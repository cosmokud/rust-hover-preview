//! Cross-process `SysListView32` reader for listings that are not Shell windows: voidtools
//! Everything results (`src/shell/explorer_hook/everything.rs`) and Q-Dir panes
//! (`src/shell/explorer_hook/q_dir.rs`).
//!
//! GOTCHA: `LVM_*`/`HDM_*` messages are `WM_USER`-range messages and are not marshaled across
//! processes; the list's window procedure dereferences struct/string pointers in its own address
//! space. A struct handed to the list must live in the list's process: `OpenProcess`, one 4 KB
//! scratch page (`PAGE_BYTES`) via `VirtualAllocEx`, `WriteProcessMemory` the struct,
//! `SendMessageTimeoutW`, `ReadProcessMemory` the answer back (see `ListViewPage`).
//! CONTRACT: every message sent here is read-only (count, hit test, row box, cell text); nothing
//! that mutates the list is ever sent.
//!
//! WHY nothing is memoized here: one full read (hit test + two cells) was measured at about
//! 0.1 ms against a 135,000-row list, a fraction of the Shell walk it replaces. The pointer
//! road's box-keyed item memo would be wrong here, not merely slow: a filter typed into the
//! listing puts another file at the same box under a parked pointer (see
//! `src/shell/explorer_hook/shell_views.rs::get_file_under_cursor`, which skips the item memo for
//! Everything/QDir rows).
//!
//! GOTCHA: an elevated listing answers nothing — `OpenProcess` fails under UIPI and messages to
//! its window are blocked. That is an absence, not an error: a page that could not be made is not
//! retried until `DENIED_RETRY_MS` (see `ListViewReads::page`), and nothing is logged.

use crate::shell::window_classes::utf16_contains_ascii_ignore_case;
use windows::core::PWSTR;
use windows::Win32::Foundation::{CloseHandle, HANDLE, WPARAM};
use windows::Win32::Graphics::Gdi::{ClientToScreen, ScreenToClient};
use windows::Win32::System::Diagnostics::Debug::{ReadProcessMemory, WriteProcessMemory};
use windows::Win32::System::Memory::{
    VirtualAllocEx, VirtualFreeEx, MEM_COMMIT, MEM_RELEASE, MEM_RESERVE, PAGE_READWRITE,
};
use windows::Win32::System::Threading::{
    OpenProcess, PROCESS_QUERY_LIMITED_INFORMATION, PROCESS_VM_OPERATION, PROCESS_VM_READ,
    PROCESS_VM_WRITE,
};
use windows::Win32::UI::Controls::{
    HDM_GETITEMCOUNT, LVHITTESTINFO, LVIF_TEXT, LVIR_BOUNDS, LVITEMW, LVM_GETHEADER,
    LVM_GETITEMCOUNT, LVM_GETITEMRECT, LVM_GETITEMTEXTW, LVM_GETNEXTITEM, LVM_GETTOPINDEX,
    LVM_HITTEST, LVNI_FOCUSED, LVNI_SELECTED,
};
use windows::Win32::UI::WindowsAndMessaging::{
    EnumChildWindows, GetClassNameW, GetClientRect, IsWindowVisible, SendMessageTimeoutW,
    SMTO_ABORTIFHUNG, SMTO_BLOCK,
};

use super::*;

/// Timeout for one list message (`SendMessageTimeoutW`).
///
/// WHY short: the answer is the whole hover, so a message not back by then is a busy or blocked
/// list (an elevated program answers nothing), and waiting longer only holds the tick.
const ANSWER_MS: u32 = 250;

/// Scratch page size in the list's own process (`VirtualAllocEx`), shared by every message.
/// UNIT: bytes; 4096. One page per list rather than one allocation per struct: a row sends one
/// struct message for its box and one per cell, each overwriting the front of this page.
const PAGE_BYTES: usize = 4096;

/// Offset of the cell-text buffer within the scratch page.
/// UNIT: `u16` index from page start, not bytes; 512 = 1024 bytes. Past every struct written at
/// page offset 0 (`LVITEMW` is 88 bytes; `exchange` rejects structs over 512 bytes) and followed
/// by `TEXT_CHARS` (512 `u16` = 1024 bytes), so text occupies bytes 1024..2048 of the 4096-byte
/// page.
const TEXT_OFFSET: usize = 512;

/// Maximum UTF-16 units read from one cell, including the terminating NUL when present.
/// UNIT: `u16` count, 512; the buffer at `TEXT_OFFSET` is `TEXT_CHARS * 2` = 1024 bytes.
const TEXT_CHARS: usize = 512;

/// Upper bound on columns read per row; `shape` clamps the header's count to `1..=MAX_COLUMNS`.
///
/// GOTCHA: cells are bounded by the list's own header column count because a list view repeats
/// the last valid cell's text for a subitem past the columns it draws (a size or date read as a
/// path); this caps a frame reporting more columns than it has.
const MAX_COLUMNS: i32 = 16;

/// Retry delay before asking again for a page that could not be made.
/// UNIT: milliseconds, 10_000. WHY: failures last for the run rather than once (an elevated
/// process cannot be opened by a lower-integrity one; Everything's `allow_lvm=0` leaves its list
/// unreadable), so this is retry rate limiting, not probing. Enforced by `ListViewReads::page`.
const DENIED_RETRY_MS: u64 = 10_000;

/// Minimum client width and height, in pixels, for a list view to be read as rows.
///
/// WHY: a frame holds same-class windows that never show a listing (Everything's own result-list
/// focus stand-in), and a list with no room to draw a row is not the one the user points at (see
/// `is_a_list_to_read`).
const THE_LIST_EDGE_PX: i32 = 50;

/// The list's process handle and the scratch page in it that its list is read through.
///
/// GOTCHA: the list's window procedure reads the struct a message carries from its own process's
/// memory, so a pointer into this process would be dereferenced against memory it cannot read;
/// the page is what makes a message about a row into the row's box. `Drop` frees the page in that
/// process (`VirtualFreeEx`) and closes the handle; owned by `ListViewReads`, so it goes when the
/// cached list changes or the resolver drops.
struct ListViewPage {
    process: HANDLE,
    remote: *mut core::ffi::c_void,
}

impl Drop for ListViewPage {
    fn drop(&mut self) {
        // SAFETY: `process` and `remote` were produced together by `ListViewPage::of`, belong to
        // this struct, and are freed/closed exactly once here.
        unsafe {
            let _ = VirtualFreeEx(self.process, self.remote, 0, MEM_RELEASE);
            let _ = CloseHandle(self.process);
        }
    }
}

impl ListViewPage {
    /// Open the list's process and allocate one scratch page there; `None` if either fails.
    ///
    /// GOTCHA: an elevated list's process refuses `OpenProcess` (higher integrity level under
    /// UIPI), and messages to its window would be blocked anyway. Retrying is gated by
    /// `ListViewReads::page` (`DENIED_RETRY_MS`), not here.
    fn of(list: HWND) -> Option<Self> {
        let mut pid = 0u32;
        if unsafe { GetWindowThreadProcessId(list, Some(&mut pid)) } == 0 || pid == 0 {
            return None;
        }

        // SAFETY: `pid` comes from `GetWindowThreadProcessId(list)`; `process` is closed on the
        // `VirtualAllocEx` failure path and otherwise owned by the returned `ListViewPage`.
        unsafe {
            let process = OpenProcess(
                PROCESS_VM_OPERATION
                    | PROCESS_VM_READ
                    | PROCESS_VM_WRITE
                    | PROCESS_QUERY_LIMITED_INFORMATION,
                false,
                pid,
            )
            .ok()?;

            let remote = VirtualAllocEx(
                process,
                None,
                PAGE_BYTES,
                MEM_COMMIT | MEM_RESERVE,
                PAGE_READWRITE,
            );
            if remote.is_null() {
                let _ = CloseHandle(process);
                return None;
            }

            Some(Self { process, remote })
        }
    }

    /// Send one read-only message with no struct argument and return its `LRESULT`.
    ///
    /// CONTRACT: `Some(v)` iff `SendMessageTimeoutW` returned nonzero; `None` on timeout or a
    /// blocked target. `v` is the raw `LRESULT` and may be `0` or `-1` (empty list count, no
    /// focused item), so callers must range-check (`shape` rejects `count <= 0`, `focused_row`
    /// filters with `row_is_in_the_list`).
    fn number(&self, list: HWND, msg: u32, wparam: usize, lparam: isize) -> Option<isize> {
        let mut answer = 0usize;
        // SAFETY: sends a pointer-free message to a window handle supplied by the caller; the
        // message result is written into the stack local `answer`.
        let sent = unsafe {
            SendMessageTimeoutW(
                list,
                msg,
                WPARAM(wparam),
                LPARAM(lparam),
                SMTO_BLOCK | SMTO_ABORTIFHUNG,
                ANSWER_MS,
                Some(&mut answer),
            )
        };

        (sent.0 != 0).then_some(answer as isize)
    }

    /// Send one read-only message whose argument is a struct through the scratch page: write
    /// `value` into the page, send the page address as `lparam`, read the answer back into
    /// `value`.
    ///
    /// CONTRACT: `false` if `size` is 0 or `> TEXT_OFFSET` bytes, or if any of the three calls
    /// fails/times out. WHY the round trip: see the cross-process note at the top of this module.
    fn exchange<T: Copy>(&self, list: HWND, msg: u32, wparam: usize, value: &mut T) -> bool {
        let size = std::mem::size_of::<T>();
        // UNIT: `size` is bytes while `TEXT_OFFSET` is a `u16` index (512); GOTCHA: the check
        // caps structs at 512 bytes, still below the text area at byte offset 1024.
        if size == 0 || size > TEXT_OFFSET {
            return false;
        }

        // SAFETY: `value` is a valid `T`, `size` bytes; `remote` is the base of a `PAGE_BYTES`
        // (4096 B) allocation in `process`, and `size <= TEXT_OFFSET` (512 B) keeps the struct below
        // the text area at 1024 B. The three messages sent through here (LVM_GETITEMRECT,
        // LVM_HITTEST, LVM_GETITEMTEXTW) write at most their own struct and, for text, the in-page
        // buffer bounded by `cchTextMax`.
        unsafe {
            if WriteProcessMemory(
                self.process,
                self.remote.cast_const(),
                (value as *const T).cast(),
                size,
                None,
            )
            .is_err()
            {
                return false;
            }

            let sent = SendMessageTimeoutW(
                list,
                msg,
                WPARAM(wparam),
                LPARAM(self.remote as isize),
                SMTO_BLOCK | SMTO_ABORTIFHUNG,
                ANSWER_MS,
                None,
            );
            if sent.0 == 0 {
                return false;
            }

            ReadProcessMemory(
                self.process,
                self.remote.cast_const(),
                (value as *mut T).cast(),
                size,
                None,
            )
            .is_ok()
        }
    }

    /// Row count and clamped column count (`1..=MAX_COLUMNS`) for the list; `None` if the list
    /// reports zero rows.
    fn shape(&self, list: HWND) -> Option<(i32, i32)> {
        let count = self.number(list, LVM_GETITEMCOUNT, 0, 0)? as i32;
        if count <= 0 {
            return None;
        }

        // The header is a separate control in the frame; its column count bounds the cells read per
        // row. A list whose header/column count cannot be read is read for the name cell only
        // (`unwrap_or(1)`).
        let columns = self
            .number(list, LVM_GETHEADER, 0, 0)
            .and_then(|header| {
                self.number(
                    HWND(header as *mut core::ffi::c_void),
                    HDM_GETITEMCOUNT,
                    0,
                    0,
                )
            })
            .unwrap_or(1) as i32;

        Some((count, columns.clamp(1, MAX_COLUMNS)))
    }

    /// One row's box, in the list's own client coordinates.
    fn row_box(&self, list: HWND, index: i32) -> Option<RECT> {
        // LVM_GETITEMRECT: `rect.left` is the input code `LVIR_BOUNDS`; the call overwrites the
        // whole RECT with the row's client box.
        let mut bounds = RECT {
            left: LVIR_BOUNDS as i32,
            ..Default::default()
        };

        self.exchange(list, LVM_GETITEMRECT, index as usize, &mut bounds)
            .then_some(bounds)
    }

    /// Cell text of one row (`LVM_GETITEMTEXTW`) up to the first NUL; `None` if the message fails.
    fn cell(&self, list: HWND, index: i32, subitem: i32) -> Option<String> {
        // The text buffer pointer is dereferenced by the list's process, so it points into the
        // page in that process; the LVITEMW carrying it also lives there (`exchange`).
        //
        // SAFETY: `remote` is a `PAGE_BYTES` (4096 B) allocation, `TEXT_OFFSET` (512 u16 = 1024 B)
        // + `TEXT_CHARS` (512 u16 = 1024 B) = 2048 B = half of `PAGE_BYTES`, so `text_at` is in
        // bounds.
        let text_at = unsafe { self.remote.cast::<u16>().add(TEXT_OFFSET) };

        let mut item = LVITEMW {
            mask: LVIF_TEXT,
            iItem: index,
            iSubItem: subitem,
            pszText: PWSTR(text_at),
            cchTextMax: TEXT_CHARS as i32,
            ..Default::default()
        };
        if !self.exchange(list, LVM_GETITEMTEXTW, index as usize, &mut item) {
            return None;
        }

        let mut text = vec![0u16; TEXT_CHARS];
        // SAFETY: reads `TEXT_CHARS * 2` (1024) bytes from `text_at` into a buffer of `TEXT_CHARS`
        // `u16`s; the source range is within the page as above.
        unsafe {
            ReadProcessMemory(
                self.process,
                text_at.cast_const().cast(),
                text.as_mut_ptr().cast(),
                TEXT_CHARS * 2,
                None,
            )
            .ok()?;
        }

        let len = text.iter().position(|ch| *ch == 0).unwrap_or(text.len());
        Some(String::from_utf16_lossy(&text[..len]))
    }

    /// Read one row by index: screen box, name cell (cell 0), remaining cells, and whether the
    /// list draws more than one column. `None` if `index` is out of range, the box is unreadable,
    /// or cell 0 is unreadable.
    fn row(&self, list: HWND, index: i32) -> Option<ListViewRow> {
        let (count, columns) = self.shape(list)?;
        if !row_is_in_the_list(index, count) {
            return None;
        }

        let box_of_row = self.row_box(list, index)?;
        // The list reports a row's box in its own client coordinates; every box the app holds is in
        // screen pixels (pointer, preview, hover hold), so translate the top-left with
        // `ClientToScreen` and keep the row's own width and height.
        let mut origin = POINT {
            x: box_of_row.left,
            y: box_of_row.top,
        };
        if !unsafe { ClientToScreen(list, &mut origin) }.as_bool() {
            return None;
        }

        // Cell 0 (the name) is required; a failed subitem read is skipped, so `cells` may be
        // shorter than the column count.
        let mut cells = vec![self.cell(list, index, 0)?];
        for subitem in 1..columns {
            let Some(cell) = self.cell(list, index, subitem) else {
                continue;
            };
            cells.push(cell);
        }

        Some(ListViewRow {
            index,
            list: list.0 as isize,
            bounds: RECT {
                left: origin.x,
                top: origin.y,
                right: origin.x + (box_of_row.right - box_of_row.left),
                bottom: origin.y + (box_of_row.bottom - box_of_row.top),
            },
            columns: columns > 1,
            cells,
        })
    }

    /// The row whose own box holds `point` on the screen, or `None`.
    fn row_at(&self, list: HWND, point: POINT) -> Option<ListViewRow> {
        let (count, _) = self.shape(list)?;

        let mut client = point;
        if !unsafe { ScreenToClient(list, &mut client) }.as_bool() {
            return None;
        }

        // GOTCHA: `LVM_HITTEST` names row 0 for a point above the first row and the last drawn row
        // for one below it, and its flags are unreliable (`LVHT_NOWHERE` inside a wide row). A
        // point outside the client rect is refused first, and `row_held_by` then requires the
        // candidate's own box to hold the point.
        let mut area = RECT::default();
        unsafe { GetClientRect(list, &mut area) }.ok()?;
        if !holds_point(area, client) {
            return None;
        }

        let mut hit = LVHITTESTINFO {
            pt: client,
            ..Default::default()
        };
        if !self.exchange(list, LVM_HITTEST, 0, &mut hit) {
            return None;
        }

        let top = self.number(list, LVM_GETTOPINDEX, 0, 0).unwrap_or(0) as i32;
        let index = row_held_by(client, hit.iItem, top, count, |index| {
            self.row_box(list, index)
        })?;

        self.row(list, index)
    }

    /// The focused row, or the first selected row when none is focused (a listing shows selection
    /// as current when focus is elsewhere); `None` if neither names an in-range row.
    fn focused_row(&self, list: HWND) -> Option<ListViewRow> {
        let (count, _) = self.shape(list)?;

        let index = [LVNI_FOCUSED, LVNI_SELECTED]
            .into_iter()
            .find_map(|flags| {
                // `usize::MAX` is `-1` to the list: search from before the first row. First with
                // `LVNI_FOCUSED`, else `LVNI_SELECTED`; `row_is_in_the_list` filters stale answers
                // (e.g. `-1` for an empty list).
                self.number(list, LVM_GETNEXTITEM, usize::MAX, flags as isize)
                    .map(|index| index as i32)
                    .filter(|index| row_is_in_the_list(*index, count))
            })?;

        self.row(list, index)
    }
}

/// Whether a UTF-16 class name contains `SysListView32` (case-insensitive substring).
fn is_a_list_view(class_name: &[u16]) -> bool {
    utf16_contains_ascii_ignore_case(class_name, b"syslistview32")
}

/// Whether a list view is one to read rows out of: class `SysListView32`, visible, and client
/// area at least `THE_LIST_EDGE_PX` in both dimensions.
///
/// WHY class and visibility, never control id: a frame's ids change per version, and other
/// windows in the frame (hidden focus stand-in, `SysHeader32`, status bar, toolbar search box) do
/// not answer a listing's questions. A list with no room to draw a row is not the one pointed at.
pub(super) fn is_a_list_to_read(window: HWND) -> bool {
    let mut class_name = [0u16; 256];
    // SAFETY: GetClassNameW writes at most `class_name.len()` UTF-16 units into the stack buffer.
    let len = unsafe { GetClassNameW(window, &mut class_name) };
    if len <= 0 || !is_a_list_view(&class_name[..len as usize]) {
        return false;
    }

    // SAFETY: queries a window handle; no dereference.
    if !unsafe { IsWindowVisible(window) }.as_bool() {
        return false;
    }

    let mut area = RECT::default();
    // SAFETY: GetClientRect writes a RECT into the stack buffer.
    unsafe { GetClientRect(window, &mut area) }.is_ok()
        && area.right - area.left >= THE_LIST_EDGE_PX
        && area.bottom - area.top >= THE_LIST_EDGE_PX
}

/// The first `is_a_list_to_read` child of `frame` in `EnumChildWindows` order; used for
/// Everything, whose frame holds one result list.
///
/// Q-Dir has four panes, so its list is resolved from the item/point window instead (see
/// `src/shell/explorer_hook/q_dir.rs::the_q_dir_list_of`).
pub(super) fn the_list_in(frame: HWND) -> Option<HWND> {
    struct TheSearch {
        found: Option<HWND>,
    }

    unsafe extern "system" fn the_first_visible_list(hwnd: HWND, lparam: LPARAM) -> BOOL {
        let search = &mut *(lparam.0 as *mut TheSearch);
        if search.found.is_some() {
            return BOOL(0);
        }

        if !is_a_list_to_read(hwnd) {
            return BOOL(1);
        }

        search.found = Some(hwnd);
        BOOL(1)
    }

    let mut search = TheSearch { found: None };
    // SAFETY: the callback is a plain function of this module, handed a pointer to `search`, which
    // outlives the synchronous enumeration.
    unsafe {
        let _ = EnumChildWindows(
            frame,
            Some(the_first_visible_list),
            LPARAM(&mut search as *mut TheSearch as isize),
        );
    }

    search.found
}

/// Cached scratch page for one list window, held in `ItemResolver::list_view` while that list is
/// the one being read.
///
/// WHY keyed by list (`isize` HWND) rather than frame: the page lives in the owning process, so a
/// second app instance is another process and handle, and a Q-Dir frame holds four lists (one per
/// pane). Dropping frees the page (see `ListViewPage`).
pub(super) struct ListViewReads {
    list: isize,
    /// Nothing until first needed, or when allocation failed — see `page`.
    page: Option<ListViewPage>,
    /// Earliest instant to retry after a failed page allocation; prevents asking an unreadable
    /// listing every tick (`DENIED_RETRY_MS`).
    retry_at: Option<Instant>,
}

impl ListViewReads {
    fn of(list: isize) -> Self {
        Self {
            list,
            page: None,
            retry_at: None,
        }
    }

    /// Return the list's page, allocating it on first use or after `retry_at`; `None` if allocation
    /// fails or the retry delay has not elapsed.
    fn page(&mut self) -> Option<&ListViewPage> {
        if self.page.is_none() {
            if self
                .retry_at
                .is_some_and(|retry_at| Instant::now() < retry_at)
            {
                return None;
            }

            self.page = ListViewPage::of(HWND(self.list as *mut core::ffi::c_void));
            self.retry_at = self
                .page
                .is_none()
                .then(|| Instant::now() + Duration::from_millis(DENIED_RETRY_MS));
        }

        self.page.as_ref()
    }
}

/// One row of a list view as the list itself describes it.
pub(super) struct ListViewRow {
    /// Zero-based list row index; `ListViewRow::item` converts it to one-based for
    /// `HoveredItem::index`.
    pub(super) index: i32,
    /// HWND as `isize` of the list window the row is drawn in; becomes `HoveredItem::native_window`.
    pub(super) list: isize,
    /// Row box in screen pixels (translated from list client coordinates by `row`).
    pub(super) bounds: RECT,
    /// Cell strings, cell 0 = name first; later cells follow column order, with failed subitem
    /// reads skipped (may be shorter than the column count).
    pub(super) cells: Vec<String>,
    /// True when the list draws more than one column; copied into `ItemText::columns`, so
    /// `HoveredItem::draws_columns` is true (`src/shell/explorer_hook/views.rs::HoveredItem::draws_columns`).
    pub(super) columns: bool,
}

impl ListViewRow {
    /// Build the `HoveredItem` for this row: one-based `index`, trimmed cell 0 as `name`, screen
    /// `bounds`, list window as `native_window`, `ItemText { all: bounds, name: bounds, columns }`,
    /// and `active_pane_vouched: false`.
    ///
    /// GOTCHA: `value`/`description` are always `None` — a `SysListView32` row exposes no
    /// accessible value or path. The path is rebuilt from the cells by
    /// `src/shell/explorer_hook/everything.rs::row_file` /
    /// `src/shell/explorer_hook/q_dir.rs::row_file_in_folder`, which gate on the file's own entry
    /// (`normalize_media_path` -> `src/formats/head.rs::Facts::read` + content sniff): a
    /// filesystem read per look, not a list read, and `item_file_path` re-reads the row by index
    /// for the cells.
    /// WHY both text boxes = `bounds`: a details row draws its text across the row, so
    /// `Avoid Details` keeps the whole row clear and `Avoid Filename` narrows from the left to
    /// the measured name width (`HoveredItem::avoid_box`, `HoveredItem::name_box`).
    pub(super) fn item(&self) -> HoveredItem {
        HoveredItem {
            index: Some(self.index + 1),
            name: self.name().to_string(),
            value: None,
            description: None,
            bounds: self.bounds,
            text: Some(ItemText {
                all: self.bounds,
                name: self.bounds,
                columns: self.columns,
            }),
            native_window: self.list,
            active_pane_vouched: false,
        }
    }

    /// The row's name: its first cell, trimmed (empty if there are no cells).
    fn name(&self) -> &str {
        self.cells
            .first()
            .map(|cell| cell.trim())
            .unwrap_or_default()
    }
}

/// Get (or replace) the resolver's cached `ListViewReads` for `list` and return its page.
///
/// INVARIANT: the cache holds the page for the last list requested; switching lists drops the
/// previous `ListViewReads`, freeing its page in the old process.
fn the_reads_of(resolver: &mut ItemResolver, list: HWND) -> Option<&ListViewPage> {
    let list = list.0 as isize;
    if resolver
        .list_view
        .as_ref()
        .is_none_or(|reads| reads.list != list)
    {
        resolver.list_view = Some(ListViewReads::of(list));
    }

    resolver.list_view.as_mut()?.page()
}

/// Read row `index` (zero-based) from `list` using the resolver's cached page.
pub(super) fn row_of_list(
    resolver: &mut ItemResolver,
    list: HWND,
    index: i32,
) -> Option<ListViewRow> {
    the_reads_of(resolver, list)?.row(list, index)
}

/// Read the row at screen `point` in `list` using the resolver's cached page.
pub(super) fn row_at_in_list(
    resolver: &mut ItemResolver,
    list: HWND,
    point: POINT,
) -> Option<ListViewRow> {
    the_reads_of(resolver, list)?.row_at(list, point)
}

/// Read the keyboard-focused row of `list` using the resolver's cached page.
pub(super) fn focused_row_in_list(resolver: &mut ItemResolver, list: HWND) -> Option<ListViewRow> {
    the_reads_of(resolver, list)?.focused_row(list)
}

/// Whether `index` is a valid row index for a list of `count` rows.
///
/// CONTRACT: `0 <= index < count`. A list that moved under an answer can return `-1` (empty
/// results-list focus) or an index past the end, and such an index is no row.
pub(super) fn row_is_in_the_list(index: i32, count: i32) -> bool {
    index >= 0 && index < count
}

/// Candidate row indices from a hit-test answer, in lookup order: `hit` as absolute, then
/// `hit + top` (relative to the first drawn row, from `LVM_GETTOPINDEX`); out-of-range candidates
/// become `None`.
///
/// GOTCHA: `LVM_HITTEST` names a row whether or not the point is on one (row 0 above the first
/// row, the last drawn row below it), and its flags are unreliable (`LVHT_NOWHERE` inside a wide
/// row); callers must verify a candidate's own box (`row_held_by`).
pub(super) fn hit_rows(hit: i32, top: i32, count: i32) -> [Option<i32>; 2] {
    [hit, hit + top].map(|index| row_is_in_the_list(index, count).then_some(index))
}

/// The first candidate of `hit_rows(hit, top, count)` whose box holds `point` (`box_of_row` is in
/// the same coordinate space as `point`); `None` if none does.
pub(super) fn row_held_by(
    point: POINT,
    hit: i32,
    top: i32,
    count: i32,
    box_of_row: impl Fn(i32) -> Option<RECT>,
) -> Option<i32> {
    hit_rows(hit, top, count)
        .into_iter()
        .flatten()
        .find(|index| box_of_row(*index).is_some_and(|box_of_row| holds_point(box_of_row, point)))
}

/// Whether `rect` holds `point` with exclusive right/bottom edges, so edge-to-edge rows partition
/// points without overlap. Same convention as `src/shell/explorer_hook/locations.rs::point_in_box`.
pub(super) fn holds_point(rect: RECT, point: POINT) -> bool {
    point.x >= rect.left && point.x < rect.right && point.y >= rect.top && point.y < rect.bottom
}
