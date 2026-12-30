//! Window-class predicates for Explorer, its dialogs and other file listings, plus the
//! foreground and point readers built on them; used by the preview loop and the Explorer hook.
//!
//! WHY here: the preview loop and the hook ask the same questions out of desktop facts read on
//! the spot, so this module holds no hook state (no cached view, no item under the pointer) and
//! takes no lock. `src/app/seam.rs::a_listing_is_previewed` combines these predicates with the
//! published per-listing switch facts.
//!
//! GOTCHA: `WindowFromPoint` names the `tooltips_class32` popup standing over a row while the
//! press goes to the row beneath it; read through the tooltip, a press on a row's text is nobody's
//! listing, the pin is lowered behind that program and raised again by the pick. Both the hook's
//! pointer tick (`src/shell/explorer_hook/hover_location.rs::PointerTick::of`) and the wheel hook's
//! press road (`src/shell/wheel_input.rs::note_a_press`) read it through
//! `the_window_under_the_point`, which steps off the tooltip and descends to the leaf.
//!
//! INVARIANT: class checks only, never the process image (except `window_process_image_matches`):
//! explorer.exe also owns the desktop, taskbar, Start menu and search box, so a process test
//! answers yes for all of them. The desktop icon view is a listing of its own
//! (`desktop_class_matches`, recognised by its own tree); Explorer folder windows stay the two
//! browser frame classes (`explorer_class_matches`); the rest of the shell is no listing.

use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{CloseHandle, HWND, POINT, RECT};
use windows::Win32::Graphics::Gdi::ScreenToClient;
use windows::Win32::System::Threading::{
    OpenProcess, QueryFullProcessImageNameW, PROCESS_NAME_WIN32, PROCESS_QUERY_LIMITED_INFORMATION,
};
use windows::Win32::UI::WindowsAndMessaging::{
    ChildWindowFromPointEx, FindWindowExW, GetAncestor, GetClassNameW, GetDlgItem,
    GetForegroundWindow, GetWindow, GetWindowRect, GetWindowThreadProcessId, IsWindowVisible,
    WindowFromPoint, CWP_SKIPDISABLED, CWP_SKIPINVISIBLE, CWP_SKIPTRANSPARENT, GA_ROOT,
    GW_HWNDNEXT,
};

/// Frame a window stands in: the top-level window (`GetAncestor` with `GA_ROOT`) whose band every
/// part of it is drawn in.
///
/// GOTCHA: the window under the point inside a listing is usually a child (tree, `DirectUIHWND`,
/// rows, toolbar, status bar), not the `CabinetWClass` frame; every app question about it (is this
/// Explorer, is this the listing a pin goes behind) is about the frame, and a placement behind a
/// child is a no-op. Callers map through `the_frame_of` before matching or placing
/// (`explorer_class_matches`, `src/shell/explorer_hook/window_state.rs::a_press_puts_us_behind`,
/// `src/shell/wheel_input.rs::note_a_press`).
///
/// CONTRACT: invalid `hwnd` or a failed `GetAncestor` returns the input; an already top-level
/// window returns itself. One `GetAncestor`, no lock or allocation, so a low-level hook may call it.
pub(crate) fn the_frame_of(hwnd: HWND) -> HWND {
    if hwnd.is_invalid() {
        return hwnd;
    }

    // SAFETY: asks the desktop for the ancestor of a handle it gave out; dereferences nothing.
    let frame = unsafe { GetAncestor(hwnd, GA_ROOT) };
    if frame.is_invalid() {
        hwnd
    } else {
        frame
    }
}

/// Window a screen point is really over: `WindowFromPoint`, with a `tooltips_class32` tooltip
/// stripped and replaced by the first window below it in the z-order, descended to its leaf.
///
/// GOTCHA: a `tooltips_class32` popup is a top-level window of the program whose row it describes,
/// often created without `WS_EX_TRANSPARENT` (measured on Everything's and Explorer's tooltips),
/// so `WindowFromPoint` answers it while the press itself goes through to the window beneath it
/// (a tooltip takes no clicks). Read as the answer, a press on a row's text names a window of
/// nobody's listing: `a_listing_is_previewed` answers no, `a_press_puts_us_behind` lowers the pin
/// behind that program, and the pick raises it again a tick later — the listing flashes over the
/// pin for one click. The wrong answer also keeps a hover of that row from being read and leaves
/// the item's frame unplaceable while the tooltip is up.
///
/// WHY z-order walk below the tooltip rather than its owner: Everything's tooltips carry no owner
/// (measured), and an owned tooltip belongs to the window that put it up, not to the row beneath.
///
/// CONTRACT: an invalid `WindowFromPoint` result is returned as-is; a tooltip with no window below
/// it holding the point returns the tooltip itself. The window found below is descended with
/// `the_leaf_at` (the leaf, not the frame: a listing's rows are children of its frame and an item
/// resolves in the window it is drawn in, see `src/shell/explorer_hook/views.rs::ItemWindow`).
///
/// Cost: one `WindowFromPoint`; where a tooltip was named, the bounded z-order walk and the leaf
/// descent (class + rect reads per window). Nothing paid when no tooltip is up. Callers:
/// `src/shell/explorer_hook/hover_location.rs::PointerTick::of` and
/// `src/shell/wheel_input.rs::note_a_press`.
pub(crate) fn the_window_under_the_point(point: POINT) -> HWND {
    // SAFETY: asks the desktop about its own z-order at a screen point; dereferences nothing.
    let named = unsafe { WindowFromPoint(point) };
    if named.is_invalid() || !tooltip_class_matches(named) {
        return named;
    }

    // Tooltip itself when nothing below it holds the point: the desktop's answer is no worse than
    // none, and such a reading cannot be improved here.
    let Some(below) = (unsafe { the_window_below_a_tooltip(named, point) }) else {
        return named;
    };

    // CONTRACT: the window below is answered as the hit test would: the leaf, not the frame. A
    // listing's rows are children of its frame and the frame answers no item the rows draw (see
    // `src/shell/explorer_hook/views.rs::ItemWindow`).
    unsafe { the_leaf_at(below, point) }
}

/// Whether a window is drawn over a listing rather than being part of it: a `tooltips_class32`
/// tooltip or a menu's `#32768`.
///
/// ORDER: asked before any frame/listing predicate because a popup is its own root and every
/// frame/class test answers no for it; read as another program's window, a press there lowers the
/// pin behind that program (`src/shell/explorer_hook/window_state.rs::the_pick_road_answers` and
/// `a_press_puts_us_behind`). Everything shows a `tooltips_class32` over the text of a result row
/// with no delay at all, which is why a press on row text flashed the pin for one click while a
/// press on the row's empty part did not.
///
/// One class read, no lock/allocation: a `WH_MOUSE_LL` callback reaches this through
/// `src/shell/explorer_hook/window_state.rs::the_pick_road_answers`.
pub(crate) fn popup_class_matches(hwnd: HWND) -> bool {
    if hwnd.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(hwnd, &mut class_name);
        len > 0
            && (utf16_contains_ascii_ignore_case(&class_name[..len as usize], b"tooltips_class32")
                || utf16_contains_ascii_ignore_case(&class_name[..len as usize], b"#32768"))
    }
}

/// Deepest visible, enabled, non-transparent child holding `point` inside `window`, or `window`
/// itself when it has none: the descent `WindowFromPoint` makes, applied to the window a tooltip
/// stands over (`the_window_under_the_point`).
///
/// CONTRACT: at most `THE_DESCENT_LIMIT` iterations; returns the current window when
/// `ScreenToClient` fails or `ChildWindowFromPointEx` yields no distinct valid child.
///
/// SAFETY: asks the desktop about a window tree it handed out; dereferences nothing.
unsafe fn the_leaf_at(window: HWND, point: POINT) -> HWND {
    /// Depth bound for the child descent: a listing's rows sit a few levels below its frame; keeps
    /// a tree this app cannot walk from looping forever.
    const THE_DESCENT_LIMIT: usize = 16;

    let mut at = window;
    for _ in 0..THE_DESCENT_LIMIT {
        let mut inside = point;
        if !unsafe { ScreenToClient(at, &mut inside) }.as_bool() {
            return at;
        }

        // SAFETY: asks the desktop for a child of a window it gave out, at a point already converted
        // to that window's client coordinates.
        let child = unsafe {
            ChildWindowFromPointEx(
                at,
                inside,
                CWP_SKIPINVISIBLE | CWP_SKIPDISABLED | CWP_SKIPTRANSPARENT,
            )
        };
        if child.is_invalid() || child == at {
            return at;
        }

        at = child;
    }

    at
}

/// First visible top-level window below `tooltip` in the z-order that is not a tooltip and whose
/// box holds `point`, or `None` when the walk finds none (`the_window_under_the_point`).
///
/// SAFETY: `tooltip` is a window handle named by the desktop; the walk follows `GW_HWNDNEXT` over
/// top-level windows. Bounded by `THE_WALK_LIMIT` (300) so an unwalkable z-order terminates.
unsafe fn the_window_below_a_tooltip(tooltip: HWND, point: POINT) -> Option<HWND> {
    /// Z-order walk bound below a tooltip: larger than any desktop stacks; ensures a walk that
    /// cannot finish terminates.
    const THE_WALK_LIMIT: usize = 300;

    let mut below = unsafe { GetWindow(tooltip, GW_HWNDNEXT) }.ok()?;
    for _ in 0..THE_WALK_LIMIT {
        if below.is_invalid() {
            return None;
        }

        if unsafe { IsWindowVisible(below) }.as_bool()
            && !tooltip_class_matches(below)
            && unsafe { holds_the_point(below, point) }
        {
            return Some(below);
        }

        below = unsafe { GetWindow(below, GW_HWNDNEXT) }.ok()?;
    }

    None
}

/// Whether `window`'s screen box holds `point`.
/// UNIT: screen coordinates; half-open `[left, right) x [top, bottom)` (right and bottom edges are
/// outside).
///
/// SAFETY: asks the desktop for the rect of a window it gave out; dereferences nothing.
unsafe fn holds_the_point(window: HWND, point: POINT) -> bool {
    let mut box_of = RECT::default();
    if unsafe { GetWindowRect(window, &mut box_of) }.is_err() {
        return false;
    }

    point.x >= box_of.left
        && point.x < box_of.right
        && point.y >= box_of.top
        && point.y < box_of.bottom
}

/// Whether a window is a `tooltips_class32` tooltip; asked of the window itself rather than of
/// its frame, because a tooltip is its own root.
///
/// One class read, no lock/allocation: a `WH_MOUSE_LL` callback reaches this through
/// `the_window_under_the_point` (`src/shell/wheel_input.rs::note_a_press`).
pub(crate) fn tooltip_class_matches(hwnd: HWND) -> bool {
    if hwnd.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(hwnd, &mut class_name);
        len > 0
            && utf16_contains_ascii_ignore_case(&class_name[..len as usize], b"tooltips_class32")
    }
}

/// Whether the window in front is a previewable listing: `GetForegroundWindow` plus
/// `src/app/seam.rs::a_listing_is_previewed` (Explorer folder frame, gated browse dialog /
/// Everything / Q-Dir / Arke / rustyfiles / GPUI app, visible desktop icon view); an invalid
/// foreground answers false.
///
/// Uncached sibling of `src/shell/explorer_hook/window_state.rs::is_foreground_explorer` (which
/// memoises via `src/shell/explorer_hook/focus_items.rs::is_explorer_window`, 1 s TTL) and
/// `the_front_is_a_listing` (uncached). Callers: `src/ui/preview_window/event_loop.rs` — the
/// pin-press listing test and the pin-band lowering check. Lock-free and allocation-free: class
/// checks plus the GPUI process-image check.
pub(crate) fn the_foreground_is_explorer() -> bool {
    unsafe {
        let foreground = GetForegroundWindow();
        if foreground.is_invalid() {
            return false;
        }
        crate::app::seam::a_listing_is_previewed(foreground)
    }
}

/// Whether a window is part of an Explorer folder window: the class of `the_frame_of(hwnd)`
/// contains `cabinetwclass` or `explorerwclass` (ASCII case-insensitive; the browser frame a
/// folder is drawn in and the legacy `ExploreWClass`).
///
/// WHY class-only: explorer.exe also owns `Progman`/`WorkerW` (desktop), the taskbar and Start
/// menu, so a process test would answer yes for all of them.
///
/// GOTCHA: tested on the frame, because a click inside a listing lands on a child; a child-only
/// test answered no in the file view (pin never put behind the listing) and asked placements to
/// go behind a child, which the desktop ignores.
pub(crate) fn explorer_class_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(frame, &mut class_name);
        if len <= 0 {
            return false;
        }

        let class_name = &class_name[..len as usize];
        utf16_contains_ascii_ignore_case(class_name, b"cabinetwclass")
            || utf16_contains_ascii_ignore_case(class_name, b"explorerwclass")
    }
}

/// Whether a window is the desktop's own icon view: a `Progman` or `WorkerW` (animated wallpaper)
/// frame holding `SHELLDLL_DefView` -> `SysListView32`.
///
/// It is a listing of its own, never an Explorer folder window: `explorer_class_matches` stays
/// folder-only because the window counts, pace and covered-window rule are read from Explorer
/// frames, while the desktop is always on screen. Its rows are desktop icons; the desktop Shell
/// view answers the same filesystem paths as a folder view
/// (`src/shell/explorer_hook/desktop.rs`).
///
/// CONTRACT: tree-only, no visibility check (`desktop_listing_matches` adds the visible checks).
/// Asked of the root frame class and its `SHELLDLL_DefView`/`SysListView32` children, so a
/// wallpaper-only `WorkerW` is no listing. One class read + two child lookups, no lock/allocation;
/// a `WH_MOUSE_LL` callback reaches this through `src/app/seam.rs::a_listing_is_previewed`.
pub(crate) fn desktop_class_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);
    !frame.is_invalid() && desktop_frame_class_matches(frame) && desktop_icon_view(frame).is_some()
}

/// Whether a window is the desktop icon view and its icons are showing: the same tree as
/// `desktop_class_matches` with the frame and the `SysListView32` icon list visible
/// (`View -> Show desktop icons` on).
///
/// Asked by `src/app/seam.rs::a_listing_is_previewed` and the window counts
/// (`src/shell/explorer_hook/window_state.rs::get_explorer_window_counts`): with icons hidden the
/// desktop is no listing to keep the loop awake for or to resolve an invisible row in.
pub(crate) fn desktop_listing_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);
    !frame.is_invalid()
        && unsafe { IsWindowVisible(frame).as_bool() }
        && desktop_frame_class_matches(frame)
        && desktop_icon_view(frame).is_some_and(|list| unsafe { IsWindowVisible(list).as_bool() })
}

/// Whether `frame`'s class is exactly `Progman` or `WorkerW` (ASCII case-insensitive): the two
/// top-level classes the desktop icon view stands under.
fn desktop_frame_class_matches(frame: HWND) -> bool {
    unsafe {
        let mut class_name = [0u16; 32];
        let len = GetClassNameW(frame, &mut class_name);
        if len <= 0 {
            return false;
        }
        let class_name = &class_name[..len as usize];
        (class_name.len() == b"Progman".len()
            && starts_with_ascii_ignore_case(class_name, b"Progman"))
            || (class_name.len() == b"WorkerW".len()
                && starts_with_ascii_ignore_case(class_name, b"WorkerW"))
    }
}

/// The `SysListView32` (`FolderView`) the Shell draws the desktop icons in, under `frame`;
/// `None` when the `SHELLDLL_DefView` -> `SysListView32` child chain is missing.
fn desktop_icon_view(frame: HWND) -> Option<HWND> {
    unsafe {
        let def_view = FindWindowExW(frame, None, w!("SHELLDLL_DefView"), PCWSTR::null()).ok()?;
        if def_view.is_invalid() {
            return None;
        }
        let list = FindWindowExW(def_view, None, w!("SysListView32"), PCWSTR::null()).ok()?;
        (!list.is_invalid()).then_some(list)
    }
}

/// Control id of the name field every Common Item Dialog carries (`File name:` on Open or Save
/// As, `Folder:` on a folder pick).
/// CONTRACT: control id 1148; tells a file dialog from other `#32770` windows: a message box has a
/// `Static` and buttons and no name field, and a property sheet is a `SysTabControl32` over nested
/// `#32770`s with none either (see `file_dialog_class_matches`).
pub(crate) const THE_NAME_EDIT_CONTROL_ID: i32 = 1148;

/// Whether a window is part of a Common Item Dialog: a Vista+ file dialog drawn for another
/// program (Chrome's or Notepad's `Ctrl`+`O`, a `Save As`, a folder pick).
///
/// It is a listing and nothing like an Explorer frame: an owned `#32770` in the requesting
/// process with shell-drawn contents (`DUIViewWndClassName` holding `DirectUIHWND` rows, the
/// navigation pane and address breadcrumb). The shown folder is read from the dialog
/// (`src/shell/explorer_hook/file_dialog.rs`) and items are named by the shell as in a folder view,
/// so the hook must recognise it as a listing.
///
/// INVARIANT: all three facts are tested on `the_frame_of(hwnd)`; each alone is wrong. `#32770`
/// is also a message box, property sheet and print dialog, so `THE_NAME_EDIT_CONTROL_ID` narrows
/// it to a file dialog and `DUIViewWndClassName` says the shell draws rows in it. A `#32770`
/// missing either is no listing (answering yes would put a hover over anything a program asks).
///
/// One class read + `GetDlgItem` + `FindWindowExW`, no lock/allocation: a `WH_MOUSE_LL` callback
/// reaches this through `src/app/seam.rs::a_listing_is_previewed`, so it may not wait. Not memoized
/// here: the hook's cached form `src/shell/explorer_hook/focus_items.rs::is_explorer_window` (1 s
/// `EXPLORER_WINDOW_CACHE_TTL_MS`) is the memo.
pub(crate) fn file_dialog_class_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(frame, &mut class_name);
        if len <= 0 || !utf16_contains_ascii_ignore_case(&class_name[..len as usize], b"#32770") {
            return false;
        }

        // Name-field control id: a message box or property sheet has none; a dialog with one asks
        // for a file.
        if GetDlgItem(frame, THE_NAME_EDIT_CONTROL_ID).is_err() {
            return false;
        }

        // Shell row host: a plain `#32770` (message box, settings page) has none.
        FindWindowExW(frame, None, w!("DUIViewWndClassName"), PCWSTR::null()).is_ok()
    }
}

// Listing kinds (combined by `src/app/seam.rs::a_listing_is_previewed`): Explorer folder
// (`explorer_class_matches`), Common Item Dialog (`file_dialog_class_matches`, gated by
// `BROWSE_DIALOG_PREVIEWS`), Everything (`everything_class_matches`), Q-Dir
// (`q_dir_class_matches`), Arke (`arke_class_matches`), rustyfiles/other GPUI
// (`gpui_class_matches` + `window_process_image_matches`), and desktop icon view
// (`desktop_listing_matches`). One predicate per kind; switchable kinds are gated by their own
// published `RunFact<AtomicBool>` in seam, never here (hook callbacks may not lock); Explorer and
// desktop have no switch. Anything asking "is this Explorer's own folder window" uses
// `explorer_class_matches`, which stays folder-only: counting another kind as one would move the
// window counts, pace and covered-window rule.

/// Whether a window is a voidtools Everything frame, including a second instance's frame.
///
/// `EVERYTHING` is 1.5.0.1423b's class; a non-first instance reports the instance in brackets
/// (`EVERYTHING_(1.5a)`) and is read as the same class. The bracket also keeps the program's other
/// windows out: `EVERYTHING_TASKBAR_NOTIFICATION` (IPC) and `EVERYTHING_RESULT_LIST_FOCUS` (hidden
/// rows focus stand-in) append something plainer to the same letters and draw no listing.
///
/// CONTRACT: frame class via `the_frame_of`; see `a_frame_class_of_everything`.
pub(crate) fn everything_class_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(frame, &mut class_name);
        len > 0 && a_frame_class_of_everything(&class_name[..len as usize])
    }
}

/// Whether a UTF-16 class name is Everything's frame class: exact `everything` (ASCII
/// case-insensitive) or a name starting with `everything_(` (second-instance form; see
/// `everything_class_matches` for why the bracket separates it from the program's other windows).
///
/// Allocation-free single pass; a `WH_MOUSE_LL` callback reaches this through
/// `src/app/seam.rs::a_listing_is_previewed` and may not wait.
pub(crate) fn a_frame_class_of_everything(class_name: &[u16]) -> bool {
    const THE_FRAME: &[u8] = b"everything";
    const AN_INSTANCE: &[u8] = b"everything_(";

    if class_name.len() < THE_FRAME.len() {
        return false;
    }

    class_name.len() == THE_FRAME.len() && starts_with_ascii_ignore_case(class_name, THE_FRAME)
        || starts_with_ascii_ignore_case(class_name, AN_INSTANCE)
}

/// Whether a window is a Q-Dir frame: class `ATL:` followed by the hex address of the window
/// procedure that draws it (see `a_frame_class_of_q_dir`).
///
/// Q-Dir draws one frame holding four panes; its class is an ATL host's own, `ATL:` plus that
/// address. The address moves with ASLR and every update, so the `ATL:` prefix is the whole
/// non-volatile fact; matching any suffix would answer for one build on one boot only.
pub(crate) fn q_dir_class_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(frame, &mut class_name);
        len > 0 && a_frame_class_of_q_dir(&class_name[..len as usize])
    }
}

/// Whether a UTF-16 class name is Q-Dir's frame class: `atl:` prefix (ASCII case-insensitive)
/// followed by at least 8 hex digits and nothing else, per `q_dir_class_matches`.
///
/// CONTRACT: all characters after the colon must be ASCII hex digits and the suffix at least 8
/// chars, so a bare prefix or truncated address is rejected.
/// Allocation-free single pass; a `WH_MOUSE_LL` callback reaches this through
/// `src/app/seam.rs::a_listing_is_previewed` and may not wait.
pub(crate) fn a_frame_class_of_q_dir(class_name: &[u16]) -> bool {
    const THE_PREFIX: &[u8] = b"atl:";
    const THE_SHORTEST_ADDRESS: usize = 8;

    class_name.len() >= THE_PREFIX.len() + THE_SHORTEST_ADDRESS
        && starts_with_ascii_ignore_case(class_name, THE_PREFIX)
        && class_name[THE_PREFIX.len()..]
            .iter()
            .all(|ch| *ch < 0x80 && (*ch as u8).is_ascii_hexdigit())
}

/// Whether a window is an Arke frame (`github.com/Koimsurai/Arke`): frame class exactly
/// `ArkeWindow` (ASCII case-insensitive), which Arke registers itself.
///
/// GOTCHA: popups, menus and tooltips carry `ArkeWindow.Popup`, so the class is matched whole and
/// a popup is never a frame.
///
/// Allocation-free single class lookup; a low-level hook callback reaches this through
/// `src/app/seam.rs::a_listing_is_previewed` (see `the_frame_of`).
pub(crate) fn arke_class_matches(hwnd: HWND) -> bool {
    a_frame_class_is_one_of(hwnd, &[b"arkewindow"])
}

/// Whether a window is a GPUI window: frame class `Zed::Window` (stock GPUI) or `GPUI::Window`
/// (rf-gpui, rustyfiles 1.3 and later), matched whole and ASCII case-insensitively.
///
/// The class is shared by every GPUI program, so it is not by itself a listing: callers also ask
/// the process image (`window_process_image_matches`) and the program's switch (see
/// `src/app/seam.rs::a_listing_is_previewed`). Allocation-free single class lookup, so a
/// low-level hook may ask it.
///
/// `GPUI::PlatformWindow` is deliberately not matched: GPUI's hidden platform message window
/// (created sizeless, never shown), not a window in which a program draws files.
pub(crate) fn gpui_class_matches(hwnd: HWND) -> bool {
    a_frame_class_is_one_of(hwnd, &[b"zed::window", b"gpui::window"])
}

/// Whether the frame class of `hwnd` equals one of `classes` (whole class, ASCII
/// case-insensitive). `the_frame_of` names the frame, so a popup or child answers for the frame
/// it stands in.
fn a_frame_class_is_one_of(hwnd: HWND, classes: &[&[u8]]) -> bool {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 128];
        let len = GetClassNameW(frame, &mut class_name);
        if len <= 0 {
            return false;
        }

        let class_name = &class_name[..len as usize];
        classes.iter().any(|class| {
            class_name.len() == class.len()
                && class_name
                    .iter()
                    .zip(class.iter())
                    .all(|(ch, byte)| *ch < 0x80 && (*ch as u8).eq_ignore_ascii_case(byte))
        })
    }
}

/// Whether the program behind `hwnd` has image leaf name `exe` (e.g. `rustyfiles.exe`): the last
/// `\` or `/` component of its full image path, ASCII case-insensitive and exact length.
///
/// WHY process image: a window class is not the program — the GPUI class is shared by every GPUI
/// application and a WinUI 3 class by every WinUI 3 application — so the executable name is what
/// tells one program from another.
///
/// CONTRACT: `the_frame_of(hwnd)` supplies the frame; invalid frame/pid, an unopenable process
/// (another user's, elevated from non-elevated) or a failed query answers false. Cost: one
/// `GetWindowThreadProcessId`, one `OpenProcess`, one `QueryFullProcessImageNameW` into a 1024-u16
/// stack buffer and one `CloseHandle`; no lock and no heap allocation, so a low-level hook may ask.
pub(crate) fn window_process_image_matches(hwnd: HWND, exe: &[u8]) -> bool {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return false;
    }

    let mut pid = 0u32;
    // SAFETY: asks the desktop for the process of a handle it gave out; dereferences nothing.
    unsafe { GetWindowThreadProcessId(frame, Some(&mut pid)) };
    if pid == 0 {
        return false;
    }

    let mut name = [0u16; 1024];
    let mut length = name.len() as u32;
    // SAFETY: `name` is this call's own stack buffer and its length is passed with it; an
    // unopenable process answers `false`, never a name.
    unsafe {
        let Ok(process) = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) else {
            return false;
        };
        let asked = QueryFullProcessImageNameW(
            process,
            PROCESS_NAME_WIN32,
            windows::core::PWSTR(name.as_mut_ptr()),
            &mut length,
        );
        let _ = CloseHandle(process);
        if asked.is_err() {
            return false;
        }
    }

    let path = &name[..length as usize];
    let leaf_start = path
        .iter()
        .rposition(|ch| *ch == '\\' as u16 || *ch == '/' as u16)
        .map_or(0, |at| at + 1);
    let leaf = &path[leaf_start..];
    leaf.len() == exe.len()
        && leaf
            .iter()
            .zip(exe)
            .all(|(ch, byte)| *ch < 0x80 && (*ch as u8).eq_ignore_ascii_case(byte))
}

/// Full image path of the program behind `hwnd` (UTF-16 lossy `PathBuf`), for callers that must
/// relaunch it (Arke's `--api` command line, `src/shell/explorer_hook/arke.rs`).
///
/// CONTRACT: `the_frame_of` + `GetWindowThreadProcessId` + `OpenProcess` +
/// `QueryFullProcessImageNameW` into a 1024-u16 stack buffer; invalid frame/pid or an unopenable
/// process answers `None`. Allocates the returned `PathBuf`, so never called from a hook callback:
/// read once per frame when an answer is due.
pub(crate) fn the_image_path_of(hwnd: HWND) -> Option<std::path::PathBuf> {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return None;
    }

    let mut pid = 0u32;
    // SAFETY: asks the desktop for the process of a handle it gave out; dereferences nothing.
    unsafe { GetWindowThreadProcessId(frame, Some(&mut pid)) };
    if pid == 0 {
        return None;
    }

    let mut name = [0u16; 1024];
    let mut length = name.len() as u32;
    // SAFETY: `name` is this call's own stack buffer and its length is passed with it; an
    // unopenable process answers `None`, never a path.
    unsafe {
        let process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid).ok()?;
        let asked = QueryFullProcessImageNameW(
            process,
            PROCESS_NAME_WIN32,
            windows::core::PWSTR(name.as_mut_ptr()),
            &mut length,
        );
        let _ = CloseHandle(process);
        asked.ok()?;
    }

    Some(std::path::PathBuf::from(String::from_utf16_lossy(
        &name[..length as usize],
    )))
}

/// Whether UTF-16 `haystack` starts with ASCII `needle`, compared one code unit per byte without
/// allocating; a `u16 >= 0x80` can never match an ASCII byte.
pub(crate) fn starts_with_ascii_ignore_case(haystack: &[u16], needle: &[u8]) -> bool {
    haystack.len() >= needle.len()
        && haystack
            .iter()
            .zip(needle)
            .all(|(ch, byte)| *ch < 0x80 && (*ch as u8).eq_ignore_ascii_case(byte))
}

/// Allocation-free ASCII case-insensitive substring search over UTF-16 `haystack`: true when any
/// same-length window matches `needle` byte per code unit; a `u16 >= 0x80` never matches an ASCII
/// byte. WHY: avoids allocating a `String` for each window-class read; non-ASCII code units can
/// never equal an ASCII needle.
pub(crate) fn utf16_contains_ascii_ignore_case(haystack: &[u16], needle: &[u8]) -> bool {
    if needle.is_empty() || haystack.len() < needle.len() {
        return false;
    }

    haystack.windows(needle.len()).any(|window| {
        window
            .iter()
            .zip(needle)
            .all(|(ch, byte)| *ch < 0x80 && (*ch as u8).eq_ignore_ascii_case(byte))
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows::core::{w, PCWSTR};
    use windows::Win32::Foundation::{LPARAM, LRESULT, WPARAM};
    use windows::Win32::System::LibraryLoader::GetModuleHandleW;
    use windows::Win32::UI::WindowsAndMessaging::{
        CreateWindowExW, DefWindowProcW, DestroyWindow, RegisterClassW, HMENU, WINDOW_EX_STYLE,
        WNDCLASSW, WS_CHILD, WS_POPUP,
    };

    unsafe extern "system" fn an_empty_window(
        hwnd: HWND,
        msg: u32,
        wparam: WPARAM,
        lparam: LPARAM,
    ) -> LRESULT {
        // SAFETY: default proc handles a message this test window's class never handles.
        unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
    }

    /// Windows a test creates, destroyed on drop: an assertion panic leaves none of them on the
    /// desktop for a parallel suite to count as an Explorer window.
    #[derive(Default)]
    struct WindowsOfTheTest {
        made: Vec<HWND>,
    }

    impl WindowsOfTheTest {
        /// A window of this process named like a Shell class: class names are per process, so a
        /// name Explorer holds is free here.
        ///
        /// SAFETY: made at (-32000, -32000) where no display is and never shown; destroyed by
        /// `WindowsOfTheTest::drop`.
        unsafe fn a_window_named(&mut self, class: PCWSTR, parent: Option<HWND>) -> HWND {
            self.a_child_named(class, parent, None)
        }

        /// Same window with a control id: `GetDlgItem` reads a dialog's controls back by id, and
        /// the name field's id is what tells a file dialog from a message box (see
        /// `file_dialog_class_matches`).
        ///
        /// SAFETY: as `a_window_named`; made off-screen and never shown, destroyed by `Drop`.
        unsafe fn a_child_named(
            &mut self,
            class: PCWSTR,
            parent: Option<HWND>,
            control_id: Option<i32>,
        ) -> HWND {
            let instance = GetModuleHandleW(None).expect("this module");
            let wc = WNDCLASSW {
                lpfnWndProc: Some(an_empty_window),
                hInstance: instance.into(),
                lpszClassName: class,
                ..Default::default()
            };
            // Already registered by an earlier window in this test: register the same class once.
            let _ = unsafe { RegisterClassW(&wc) };

            let style = if parent.is_some() { WS_CHILD } else { WS_POPUP };
            // SAFETY: class registered above; window made at (-32000, -32000) and never shown.
            let hwnd = unsafe {
                CreateWindowExW(
                    WINDOW_EX_STYLE::default(),
                    class,
                    w!(""),
                    style,
                    -32000,
                    -32000,
                    320,
                    240,
                    parent.unwrap_or_default(),
                    control_id
                        .map(|id| HMENU(id as *mut core::ffi::c_void))
                        .unwrap_or_default(),
                    None,
                    None,
                )
            }
            .expect("a window of the test's own");

            self.made.push(hwnd);
            hwnd
        }
    }

    impl Drop for WindowsOfTheTest {
        fn drop(&mut self) {
            // SAFETY: every handle is a window this test made, each destroyed once here.
            unsafe {
                for window in self.made.drain(..) {
                    let _ = DestroyWindow(window);
                }
            }
        }
    }

    /// A press anywhere inside a folder window is a press on Explorer, whatever child it lands on:
    /// the view, rows, tree, toolbar and status bar all resolve to the frame (`the_frame_of`,
    /// `explorer_class_matches`). A window of another program never matches; the null window
    /// (`HWND::default()`) matches nothing either.
    ///
    /// One answer backs every caller: pin demotion
    /// (`src/shell/explorer_hook/window_state.rs::the_pick_road_answers`), the keyboard hook's
    /// foreground listing test (`src/shell/key_input.rs::foreground_is_a_listing`), hover
    /// admission (`is_explorer_window`), and the selection-event filter.
    #[test]
    fn a_click_inside_a_listing_is_a_click_on_explorer() {
        let mut windows = WindowsOfTheTest::default();

        // SAFETY: every window is this test's own, made off-screen and never shown; the set
        // destroys them when the test ends.
        let (frame, children, another_program) = unsafe {
            let frame = windows.a_window_named(w!("CabinetWClass"), None);
            let view = windows.a_window_named(w!("SHELLDLL_DefView"), Some(frame));
            let rows_drawn_by_the_view = windows.a_window_named(w!("DirectUIHWND"), Some(view));
            let rows = windows.a_window_named(w!("SysListView32"), Some(view));
            let inside_the_views_rows =
                windows.a_window_named(w!("SysListView32"), Some(rows_drawn_by_the_view));
            let tree = windows.a_window_named(w!("SysTreeView32"), Some(frame));
            let toolbar = windows.a_window_named(w!("ToolbarWindow32"), Some(frame));
            let status_bar = windows.a_window_named(w!("msctls_statusbar32"), Some(frame));
            let another_program = windows.a_window_named(w!("RustHoverPreviewWindow"), None);

            (
                frame,
                [
                    view,
                    rows_drawn_by_the_view,
                    rows,
                    inside_the_views_rows,
                    tree,
                    toolbar,
                    status_bar,
                ],
                another_program,
            )
        };

        assert!(
            explorer_class_matches(frame),
            "the frame a folder is drawn in"
        );
        for child in children {
            assert!(
                explorer_class_matches(child),
                "a click inside the listing lands on a child of the frame it is drawn in"
            );
            assert_eq!(
                the_frame_of(child),
                frame,
                "every part of the listing answers the frame it stands in"
            );
        }

        assert!(
            !explorer_class_matches(another_program),
            "a window of another program is not Explorer's, whatever it stands over"
        );
        assert!(
            !explorer_class_matches(HWND::default()),
            "no window is no window"
        );
    }

    /// A `#32770` is a listing only where it is a file dialog: the file dialog carries the name
    /// field and the shell row host, a message box carries neither, and a property sheet is tabs
    /// over nested pages of the same class. Class alone would make all three listings — a hover
    /// over a program's own message — which the control id and row host prevent.
    ///
    /// A dialog is a listing and never an Explorer window: Explorer's class is what the window
    /// counts, pace and covered-window rule are read from, and counting a dialog as one would tie
    /// the count to how many programs have a file dialog open.
    #[test]
    fn a_file_dialog_is_a_listing_and_never_an_explorer_window() {
        let mut windows = WindowsOfTheTest::default();

        // SAFETY: every window is this test's own, made off-screen and never shown; the set
        // destroys them when the test ends.
        let (dialog, rows_host, name_edit, message_box, property_sheet) = unsafe {
            let dialog = windows.a_window_named(w!("#32770"), None);
            let rows_host = windows.a_window_named(w!("DUIViewWndClassName"), Some(dialog));
            let name_edit =
                windows.a_child_named(w!("Edit"), Some(dialog), Some(THE_NAME_EDIT_CONTROL_ID));
            let rows = windows.a_window_named(w!("DirectUIHWND"), Some(rows_host));
            let _ = windows.a_window_named(w!("CtrlNotifySink"), Some(rows));

            // A message box: `Static` and a button, no name field.
            let message_box = windows.a_window_named(w!("#32770"), None);
            let _ = windows.a_child_named(w!("Static"), Some(message_box), Some(0xFFFF));
            let _ = windows.a_child_named(w!("Button"), Some(message_box), Some(1));

            // A property sheet: a tab control over nested pages, no row host.
            let property_sheet = windows.a_window_named(w!("#32770"), None);
            let _ = windows.a_child_named(w!("SysTabControl32"), Some(property_sheet), None);

            (dialog, rows_host, name_edit, message_box, property_sheet)
        };

        assert!(
            file_dialog_class_matches(dialog),
            "a dialog with a name field and the shell's rows in it is a file listing"
        );
        for child in [rows_host, name_edit] {
            assert!(
                file_dialog_class_matches(child),
                "a click inside a dialog lands on a child of the frame it is drawn in"
            );
            assert_eq!(
                the_frame_of(child),
                dialog,
                "every part of the dialog answers the frame it stands in"
            );
        }

        assert!(
            !file_dialog_class_matches(message_box),
            "a message box is the same class and no file dialog"
        );
        assert!(
            !file_dialog_class_matches(property_sheet),
            "and a property sheet is tabs rather than rows"
        );
        assert!(
            !everything_class_matches(message_box) && !everything_class_matches(property_sheet),
            "and neither is any other kind of listing either: a hover there would be a hover over a program's own window"
        );

        // A dialog is a listing and never an Explorer window: the window counts, pace and
        // covered-window rule are Explorer's own; a dialog is neither counted nor a foreground
        // cover — a dialog in front of a folder window leaves that window visible behind it.
        assert!(
            !explorer_class_matches(dialog) && !explorer_class_matches(rows_host),
            "Explorer's own class stays Explorer's"
        );
    }

    /// A bare `Progman` is no Explorer folder window, file dialog or Everything frame, and neither
    /// is the taskbar (`Shell_TrayWnd`); the desktop is a listing of its own kind only through the
    /// icon view under it, so a bare `Progman` is also no `desktop_class_matches` (see
    /// `the_desktop_icon_view_is_a_listing_of_its_own_kind`).
    #[test]
    fn the_desktop_frame_is_no_folder_window_or_dialog() {
        let mut windows = WindowsOfTheTest::default();

        // SAFETY: this test's own windows, made off-screen and never shown.
        let (folder, desktop, taskbar) = unsafe {
            (
                windows.a_window_named(w!("CabinetWClass"), None),
                windows.a_window_named(w!("Progman"), None),
                windows.a_window_named(w!("Shell_TrayWnd"), None),
            )
        };

        assert!(
            explorer_class_matches(folder),
            "Explorer's own frame is a listing, as it always was"
        );
        assert!(
            !file_dialog_class_matches(folder) && !everything_class_matches(folder),
            "and it is only that kind of listing"
        );
        for window in [desktop, taskbar] {
            assert!(
                !explorer_class_matches(window)
                    && !file_dialog_class_matches(window)
                    && !everything_class_matches(window),
                "the rest of explorer.exe is no folder window or dialog, whatever its children draw"
            );
        }
        assert!(
            !desktop_class_matches(desktop),
            "a bare Progman with no icon view is no listing"
        );
    }

    /// The desktop icon view is a listing of its own kind: its frame is `Progman` or the `WorkerW`
    /// an animated wallpaper moves the icon view under, and the `SHELLDLL_DefView` ->
    /// `SysListView32` tree is what makes it a listing. A wallpaper-only `WorkerW` is none; the
    /// desktop is never an Explorer folder window or a dialog; a hidden icon list is not
    /// `desktop_listing_matches`.
    #[test]
    fn the_desktop_icon_view_is_a_listing_of_its_own_kind() {
        let mut windows = WindowsOfTheTest::default();

        // SAFETY: this test's own windows, made off-screen and never shown.
        let (desktop, taskbar) = unsafe {
            (
                windows.a_window_named(w!("Progman"), None),
                windows.a_window_named(w!("Shell_TrayWnd"), None),
            )
        };
        assert!(
            !desktop_class_matches(desktop),
            "a Progman with no icon view is not the desktop listing"
        );
        let def_view = unsafe { windows.a_window_named(w!("SHELLDLL_DefView"), Some(desktop)) };
        let list = unsafe { windows.a_window_named(w!("SysListView32"), Some(def_view)) };
        assert!(
            desktop_class_matches(desktop)
                && desktop_class_matches(def_view)
                && desktop_class_matches(list),
            "the desktop frame, its view and its icon list are one listing"
        );
        assert!(
            !explorer_class_matches(desktop)
                && !explorer_class_matches(list)
                && !file_dialog_class_matches(list),
            "and it is never counted as an Explorer folder window or a dialog"
        );
        assert!(
            !desktop_listing_matches(list),
            "a hidden icon view — the window this test made, never shown — is no active listing"
        );
        assert!(!desktop_class_matches(taskbar), "the taskbar is no listing");

        // SAFETY: this test's own windows, made off-screen and never shown.
        let (worker, bare_worker) = unsafe {
            (
                windows.a_window_named(w!("WorkerW"), None),
                windows.a_window_named(w!("WorkerW"), None),
            )
        };
        let worker_view = unsafe { windows.a_window_named(w!("SHELLDLL_DefView"), Some(worker)) };
        let worker_list = unsafe { windows.a_window_named(w!("SysListView32"), Some(worker_view)) };
        assert!(
            desktop_class_matches(worker) && desktop_class_matches(worker_list),
            "a WorkerW holding the icon view is the desktop too"
        );
        assert!(
            !desktop_class_matches(bare_worker),
            "a WorkerW that only draws a wallpaper is no listing"
        );
    }

    /// Everything's frame is a listing and never an Explorer window or dialog. `EVERYTHING`
    /// matches, and any child of the frame (`SysListView32`, `EVERYTHING_RESULT_LIST_FOCUS`)
    /// matches through `the_frame_of`; the top-level `EVERYTHING_TASKBAR_NOTIFICATION` IPC window
    /// does not. As bare class names, `a_frame_class_of_everything` accepts `everything` and
    /// `EVERYTHING_(1.5a)` and rejects both other `EVERYTHING_*` names, `EVERYTHIN`,
    /// `CabinetWClass` and the empty string.
    #[test]
    fn an_everything_frame_is_a_listing_of_its_own_kind() {
        let mut windows = WindowsOfTheTest::default();

        // SAFETY: this test's own windows, made off-screen and never shown.
        let (frame, list, ipc, focus_stand_in) = unsafe {
            let frame = windows.a_window_named(w!("EVERYTHING"), None);
            let list = windows.a_window_named(w!("SysListView32"), Some(frame));
            (
                frame,
                list,
                windows.a_window_named(w!("EVERYTHING_TASKBAR_NOTIFICATION"), None),
                windows.a_window_named(w!("EVERYTHING_RESULT_LIST_FOCUS"), Some(frame)),
            )
        };

        assert!(
            everything_class_matches(frame),
            "Everything's frame is the window its rows are drawn in"
        );
        assert!(
            everything_class_matches(list) && the_frame_of(list) == frame,
            "and a click inside its rows lands on a child of that frame"
        );
        assert!(
            everything_class_matches(focus_stand_in),
            "a hidden stand-in drawn in the frame is part of it, as any child of a listing is"
        );
        assert!(
            !everything_class_matches(ipc),
            "and the program's own IPC window carries the same letters and is nobody's frame"
        );
        assert!(
            !explorer_class_matches(frame) && !file_dialog_class_matches(frame),
            "and it is no Explorer window and no dialog: the counts and the pace stay Explorer's own"
        );

        // A second instance's frame: the same name with the instance in brackets after it.
        assert!(a_frame_class_of_everything(
            &"EVERYTHING_(1.5a)".encode_utf16().collect::<Vec<_>>()
        ));
        assert!(a_frame_class_of_everything(
            &"everything".encode_utf16().collect::<Vec<_>>()
        ));
        for not_the_frame in [
            "EVERYTHING_TASKBAR_NOTIFICATION",
            "EVERYTHING_RESULT_LIST_FOCUS",
            "EVERYTHIN",
            "CabinetWClass",
            "",
        ] {
            assert!(
                !a_frame_class_of_everything(&not_the_frame.encode_utf16().collect::<Vec<_>>()),
                "{not_the_frame:?} is not the frame a listing is drawn in"
            );
        }
    }

    /// Q-Dir's frame is matched by the `ATL:` prefix plus its hex address, because the address of
    /// the drawing procedure moves with ASLR and every update. The frame and a child of it both
    /// match; the frame is never an Explorer window or dialog.
    #[test]
    fn a_q_dir_frame_is_a_listing_of_its_own_kind() {
        let mut windows = WindowsOfTheTest::default();

        // SAFETY: this test's own windows, made off-screen and never shown.
        let (frame, list) = unsafe {
            let frame = windows.a_window_named(w!("ATL:00000001401C5A80"), None);
            let list = windows.a_window_named(w!("SysListView32"), Some(frame));
            (frame, list)
        };

        assert!(q_dir_class_matches(frame), "Q-Dir's frame is a listing");
        assert!(
            q_dir_class_matches(list) && the_frame_of(list) == frame,
            "and a click inside a pane's rows lands on a child of that frame"
        );
        assert!(
            !explorer_class_matches(frame) && !file_dialog_class_matches(frame),
            "and it is no Explorer window and no dialog: the counts and the pace stay Explorer's own"
        );
    }

    /// Class-name-only Q-Dir answers: `ATL:` + hex address matches case-insensitively regardless of
    /// address value; bare `ATL:`, truncated `ATL:0000`, other listing classes (`CabinetWClass`,
    /// `EVERYTHING`, `#32770`, `WTL_XSplitterWindow`) and the empty string do not.
    #[test]
    fn a_q_dir_frame_is_the_atl_prefix_of_its_class() {
        for the_frame in [
            "ATL:00000001401C5A80",
            "ATL:0000000140999999",
            "atl:00000001401c5a80",
        ] {
            assert!(
                a_frame_class_of_q_dir(&the_frame.encode_utf16().collect::<Vec<_>>()),
                "{the_frame:?} is the frame a pane is drawn in"
            );
        }

        for not_the_frame in [
            "ATL:",
            "ATL:0000",
            "CabinetWClass",
            "EVERYTHING",
            "#32770",
            "WTL_XSplitterWindow",
            "",
        ] {
            assert!(
                !a_frame_class_of_q_dir(&not_the_frame.encode_utf16().collect::<Vec<_>>()),
                "{not_the_frame:?} is not the frame a pane is drawn in"
            );
        }
    }

    /// Arke and GPUI windows are listings of their own kinds, each with its own published switch.
    /// Arke's `ArkeWindow` class is the whole test (a popup is `ArkeWindow.Popup`, never a frame);
    /// `gpui_class_matches` accepts `Zed::Window` and `GPUI::Window` but not `GPUI::PlatformWindow`,
    /// and `window_process_image_matches` checks the executable name beside the shared GPUI class.
    /// This test's own process is not `rustyfiles.exe`, so its GPUI window answers to the generic
    /// GPUI switch, not the rustyfiles switch. With the Arke switch off, `arke_class_matches` still
    /// answers (hook callbacks may not lock); `a_listing_is_previewed` follows the switch.
    #[test]
    fn arke_and_gpui_windows_are_listings_with_their_own_switches() {
        let mut windows = WindowsOfTheTest::default();
        let was_arke = crate::app::seam::arke_previews();
        let was_rustyfiles = crate::app::seam::rustyfiles_previews();
        let was_gpui = crate::app::seam::gpui_app_previews();

        // SAFETY: this test's own windows, made off-screen and never shown.
        let (arke, popup, zed, gpui, platform, folder) = unsafe {
            (
                windows.a_window_named(w!("ArkeWindow"), None),
                windows.a_window_named(w!("ArkeWindow.Popup"), None),
                windows.a_window_named(w!("Zed::Window"), None),
                windows.a_window_named(w!("GPUI::Window"), None),
                windows.a_window_named(w!("GPUI::PlatformWindow"), None),
                windows.a_window_named(w!("CabinetWClass"), None),
            )
        };

        assert!(arke_class_matches(arke), "Arke's own frame class is Arke's");
        assert!(
            !arke_class_matches(popup),
            "a popup of Arke's is a different class and never the frame"
        );
        assert!(
            gpui_class_matches(zed) && gpui_class_matches(gpui),
            "stock GPUI's class and rf-gpui's drawn window class are both GPUI windows"
        );
        assert!(
            !gpui_class_matches(platform),
            "GPUI's hidden platform message window is not a drawn window"
        );
        assert!(
            !gpui_class_matches(arke) && !gpui_class_matches(folder),
            "and no other program's frame is one"
        );

        crate::app::seam::publish_arke_previews(true);
        assert!(
            crate::app::seam::a_listing_is_previewed(arke),
            "on, an Arke frame is a listing a file is previewed in"
        );
        crate::app::seam::publish_arke_previews(false);
        assert!(
            !crate::app::seam::a_listing_is_previewed(arke),
            "off, it is no listing at all"
        );
        assert!(
            arke_class_matches(arke),
            "and the class still answers for it: a hook callback may take no lock"
        );

        // This test's own process is not `rustyfiles.exe`: a GPUI window here is the generic kind.
        let own_exe = std::env::current_exe()
            .ok()
            .and_then(|path| {
                path.file_name()
                    .map(|name| name.to_string_lossy().into_owned())
            })
            .expect("the test's own executable name");
        assert!(
            window_process_image_matches(gpui, own_exe.as_bytes()),
            "the process image of a window is its executable's own name"
        );
        assert!(
            !window_process_image_matches(gpui, b"rustyfiles.exe"),
            "and not another program's"
        );
        assert!(
            !crate::app::seam::a_rustyfiles_is_previewed(gpui),
            "no rustyfiles is behind this window"
        );

        crate::app::seam::publish_rustyfiles_previews(true);
        crate::app::seam::publish_gpui_app_previews(false);
        assert!(
            !crate::app::seam::a_listing_is_previewed(gpui),
            "rustyfiles' switch does not answer for another program's GPUI window"
        );
        crate::app::seam::publish_gpui_app_previews(true);
        assert!(
            crate::app::seam::a_listing_is_previewed(gpui),
            "the generic GPUI switch is the one that answers for it"
        );
        assert!(
            crate::app::seam::a_listing_is_previewed(folder),
            "and a folder view is Explorer's own whatever the switches say"
        );

        crate::app::seam::publish_arke_previews(was_arke);
        crate::app::seam::publish_rustyfiles_previews(was_rustyfiles);
        crate::app::seam::publish_gpui_app_previews(was_gpui);
    }

    /// A Q-Dir frame's class is not the setting, and the setting decides whether a preview is made
    /// in it: `q_dir_class_matches` keeps answering whatever the switch says (asked from a
    /// `WH_MOUSE_LL` callback, which may take no lock), while `a_listing_is_previewed` follows the
    /// published switch. A folder view answers regardless of the switch.
    #[test]
    fn the_q_dir_gate_follows_the_published_fact_and_the_class_does_not() {
        let mut windows = WindowsOfTheTest::default();
        let was = crate::app::seam::q_dir_previews();

        // SAFETY: this test's own windows, made off-screen and never shown.
        let (frame, folder) = unsafe {
            (
                windows.a_window_named(w!("ATL:00000001401C5A80"), None),
                windows.a_window_named(w!("CabinetWClass"), None),
            )
        };

        crate::app::seam::publish_q_dir_previews(true);
        assert!(
            crate::app::seam::a_listing_is_previewed(frame),
            "on, a Q-Dir pane is a listing a file is previewed in"
        );

        crate::app::seam::publish_q_dir_previews(false);
        assert!(
            !crate::app::seam::a_listing_is_previewed(frame),
            "off, it is no listing at all — exactly as it was before Q-Dir was one"
        );
        assert!(
            q_dir_class_matches(frame),
            "and the class still answers for it: a hook callback may take no lock, and the class is \
             the desktop's fact rather than the setting's"
        );
        assert!(
            crate::app::seam::a_listing_is_previewed(folder),
            "a folder view is Explorer's own and the switch is not about it"
        );

        crate::app::seam::publish_q_dir_previews(was);
    }

    /// A dialog's class is not the setting, and the setting decides whether a preview is made in
    /// one: `file_dialog_class_matches` keeps answering for a `#32770` file dialog whatever the
    /// switch says (asked from a `WH_MOUSE_LL` callback that may take no lock), and the gate is
    /// `a_listing_is_previewed`, which reads the published fact beside the class (see
    /// `src/app/seam.rs::BROWSE_DIALOG_PREVIEWS`).
    ///
    /// Off, a dialog is what it was before the feature: not a listing; a folder view is untouched
    /// by the switch (Explorer's own class never asks the fact).
    #[test]
    fn the_dialog_gate_follows_the_published_fact_and_the_class_does_not() {
        let mut windows = WindowsOfTheTest::default();
        let was = crate::app::seam::browse_dialog_previews();

        // SAFETY: this test's own windows, made off-screen and never shown.
        let (dialog, folder) = unsafe {
            let dialog = windows.a_window_named(w!("#32770"), None);
            let _ = windows.a_window_named(w!("DUIViewWndClassName"), Some(dialog));
            let _ = windows.a_child_named(w!("Edit"), Some(dialog), Some(THE_NAME_EDIT_CONTROL_ID));
            (dialog, windows.a_window_named(w!("CabinetWClass"), None))
        };

        crate::app::seam::publish_browse_dialog_previews(true);
        assert!(
            crate::app::seam::a_listing_is_previewed(dialog),
            "on, a dialog is a listing a file is previewed in"
        );

        crate::app::seam::publish_browse_dialog_previews(false);
        assert!(
            !crate::app::seam::a_listing_is_previewed(dialog),
            "off, it is no listing at all — exactly as it was before the dialog was one"
        );
        assert!(
            file_dialog_class_matches(dialog),
            "and the class still answers for it: a hook callback may take no lock, and the class is \
             the desktop's fact rather than the setting's"
        );
        assert!(
            crate::app::seam::a_listing_is_previewed(folder),
            "a folder view is Explorer's own and the switch is not about it"
        );

        crate::app::seam::publish_browse_dialog_previews(was);
    }

    /// A tooltip is a class of its own and no listing's frame, which is what lets the point's own
    /// reading strip it: a top-level popup of the program whose row it describes, and
    /// `the_window_under_the_point` walks below it where the desktop's hit test named one (measured
    /// on Everything's list tooltips, often without `WS_EX_TRANSPARENT`, named by `WindowFromPoint`
    /// while the press goes to the row beneath).
    ///
    /// Asserts the two class facts the reading is built on, on windows made off-screen:
    /// `tooltip_class_matches` answers for `tooltips_class32` only, and a tooltip is no listing
    /// frame (`everything_class_matches` answers for the `EVERYTHING` frame under it only).
    #[test]
    fn a_tooltip_is_a_class_of_its_own_and_no_listing() {
        let mut windows = WindowsOfTheTest::default();

        // SAFETY: every window is this test's own, made off-screen and never shown; the set
        // destroys them when the test ends.
        let (tooltip, frame) = unsafe {
            let frame = windows.a_window_named(w!("EVERYTHING"), None);
            let _ = windows.a_window_named(w!("SysListView32"), Some(frame));
            let tooltip = windows.a_window_named(w!("tooltips_class32"), None);
            (tooltip, frame)
        };

        assert!(
            tooltip_class_matches(tooltip),
            "a `tooltips_class32` popup is the class a tooltip is read by"
        );
        assert!(
            !tooltip_class_matches(frame) && !tooltip_class_matches(HWND::default()),
            "and nothing else is one: a listing's frame and no window at all answer no"
        );
        assert!(
            !everything_class_matches(tooltip),
            "which is what the tooltip's own class was already refused by: a tooltip is no listing, \
             and reading one as a program's window is the pin put behind it"
        );
        assert!(
            everything_class_matches(frame),
            "while the frame the tooltip stands over is the listing the press did land in"
        );
    }
}
