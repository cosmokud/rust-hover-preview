//! Shared data types and pure comparisons for Explorer-hook item and place resolution.
//!
//! Nothing here reads the Shell: these are the values the walks in the sibling modules produce, plus
//! the comparisons every caller would otherwise repeat (same item, draws columns, name box width).

use super::*;

/// Result of the top-level walk over Explorer's windows
/// (`src/shell/explorer_hook/window_state.rs::get_explorer_window_counts`): `total` matches
/// `src/shell/window_classes.rs::explorer_class_matches` or `desktop_listing_matches` (the desktop icon
/// view counts as one);
/// `visible` excludes minimized windows; `reachable` excludes windows behind `cover`.
pub(super) struct ExplorerWindowCounts {
    pub(super) total: usize,
    pub(super) visible: usize,
    pub(super) reachable: usize,
    /// Region the foreground window hides what is behind: `Some` only when the foreground is valid,
    /// fails `is_explorer_window`, is not `Progman`/`WorkerW`, and is maximized or fullscreen
    /// (`src/shell/explorer_hook/window_state.rs::foreground_cover_rect`).
    pub(super) cover: Option<RECT>,
}

/// Display layout snapshot used for change detection
/// (`src/shell/explorer_hook/probe_trace.rs::current_display_signature` / `display_signature_changed`:
/// first look `None` is never a change; any rect, DPI or primary-flag difference is).
///
/// WHY per-display entries rather than a union: rescaling one display (100% -> 150%) rearranges what
/// is drawn on it, and making one display primary moves where new windows open and what system
/// metrics measure against, while the union rect stays unchanged in both cases.
#[derive(Clone, Debug, Eq, PartialEq)]
pub(super) struct DisplaySignature {
    pub(super) displays: Vec<DisplayEntry>,
}

/// One display in a `DisplaySignature`.
#[derive(Clone, Debug, Eq, PartialEq)]
pub(super) struct DisplayEntry {
    /// Monitor rect in screen pixels `(left, top, right, bottom)`.
    pub(super) rect: (i32, i32, i32, i32),
    /// Effective DPI (`GetDpiForMonitor(MDT_EFFECTIVE_DPI)`); `0` when the query fails.
    pub(super) dpi: u32,
    /// `MONITORINFOF_PRIMARY` set in `MONITORINFO::dwFlags`.
    pub(super) primary: bool,
}

/// Place facts for the view under a point (`src/shell/explorer_hook/locations.rs::anchored_view_context`).
///
/// CONTRACT: `shell_view_hwnd` is the Shell view's window for `Listing::Shell`, the frame HWND for
/// `Listing::Everything`, `Listing::QDir`, `Listing::OtherManager` and `Listing::Desktop`, and `0` for
/// `Listing::Dialog`. `folder_path` is computed for `Listing::Dialog`, `Listing::QDir` and
/// `Listing::OtherManager` regardless of `want_folder`; `location_url` is `None` for every non-Shell
/// listing. `view_resolver_hints` converts this into `HoverResolverHints`.
pub(super) struct ActiveShellViewContext {
    pub(super) shell_view_hwnd: isize,
    pub(super) location_url: Option<String>,
    pub(super) folder_path: Option<String>,
}

/// Place facts from one view look, consumed by `HoverLocation::of`
/// (`src/shell/explorer_hook/hover_location.rs`) for change detection; built by `view_resolver_hints`
/// (`src/shell/explorer_hook/locations.rs`). All `None`/`false` means no fact was read.
#[derive(Clone, Default)]
pub(super) struct HoverResolverHints {
    /// Open folder, or `search_root` when a results view has no folder of its own.
    pub(super) current_folder: Option<String>,
    pub(super) location_url: Option<String>,
    pub(super) is_search_view: bool,
    pub(super) search_root: Option<String>,
    /// Non-zero handle only (`0`, e.g. for a dialog, becomes `None`).
    pub(super) shell_view_hwnd: Option<isize>,
}

/// Resolver state for pointer and keyboard item resolution: the UI Automation client/cache/walker,
/// Explorer's registered `ItemIndex` property, the Shell windows collection, the cached view set and
/// its anchor, and the item/probe/folder memos + list-view scratch page.
///
/// It is not a folder index or search index: Shell items resolve by one-based position against the
/// cached view set; non-Shell listings resolve through their own module (`file_dialog`, `q_dir`,
/// `everything`, `other_manager`, `desktop`) using the folder/memo fields here.
#[derive(Default)]
pub(super) struct ItemResolver {
    /// UI Automation client (`src/shell/explorer_hook/resolver.rs::automation_client`), replaced by
    /// `rebuild_automation`; `None` until one is available.
    pub(super) automation: Option<IUIAutomation>,
    /// True iff `automation` is an `IUIAutomation2` client whose connection and transaction timeouts both
    /// accepted `UIA_TIMEOUT_MS`. While false, `src/shell/explorer_hook/main_loop.rs::run_explorer_hook` retries
    /// `src/shell/explorer_hook/resolver.rs::ItemResolver::rebuild_automation` (from `UIA_REBIND_RETRY_MS`
    /// doubling to `UIA_REBIND_INTERVAL_MAX_MS`): a probe through an unbounded client can block indefinitely.
    pub(super) automation_bounded: bool,
    /// Batched UIA cache request built once per client
    /// (`src/shell/explorer_hook/resolver.rs::rebuild_automation_parts`): cached properties are control
    /// type, bounding rectangle, native window handle, name, full description, ARIA role and `ItemIndex`,
    /// with `LegacyIAccessible` and `Value` patterns, so an element read costs one crossing, not one per
    /// property.
    pub(super) cache: Option<IUIAutomationCacheRequest>,
    /// Control-view walker built from the same client in `rebuild_automation_parts`; callers pass `cache` to
    /// the `*BuildCache` walk methods.
    pub(super) walker: Option<IUIAutomationTreeWalker>,
    /// Explorer's `ItemIndex` property, registered once per process (`src/shell/explorer_hook/resolver.rs::register_item_index_property`).
    /// CONTRACT: `None` when registration fails; `src/shell/explorer_hook/ui_elements.rs::element_item_index` then yields no
    /// position for UIA items, skipping the Shell view route and leaving the `item.value`/`item.name` text fallback.
    pub(super) item_index_property: Option<UIA_PROPERTY_ID>,
    /// Shell window collection (`IShellWindows`), rebuilt by `rebuild_shell` on Explorer restart; kept
    /// because every view walk and `shell_window_count` would otherwise recreate it.
    pub(super) shell_windows: Option<IShellWindows>,
    /// Cached view set + anchor for the last window looked at (`src/shell/explorer_hook/shell_views.rs::frame_views` keeps it
    /// while live and `registrations` matches; `forget_window_views`/`rebuild_shell` drop it). A tabbed
    /// window is one registration per tab; a walk costs several COM crossings per registration.
    pub(super) window_views: Option<WindowViews>,
    /// Memoized item box/window/path (`AnsweredItem`), kept while the pointer stays in the same box of
    /// the same `drawn_in`; dropped by `forget_item` and on a view-set re-read.
    pub(super) item: Option<AnsweredItem>,
    /// Per-tick point memo (`ProbeMemo`); cleared at the top of every tick by `forget_probe`.
    pub(super) probe: Option<ProbeMemo>,
    /// Memo of the folder a Common Item Dialog is showing (`src/shell/explorer_hook/file_dialog.rs::dialog_folder`),
    /// keyed by dialog frame.
    pub(super) dialog_folder: Option<DialogFolderMemo>,
    /// Memo of the folder a Q-Dir pane is showing (`src/shell/explorer_hook/q_dir.rs::pane_folder`), keyed by
    /// the pane's list HWND (stored in `DialogFolderMemo::frame`) — a frame has four panes and four folders.
    pub(super) pane_folder: Option<DialogFolderMemo>,
    /// Memo of what a GPU-drawn manager's frame shows (`src/shell/explorer_hook/other_manager.rs::folder_candidates`):
    /// path lines, crumb rows, address folder and listboxes; keyed by frame, TTL `FOLDER_PROBE_MS`.
    pub(super) other_manager_folder: Option<other_manager::FolderCandidatesMemo>,
    /// Cross-process `SysListView32` scratch page for the last list read
    /// (`src/shell/explorer_hook/list_view.rs::ListViewReads`); switching lists drops it.
    pub(super) list_view: Option<ListViewReads>,
}

/// Memo of a folder read from a non-Shell listing (Common Item Dialog or Q-Dir pane), valid while `frame`
/// matches and `read_at.elapsed() < FOLDER_PROBE_MS`.
///
/// WHY TTL + `forget_window_views`: a dialog/pane has no Shell view to keep the answer against, so
/// `ItemResolver::forget_window_views`/`rebuild_shell` (`src/shell/explorer_hook/resolver.rs`) and this
/// TTL are the only invalidation; `answer: None` is memoized too so a listing that names no folder is
/// not re-walked every tick.
pub(super) struct DialogFolderMemo {
    /// Dialog frame HWND, or Q-Dir list HWND (`src/shell/explorer_hook/q_dir.rs::pane_folder`), the answer was read from.
    pub(super) frame: isize,
    /// Folder read, or `None` when the read answered no folder; `None` is cached for the same TTL.
    pub(super) answer: Option<PathBuf>,
    pub(super) read_at: Instant,
}

/// One live Shell view of a window, from `src/shell/explorer_hook/shell_views.rs::folder_views_for_window` or
/// `src/shell/explorer_hook/desktop.rs::views_for_desktop`.
pub(super) struct AnsweredView {
    /// Raw `IUnknown` pointer of the `IShellView`: dedupe key in `folder_views_for_window`. Same object
    /// across navigation (folder changes, view does not); one per tab in a tabbed window.
    pub(super) view_identity: *mut core::ffi::c_void,
    /// Window the view is drawn in (`IShellView::GetWindow`), or `0` when it refuses. `ItemWindow::draws_inside`
    /// matches `drawn_in` against it; a `0` view is never claimed by `view_holding`.
    pub(super) view_hwnd: isize,
    /// `IWebBrowser2` the view was found through; `describe` reads `LocationURL()` from it.
    pub(super) browser: IWebBrowser2,
    /// `IShellView` kept from the walk (`QueryActiveShellView`); `describe` walks its folder only when
    /// `want_folder` (`src/shell/explorer_hook/locations.rs::get_shell_view_folder_path`).
    pub(super) shell_view: IShellView,
    /// `IFolderView2` cast of `shell_view`; `view_item` calls `GetItem(index)` on it.
    pub(super) folder_view: IFolderView2,
}

impl AnsweredView {
    /// Place facts of this view: `location_url` from `browser.LocationURL()`, `folder_path` walked from
    /// `shell_view` only when `want_folder` (else `None`), and `shell_view_hwnd = view_hwnd`.
    ///
    /// Called from `src/shell/explorer_hook/locations.rs::anchored_view_context` on the cached view set
    /// (`WindowViews` / `frame_views`), so finding the view (one Shell walk per registration) is paid
    /// once per window, not once per probe; each call still reads the URL (one COM call) and the folder
    /// only when asked.
    pub(super) fn describe(&self, want_folder: bool) -> ActiveShellViewContext {
        unsafe {
            let location_url = self.browser.LocationURL().ok().map(|url| url.to_string());
            let folder_path = if want_folder {
                get_shell_view_folder_path(&self.shell_view)
            } else {
                None
            };

            ActiveShellViewContext {
                shell_view_hwnd: self.view_hwnd,
                location_url,
                folder_path,
            }
        }
    }
}

/// A window's live Shell views, cached per frame by `src/shell/explorer_hook/shell_views.rs::frame_views`.
///
/// INVARIANT: `frame_views` keeps the set only while `frame` matches, `is_live()` holds and
/// `registrations` is `None` or equals `set.registrations`; a re-walk replaces the set (anchor reset to
/// `None`), and an empty walk stores `None`. Place changes the checks cannot see (navigation, display
/// layout, pin click/retry) drop it via `ItemResolver::forget_window_views`. A tabbed window registers
/// one Shell window per tab, so the whole set is kept and `ItemWindow::view_holding` picks the showing
/// tab; switching tabs changes no registration count.
pub(super) struct WindowViews {
    pub(super) frame: isize,
    /// Desktop-wide `IShellWindows::Count` when the set was read; falls back to `views.len() as i32`
    /// when the count could not be read (`frame_views`).
    pub(super) registrations: i32,
    /// Index into `views` of the view a probe last found the pointer inside; `None` until recorded and
    /// reset with every new set.
    ///
    /// WHY: a pointer in none of the frame's views (nav pane, toolbar, details pane) cannot pick a tab
    /// by window; answering with the last tab worked in keeps one place from reading as two while the
    /// pointer moves over chrome (`src/shell/explorer_hook/locations.rs::anchored_view_context`).
    /// Written by `ItemResolver::remember_view` from `anchored_view_context` and `item_file_path`.
    pub(super) anchor: Option<usize>,
    pub(super) views: Vec<AnsweredView>,
}

impl WindowViews {
    /// Whether the cached frame is still drawable: valid, visible and not minimized. Mirrors the
    /// `IsWindowVisible && !IsIconic` filter `folder_views_for_window` applies per registration; a
    /// non-live window forces a re-walk (`frame_views`).
    pub(super) fn is_live(&self) -> bool {
        let frame = HWND(self.frame as *mut core::ffi::c_void);
        !frame.is_invalid()
            && unsafe { IsWindowVisible(frame).as_bool() && !IsIconic(frame).as_bool() }
    }
}

/// Resolution target: the frame whose views may hold the item, plus the window the item is drawn in.
///
/// A tabbed window registers one Shell window per tab, all reporting the frame HWND. The showing tab's
/// view window is on the parent chain of `drawn_in` (`view_holding`), so only that view is asked.
/// `drawn_in == 0` (provider reported no window) or no view claiming it leaves `view_holding` `None`;
/// `src/shell/explorer_hook/shell_views.rs::item_file_path` then treats a set with named windows as
/// `unclaimed` (one re-read) and falls to the all-views agreement pass. A pointer over the nav pane,
/// toolbar or details pane is in no view at all.
#[derive(Clone, Copy)]
pub(super) struct ItemWindow {
    /// Frame to resolve against: `GetAncestor(GA_ROOT)` of the pointer window, or the focused item's
    /// root window (`src/shell/explorer_hook/focus_items.rs::FocusedItemInfo::item_window`).
    pub(super) frame: isize,
    /// Window the item is drawn in: the leaf window under the pointer, or the keyboard item's
    /// `HoveredItem::native_window`; `0` when unknown. Used by `draws_inside`.
    pub(super) drawn_in: isize,
    /// Listing kind, decided once by `Listing::of(frame, ...)` (its `drawn_in` argument is unused).
    /// Every road branches on this before reading a position. `Listing::Dialog` is the one kind that
    /// cannot use a Shell view: no `ItemIndex`, no `ShellWindows` entry, no Shell view registered; its
    /// item path is `src/shell/explorer_hook/file_dialog.rs::dialog_item_path` and its place comes from the dialog folder memo
    /// (`anchored_view_context`).
    pub(super) listing: Listing,
}

/// Listing kind of a frame, decided once per `ItemWindow` by `Listing::of(frame, _drawn_in)`.
///
/// `src/shell/explorer_hook/shell_views.rs::item_file_path` and
/// `src/shell/explorer_hook/locations.rs::anchored_view_context` dispatch on this before reading
/// positions or asking views. `src/shell/explorer_hook/ui_elements.rs::uia_item_from_point` /
/// `uia_item_from_focus` do not take a `Listing`; they re-ask the same frame/point predicates
/// (`the_everything_frame_of`, `src/shell/explorer_hook/desktop.rs::the_desktop_frame_of`, and for the
/// pointer `the_q_dir_list_under` / focus `src/shell/explorer_hook/q_dir.rs::focused_list`) before the UIA walk.
/// GOTCHA: Everything's list must never be walked with UI Automation (reported to hang Everything and
/// hold gigabytes); Q-Dir panes are read with `src/shell/explorer_hook/list_view.rs` `LVM_*` messages because UIA would walk
/// pane chrome rather than the row; desktop rows likewise (desktop UIA items carry no `ItemIndex`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Listing {
    /// Explorer folder window (`src/shell/window_classes.rs::explorer_class_matches`): item position via `IFolderView2::GetItem` in
    /// the window's Shell views (`src/shell/explorer_hook/shell_views.rs`).
    Shell,
    /// Common Item Dialog (`src/shell/explorer_hook/file_dialog.rs`): no Shell view/`ItemIndex`; dialog folder memo + display-name join.
    Dialog,
    /// voidtools Everything result list (`src/shell/explorer_hook/everything.rs`): rows read from its own
    /// `SysListView32` via `src/shell/explorer_hook/list_view.rs`; columns joined by `row_file`.
    Everything,
    /// Q-Dir pane (`src/shell/explorer_hook/q_dir.rs`): one of four `SysListView32` lists read via
    /// `src/shell/explorer_hook/list_view.rs`; folder from the pane's address bar.
    QDir,
    /// GPU-drawn manager — Arke, rustyfiles or other GPUI app (`src/shell/explorer_hook/other_manager.rs`):
    /// `AccessKit` UIA rows; folder from window chrome or the Arke integration API.
    OtherManager,
    /// Desktop icon view — `Progman`/`WorkerW` -> `SHELLDLL_DefView` -> `SysListView32`
    /// (`src/shell/explorer_hook/desktop.rs`);
    /// rows read from the desktop list, file asked of the desktop Shell view (`GetItem`, fallback
    /// by-name walk).
    Desktop,
}

impl Listing {
    /// Classify `frame`; `_drawn_in` is unused (the kind depends on the frame only).
    ///
    /// ORDER: `src/app/seam.rs::a_dialog_is_previewed` -> `an_everything_is_previewed` ->
    /// `a_q_dir_is_previewed` -> `src/shell/explorer_hook/other_manager.rs::a_manager_frame_is_previewed` ->
    /// `src/shell/window_classes.rs::desktop_class_matches` -> `Shell`. Each switchable arm combines its
    /// published setting with its class predicate (`src/app/seam.rs::a_listing_is_previewed`), so a switch
    /// turned off removes that kind (the frame falls back to `Shell`). `a_manager_frame_is_previewed` uses
    /// the 1 s cached classification (`src/shell/explorer_hook/other_manager.rs::the_manager_of`). GOTCHA:
    /// the desktop arm uses the tree-only `desktop_class_matches` (no visibility check, no switch);
    /// hidden desktop icons are filtered later by `src/shell/explorer_hook/desktop.rs::the_desktop_list`,
    /// whereas `a_listing_is_previewed` uses `src/shell/window_classes.rs::desktop_listing_matches`.
    pub(super) fn of(frame: HWND, _drawn_in: HWND) -> Self {
        if crate::app::seam::a_dialog_is_previewed(frame) {
            Self::Dialog
        } else if crate::app::seam::an_everything_is_previewed(frame) {
            Self::Everything
        } else if crate::app::seam::a_q_dir_is_previewed(frame) {
            Self::QDir
        } else if a_manager_frame_is_previewed(frame) {
            Self::OtherManager
        } else if crate::shell::window_classes::desktop_class_matches(frame) {
            Self::Desktop
        } else {
            Self::Shell
        }
    }
}

impl ItemWindow {
    /// True when the item was read in this listing kind.
    pub(super) fn is(&self, listing: Listing) -> bool {
        self.listing == listing
    }

    /// The unique view index whose `view_hwnd` is `drawn_in` or an ancestor of it (`draws_inside`);
    /// `None` when no view claims it or more than one does.
    ///
    /// INVARIANT: one window has one parent chain, so two views claiming `drawn_in` cannot be trusted.
    /// Callers treat `None` as "no single view": `src/shell/explorer_hook/shell_views.rs::item_file_path` marks `unclaimed` only
    /// when some view names a window and none contains `drawn_in` (retried once), then asks every view
    /// and requires agreement; `src/shell/explorer_hook/locations.rs::anchored_view_context` answers from
    /// `WindowViews::anchor`/`remembered_view` when one resolves to a view index, else `None`.
    pub(super) fn view_holding(&self, views: &[AnsweredView]) -> Option<usize> {
        let mut found = None;
        for (position, view) in views.iter().enumerate() {
            if !self.draws_inside(view.view_hwnd) {
                continue;
            }
            if found.is_some() {
                return None;
            }
            found = Some(position);
        }

        found
    }

    /// Whether `view_hwnd` is non-zero and `drawn_in` is `view_hwnd` or a descendant of it
    /// (`src/shell/explorer_hook/locations.rs::hwnd_is_same_or_ancestor`, parent walk bounded at 32 steps).
    pub(super) fn draws_inside(&self, view_hwnd: isize) -> bool {
        self.drawn_in != 0
            && view_hwnd != 0
            && hwnd_is_same_or_ancestor(
                HWND(self.drawn_in as *mut core::ffi::c_void),
                HWND(view_hwnd as *mut core::ffi::c_void),
            )
    }
}

/// One view's answer for the item at a zero-based position (`src/shell/explorer_hook/shell_views.rs::view_item`).
///
/// The item object is fetched once (`IFolderView2::GetItem`) and then asked for its display name and
/// filesystem path (`SIGDN_FILESYSPATH`); fetching it per question doubled the `GetItem` crossings.
pub(super) enum ViewItem {
    /// `GetItem` failed: view unaskable (closed tab/stale proxy);
    /// `src/shell/explorer_hook/shell_views.rs::item_file_path` re-reads the set on attempt 0 and
    /// returns `None` on attempt 1.
    Unaskable,
    /// View holds no item with `expected_name` at that position (display name differs, trimmed
    /// ASCII-case-insensitive); same retry rule in `item_file_path`.
    NotHeld,
    /// `index < 0`, or the name matched but `SIGDN_FILESYSPATH` failed or
    /// `src/shell/explorer_hook/locations.rs::normalize_media_path` rejected it.
    NoFile,
    /// Display name matched (or was empty) and the filesystem path passed `normalize_media_path`.
    File(PathBuf),
}

/// Memoized answer for the item under the pointer, keyed by `drawn_in` + `bounds`.
///
/// Kept while the pointer stays inside the same box of the same `drawn_in` (`ItemResolver::item_under`,
/// right/bottom exclusive via `src/shell/explorer_hook/locations.rs::point_in_box`). A tab switched under a parked pointer changes
/// `drawn_in`, so the old box cannot answer for the new tab; every other new-question event (wheel,
/// navigation key, press, display/place change, click, view-set re-read) calls `ItemResolver::forget_item`.
/// `path: None` is memoized too: a held item with no previewable file is an answer, not a miss.
pub(super) struct AnsweredItem {
    /// `ItemWindow::drawn_in` the item was drawn in; the lookup's `drawn_in` must match.
    pub(super) drawn_in: isize,
    /// Item box `(left, top, right, bottom)`, right/bottom exclusive; the pointer must stay inside.
    pub(super) bounds: (i32, i32, i32, i32),
    /// Previewable file, or `None` for a held item with no previewable file (folder, app).
    pub(super) path: Option<PathBuf>,
}

/// One pointer look (`src/shell/explorer_hook/shell_views.rs::resolve_file_under_cursor`).
pub(super) struct PointerLook {
    /// Previewable file under the pointer, if any.
    pub(super) path: Option<PathBuf>,
    /// `HoveredItem::bounds` of the item the look read, or `None` when no item was found; published via
    /// `src/ui/preview_window/pointer.rs::publish_pointer_item_box` and stored as `AnsweredItem::bounds`
    /// (`remember_item`).
    pub(super) item_bounds: Option<(i32, i32, i32, i32)>,
    /// `ItemWindow::drawn_in`, or `0` when the pointer window was not a usable frame.
    pub(super) drawn_in: isize,
}

/// Per-tick memo for one screen point, cleared at the top of every tick by `ItemResolver::forget_probe`.
/// `answer: None` means the point was probed and resolved no file (see `ItemResolver::probed_at`).
pub(super) struct ProbeMemo {
    pub(super) point: POINT,
    pub(super) answer: Option<PathBuf>,
}

/// Text pieces an item draws inside its own box, as its children report them
/// (`src/shell/explorer_hook/ui_elements.rs::item_text_box` / `text_boxes`). One child walk yields both boxes and `columns`.
#[derive(Clone, Copy)]
pub(super) struct ItemText {
    /// Union of all text pieces: a row's name + columns, or an icon label. Region for `Avoid Details`;
    /// `all.right` is where the item's content stops.
    pub(super) all: RECT,
    /// The name's own piece: leftmost piece, ties by higher top (the name above the path of `Content`);
    /// the `Name` column in row views. Region base for `Avoid Filename Column`; `name_box` narrows it
    /// for `Avoid Filename`.
    pub(super) name: RECT,
    /// `all.right > name.right`: anything drawn to the right of the name piece (`Details`/`Content`
    /// columns). False for icon labels, stacked tile lines or a name alone. Read by `HoveredItem::draws_columns`.
    pub(super) columns: bool,
}

/// The item a file is resolved from, as the view's accessibility provider or list reader reports it;
/// built by `src/shell/explorer_hook/ui_elements.rs::uia_item_from_point`/`uia_item_from_focus`/`walk_to_item` (pointer and
/// keyboard share this shape) or by `src/shell/explorer_hook/list_view.rs::ListViewRow::item`.
pub(super) struct HoveredItem {
    /// One-based position in the view (`ItemIndex`/`ListViewRow` + 1); `0` is reported as `None`.
    /// Disambiguates same-name search results; Shell resolution requires it (`index - 1`).
    pub(super) index: Option<i32>,
    /// Display name as shown in the view (may omit the extension); trimmed by `item_from_element` /
    /// `ListViewRow::item`.
    pub(super) name: String,
    /// Legacy accessible value (`LegacyIAccessible.Value`), often the full path of a search result;
    /// fallback after `item_file_path` via `src/shell/explorer_hook/locations.rs::resolve_media_path_from_text`, before `name`.
    pub(super) value: Option<String>,
    /// `FullDescription` (`AccessKit` `aria_description`), read from the cached request beside `name`;
    /// consumed only by the GPU-drawn reader (`src/shell/explorer_hook/other_manager.rs::item_path`, after `name` and `value`).
    pub(super) description: Option<String>,
    /// Screen box `(left, top, right, bottom)`; clipped to the view's visible box in `walk_to_item`
    /// (`src/shell/explorer_hook/ui_elements.rs::view_bounds` + `clip_box`), then used for the item memo's
    /// pointer-in-box test (`AnsweredItem::bounds`), keyboard placement and `avoid` fallback.
    pub(super) bounds: RECT,
    /// Measured text boxes, or `None` when the view reported none or `measure_content` was false
    /// (pointer probes pass false; only `src/shell/explorer_hook/shell_views.rs::avoid_box_under_cursor`
    /// and `src/shell/explorer_hook/ui_elements.rs::uia_item_from_focus` walk with text). Drives
    /// `avoid_box`/`keyboard_avoid_box` and `draws_columns`.
    pub(super) text: Option<ItemText>,
    /// Window the item is drawn in (`NativeWindowHandle`, `0` when absent); `src/shell/explorer_hook/focus_items.rs::root_window_of_item`
    /// derives the keyboard frame from it (fallback: foreground window) and `FocusedItemInfo::item_window`
    /// uses it as `drawn_in`. List rows set the list HWND (`src/shell/explorer_hook/list_view.rs::ListViewRow`).
    pub(super) native_window: isize,
    /// Set by `src/shell/explorer_hook/other_manager.rs::selected_item_in_gpu_frame` for a keyboard row accepted from listbox
    /// selection via `the_selected_row_of_the_active_pane` (`<= 1` listbox: sole selected row; split:
    /// exactly one selected row's name resolves under the window's address-bar folder). Lets
    /// `src/shell/explorer_hook/other_manager.rs::folder_for_item` accept the window-level folder in a split window without
    /// re-checking the focused listbox, which GPUI's role-less root cannot answer.
    pub(super) active_pane_vouched: bool,
}

impl HoveredItem {
    /// Whether a second look found the same item: equal `index` and `name`.
    /// `resolve_file_under_cursor` keeps a view-route path only when the repeated look agrees (a list
    /// can move under a parked pointer).
    pub(super) fn same_item(&self, other: &HoveredItem) -> bool {
        self.index == other.index && self.name == other.name
    }

    /// Pointer `Avoid` region and whether it is a view column (`(rect, is_column)`); `None` for
    /// `AvoidMode::Off`.
    ///
    /// CONTRACT: `Filename` -> `name_box()` (drawn-width-cut name), `FilenameColumn` ->
    /// `ItemText::name` (room given to the name), `Details` -> `ItemText::all`; an item with
    /// `text: None` falls back to `bounds`. `is_column` is true only for `FilenameColumn`/`Details`
    /// in a view that draws columns (`draws_columns`): a column overlaps neighbouring rows above/below,
    /// so placement prefers the two side steps (`src/ui/preview_window/layout.rs::avoiding_text`).
    /// The keyboard region differs only at `Off` — see `keyboard_avoid_box`.
    pub(super) fn avoid_box(&self) -> Option<((i32, i32, i32, i32), bool)> {
        let (region, column) = match avoid_mode() {
            AvoidMode::Off => return None,
            AvoidMode::Filename => (self.name_box(), false),
            AvoidMode::FilenameColumn => (self.text.map(|text| text.name), true),
            AvoidMode::Details => (self.text.map(|text| text.all), true),
        };

        let region = region.unwrap_or(self.bounds);

        Some((
            (region.left, region.top, region.right, region.bottom),
            column && self.draws_columns(),
        ))
    }

    /// Keyboard `Avoid` region: same as `avoid_box` except `AvoidMode::Off` is treated as `Filename`
    /// and the column flag is dropped (keyboard placement takes the item box + `draws_columns`
    /// separately). Always `Some`: `text: None` falls back to `bounds`.
    ///
    /// WHY: a keyboard preview has no cursor; at `Off` the position mode alone would centre on a row
    /// box as wide as the view — over the file it describes. The name is the one line it can sit
    /// beside, so `Off` keeps the name clear like `Filename`
    /// (`src/ui/preview_window/layout.rs::compute_keyboard_layout`).
    pub(super) fn keyboard_avoid_box(&self) -> Option<(i32, i32, i32, i32)> {
        let region = match avoid_mode() {
            AvoidMode::Off | AvoidMode::Filename => self.name_box(),
            AvoidMode::FilenameColumn => self.text.map(|text| text.name),
            AvoidMode::Details => self.text.map(|text| text.all),
        }
        .unwrap_or(self.bounds);

        Some((region.left, region.top, region.right, region.bottom))
    }

    /// Whether the item's text is a row of its view: `ItemText::columns` (`all.right > name.right`),
    /// `false` when `text` is `None`.
    ///
    /// WHY from text, not box: a row's box spans the view, not the display; at `Avoid Filename` the
    /// keyboard preview belongs past the name box (over the columns the setting allows) rather than
    /// past the box's right edge. `compute_keyboard_layout` reads this with `item_width >= 4 * item_height`
    /// to treat the item as a row; `false` (or a box under 4:1 wide) leaves box-based placement.
    pub(super) fn draws_columns(&self) -> bool {
        self.text.is_some_and(|text| text.columns)
    }

    /// Region `Avoid Filename` keeps a preview off: `ItemText::name` narrowed to
    /// `left + drawn_name_width(name, dpi)` (never widened: truncated/full-width names stay as reported).
    /// `None` when `text` is `None`.
    ///
    /// WHY measure: the view reports the room the name is given (one width per `Name` column for every
    /// row), not the drawn width; `drawn_name_width` measures at the larger of the two row font sizes
    /// (`NAME_FONT_SCALE`) on the display the name box is on (`region_display_dpi`).
    fn name_box(&self) -> Option<RECT> {
        let text = self.text?;

        let Some(width) = drawn_name_width(&self.name, region_display_dpi(&text.name)) else {
            return Some(text.name);
        };

        Some(RECT {
            right: (text.name.left + width).min(text.name.right),
            ..text.name
        })
    }
}

/// Effective DPI of the display `region` is drawn on (`src/ui/preview_window/dimensions.rs::monitor_dpi_from_point`
/// at the region's centre).
///
/// WHY not `GetDpiForSystem` or the item's window: the Shell's UIA item provider reports no native
/// window, and system DPI is wrong on a scaled display (a name at 200% would be measured half width);
/// the region's own midpoint lies on the display drawing it.
pub(super) fn region_display_dpi(region: &RECT) -> u32 {
    monitor_dpi_from_point(
        (region.left + region.right) / 2,
        (region.top + region.bottom) / 2,
    )
}

/// Font-height multiplier used to measure a name: `(5, 4)` = 125% of the Shell icon font.
/// UNIT: rational numerator/denominator applied to `LOGFONTW::lfHeight` in `drawn_name_width`.
///
/// WHY 5/4: `Content` draws names at 125% of the icon font, `Details` at 100%; measuring the larger
/// clears either view (extension included) at the cost of 25% extra room on a `Details` row.
pub(super) const NAME_FONT_SCALE: (i64, i64) = (5, 4);

/// Width in pixels a name is drawn at on a display with `dpi`, using the Shell icon-title font
/// (`SPI_GETICONTITLELOGFONT`) scaled to `dpi` and multiplied by `NAME_FONT_SCALE`; `None` when it
/// cannot be measured (`name` empty, `dpi == 0`, `SystemParametersInfoW`/font/DC/`GetTextExtentPoint32W`
/// failure or `cx == 0`) — callers then keep the view-reported box.
///
/// ORDER: one temporary `LOGFONTW`/`HFONT`/memory DC created and released per call; `lfHeight` scaled
/// from system DPI to `dpi` (only when both are non-zero and differ), then by `NAME_FONT_SCALE`.
/// Called from `HoveredItem::name_box` only when a preview is being placed
/// (`src/shell/explorer_hook/shell_views.rs::avoid_box_under_cursor` for the pointer, keyboard placement
/// for focus), not on every probe.
///
/// WHY no fallback scale: measuring at another display's DPI either over-clears (preview placed too
/// far away) or under-clears (box cuts into the drawn name).
pub(super) fn drawn_name_width(name: &str, dpi: u32) -> Option<i32> {
    let wide: Vec<u16> = name.encode_utf16().collect();
    if wide.is_empty() || dpi == 0 {
        return None;
    }

    unsafe {
        let mut logfont = LOGFONTW::default();
        SystemParametersInfoW(
            SPI_GETICONTITLELOGFONT,
            0,
            Some(&mut logfont as *mut LOGFONTW as *mut core::ffi::c_void),
            SYSTEM_PARAMETERS_INFO_UPDATE_FLAGS(0),
        )
        .ok()?;

        let system_dpi = GetDpiForSystem();
        if system_dpi != 0 && dpi != system_dpi {
            let height = logfont.lfHeight as i64 * dpi as i64;
            logfont.lfHeight = (height / system_dpi as i64) as i32;
        }

        // The name may be drawn at either row size; measure the larger so one box clears both — see `NAME_FONT_SCALE`.
        let height = logfont.lfHeight as i64 * NAME_FONT_SCALE.0;
        logfont.lfHeight = (height / NAME_FONT_SCALE.1) as i32;

        let font = CreateFontIndirectW(&logfont);
        if font.0.is_null() {
            return None;
        }

        let dc = CreateCompatibleDC(None);
        if dc.0.is_null() {
            let _ = DeleteObject(font);
            return None;
        }

        let previous = SelectObject(dc, font);
        let mut extent = SIZE::default();
        let measured = GetTextExtentPoint32W(dc, &wide, &mut extent).as_bool();
        let _ = SelectObject(dc, previous);
        let _ = DeleteObject(font);
        let _ = DeleteDC(dc);

        (measured && extent.cx > 0).then_some(extent.cx)
    }
}
