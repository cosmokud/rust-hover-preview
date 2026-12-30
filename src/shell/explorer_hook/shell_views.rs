//! Shell-view side of hovered-item resolution: the views a window holds, the item at an index in
//! one of them, and the file path that item names.
//!
//! The item comes from `src/shell/explorer_hook/ui_elements.rs::uia_item_from_point` (UI Automation,
//! or list reads for Everything/Q-Dir/Desktop). This module turns that `HoveredItem` into a path:
//! Shell views by frame + `IFolderView2::GetItem` for Explorer folder windows, and the per-listing
//! resolvers (`file_dialog`, `q_dir`, `everything`, `other_manager`, `desktop`) for listings no
//! Shell view holds.

use super::*;

/// Build the `ItemWindow` for the window under the pointer: root frame (`GetAncestor(GA_ROOT)`),
/// the window itself (`drawn_in`), and `Listing::of(frame, window)`.
///
/// CONTRACT: `None` when `window` or its root is invalid; otherwise `frame` is the root and
/// `drawn_in` is the leaf window under the pointer (tooltip-stripped by
/// `src/shell/window_classes.rs::the_window_under_the_point`), which is what tells a frame's views
/// apart (`src/shell/explorer_hook/views.rs::ItemWindow`).
///
/// WHY input: the caller passes the tick's single `PointerTick::window`
/// (`src/shell/explorer_hook/hover_location.rs::PointerTick`), so the resolved item and the place
/// described for it come from one window sample, not two.
pub(super) fn item_window_of(window: HWND) -> Option<ItemWindow> {
    unsafe {
        if window.is_invalid() {
            return None;
        }

        let frame = GetAncestor(window, GA_ROOT);
        if frame.is_invalid() {
            return None;
        }

        Some(ItemWindow {
            frame: frame.0 as isize,
            drawn_in: window.0 as isize,
            listing: Listing::of(frame, window),
        })
    }
}

/// Every live Shell view registered for `frame`, deduplicated by raw `IUnknown` identity.
///
/// CONTRACT: walks `resolver.shell_windows` (capped at `SHELL_WINDOW_LIMIT` = 64,
/// `src/shell/explorer_hook/view_sort.rs`) taking each registration whose `IWebBrowser2::HWND`
/// equals `frame` and is visible and not minimized; then `QueryService(SID_STopLevelBrowser)` ->
/// `QueryActiveShellView` -> cast `IFolderView2`. A window with tabs has one registration per tab,
/// all reporting the frame HWND, so the result is a set and this walk never filters by which tab
/// is showing (that is `ItemWindow::view_holding`). A view whose `GetWindow` fails is kept with
/// `view_hwnd = 0`; a view that will not cast to `IFolderView2` is dropped. No view is asked for an
/// item or folder here.
///
/// ORDER: desktop frames branch first, before `shell_windows` is touched — the desktop is not in
/// `IShellWindows`' enumeration, so its view comes from
/// `src/shell/explorer_hook/desktop.rs::views_for_desktop` (`FindWindowSW`).
///
/// WHY cached by caller: a few COM crossings per registration (per tab); `frame_views` keeps the
/// result per window instead of re-walking every probe.
pub(super) fn folder_views_for_window(
    resolver: &ItemResolver,
    frame: isize,
    registrations: Option<i32>,
) -> Vec<AnsweredView> {
    // Desktop view is not in `IShellWindows`' enumeration: resolve it by desktop identity
    // (`src/shell/explorer_hook/desktop.rs::views_for_desktop`, `FindWindowSW`), not by matching a
    // registered browser HWND.
    if crate::shell::window_classes::desktop_class_matches(HWND(frame as *mut core::ffi::c_void)) {
        return desktop::views_for_desktop(resolver, frame);
    }

    let mut candidates: Vec<AnsweredView> = Vec::new();
    let Some(shell_windows) = resolver.shell_windows.as_ref() else {
        return candidates;
    };
    note_probe(&PROBE_VIEW_WALKS);

    unsafe {
        // Reuse the caller's count (`shell_window_count`) instead of a second COM `Count()`
        // crossing; `None` reaches `Count()` here (earlier count failed or caller had none) and a
        // failed `Count()` yields an empty set.
        let count = match registrations {
            Some(registrations) => registrations,
            None => match shell_windows.Count() {
                Ok(count) => count,
                Err(_) => return candidates,
            },
        };

        for index in 0..count.min(SHELL_WINDOW_LIMIT) {
            note_probe(&PROBE_VIEW_WINDOWS);
            let Ok(dispatch) = shell_windows.Item(&VARIANT::from(index)) else {
                continue;
            };
            let Ok(browser) = dispatch.cast::<IWebBrowser2>() else {
                continue;
            };
            let Ok(handle) = browser.HWND() else {
                continue;
            };
            let browser_window = HWND(handle.0 as *mut core::ffi::c_void);
            if browser_window.0 as isize != frame {
                continue;
            }
            if !IsWindowVisible(browser_window).as_bool() || IsIconic(browser_window).as_bool() {
                continue;
            }

            let Ok(service_provider) = browser.cast::<IServiceProvider>() else {
                continue;
            };
            let shell_browser: IShellBrowser =
                match service_provider.QueryService(&SID_STopLevelBrowser) {
                    Ok(shell_browser) => shell_browser,
                    Err(_) => continue,
                };
            let shell_view = match shell_browser.QueryActiveShellView() {
                Ok(shell_view) => shell_view,
                Err(_) => continue,
            };
            let Ok(identity) = shell_view.cast::<IUnknown>() else {
                continue;
            };
            let view_identity = Interface::as_raw(&identity);
            if candidates
                .iter()
                .any(|candidate| candidate.view_identity == view_identity)
            {
                continue;
            }

            // `GetWindow` may fail: keep the view with `view_hwnd = 0` rather than dropping it —
            // it can still answer the item question; it just cannot be anchored to `drawn_in`.
            let view_hwnd = shell_view
                .GetWindow()
                .map(|hwnd| hwnd.0 as isize)
                .unwrap_or_default();

            let Ok(folder_view) = shell_view.cast::<IFolderView2>() else {
                continue;
            };

            candidates.push(AnsweredView {
                view_identity,
                view_hwnd,
                browser,
                shell_view,
                folder_view,
            });
        }
    }

    candidates
}

/// Number of Shell windows registered desktop-wide (`IShellWindows::Count`), or `None` when there
/// is no collection or `Count()` fails.
///
/// WHY carried: callers pass it to `frame_views`/`folder_views_for_window` so the walk does not
/// cross into the shell for it again; it is also the tab/window-change signal that invalidates the
/// kept `WindowViews` set (see `frame_views`).
pub(super) fn shell_window_count(resolver: &ItemResolver) -> Option<i32> {
    unsafe { resolver.shell_windows.as_ref()?.Count().ok() }
}

/// The views of `frame`: the kept `ItemResolver::window_views` set when it still describes the
/// window, else a fresh `folder_views_for_window` walk.
///
/// CONTRACT: kept iff `set.frame == frame`, `set.is_live()` (frame valid, visible, not minimized;
/// `src/shell/explorer_hook/views.rs::WindowViews::is_live`), and `registrations` is `None` or
/// equals `set.registrations`. A non-empty walk is stored; an empty walk stores `None` (never an
/// empty set). Returns `&[]` when there is no set. On store, `registrations` falls back to
/// `views.len() as i32` when the caller had `None` (a later readable count that differs re-walks),
/// and `anchor` resets to `None` because its index was into the old `views`.
///
/// INVARIANT: within this function the set is kept only while `frame` is unchanged, the window is
/// live, and the Shell window count has not moved — the count being the one cheap signal that a
/// tab or window opened/closed (view added/removed). Navigation keeps the same view object across
/// folder changes, and which view is showing is decided per item by `ItemWindow::view_holding`
/// rather than by this set. Explicit drops go through `ItemResolver::forget_window_views`
/// (`src/shell/explorer_hook/resolver.rs`: main-loop place changes, pin watch, and the retry in
/// `item_file_path`). An empty walk must never be stored: neither in-function check fires for it
/// (count unchanged, window live), so the window would stay unanswered until the next tab, window,
/// minimization, or explicit `forget_window_views`.
///
/// WHY: one walk crosses into the shell a few calls per registration (per tab); asking one kept
/// view for an item is a call or two.
pub(super) fn frame_views(
    resolver: &mut ItemResolver,
    frame: isize,
    registrations: Option<i32>,
) -> &[AnsweredView] {
    let kept = resolver.window_views.as_ref().is_some_and(|set| {
        set.frame == frame
            && registrations.is_none_or(|count| count == set.registrations)
            && set.is_live()
    });

    if kept {
        note_probe(&PROBE_VIEW_SETS_KEPT);
    } else {
        // Time the walk only: a kept hit is cheap and is not a shell hold.
        let started = Instant::now();
        let views = folder_views_for_window(resolver, frame, registrations);
        note_probe_ms(&PROBE_VIEW_SLOWEST_MS, started.elapsed());

        // Empty walk -> store `None`: a shell between two views is not a cacheable answer (see
        // the `frame_views` INVARIANT).
        resolver.window_views = (!views.is_empty()).then(|| WindowViews {
            frame,
            // Unreadable count: store the view count produced; the next readable count that
            // differs forces a re-walk (`registrations.is_none_or` above).
            registrations: registrations.unwrap_or(views.len() as i32),
            // New set -> drop the anchor: its index referred to the old `views`.
            anchor: None,
            views,
        });
    }

    match resolver.window_views.as_ref() {
        Some(set) => set.views.as_slice(),
        None => &[],
    }
}

/// The file an item stands for, dispatched to the resolver of its `Listing`.
///
/// CONTRACT: non-Shell listings (`Listing::Dialog`, `Listing::QDir`, `Listing::Everything`,
/// `Listing::OtherManager`, `Listing::Desktop`) answer before `item.index` is read, each through
/// its own module. Shell listings then need `item.index` (one-based; zero-based `index =
/// item.index - 1`), and an empty `item.name` is admitted only when `shell_window_count` is
/// `Some(1)` (a single registered Shell window) because an unnamed item cannot be told from
/// another tab's item.
///
/// A frame with tabs registers one Shell window per tab, all reporting the frame HWND, so the
/// frame names a set of views. Which view answers is two separate steps:
///
/// First the view: `ItemWindow::view_holding` claims the one view whose window contains
/// `window.drawn_in` (the showing tab), and only that view is asked — a view answers for its own
/// folder whether or not it is showing, so another tab's agreement is neither asked for nor
/// waited on. When no view claims `drawn_in` (pointer over navigation pane, toolbar, or details
/// pane) or the window cannot single one out (all `view_hwnd == 0`, or two views claim
/// `drawn_in`), every view is asked and answers must agree.
///
/// Retry: a first-attempt result that cannot be trusted — `ViewItem::Unaskable`,
/// `ViewItem::NotHeld`, or no view claiming `drawn_in` while at least one view names a window
/// (`unclaimed`) — calls `ItemResolver::forget_window_views` + `ItemResolver::forget_item` and
/// re-reads once. WHY: a set read while a folder change was mid-swap holds the view the folder was
/// left from, which still answers for its old folder and is indistinguishable until the item
/// disagrees. A second-attempt `Unaskable`/`NotHeld` returns `None`; a second-attempt `unclaimed`
/// falls through to agreement. Sets with no view windows, or two views claiming `drawn_in`, are
/// not retried.
///
/// Then the item: `view_item` first asks identity (display name vs `item.name`, trimmed,
/// ASCII-case-insensitive; empty `expected_name` skips the name test) — what the item *is* is not
/// part of identity, or a folder tab would abstain and another tab's file could answer. Only a
/// claimed item is asked for its file (`SIGDN_FILESYSPATH`, gated by `normalize_media_path`). A
/// claimed item with no previewable file (folder, non-previewable kind) is `ViewItem::NoFile`: a
/// match with nothing to show, not a failed match. Agreement across matches: `matches == 0` ->
/// `None`; any `NoFile` with more than one match or with differing `File` paths -> `None`; a
/// single `NoFile` -> `None`; identical `File` paths (two tabs on one folder) -> that path.
pub(super) fn item_file_path(
    resolver: &mut ItemResolver,
    window: &ItemWindow,
    item: &HoveredItem,
) -> Option<PathBuf> {
    // Dialog answers before position: a `#32770` registers no Shell window and its rows report no
    // `ItemIndex`. `src/shell/explorer_hook/file_dialog.rs::dialog_item_path` turns the display
    // name into a file through the folder the dialog is showing.
    if window.is(Listing::Dialog) {
        return dialog_item_path(resolver, window, item);
    }

    // Q-Dir answers before position too: its four `SysListView32` panes live in Q-Dir's own
    // process and no Shell view holds the row.
    // `src/shell/explorer_hook/q_dir.rs::item_path` re-reads the row by index and joins cell 0
    // onto the pane's address-bar folder (or takes an absolute cell 0), gated by
    // `src/shell/explorer_hook/locations.rs::normalize_media_path`.
    if window.is(Listing::QDir) {
        return q_dir::item_path(resolver, window, item);
    }

    // Everything answers before position: its result list lives in Everything's own process and no
    // Shell view holds the row. `src/shell/explorer_hook/everything.rs::item_path` re-reads the row
    // by index and `row_file` joins cell 0 (name) onto the first later cell that is an absolute
    // existing directory. Sole entry point for pointer, keyboard, and selection roads via this
    // dispatch.
    if window.is(Listing::Everything) {
        return everything::item_path(resolver, window, item);
    }

    // GPU-drawn file managers (Arke, rustyfiles, other GPUI apps) answer before position: rows are
    // not Shell view items. `src/shell/explorer_hook/other_manager.rs::item_path` first tries
    // path-carrying name/value/description text, then joins candidate names onto a folder read
    // from the window's own chrome, gated by `normalize_media_path`.
    if window.is(Listing::OtherManager) {
        return other_manager::item_path(resolver, window, item);
    }

    // Desktop icons answer before position through the desktop Shell view found by
    // `IShellWindows::FindWindowSW(CSIDL_DESKTOP, SWC_DESKTOP, SWFO_NEEDDISPATCH)` — the desktop is
    // not in the collection. `src/shell/explorer_hook/desktop.rs::item_path` maps one-based
    // `item.index` to zero-based `IFolderView2::GetItem` and falls back to a bounded by-name walk
    // (`find_item_by_name`) on `NotHeld`.
    if window.is(Listing::Desktop) {
        return desktop::item_path(resolver, window, item);
    }

    let index = item.index? - 1;
    let registrations = shell_window_count(resolver);

    // Identity is by name only, so an unnamed item cannot be told from another tab's copy: admit
    // it only when exactly one Shell window is registered (`registrations == Some(1)`).
    if item.name.is_empty() && registrations != Some(1) {
        return None;
    }

    // Retry once on a set that fails against the item. A view that cannot be asked (`Unaskable`),
    // names another item at `index` (`NotHeld`), or a set where no view claims `window.drawn_in`
    // while at least one names a window (`unclaimed`, also true when `drawn_in == 0`) means the
    // kept set may have been read mid folder swap: the old view answers for its old folder and is
    // otherwise indistinguishable from a good set (`frame_views`). First failure drops both caches
    // (`forget_window_views`, `forget_item`) and re-reads. On attempt 1, `Unaskable`/`NotHeld`
    // returns `None`; `unclaimed` falls to the agreement pass. A set whose views name no window, or
    // whose windows claim `drawn_in` twice, is not retried and goes straight to agreement.
    for attempt in 0..2 {
        let (asked, anchored, unclaimed) = {
            let views = frame_views(resolver, window.frame, registrations);
            match window.view_holding(views) {
                Some(position) => {
                    note_probe(&PROBE_VIEW_ANCHORED);
                    note_view_sort(&views[position]);
                    (
                        Some(view_item(&views[position].folder_view, index, &item.name)),
                        Some(position),
                        false,
                    )
                }
                // No view of the set claims `drawn_in`. `unclaimed` is true only when some view
                // names a window and none contains `drawn_in` — the shape of a set read wrong
                // (re-read below), and also of a pointer over chrome. A set with no view windows,
                // or with two views claiming `drawn_in` (`view_holding` returns `None`), is
                // `unclaimed = false`: not retried, answered by the agreement pass below.
                None => (
                    None,
                    None,
                    views.iter().any(|view| view.view_hwnd != 0)
                        && !views.iter().any(|view| window.draws_inside(view.view_hwnd)),
                ),
            }
        };

        // Remember the anchored view for probes that land in none of the frame's views (chrome):
        // this sets `WindowViews::anchor`, which `anchored_view_context`
        // (`src/shell/explorer_hook/locations.rs`) falls back to. The hint probe also calls
        // `remember_view` at `FOLDER_PROBE_MS` (200 ms); this path runs on every pointer look, so
        // it keeps the anchor fresh between hint probes.
        if let Some(anchored) = anchored {
            resolver.remember_view(window.frame, anchored);
        }

        match asked {
            Some(ViewItem::File(path)) => return Some(path),
            // Claimed item with no previewable file (folder, non-previewable kind), or `index < 0`
            // from `view_item`: terminal `None`, not a reason to ask tabs the pointer is not in.
            Some(ViewItem::NoFile) => return None,
            // `Unaskable` and `NotHeld` are the two answers a stale/mid-swap set gives: retried
            // once on attempt 0, `None` on attempt 1.
            Some(ViewItem::Unaskable | ViewItem::NotHeld) if attempt == 1 => return None,
            Some(ViewItem::Unaskable | ViewItem::NotHeld) => {
                // Drop the kept item answer with the views: an answer read through the abandoned
                // views describes the folder they were left from
                // (`src/shell/explorer_hook/resolver.rs::ItemResolver::forget_item`).
                resolver.forget_window_views();
                resolver.forget_item();
            }
            // No view claims `drawn_in` though some names a window: re-read once; on attempt 1
            // this arm no longer matches and `None => break` falls to the agreement pass.
            None if attempt == 0 && unclaimed => {
                resolver.forget_window_views();
                resolver.forget_item();
            }
            None => break,
        }
    }

    let mut matches = 0usize;
    let mut matched_without_file = 0usize;
    let mut answer: Option<PathBuf> = None;
    let mut disagreed = false;

    {
        let views = frame_views(resolver, window.frame, registrations);
        for candidate in views {
            match view_item(&candidate.folder_view, index, &item.name) {
                // `Unaskable`/`NotHeld` count as nothing: another view may still answer, and
                // `matches == 0` below means no view held the item.
                ViewItem::Unaskable | ViewItem::NotHeld => continue,
                ViewItem::NoFile => {
                    matches += 1;
                    matched_without_file += 1;
                }
                ViewItem::File(path) => {
                    matches += 1;
                    match &answer {
                        None => answer = Some(path),
                        Some(existing) if !same_path(existing, &path) => disagreed = true,
                        // Same path (ASCII-case-insensitive, `locations.rs::same_path`): two tabs
                        // showing the same folder agree.
                        Some(_) => {}
                    }
                }
            }
        }
    }

    if matches == 0 {
        return None;
    }

    // Agreement pass: a `NoFile` match with any second match or disagreeing file paths -> `None`
    // (one tab holds a file, another a folder at the same position); differing `File` paths ->
    // `None`. A single `NoFile` falls through to `answer == None`; identical `File` paths keep the
    // path.
    if matched_without_file > 0 && (matches > 1 || disagreed) {
        return None;
    }
    if disagreed {
        return None;
    }

    answer
}

/// The filesystem path the Shell holds for an item (`SIGDN_FILESYSPATH`): the path the item is,
/// not the name it is shown under.
///
/// CONTRACT: `None` when `GetDisplayName(SIGDN_FILESYSPATH)` fails (virtual items such as a
/// library), the string conversion fails, or the path is empty. A directory or
/// drive that has a filesystem path still yields `Some`;
/// `src/shell/explorer_hook/locations.rs::normalize_media_path` is the gate that rejects it later.
///
/// GOTCHA: the COM string is freed with `CoTaskMemFree` even when `to_string()` fails.
pub(super) fn shell_item_filesystem_path(item: &IShellItem) -> Option<PathBuf> {
    unsafe {
        let display_name = item.GetDisplayName(SIGDN_FILESYSPATH).ok()?;
        let path_string = display_name.to_string().ok();
        CoTaskMemFree(Some(display_name.0 as *const core::ffi::c_void));
        let path_string = path_string?;
        let path = PathBuf::from(path_string);

        (!path.as_os_str().is_empty()).then_some(path)
    }
}

/// Whether the item's own display name matches `expected_name` (`SIGDN_NORMALDISPLAY`).
///
/// CONTRACT: both names trimmed, compared ASCII-case-insensitively (`eq_ignore_ascii_case`);
/// `false` when the display name cannot be read or converted. WHY display name: Explorer labels a
/// file with the extension hidden when the user chose to hide it, so the view's shown name is
/// what the accessibility tree reports and what must be compared.
pub(super) fn item_display_name_matches(item: &IShellItem, expected_name: &str) -> bool {
    unsafe {
        let Ok(display_name) = item.GetDisplayName(SIGDN_NORMALDISPLAY) else {
            return false;
        };
        let name = display_name.to_string().ok();
        CoTaskMemFree(Some(display_name.0 as *const core::ffi::c_void));

        name.map(|name| name.trim().eq_ignore_ascii_case(expected_name.trim()))
            .unwrap_or(false)
    }
}

/// What a view answers about the item at a position: whether it holds it, and what the item is if
/// it does.
///
/// ORDER: `index < 0` -> `NoFile` (terminal nothing-to-preview, not a failed ask). Otherwise one
/// `IFolderView2::GetItem::<IShellItem>(index)` crossing serves both questions: a failed `GetItem`
/// -> `Unaskable`; a non-empty `expected_name` that does not match the item's display name ->
/// `NotHeld`; `shell_item_filesystem_path` + `normalize_media_path` -> `File(path)` or `NoFile`.
///
/// CONTRACT: identity is by display name only — what the item *is* plays no part, so a folder is
/// claimed by name exactly as a file is; otherwise the owning tab would abstain and another tab's
/// file could answer. Empty `expected_name` skips the name test (treated as held;
/// `item_file_path` admits empty names only when `shell_window_count == Some(1)`).
/// `SIGDN_FILESYSPATH` gives the real file for a search result wherever it lives; folders and
/// non-previewable kinds reach `NoFile` (held, nothing to preview), which keeps a folder hover from
/// showing another tab's file.
///
/// WHY one function: both answers are read from one item object; fetching it per question crossed
/// into the shell twice per view asked.
pub(super) fn view_item(folder_view: &IFolderView2, index: i32, expected_name: &str) -> ViewItem {
    // `index < 0` (a one-based `HoveredItem::index` of 0 becomes -1): terminal `NoFile`, not
    // `Unaskable`/`NotHeld`, so it triggers neither the re-read nor a failed-match retry.
    if index < 0 {
        return ViewItem::NoFile;
    }

    unsafe {
        let item = match folder_view.GetItem::<IShellItem>(index) {
            Ok(item) => item,
            Err(_) => return ViewItem::Unaskable,
        };

        if !expected_name.is_empty() && !item_display_name_matches(&item, expected_name) {
            return ViewItem::NotHeld;
        }

        match shell_item_filesystem_path(&item).and_then(normalize_media_path) {
            Some(path) => ViewItem::File(path),
            None => ViewItem::NoFile,
        }
    }
}

/// The file the pointer is over, memoized per point (tick) and per item (across ticks).
///
/// ORDER: `ItemResolver::probed_at` (exact point) -> `item_window_of(pointer.window)` ->
/// `Everything`/`QDir`/`OtherManager` resolve without the item memo -> `ItemResolver::item_under`
/// (`drawn_in` + box) -> `resolve_file_under_cursor` -> `remember_probe` (+ `remember_item`
/// unless one of those three listings). Never looks up a bare name: a search spans folders and
/// names repeat.
///
/// CONTRACT: `Some(path)` or `None` (no previewable file, no item, or no view answer). The probe
/// memo is cleared every tick by `ItemResolver::forget_probe`. The item memo (`AnsweredItem`) is
/// keyed by the window the item is drawn in and the item box, so a `Details` row is answered once
/// while the pointer moves along it; `forget_item` drops it on any new question (wheel, navigation,
/// click), and a look that found no item sets the memo to `None` (`remember_item`).
///
/// Note: the item-window read happens before the item memo because a tab switched under a parked
/// pointer puts another view/folder at the same box
/// (`src/shell/explorer_hook/views.rs::AnsweredItem`).
pub(super) fn get_file_under_cursor(
    resolver: &mut ItemResolver,
    pointer: &PointerTick,
) -> Option<PathBuf> {
    let point = pointer.point;

    // Per-tick probe memo: one tick calls this for the same point more than once (the move path
    // checks the suppressed file and then the file on screen; pin follow also asks). Cleared by
    // `ItemResolver::forget_probe` at the top of every tick, so a list that scrolled under a parked
    // pointer is re-read next tick.
    if let Some(answer) = resolver.probed_at(point) {
        return answer;
    }

    // Read `window` before the item memo: the memo is keyed by `drawn_in` + item box, so a tab
    // switched under a parked pointer changes the view/folder at the same box. `pointer.window` is
    // the tick's single reading (`PointerTick`), never a fresh cursor/window read.
    let window = item_window_of(pointer.window);
    let drawn_in = window
        .as_ref()
        .map(|window| window.drawn_in)
        .unwrap_or_default();

    // Everything / QDir / OtherManager skip the item memo: their rows are re-read out of the list
    // itself (~0.1 ms a row) and can change at the same box while box and window stay the same (a
    // query typed into Everything, Q-Dir/GPU-manager pane navigation), so the memo would keep
    // answering a gone row. The probe memo above still covers repeats within the tick.
    if window.as_ref().is_some_and(|window| {
        window.is(Listing::Everything)
            || window.is(Listing::QDir)
            || window.is(Listing::OtherManager)
    }) {
        let look = resolve_file_under_cursor(resolver, point, window.as_ref());
        resolver.remember_probe(point, look.path.clone());
        return look.path;
    }

    if let Some(answer) = resolver.item_under(point, drawn_in) {
        note_probe(&PROBE_ITEM_MEMO_HITS);
        return answer;
    }

    let look = resolve_file_under_cursor(resolver, point, window.as_ref());
    resolver.remember_probe(point, look.path.clone());
    resolver.remember_item(&look);

    look.path
}

/// One look at the pointer: the file under it, its item box, and the window it was read in.
///
/// ORDER: `PROBE_POINTER_RESOLUTIONS`; `uia_item_from_point(point, false)` — no item returns a look
/// with `item_bounds: None` and publishes no box; publish the item box
/// (`publish_pointer_item_box`); resolve `item_file_path` for `window` and confirm with a second
/// `uia_item_from_point` whose `HoveredItem::same_item` (same `index` and `name`) agrees; then
/// fall back to the item's own text, `item.value` then `item.name`, through
/// `src/shell/explorer_hook/locations.rs::resolve_media_path_from_text` (whole trimmed text or a
/// drive-letter suffix, `is_valid_file_path` + `is_media_file`).
///
/// CONTRACT: `item_bounds` is `Some(bounds)` for every look that found an item, `None` otherwise;
/// `drawn_in` is `window.drawn_in` or 0 when `window` is `None` (view route skipped, text fallback
/// still tried). Nothing is looked up by bare name.
///
/// Listings whose items `uia_item_from_point` reads through `list_view` messages (Everything,
/// Q-Dir, Desktop) go through this same path: the second look is another `row_at`, and
/// `item_file_path` dispatches to that listing's resolver.
pub(super) fn resolve_file_under_cursor(
    resolver: &mut ItemResolver,
    point: POINT,
    window: Option<&ItemWindow>,
) -> PointerLook {
    let drawn_in = window.map(|window| window.drawn_in).unwrap_or_default();

    note_probe(&PROBE_POINTER_RESOLUTIONS);
    let Some(item) = uia_item_from_point(resolver, point, false) else {
        return PointerLook {
            path: None,
            item_bounds: None,
            drawn_in,
        };
    };

    // Publish the item box before resolving the file: the preview thread holds a reveal to it
    // (`src/ui/preview_window/pointer.rs::pointer_item_holds`) and the hook reads a move off it
    // (`src/shell/explorer_hook/probe_trace.rs::pointer_moved_off_the_hovered_item` — a pointer
    // outside the box has left the item whatever the distance says). One publish per look keeps the
    // box at the current pointer position rather than the hover on screen. A look that finds no
    // item publishes nothing, leaving the previous box for
    // `src/shell/explorer_hook/probe_trace.rs::read_failure_is_the_same_item`.
    //
    // GOTCHA: the published box is clipped to what the view shows: `walk_to_item` clips
    // `HoveredItem::bounds` to the container rect via
    // `src/shell/explorer_hook/ui_elements.rs::view_bounds` + `clip_box`. A pointer over the toolbar
    // above a scrolled-out item, or below the window, is therefore outside the box and counts as
    // having left the item even though the provider's raw rect still contains the point. List-view
    // rows (Everything/Q-Dir/Desktop) get their box from `LVM_GETITEMRECT` instead.
    let bounds = (
        item.bounds.left,
        item.bounds.top,
        item.bounds.right,
        item.bounds.bottom,
    );
    publish_pointer_item_box(bounds);

    // Second look confirms: a wheel can turn the list under a parked pointer between the two, so
    // the file is kept only if another `uia_item_from_point` at the same point reports
    // `same_item` (same `index` and `name`). `.filter` runs only on `Some(path)`: an unanswered
    // item is not re-checked.
    let path = window
        .and_then(|window| item_file_path(resolver, window, &item))
        .filter(|_| {
            uia_item_from_point(resolver, point, false)
                .map(|again| again.same_item(&item))
                .unwrap_or(false)
        });

    // Text fallback, tried after the view route (also when `item_file_path` returned `None`):
    // `item.value` (a search result's legacy accessible value) then `item.name`, each parsed by
    // `src/shell/explorer_hook/locations.rs::resolve_media_path_from_text` (whole text or a
    // drive-letter suffix, gated by `is_valid_file_path` + `is_media_file`).
    let path = path
        .or_else(|| item.value.as_deref().and_then(resolve_media_path_from_text))
        .or_else(|| resolve_media_path_from_text(&item.name));

    PointerLook {
        path,
        item_bounds: Some(bounds),
        drawn_in,
    }
}

/// The `Avoid` region for the file under the pointer: `(rect, is_column)`, or `None` when the
/// setting is `AvoidMode::Off` or no item is found at `point`.
///
/// CONTRACT: delegates to `HoveredItem::avoid_box`
/// (`src/shell/explorer_hook/views.rs::HoveredItem::avoid_box`); `is_column` means the region is a
/// view column, so placement steps to its side rather than over/under it. Called only when a
/// preview is about to be shown (`show_preview` in `src/shell/explorer_hook/main_loop.rs`), not on
/// every probe: a pointer sweeping a list never pays the `uia_item_from_point(point, true)` text
/// measurement. No item -> `None`, leaving the preview placed as before.
pub(super) fn avoid_box_under_cursor(
    resolver: &mut ItemResolver,
    point: POINT,
) -> Option<((i32, i32, i32, i32), bool)> {
    // Short-circuit before the UIA walk: `avoid_mode()` reads `CONFIG` and defaults to
    // `AvoidMode::Off` on lock failure (`src/shell/explorer_hook/locations.rs::avoid_mode`). With
    // `Off`, `HoveredItem::avoid_box` would also return `None`, so the item (and its text
    // measurement) is never asked for.
    if avoid_mode() == AvoidMode::Off {
        return None;
    }

    let item = uia_item_from_point(resolver, point, true)?;
    item.avoid_box()
}
