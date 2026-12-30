//! Keyboard-focus and view-selection reads for the Explorer hook: which windows are previewable
//! listings (`is_explorer_window`, `is_cursor_over_explorer_full`), the focused/selected item and its
//! path or place, and the focus baseline that detects a move to another listing.
//!
//! A listing answers for its own selection whoever has the keyboard, which is what makes
//! `selected_file_in_view` the reading a click behind a focused pin is followed by
//! (`PinUpdateWatch::follow_selection` in `pin_watch.rs`).

use super::*;

/// The file the view under the pointer has selected, read from the view's own selection rather than
/// from the point or keyboard focus.
///
/// ORDER: Everything, Q-Dir, and desktop listings answer first from their own `SysListView32` (see
/// branches and `everything`/`q_dir`/`desktop`); otherwise UIA `ElementFromPointBuildCache` at
/// `pointer.point`, climbing at most `POINTER_ITEM_ANCESTOR_LIMIT` ancestors to the first element with
/// `IUIAutomationSelectionPattern`. The chosen candidate goes through `walk_to_item` and
/// `item_file_path` like the pointer's own item.
///
/// CONTRACT: among the first 16 selected items scanned, the first naming an item with keyboard focus
/// wins, else the first naming an item (`element_names_an_item`). A selection that names no item
/// answers `None` without climbing further — the list holds this item and nothing above it holds
/// another selection; likewise a candidate `walk_to_item`/`item_file_path` cannot resolve answers
/// `None`. `None` when the point's window is invalid or no element in the climb has the pattern.
pub(super) fn selected_file_in_view(
    resolver: &mut ItemResolver,
    pointer: &PointerTick,
) -> Option<PathBuf> {
    let window = item_window_of(pointer.window)?;

    // Everything's list answers before any UIA call: its own `SysListView32` focused row (else first
    // selected row) via `everything::focused_row`, no walk made in that window (see `everything`).
    //
    // GOTCHA: the row under the point is not that answer. `LVM_HITTEST` names the row under the hand,
    // not the picked row; read that way, a pointer merely crossing results updated the pin every poll
    // even with `Pin Mode → Update Preview → On Hover` off (see `PinUpdateWatch::follow_selection`).
    if window.is(Listing::Everything) {
        return everything::focused_row(resolver, window.frame)
            .and_then(|row| item_file_path(resolver, &window, &row.item()));
    }

    // Q-Dir answers the same way from the pane under the point: `the_q_dir_list_under` walks up from
    // the window at `pointer.point` to the first pane list (`q_dir::the_q_dir_list_of`); its focused
    // row (else first selected row) is read, not the row under the hand, for the same reason.
    if window.is(Listing::QDir) {
        let list = the_q_dir_list_under(pointer.point)?;
        return focused_row_in_list(resolver, list)
            .and_then(|row| item_file_path(resolver, &window, &row.item()));
    }

    // The desktop's `SysListView32` answers its own selection: focused row, else first selected row.
    // Its UIA items carry no item position for a Shell view to resolve (see `desktop`).
    if window.is(Listing::Desktop) {
        return desktop::focused_row(resolver, window.frame)
            .and_then(|row| item_file_path(resolver, &window, &row.item()));
    }

    let automation = resolver.automation.as_ref()?;
    let cache = resolver.cache.as_ref()?;
    let walker = resolver.walker.as_ref()?;

    let mut element =
        unsafe { automation.ElementFromPointBuildCache(pointer.point, cache) }.ok()?;
    for _ in 0..POINTER_ITEM_ANCESTOR_LIMIT {
        if let Ok(pattern) = unsafe {
            element.GetCurrentPatternAs::<IUIAutomationSelectionPattern>(UIA_SelectionPatternId)
        } {
            if let Ok(selection) = unsafe { pattern.GetCurrentSelection() } {
                if let Ok(count) = unsafe { selection.Length() } {
                    let mut first_named: Option<IUIAutomationElement> = None;
                    let mut focused_named: Option<IUIAutomationElement> = None;
                    for index in 0..count.min(16) {
                        let Ok(candidate) = (unsafe { selection.GetElement(index) }) else {
                            continue;
                        };
                        if !element_names_an_item(&candidate) {
                            continue;
                        }
                        let has_keyboard_focus = unsafe { candidate.CurrentHasKeyboardFocus() }
                            .map(|focused| focused.as_bool())
                            .unwrap_or(false);
                        if has_keyboard_focus {
                            focused_named = Some(candidate);
                            break;
                        }
                        if first_named.is_none() {
                            first_named = Some(candidate);
                        }
                    }
                    if let Some(candidate) = focused_named.or(first_named) {
                        if let Some(item) = walk_to_item(
                            resolver,
                            &candidate,
                            None,
                            false,
                            window.is(Listing::OtherManager),
                        ) {
                            return item_file_path(resolver, &window, &item);
                        }
                        return None;
                    }
                }
                return None;
            }
        }
        element = unsafe { walker.GetParentElementBuildCache(&element, cache) }.ok()?;
    }

    None
}

/// Whether `window` is a previewable listing or sits inside/owned by one (`is_explorer_window`,
/// i.e. `app::seam::a_listing_is_previewed`).
///
/// The window is handed in rather than read here: one tick's reading of what is under the pointer
/// answers every question that tick asks (see `PointerTick`).
///
/// WHY HWND/class-based: calling `ShellWindows` here caused Explorer-side COM providers to allocate
/// while merely checking cursor position.
/// GOTCHA: walks up to 20 `GetParent` hops (the parent/owner chain catches owned popups whose owner
/// reaches a listing frame); stops at an invalid or self parent.
pub(super) fn is_cursor_over_explorer_full(window: HWND) -> bool {
    unsafe {
        if window.is_invalid() {
            return false;
        }

        let mut current_hwnd = window;

        for _ in 0..20 {
            if is_explorer_window(current_hwnd) {
                return true;
            }

            if let Ok(parent) = windows::Win32::UI::WindowsAndMessaging::GetParent(current_hwnd) {
                if parent.is_invalid() || parent == current_hwnd {
                    break;
                }
                current_hwnd = parent;
            } else {
                break;
            }
        }
    }
    false
}

/// Whether `hwnd` is a previewable listing this hook answers for, memoized per HWND for
/// `EXPLORER_WINDOW_CACHE_TTL_MS` (1 s): `app::seam::a_listing_is_previewed`.
///
/// Kinds (each class predicate in `src/shell/window_classes.rs`):
/// - Explorer folder frame: `explorer_class_matches` (`CabinetWClass`/`ExplorerWClass`); always on;
/// - Common Item Dialog: `file_dialog_class_matches` (`#32770` + name-field control
///   `THE_NAME_EDIT_CONTROL_ID` + `DUIViewWndClassName` child), gated by `browse_dialog_previews`;
/// - Everything (`everything_class_matches`), Q-Dir (`q_dir_class_matches`), Arke
///   (`arke_class_matches`): class compare + their published switches;
/// - rustyfiles / other GPUI apps: `gpui_class_matches` + `window_process_image_matches`, gated by
///   `rustyfiles_previews` / `gpui_app_previews`;
/// - desktop icon view: `desktop_listing_matches` (visible `Progman`/`WorkerW` frame holding a visible
///   `SHELLDLL_DefView` -> `SysListView32`); always on.
///
/// What it keeps out is the rest of explorer.exe — taskbar, Start menu, search box, wallpaper-only
/// `WorkerW`: reading any of those as a listing made the foreground test answer yes with no file
/// under it. WHY class-only for Explorer frames: the process image is read only for GPUI-class
/// windows; an earlier process-image fallback for unknown windows answered yes for all explorer.exe
/// chrome. Window counts (`window_state.rs::get_explorer_window_counts`) count only
/// `explorer_class_matches` and `desktop_listing_matches`, so a folder preview still comes down when
/// Explorer is minimized or covered.
///
/// GOTCHA: switchable kinds read their switch from published `RunFact<AtomicBool>` facts (no config
/// lock), but the memo key is the HWND alone, so a switch flip can serve a stale answer for up to the
/// 1 s TTL. Inserts prune expired entries only when the cache already holds 512+; the cache is cleared
/// by `probe_trace::clear_shell_view_probe_caches` (shell restart, display change, place change).
pub(super) fn is_explorer_window(hwnd: HWND) -> bool {
    let hwnd_key = hwnd.0 as isize;
    if hwnd_key == 0 {
        return false;
    }

    if let Ok(cache) = EXPLORER_WINDOW_CACHE.lock() {
        if let Some((is_explorer, cached_at)) = cache.get(&hwnd_key) {
            if cached_at.elapsed() <= Duration::from_millis(EXPLORER_WINDOW_CACHE_TTL_MS) {
                return *is_explorer;
            }
        }
    }

    let is_explorer = crate::app::seam::a_listing_is_previewed(hwnd);

    if let Ok(mut cache) = EXPLORER_WINDOW_CACHE.lock() {
        if cache.len() >= 512 {
            cache.retain(|_, (_, cached_at)| {
                cached_at.elapsed() <= Duration::from_millis(EXPLORER_WINDOW_CACHE_TTL_MS)
            });
        }
        cache.insert(hwnd_key, (is_explorer, Instant::now()));
    }

    is_explorer
}

/// What a keyboard preview is resolved from: the item the foreground listing reports as focused and
/// the listing frame it belongs to.
pub(super) struct FocusedItemInfo {
    pub(super) item: HoveredItem,
    /// Root frame (`GetAncestor(GA_ROOT)`) of the item's `native_window`, or the foreground window when
    /// the provider reports none (see `root_window_of_item`).
    root_window: Option<isize>,
}

impl FocusedItemInfo {
    /// The `ItemWindow` the item path is resolved in: `root_window` as `frame`, the item's
    /// `native_window` as `drawn_in` (which says which of the frame's views drew it, see `ItemWindow`
    /// in `views.rs`), and `Listing::of` over the frame.
    ///
    /// The keyboard has no pointer window; where the provider reports no native window, `drawn_in` is
    /// 0 and the frame's views are told apart by what they answer.
    fn item_window(&self) -> Option<ItemWindow> {
        let frame = self.root_window?;
        Some(ItemWindow {
            frame,
            drawn_in: self.item.native_window,
            listing: Listing::of(
                HWND(frame as *mut core::ffi::c_void),
                HWND(self.item.native_window as *mut core::ffi::c_void),
            ),
        })
    }
}

/// The frame of the listing a keyboard-focus observation was made in, or `None` (`root_window`).
///
/// WHY the frame rather than the item: entering a new listing (a dialog opened over the last folder,
/// `Alt`+`Tab`) must reset the focus baseline. A dialog over the user's last folder shows the same
/// first row, name and box, so the item alone compares equal and the first ↓ would be swallowed as
/// baseline (see `the_focus_baseline_is_new`).
pub(super) fn frame_of_focused_item(focused: &FocusedItemInfo) -> Option<isize> {
    focused.root_window
}

/// Whether a keyboard-focus observation comes from a different listing frame (`listing_frame`) than
/// the recorded `baseline_frame`, so the baseline must be cleared and the observation acted on.
///
/// INVARIANT: the baseline is `(FocusedItemKey, frame)`, and the loop previews only when the focused
/// key differs from the baseline. A new listing often starts on the same name in the same box (dialog
/// over the last folder, `Ctrl`+`O` in a program with no item), which would compare equal and swallow
/// the first ↓ as baseline (see `main_loop.rs` caller). An observation in another frame means the
/// keyboard left the listing the baseline describes: the caller clears `last_focused_key` and sets
/// `allow_keyboard_preview_on_first_observation = true`, as it does after a mouse move.
///
/// CONTRACT: `true` only when both frames are `Some` and differ; `None` on either side is `false` (an
/// unreadable frame cannot distinguish a move from a failed read). Independent of the folder-change
/// gate, `keyboard_screen_owner`, and `Prioritize Keyboard`, which keep their own answers.
pub(super) fn the_focus_baseline_is_new(
    baseline_frame: Option<isize>,
    listing_frame: Option<isize>,
) -> bool {
    // An unreadable frame on either side is not evidence of a listing change: the loop cannot tell a
    // move from a read that came back empty.
    match (baseline_frame, listing_frame) {
        (Some(baseline), Some(listing)) => baseline != listing,
        _ => false,
    }
}

/// Identity of one keyboard-focus observation: item `name` plus its screen `rect`
/// `(left, top, right, bottom)`.
///
/// WHY the box: a search across folders can show the same file name twice (`README.md` in two
/// folders), and moving between them would compare equal by name alone and leave the old preview up.
/// Same-name files occupy different rows/boxes; an unmoved item keeps its box.
#[derive(Clone, PartialEq)]
pub(super) struct FocusedItemKey {
    pub(super) name: String,
    pub(super) rect: (i32, i32, i32, i32),
}

impl FocusedItemKey {
    pub(super) fn new(name: String, rect: &RECT) -> Self {
        Self {
            name,
            rect: (rect.left, rect.top, rect.right, rect.bottom),
        }
    }
}

/// Whether a UIA element's current `Name` names a file: non-empty and not in `CONTAINER_NAMES`
/// (`is_container_name`, `ui_elements.rs`). Lists, headers, and toolbars fail it.
pub(super) fn element_names_an_item(element: &IUIAutomationElement) -> bool {
    match unsafe { element.CurrentName() } {
        Ok(name) => {
            let name = name.to_string();
            !name.is_empty() && !is_container_name(&name)
        }
        Err(_) => false,
    }
}

/// The selected item of a list element that reports itself (not a row) as focused, via
/// `IUIAutomationSelectionPattern`.
///
/// WHY: search-results views can report the list as focused while drawing focus on a result; the
/// list's own name is a container name, so nothing downstream could resolve it. Also called from
/// `selected_file_in_view` and `ui_elements::uia_item_from_focus`.
///
/// CONTRACT: scans at most the first 16 selected elements; skips elements failing
/// `element_names_an_item`; returns the first named element with keyboard focus, else the first named
/// element, else `None`.
pub(super) fn selected_item_of_focused_list(
    element: &IUIAutomationElement,
) -> Option<IUIAutomationElement> {
    unsafe {
        let pattern = element
            .GetCurrentPatternAs::<IUIAutomationSelectionPattern>(UIA_SelectionPatternId)
            .ok()?;
        let selection = pattern.GetCurrentSelection().ok()?;
        let count = selection.Length().ok()?;

        let mut first_named: Option<IUIAutomationElement> = None;

        for index in 0..count.min(16) {
            let Ok(candidate) = selection.GetElement(index) else {
                continue;
            };
            if !element_names_an_item(&candidate) {
                continue;
            }

            let has_keyboard_focus = candidate
                .CurrentHasKeyboardFocus()
                .map(|focused| focused.as_bool())
                .unwrap_or(false);
            if has_keyboard_focus {
                return Some(candidate);
            }

            if first_named.is_none() {
                first_named = Some(candidate);
            }
        }

        first_named
    }
}

/// Whether the foreground listing's keyboard focus is in its file view rather than its chrome.
///
/// Everything: `everything::the_keyboard_is_in_the_list` (its search box and toolbar are frame chrome
/// while the list keeps a focused row behind). Every other listing: the focused element is already
/// read through UIA for an item (see `get_focused_explorer_item`), so this answers `true`.
/// Asked only from `PinUpdateWatch::follow` for `Pin Mode → Shortcuts → In-Focus Only`.
pub(super) fn the_file_view_holds_the_keyboard() -> bool {
    let foreground = unsafe { GetForegroundWindow() };
    if let Some(frame) = everything::the_everything_frame_of(foreground) {
        return everything::the_keyboard_is_in_the_list(frame);
    }
    true
}

/// The item the foreground listing reports as keyboard-focused, as UI Automation returns it.
///
/// CONTRACT: `None` unless the foreground window is a previewable listing (`is_explorer_window`),
/// `uia_item_from_focus` returns an item, its name is non-empty and not a container name, and its box
/// is non-empty.
pub(super) fn get_focused_explorer_item(resolver: &mut ItemResolver) -> Option<FocusedItemInfo> {
    let foreground = unsafe { GetForegroundWindow() };
    if foreground.is_invalid() || !is_explorer_window(foreground) {
        return None;
    }

    let item = uia_item_from_focus(resolver)?;
    if item.name.is_empty() || is_container_name(&item.name) {
        return None;
    }
    if item.bounds.right <= item.bounds.left || item.bounds.bottom <= item.bounds.top {
        return None;
    }

    Some(FocusedItemInfo {
        root_window: root_window_of_item(&item),
        item,
    })
}

/// Root frame (`GetAncestor(GA_ROOT)`) of `item.native_window`, falling back to the foreground window
/// when the provider reports no valid window (the keyboard drives the foreground listing).
pub(super) fn root_window_of_item(item: &HoveredItem) -> Option<isize> {
    let window = HWND(item.native_window as *mut core::ffi::c_void);
    if !window.is_invalid() {
        let root = unsafe { GetAncestor(window, GA_ROOT) };
        if !root.is_invalid() {
            return Some(root.0 as isize);
        }
    }

    let foreground = unsafe { GetForegroundWindow() };
    (!foreground.is_invalid()).then_some(foreground.0 as isize)
}

/// The file a keyboard preview is about, resolved from a focused item.
///
/// ORDER:
/// 1. `item_file_path` over `FocusedItemInfo::item_window` — the view that drew the item, which
///    resolves search results whose file lives in another folder;
/// 2. `resolve_media_path_from_text(&item.name)` — the name is itself a whole path;
/// 3. `resolve_media_path_from_text` on `item.value` — the legacy accessible value often holds the
///    path of a search result that reports no position.
///
/// Nothing else is tried: a name nothing vouches for stays unanswered.
pub(super) fn resolve_focused_item_to_path(
    resolver: &mut ItemResolver,
    focused: &FocusedItemInfo,
) -> Option<PathBuf> {
    if let Some(window) = focused.item_window() {
        if let Some(path) = item_file_path(resolver, &window, &focused.item) {
            return Some(path);
        }
    }

    if let Some(path) = resolve_media_path_from_text(&focused.item.name) {
        return Some(path);
    }

    focused
        .item
        .value
        .as_deref()
        .and_then(resolve_media_path_from_text)
}

/// The `HoverLocation` of the place the keyboard-focused item was read in: `place_of_window` over
/// `FocusedItemInfo::item_window` (view that drew it + what that view was showing).
pub(super) fn focused_item_location(
    resolver: &mut ItemResolver,
    focused: &FocusedItemInfo,
) -> Option<HoverLocation> {
    place_of_window(resolver, focused.item_window()?)
}
