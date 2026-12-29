//! The item the keyboard is on rather than the one under the pointer: the focused list,
//! the item it holds selected, and the path that item names.
//!
//! A walk from the focus rather than from the point, asked when the pin's own keys
//! move the listing and when the keyboard is the only thing that has — and a listing
//! answers for its own selection whoever has the keyboard, which is what makes it the
//! reading a click behind a focused pin is followed by.

use super::*;

/// The file the view under the pointer has selected, read from the view's own selection
/// rather than from the point or the keyboard focus.
///
/// The list is what answers for its own selection, through the same pattern the focused
/// list is asked with when the view reports the list itself as focused (see
/// `selected_item_of_focused_list`) — and a list answers it whoever has the keyboard, which
/// is what makes this the reading a click behind a focused pin is followed by. The walk
/// starts at what the point is on and climbs to the list the way the item walks climb to
/// the item (see `walk_to_item`), and the item it names is resolved the way the pointer's
/// own item is: by the view that is showing it (see `item_file_path`).
///
/// A selection nothing names a file for is an answer rather than a reason to ask the
/// element above: the list holds this item, and nothing above it holds another selection.
/// Where several items are selected, the one with the keyboard focus is the item the view
/// is acting on, and the first visible selected candidate is the fallback so multi-selection
/// stays deterministic (see `selected_item_of_focused_list` for the same rule on a focused list).
/// Nothing at all is answered where the point is on no list, or where the shell will not
/// describe the item the list holds.
pub(super) fn selected_file_in_view(
    resolver: &mut ItemResolver,
    pointer: &PointerTick,
) -> Option<PathBuf> {
    let window = item_window_of(pointer.window)?;

    // **Everything's own list answers before any automation is asked for it** — no walk is made in
    // that window at all (see `everything`) — and what it answers is its own selection, the row the
    // keyboard is on, exactly as a folder view answers through the selection pattern below.
    //
    // **The row under the point is not that answer.** A list this listing is read out of is a plain
    // `SysListView32`, and a row's `LVM_HITTEST` answer says what the hand is over rather than what
    // was picked: read there, a hand merely crossing the results answered every poll with a new file,
    // so `Pin Mode → Update Preview → On Hover` off followed the pointer in Everything as surely as
    // on (see `PinUpdateWatch::follow_selection`).
    if window.is(Listing::Everything) {
        return everything::focused_row(resolver, window.frame)
            .and_then(|row| item_file_path(resolver, &window, &row.item()));
    }

    // **A Q-Dir pane answers the same way, and from the pane the point is in**: the frame holds four
    // panes, so the list is the one above the point's own window (see `q_dir`) — and its selection
    // rather than the row under the hand, for the reason Everything's is read that way.
    if window.is(Listing::QDir) {
        let list = the_q_dir_list_under(pointer.point)?;
        return focused_row_in_list(resolver, list)
            .and_then(|row| item_file_path(resolver, &window, &row.item()));
    }

    // **The desktop's own list answers its selection as well**, read from the focused row or the
    // first selected one — the desktop's list is a `SysListView32` whose selection is the list's,
    // and its UI Automation items carry no item position to ask the view with (see `desktop`).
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

/// Whether the window under the pointer is an Explorer window or one inside one.
///
/// The window is handed in rather than read here: what a tick has under the pointer is one
/// window, and the walk up from it to a class the shell is known by is the same walk
/// whoever starts it.
/// Keep this HWND/class based; calling ShellWindows here caused Explorer-side
/// COM providers to allocate while we were merely checking cursor position.
pub(super) fn is_cursor_over_explorer_full(window: HWND) -> bool {
    unsafe {
        if window.is_invalid() {
            return false;
        }

        // Walk up parent windows to find Explorer window
        let mut current_hwnd = window;

        for _ in 0..20 {
            if is_explorer_window(current_hwnd) {
                return true;
            }

            // Get parent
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

/// Whether a window is a listing this hook answers for: one of Explorer's folder windows, a Common
/// Item Dialog, or the desktop's icon view — and never a window of the rest of the shell.
///
/// The class is the whole of the test, and only the class (the settings are asked inside
/// `a_listing_is_previewed`): a folder view is drawn in the browser frame, a dialog in its own
/// `#32770`, and the desktop's icons in the `SHELLDLL_DefView`/`SysListView32` under `Progman` or
/// `WorkerW` (`desktop_class_matches`). What it keeps out is the rest of the shell, which is
/// explorer.exe as well — the taskbar, the Start menu, the search box, a `WorkerW` that only draws a
/// wallpaper: reading one of those as a listing is what made the foreground test answer yes with no
/// file under it. The desktop is a listing now because its icons are files this app previews; the
/// window counts still count only folder windows and the desktop frame, so a preview of a folder file
/// is still taken down when Explorer is minimized or covered (see `window_state`).
///
/// The ask is one class lookup plus, for a `#32770`, the two child lookups that say it is a file dialog
/// rather than a message box, kept for the window (see `EXPLORER_WINDOW_CACHE`). A dialog is a listing
/// here and never an Explorer window: the keyboard it holds is on an item the shell draws for its own
/// list (see `file_dialog`), and a pin taken in a `Ctrl`+`O` is followed the same way a pin taken in a
/// folder view is. The process behind the window used to be read as well, for any window that was not
/// one of the two classes — an `OpenProcess` and an image name for every window the pointer walked
/// over — and it answered yes for every piece of the shell that is explorer.exe, which is the answer
/// this test must never give.
///
/// **And the dialog half of it is the setting's**, asked of the run's published fact rather than of
/// the configuration: `Preview Settings → General → Enable in Browse Dialogs` off, a dialog is no
/// listing a preview is made in, and this answers no for it exactly as it did before one was (see
/// `app::seam::a_listing_is_previewed`). The memo is keyed by the window alone and kept for a second
/// (see `EXPLORER_WINDOW_CACHE_TTL_MS`), so a switch thrown off answers for a dialog it holds from
/// the next tick rather than from this one — a dialog appears and goes with one keystroke anyway,
/// which is why nothing here is cleared on the switch.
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

/// What a keyboard preview is resolved from: the item Explorer says holds the
/// focus, and the window its view belongs to.
pub(super) struct FocusedItemInfo {
    pub(super) item: HoveredItem,
    /// The frame of the window the item is drawn in — the window whose views can
    /// be the one holding it.
    root_window: Option<isize>,
}

impl FocusedItemInfo {
    /// The window the item is resolved in, as the item path asks for one: the frame whose
    /// views can hold it, and the window the item's own provider says it is drawn in —
    /// which is what says which of that frame's views drew it (see `ItemWindow`).
    ///
    /// The keyboard has no pointer to take a window from, so where the provider reports
    /// none — the shell's item provider often does not — the frame's views are told apart
    /// by what they answer, which is how the keyboard path resolved its item before the
    /// window the item is drawn in was read at all.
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

/// The frame of the listing an observation of the keyboard focus was made in: the frame whose views
/// hold the item, or nothing where nothing named one.
///
/// It is the frame rather than the item because what the keyboard being in a *new* listing means is a
/// new baseline, and the item alone cannot say that: a dialog opened on a folder the user was just in
/// shows the same first row, with the same name, in the same place, as the folder window it was opened
/// from — so an observation of it is no change to compare against and the first ↓ pressed in it was
/// swallowed as a baseline (see `the_focus_baseline_is_new`).
pub(super) fn frame_of_focused_item(focused: &FocusedItemInfo) -> Option<isize> {
    focused.root_window
}

/// Whether the item the keyboard was last observed on belongs to another listing than the listing the
/// keyboard is in now — the dialog that has just opened, or a window switched to with `Alt`+`Tab` — and
/// whether that means the focus baseline has to be taken again before a key pressed in it previews.
///
/// **The baseline is an item, and the item is a fact about one listing.** The loop records the focused
/// item and previews the next one only where it differs, so a listing whose selection is the same item
/// in the same place is one whose first ↓ moves that selection to an item the baseline already names —
/// which reads as no key pressed at all. That is what a dialog opened on the last folder shows: the
/// shell opens it with the first item selected, which in a folder the user just left is often exactly
/// the row the folder window had focused, and `Ctrl`+`O` in a program whose own window has no item at
/// all is the same case with no item to fall back on.
///
/// So the frame is tracked beside the item, and an observation made in another frame is the answer
/// that the last baseline describes a listing the keyboard has left: the caller clears it and lets the
/// observation act, which is the same thing it does after the mouse moves. It is deliberately about a
/// **listing**, not about the item — a key pressed onto another row of the same listing is the change
/// the baseline exists to catch, and an arrow that ends on a new frame is the keyboard having gone
/// somewhere with no row under it yet.
///
/// Nothing is asked of the Explorer folder-change gate, of `keyboard_screen_owner`, or of
/// `Prioritize Keyboard`: this only says the next observation should act rather than be recorded, and
/// every one of those stays the answer it was.
pub(super) fn the_focus_baseline_is_new(
    baseline_frame: Option<isize>,
    listing_frame: Option<isize>,
) -> bool {
    // A frame nobody could read is no news at all, on either side: the loop cannot tell a listing that
    // moved from a read that came back with nothing, and a baseline recorded in no frame is one that
    // describes no listing to have left.
    match (baseline_frame, listing_frame) {
        (Some(baseline), Some(listing)) => baseline != listing,
        _ => false,
    }
}

/// What tells one keyboard focus observation from the next.
///
/// The name alone does not. A search whose results come from several folders can
/// hold the same file name in more than one of them — a `README.md` here and a
/// `README.md` there — and moving between the two would read as no change at all,
/// which leaves the preview on the file the keyboard came from and never asks the
/// new one up. The item's box is taken with the name for that reason: two files
/// that share a name do not share a row, and an item that did not move keeps its
/// box.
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

/// Whether a UIA element names a file: an Explorer item does, and a list, a header
/// or a toolbar does not.
pub(super) fn element_names_an_item(element: &IUIAutomationElement) -> bool {
    match unsafe { element.CurrentName() } {
        Ok(name) => {
            let name = name.to_string();
            !name.is_empty() && !is_container_name(&name)
        }
        Err(_) => false,
    }
}

/// The item a view has selected, for a focused element that is the view itself.
///
/// The search results view is why this exists: it can report the list as the
/// focused element while the focus it draws is on one of the results, and a list's
/// name stands for no file, so nothing downstream can be resolved from it — which
/// is why a keyboard preview in such a view found nothing at all. The list answers
/// for its own selection, and the item of that selection with the keyboard focus,
/// or the first one it holds, is the item a keyboard preview is about.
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

/// Whether the keyboard focus of the supported listing in front is in its file view rather than
/// its chrome: Everything's list is asked where its own focus is drawn (its search box and toolbar
/// are the frame's, not the list's), and every other listing's focused element is already read
/// through UI Automation for an item of its view (see `get_focused_explorer_item`).
///
/// Asked only for `Pin Mode → Shortcuts → In-Focus Only`, where a caret in Everything's search box
/// is not an item focused in the listing even though the list still holds a focused row behind it.
pub(super) fn the_file_view_holds_the_keyboard() -> bool {
    let foreground = unsafe { GetForegroundWindow() };
    if let Some(frame) = everything::the_everything_frame_of(foreground) {
        return everything::the_keyboard_is_in_the_list(frame);
    }
    true
}

/// The item Explorer says holds the keyboard focus, as the view reports it.
pub(super) fn get_focused_explorer_item(resolver: &mut ItemResolver) -> Option<FocusedItemInfo> {
    // Only works when Explorer is the foreground window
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

/// The frame of the window an item is drawn in, which is the window whose views
/// can be the one holding it. A provider that reports no window of its own leaves
/// the foreground window, which is Explorer's while the keyboard is driving.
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

/// The file a keyboard preview is about.
///
/// The item the focus is on is turned into a file the same way the pointer's item
/// is: by the view that is showing it, which is what resolves a search result whose
/// file lives in another folder — a name has no folder to be found in when the
/// results span folders, and two results may share one. The item's own accessible
/// value answers when its position is not reported, and when the name itself is a
/// path. Nothing else is tried: a name that nothing can vouch for is left
/// unanswered rather than guessed at.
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

/// The place the item the keyboard is on was read in: the view that drew it, and what that view
/// was showing, in the form places are compared in (see `place_of_window`).
pub(super) fn focused_item_location(
    resolver: &mut ItemResolver,
    focused: &FocusedItemInfo,
) -> Option<HoverLocation> {
    place_of_window(resolver, focused.item_window()?)
}
