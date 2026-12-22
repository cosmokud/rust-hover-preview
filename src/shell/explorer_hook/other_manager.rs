//! GPU-drawn file managers that are not Explorer, Everything or Q-Dir: **Arke**, **rustyfiles** and
//! any other **GPUI** application the user turns the generic switch on for.
//!
//! **Nothing here is a Shell view and nothing here is a raw list.** These programs draw their rows
//! themselves and expose them through AccessKit's Windows UI Automation provider, so the item under
//! the pointer is read the same way a dialog's or a folder view's is — `ElementFromPoint` and the walk
//! up to the row — and what turns that row into a file is the folder its window is showing.
//!
//! **The folder is read by the one rule that keeps a multi-pane window honest**: a path line or a row
//! of breadcrumb links is only read when it is drawn **above** the item and its box covers the item's
//! centre across, and of those the nearest one above wins. A window with two panes, two columns or a
//! navigation pane shows more than one path; the one that is not the pointer's would name another
//! folder in which a file of the same name may exist, and no preview is better than the wrong file.
//! Where the program states its folder as a property of the window rather than of the item (Arke's
//! integration API, rustyfiles' address bar) that answer is taken only when it belongs to the item's
//! own pane: Arke's list is named after the folder it shows, and rustyfiles' address bar is the active
//! pane's — so a dual-pane window answers for the active pane and nothing for the other side.
//!
//! **Every candidate path is vouched for by the file itself** (`normalize_media_path`, through
//! `item_path_in_folder`), so a row's name is a hint and never a path on its own. A folder that tells
//! this reader nothing leaves the hover unanswered, and Explorer's road is never touched.
//!
//! The managers it answers for are the classes in `window_classes::arke_class_matches` and
//! `window_classes::gpui_class_matches`, each behind its own published switch (see
//! `app::seam::a_listing_is_previewed`).

use super::*;
use windows::Win32::UI::Accessibility::IUIAutomationValuePattern;
use windows::Win32::UI::WindowsAndMessaging::GetWindowRect;

/// Which GPU-drawn program a window belongs to, and the switch that answers for it.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Manager {
    /// Arke (`github.com/Koimsurai/Arke`): its own `ArkeWindow` class and its own integration API.
    Arke,
    /// rustyfiles (`github.com/gelenmedya/rustyfiles`): a stock GPUI class and the `rustyfiles.exe`
    /// process behind it.
    Rustyfiles,
    /// Any other GPUI application (the Zed editor and every program drawn by the same framework),
    /// behind the generic switch.
    Gpui,
}

impl Manager {
    /// Whether this program's switch is on right now (see `app::seam::a_listing_is_previewed`).
    pub(super) fn is_enabled(self) -> bool {
        match self {
            Manager::Arke => crate::app::seam::arke_previews(),
            Manager::Rustyfiles => crate::app::seam::rustyfiles_previews(),
            Manager::Gpui => crate::app::seam::gpui_app_previews(),
        }
    }
}

/// Which program the frame of `hwnd` is, or nothing where it is none of the GPU-drawn file managers.
///
/// The classification is kept per frame for a second: the hook loop asks it on every tick, and the
/// process lookup behind it (`OpenProcess` and `QueryFullProcessImageNameW`) is not a question to ask
/// thirty times a second. A frame is stable for a second in the only sense this needs — a class does
/// not change under a window and the process behind a frame does not change at all.
pub(super) fn the_manager_of(hwnd: HWND) -> Option<Manager> {
    use std::collections::HashMap;
    use std::time::{Duration, Instant};
    type Answers = HashMap<isize, (Option<Manager>, Instant)>;
    static CACHE: Mutex<Option<Answers>> = Mutex::new(None);

    let frame = crate::shell::window_classes::the_frame_of(hwnd);
    if frame.is_invalid() {
        return None;
    }
    let key = frame.0 as isize;
    let now = Instant::now();
    if let Ok(cache) = CACHE.lock() {
        if let Some((answer, at)) = cache.as_ref().and_then(|answers| answers.get(&key)) {
            if now.duration_since(*at) < Duration::from_secs(1) {
                return *answer;
            }
        }
    }

    let answer = classify(frame);

    if let Ok(mut cache) = CACHE.lock() {
        let answers = cache.get_or_insert_with(Default::default);
        if answers.len() >= 128 {
            answers.clear();
        }
        answers.insert(key, (answer, now));
    }
    answer
}

fn classify(frame: HWND) -> Option<Manager> {
    if crate::shell::window_classes::arke_class_matches(frame) {
        return Some(Manager::Arke);
    }
    if !crate::shell::window_classes::gpui_class_matches(frame) {
        return None;
    }
    if crate::shell::window_classes::window_process_image_matches(frame, b"rustyfiles.exe") {
        Some(Manager::Rustyfiles)
    } else {
        Some(Manager::Gpui)
    }
}

/// Whether the frame of `hwnd` is a GPU-drawn file manager whose switch is on — the classification
/// the hook loop uses (`Listing::of`), cached for a second (see `the_manager_of`).
pub(crate) fn a_manager_frame_is_previewed(hwnd: HWND) -> bool {
    the_manager_of(hwnd).is_some_and(Manager::is_enabled)
}

/// How much of the window's width a line has to span to be read as a path line.
const A_PATH_IS_WIDE: i32 = 30;

/// How many descendants of a frame are read for its path lines and panes before the walk is given up
/// on. A frame holds a title bar, a sidebar, a toolbar and the visible rows; the path bar and the file
/// list are inside this many elements of the root.
const THE_MOST_ELEMENTS_READ: i32 = 512;

/// What a frame shows about the folders its panes hold, read once per `FOLDER_PROBE_MS`:
///
/// - `lines`: every element whose `FullDescription`, value or name names an existing folder, with the
///   box it is drawn in;
/// - `crumb_rows`: every row of links that joins into an existing folder, with the row's box and its
///   last crumb's label;
/// - `address_folder`: the folder the window's own address element names, wherever its box is — the
///   answer a rustyfiles window states as the description of its omnibar group;
/// - `listboxes`: every file-list pane in the frame, with its box and accessible name — what tells a
///   dual-pane window's active side from the other one.
#[derive(Clone, Default)]
pub(super) struct FolderCandidates {
    lines: Vec<(RECT, PathBuf)>,
    crumb_rows: Vec<(RECT, PathBuf, String)>,
    address_folder: Option<PathBuf>,
    listboxes: Vec<(RECT, String)>,
}

/// The folder candidates of one frame, kept against it for `FOLDER_PROBE_MS` (see
/// `other_manager_folder`).
pub(super) struct FolderCandidatesMemo {
    pub(super) frame: isize,
    pub(super) candidates: FolderCandidates,
    pub(super) read_at: Instant,
}

/// The folder candidates of the frame, memoized per frame for `FOLDER_PROBE_MS`.
pub(super) fn folder_candidates(resolver: &mut ItemResolver, frame: isize) -> FolderCandidates {
    let kept = resolver
        .other_manager_folder
        .as_ref()
        .filter(|memo| {
            memo.frame == frame && memo.read_at.elapsed() < Duration::from_millis(FOLDER_PROBE_MS)
        })
        .map(|memo| memo.candidates.clone());
    if let Some(candidates) = kept {
        return candidates;
    }

    let frame_window = HWND(frame as *mut core::ffi::c_void);
    let candidates = read_candidates(resolver, frame_window);
    resolver.other_manager_folder = Some(FolderCandidatesMemo {
        frame,
        candidates: candidates.clone(),
        read_at: Instant::now(),
    });
    candidates
}

/// Read the folder candidates of one frame through UI Automation.
fn read_candidates(resolver: &ItemResolver, frame: HWND) -> FolderCandidates {
    let mut candidates = FolderCandidates::default();
    if frame.is_invalid() {
        return candidates;
    }
    let (Some(automation), Some(cache)) = (resolver.automation.as_ref(), resolver.cache.as_ref())
    else {
        return candidates;
    };

    let mut frame_rect = RECT::default();
    // Safety: the rectangle is this call's own and a handle the desktop gave out is asked about.
    if unsafe { GetWindowRect(frame, &mut frame_rect) }.is_err() {
        return candidates;
    }
    let wide_enough = ((frame_rect.right - frame_rect.left) * A_PATH_IS_WIDE / 100).max(1);

    let mut crumbs: Vec<(i32, i32, i32, i32, String)> = Vec::new();
    let mut widest_address = 0i32;
    unsafe {
        let Ok(root) = automation.ElementFromHandle(frame) else {
            return candidates;
        };
        let mut condition = match automation.CreatePropertyCondition(
            UIA_ControlTypePropertyId,
            &VARIANT::from(UIA_EditControlTypeId.0),
        ) {
            Ok(condition) => condition,
            Err(_) => return candidates,
        };
        for control_type in [
            UIA_GroupControlTypeId,
            UIA_TextControlTypeId,
            UIA_DocumentControlTypeId,
            UIA_HyperlinkControlTypeId,
            UIA_ButtonControlTypeId,
            UIA_ListControlTypeId,
        ] {
            let Ok(other) = automation
                .CreatePropertyCondition(UIA_ControlTypePropertyId, &VARIANT::from(control_type.0))
            else {
                continue;
            };
            let Ok(combined) = automation.CreateOrCondition(&condition, &other) else {
                continue;
            };
            condition = combined;
        }
        let Ok(found) = root.FindAllBuildCache(TreeScope_Subtree, &condition, cache) else {
            return candidates;
        };

        for index in 0..found.Length().unwrap_or(0).min(THE_MOST_ELEMENTS_READ) {
            let Ok(element) = found.GetElement(index) else {
                continue;
            };
            let Some(bounds) = element_bounds(&element) else {
                continue;
            };
            let control_type = element_control_type(&element);
            let name = element_name(&element);
            let description = element_description(&element);
            // AccessKit implements no LegacyIAccessible pattern, so `element_value` answers nothing
            // for these programs; an edit field's text comes from the Value pattern (cached).
            let value = (control_type == Some(UIA_EditControlTypeId))
                .then(|| element_edit_text(&element))
                .flatten();
            let aria_role = element_aria_role(&element);

            if control_type == Some(UIA_ListControlTypeId)
                && aria_role.as_deref() == Some("listbox")
            {
                candidates
                    .listboxes
                    .push((bounds, name.clone().unwrap_or_default()));
            }

            if control_type == Some(UIA_HyperlinkControlTypeId) {
                if let Some(name) = name.as_deref().map(str::trim).filter(|n| !n.is_empty()) {
                    if bounds.right > bounds.left {
                        crumbs.push((
                            bounds.top,
                            bounds.left,
                            bounds.right,
                            bounds.bottom,
                            name.to_string(),
                        ));
                    }
                }
            }

            let is_text_control = control_type.is_some_and(|control_type| {
                control_type == UIA_EditControlTypeId
                    || control_type == UIA_GroupControlTypeId
                    || control_type == UIA_TextControlTypeId
                    || control_type == UIA_DocumentControlTypeId
            });
            if !is_text_control {
                continue;
            }

            let width = bounds.right - bounds.left;
            if width < wide_enough {
                // A small element can still be the address box (a narrow window), but a path line
                // that is not wide is the title of something else.
                if control_type != Some(UIA_EditControlTypeId) {
                    continue;
                }
            }

            let mut found_path = None;
            let mut from_description = false;
            for (text, explicit) in [
                (description.as_deref(), true),
                (
                    value.as_deref(),
                    control_type == Some(UIA_EditControlTypeId),
                ),
                (name.as_deref(), false),
            ] {
                if let Some(text) = text {
                    if let Some(path) = folder_in_text(text) {
                        found_path = Some(path);
                        from_description = explicit;
                        break;
                    }
                }
            }
            if let Some(path) = found_path {
                candidates.lines.push((bounds, path.clone()));
                if from_description && width >= widest_address {
                    widest_address = width;
                    candidates.address_folder = Some(path);
                }
            }
        }
    }

    // Breadcrumb rows: the link elements at one height, left to right, joined from the drive they
    // start with. A row that does not join into a folder that is there answers nothing at all.
    crumbs.sort_by_key(|(top, left, _, _, _)| (*top, *left));
    let mut rows: Vec<(i32, i32, i32, i32, Vec<String>)> = Vec::new();
    for (top, left, right, bottom, name) in crumbs {
        let same_row = rows
            .last()
            .is_some_and(|(row_top, _, _, _, _)| (*row_top - top).abs() <= 8);
        if same_row {
            if let Some((_, row_left, row_right, row_bottom, names)) = rows.last_mut() {
                *row_left = (*row_left).min(left);
                *row_right = (*row_right).max(right);
                *row_bottom = (*row_bottom).max(bottom);
                names.push(name);
            }
        } else {
            rows.push((top, left, right, bottom, vec![name]));
        }
    }
    for (top, left, right, bottom, names) in rows {
        let borrowed: Vec<&str> = names.iter().map(String::as_str).collect();
        if let Some(folder) = folder_from_crumb_names(&borrowed) {
            if let Some(last) = names.last() {
                candidates.crumb_rows.push((
                    RECT {
                        left,
                        top,
                        right,
                        bottom,
                    },
                    folder,
                    last.clone(),
                ));
            }
        }
    }

    candidates
}

/// The folder of the item, from the candidates and the manager's own fallback.
fn folder_for_item(
    resolver: &ItemResolver,
    frame: HWND,
    manager: Manager,
    item: &HoveredItem,
    candidates: &FolderCandidates,
) -> Option<PathBuf> {
    let center = (item.bounds.left + item.bounds.right) / 2;
    let above_limit = item.bounds.top + 4;

    // The nearest path line or breadcrumb row drawn above the item whose box covers its centre.
    // rustyfiles has no per-pane path line: the one path its window states is the active pane's
    // address bar, and that is read below where the pane it belongs to can be checked.
    let mut nearest: Option<(i32, PathBuf)> = None;
    if manager != Manager::Rustyfiles {
        for (bounds, path) in &candidates.lines {
            if bounds.left <= center
                && center <= bounds.right
                && bounds.bottom <= above_limit
                && nearest.as_ref().is_none_or(|(at, _)| bounds.bottom > *at)
            {
                nearest = Some((bounds.bottom, path.clone()));
            }
        }
    }
    if manager != Manager::Rustyfiles {
        for (bounds, path, last_crumb) in &candidates.crumb_rows {
            if bounds.left <= center && center <= bounds.right && bounds.bottom <= above_limit {
                if manager == Manager::Arke {
                    if let Some(list_name) = listbox_name_holding(candidates, item.bounds) {
                        if !list_name_matches_crumb(&list_name, last_crumb) {
                            continue;
                        }
                    }
                }
                if nearest.as_ref().is_none_or(|(at, _)| bounds.bottom > *at) {
                    nearest = Some((bounds.bottom, path.clone()));
                }
            }
        }
    }
    if let Some((_, path)) = nearest {
        return Some(path);
    }

    match manager {
        Manager::Arke => {
            let folder = arke::the_folder_arke_shows(frame)?;
            // A single file list is one pane, so its active pane is the item's own. With more than
            // one (a split tab or a columns view) the list the item is in has to agree with the
            // folder: named after it, or holding the keyboard focus the active pane has.
            if candidates.listboxes.len() <= 1
                || item.active_pane_vouched
                || item_is_in_focused_listbox(resolver, frame, candidates, item.bounds)
                || listbox_name_holding(candidates, item.bounds)
                    .is_some_and(|name| list_name_matches_folder(&name, &folder))
            {
                Some(folder)
            } else {
                None
            }
        }
        Manager::Rustyfiles => {
            let folder = candidates.address_folder.clone()?;
            if candidates.listboxes.len() <= 1
                || item.active_pane_vouched
                || item_is_in_focused_listbox(resolver, frame, candidates, item.bounds)
            {
                Some(folder)
            } else {
                None
            }
        }
        Manager::Gpui => None,
    }
}

/// Whether `item` is inside one of the frame's file-list panes.
fn item_is_in_a_listbox(candidates: &FolderCandidates, item: RECT) -> bool {
    let center = ((item.left + item.right) / 2, (item.top + item.bottom) / 2);
    candidates.listboxes.iter().any(|(bounds, _)| {
        center.0 >= bounds.left
            && center.0 < bounds.right
            && center.1 >= bounds.top
            && center.1 < bounds.bottom
    })
}

/// The accessible name of the listbox holding `item` (the smallest one whose box holds the item's
/// centre), or nothing where no listbox does.
fn listbox_name_holding(candidates: &FolderCandidates, item: RECT) -> Option<String> {
    let center = ((item.left + item.right) / 2, (item.top + item.bottom) / 2);
    candidates
        .listboxes
        .iter()
        .filter(|(bounds, _)| {
            center.0 >= bounds.left
                && center.0 < bounds.right
                && center.1 >= bounds.top
                && center.1 < bounds.bottom
        })
        .min_by_key(|(bounds, _)| {
            (bounds.right - bounds.left).max(0) as i64 * (bounds.bottom - bounds.top).max(0) as i64
        })
        .map(|(_, name)| name.clone())
}

/// Whether the listbox holding `item` is the one the keyboard focus is in, asked of the frame's own
/// focused element.
fn item_is_in_focused_listbox(
    resolver: &ItemResolver,
    frame: HWND,
    candidates: &FolderCandidates,
    item: RECT,
) -> bool {
    let center = ((item.left + item.right) / 2, (item.top + item.bottom) / 2);
    let Some((item_box, _)) = candidates
        .listboxes
        .iter()
        .filter(|(bounds, _)| {
            center.0 >= bounds.left
                && center.0 < bounds.right
                && center.1 >= bounds.top
                && center.1 < bounds.bottom
        })
        .min_by_key(|(bounds, _)| {
            (bounds.right - bounds.left).max(0) as i64 * (bounds.bottom - bounds.top).max(0) as i64
        })
    else {
        return false;
    };
    focused_listbox(resolver, frame).is_some_and(|focused| same_rect(&focused, item_box))
}

/// The box of the listbox the keyboard focus is in, where the focused element is inside one of the
/// frame's file lists.
fn focused_listbox(resolver: &ItemResolver, frame: HWND) -> Option<RECT> {
    let automation = resolver.automation.as_ref()?;
    let cache = resolver.cache.as_ref()?;
    let walker = resolver.walker.as_ref()?;
    let mut frame_rect = RECT::default();
    // Safety: the rectangle is this call's own and a handle the desktop gave out is asked about.
    if unsafe { GetWindowRect(frame, &mut frame_rect) }.is_err() {
        return None;
    }
    let focused = unsafe { automation.GetFocusedElementBuildCache(cache) }.ok()?;
    let mut element = focused;
    for _ in 0..POINTER_ITEM_ANCESTOR_LIMIT {
        if element_control_type(&element) == Some(UIA_ListControlTypeId)
            && element_aria_role(&element).as_deref() == Some("listbox")
        {
            let bounds = element_bounds(&element)?;
            let center = (
                (bounds.left + bounds.right) / 2,
                (bounds.top + bounds.bottom) / 2,
            );
            return (center.0 >= frame_rect.left
                && center.0 < frame_rect.right
                && center.1 >= frame_rect.top
                && center.1 < frame_rect.bottom)
                .then_some(bounds);
        }
        element = unsafe { walker.GetParentElementBuildCache(&element, cache) }.ok()?;
    }
    None
}

fn same_rect(a: &RECT, b: &RECT) -> bool {
    (a.left - b.left).abs() <= 2
        && (a.top - b.top).abs() <= 2
        && (a.right - b.right).abs() <= 2
        && (a.bottom - b.bottom).abs() <= 2
}

/// Whether a listbox's accessible name is the folder it shows: Arke names its file list after the
/// folder shown (`path_label`), so an item in the list is in that folder's pane and not in the other
/// side of a split tab.
fn list_name_matches_folder(list_name: &str, folder: &Path) -> bool {
    let label = list_name.trim();
    if label.is_empty() {
        return false;
    }
    if let Some(drive) = drive_of(label) {
        return drive_of(&folder.to_string_lossy()).is_some_and(|other| other == drive);
    }
    folder
        .file_name()
        .and_then(|name| name.to_str())
        .is_some_and(|name| name.eq_ignore_ascii_case(label))
}

/// Whether the last crumb of a breadcrumb row is the folder the item's own list is named after (see
/// `list_name_matches_folder`).
fn list_name_matches_crumb(list_name: &str, crumb: &str) -> bool {
    let label = list_name.trim();
    let crumb = crumb.trim();
    if label.is_empty() || crumb.is_empty() {
        return true;
    }
    if label.eq_ignore_ascii_case(crumb)
        || label
            .trim_end_matches(['\\', '/'])
            .eq_ignore_ascii_case(crumb.trim_end_matches(['\\', '/']))
    {
        return true;
    }
    match (drive_of(label), drive_of(crumb)) {
        (Some(a), Some(b)) => a == b,
        _ => false,
    }
}

/// The folder a window is showing, for the place a probe compares (see `anchored_view_context`): the
/// active pane's folder where the program states it, else the first folder its own path lines or
/// breadcrumbs name.
pub(super) fn folder_of_window(resolver: &mut ItemResolver, frame: isize) -> Option<PathBuf> {
    let frame_window = HWND(frame as *mut core::ffi::c_void);
    let manager = the_manager_of(frame_window)?;
    if !manager.is_enabled() {
        return None;
    }
    let candidates = folder_candidates(resolver, frame);
    match manager {
        Manager::Arke => arke::the_folder_arke_shows(frame_window).or_else(|| {
            candidates
                .crumb_rows
                .first()
                .map(|(_, folder, _)| folder.clone())
        }),
        Manager::Rustyfiles => candidates.address_folder.clone().or_else(|| {
            candidates
                .crumb_rows
                .first()
                .map(|(_, folder, _)| folder.clone())
        }),
        Manager::Gpui => candidates
            .crumb_rows
            .first()
            .map(|(_, folder, _)| folder.clone())
            .or_else(|| candidates.lines.first().map(|(_, folder)| folder.clone())),
    }
}

/// Which selected row belongs to the active pane of a GPU-drawn listing.
///
/// With one file list the answer is that list's selected row. With several (a split tab) the
/// listboxes' own names do not tell the panes apart, so the row has to name a file in the folder the
/// window's address bar states — the active pane's — and only one such row is accepted. Two matches
/// are two panes' rows and answer nothing rather than guess a file.
fn the_selected_row_of_the_active_pane(
    listbox_count: usize,
    active_folder: Option<&Path>,
    rows: Vec<(RECT, String, IUIAutomationElement)>,
) -> Option<(RECT, String, IUIAutomationElement)> {
    let names: Vec<&str> = rows.iter().map(|(_, name, _)| name.as_str()).collect();
    let at = selected_row_index_of_active_pane(listbox_count, active_folder, &names)?;
    rows.into_iter().nth(at)
}

/// Which of the selected row names belongs to the active pane (see
/// `the_selected_row_of_the_active_pane`).
fn selected_row_index_of_active_pane(
    listbox_count: usize,
    active_folder: Option<&Path>,
    names: &[&str],
) -> Option<usize> {
    if listbox_count <= 1 {
        return (names.len() == 1).then_some(0);
    }

    let folder = active_folder?;
    let mut matches = names.iter().enumerate().filter(|(_, name)| {
        candidate_names(name)
            .into_iter()
            .any(|candidate| item_path_in_folder(folder, candidate).is_some())
    });
    let (at, _) = matches.next()?;
    matches.next().is_none().then_some(at)
}

/// Every file-list pane's selected row in a GPU-drawn frame, as the listbox's own Selection pattern
/// reports it.
fn selected_listbox_rows(
    resolver: &ItemResolver,
    frame: HWND,
) -> Vec<(RECT, String, IUIAutomationElement)> {
    let mut rows = Vec::new();
    let (Some(automation), Some(cache)) = (resolver.automation.as_ref(), resolver.cache.as_ref())
    else {
        return rows;
    };
    let Ok(root) = (unsafe { automation.ElementFromHandle(frame) }) else {
        return rows;
    };
    let Ok(condition) = (unsafe {
        automation.CreatePropertyCondition(
            UIA_ControlTypePropertyId,
            &VARIANT::from(UIA_ListControlTypeId.0),
        )
    }) else {
        return rows;
    };
    let Ok(found) = (unsafe { root.FindAllBuildCache(TreeScope_Subtree, &condition, cache) })
    else {
        return rows;
    };

    unsafe {
        for index in 0..found.Length().unwrap_or(0).min(THE_MOST_ELEMENTS_READ) {
            let Ok(listbox) = found.GetElement(index) else {
                continue;
            };
            if element_aria_role(&listbox).as_deref() != Some("listbox") {
                continue;
            }
            let Some(row) = selected_item_of_focused_list(&listbox) else {
                continue;
            };
            let Some(bounds) = element_bounds(&row) else {
                continue;
            };
            let name = element_name(&row).unwrap_or_default();
            if name.trim().is_empty() || is_container_name(&name) {
                continue;
            }
            rows.push((bounds, name, row));
        }
    }

    rows
}

/// The item a GPU-drawn file manager has selected when its accessibility focus does not name a row.
///
/// rustyfiles draws keyboard focus on an element with no accessible role, so GPUI's tree reports no
/// focused node and the row's active descendant is never exposed; the focused element UIA answers
/// with is the window root, which names no item. The file list is still a `ListBox` whose rows carry
/// `aria_selected` through the Selection pattern, so the selected row of its listbox is read here.
/// Only used as the fallback after the focused element itself answered nothing.
pub(super) fn selected_item_in_gpu_frame(
    resolver: &mut ItemResolver,
    frame: HWND,
) -> Option<HoveredItem> {
    let frame = crate::shell::window_classes::the_frame_of(frame);
    if frame.is_invalid() {
        return None;
    }
    let manager = the_manager_of(frame)?;
    if !manager.is_enabled() {
        return None;
    }

    let candidates = folder_candidates(resolver, frame.0 as isize);
    let rows = selected_listbox_rows(resolver, frame);
    let (_, _, row) = the_selected_row_of_the_active_pane(
        candidates.listboxes.len(),
        candidates.address_folder.as_deref(),
        rows,
    )?;

    let mut item = walk_to_item(resolver, &row, None, true, true)?;
    item.active_pane_vouched = true;
    Some(item)
}

/// The file the hovered row of a GPU-drawn file manager stands for, or nothing where nothing vouches
/// for it.
pub(super) fn item_path(
    resolver: &mut ItemResolver,
    window: &ItemWindow,
    item: &HoveredItem,
) -> Option<PathBuf> {
    let frame = HWND(window.frame as *mut core::ffi::c_void);
    let manager = the_manager_of(frame)?;
    // The switch is read here as well as where the window was classified, because a tick that
    // classified the window while its switch was on must answer nothing after it is turned off.
    if !manager.is_enabled() {
        return None;
    }

    if let Some(path) = resolve_media_path_from_text(&item.name) {
        return Some(path);
    }
    if let Some(path) = item.value.as_deref().and_then(resolve_media_path_from_text) {
        return Some(path);
    }
    if let Some(path) = item
        .description
        .as_deref()
        .and_then(resolve_media_path_from_text)
    {
        return Some(path);
    }

    let candidates = folder_candidates(resolver, window.frame);

    // **A row of the sidebar or the toolbar is not a file row**, even where the program draws it as a
    // list item: Arke and rustyfiles both list their places in a list of their own, and joining one of
    // those names onto the folder the window shows would name a file nobody pointed at. Their file
    // rows are the ones inside a listbox (see `FolderCandidates::listboxes`).
    if matches!(manager, Manager::Arke | Manager::Rustyfiles)
        && !item_is_in_a_listbox(&candidates, item.bounds)
    {
        return None;
    }

    // A search pane is the one place Arke names the file itself: its selection is the result under
    // the cursor, as a full path. It is the active pane's selection, so a split tab answers it only
    // where the item is in the pane holding the keyboard focus (or there is one pane at all).
    if manager == Manager::Arke
        && (candidates.listboxes.len() <= 1
            || item_is_in_focused_listbox(resolver, frame, &candidates, item.bounds))
    {
        if let Some(path) =
            arke::the_item_arke_has_under_the_pointer(frame).and_then(normalize_media_path)
        {
            note_pin_click!("arke search item  {}  -> {}", item.name, path.display());
            return Some(path);
        }
    }

    let name = item.name.trim();
    if name.is_empty() || is_container_name(name) {
        return None;
    }

    let folder = folder_for_item(resolver, frame, manager, item, &candidates)?;
    let answer = candidate_names(name)
        .into_iter()
        .find_map(|candidate| item_path_in_folder(&folder, candidate));

    note_pin_click!(
        "gpui item  {}  in {}  -> {}",
        name,
        folder.display(),
        answer
            .as_deref()
            .map_or_else(|| "-".to_string(), |path| path.display().to_string()),
    );

    answer
}

/// The folder a piece of text names, whole or as one of its ` - ` / ` | ` parts.
pub(super) fn folder_in_text(text: &str) -> Option<PathBuf> {
    let text = text.trim();
    let whole = std::iter::once(text);
    let parts = text.split(" - ").chain(text.split(" | "));
    whole
        .chain(parts)
        .map(|piece| {
            let piece = piece.trim();
            let piece = match piece.get(..9) {
                Some(head) if head.eq_ignore_ascii_case("Address: ") => &piece[9..],
                _ => piece,
            };
            piece.trim()
        })
        .filter(|piece| is_valid_file_path(piece))
        .map(PathBuf::from)
        .find(|path| path.is_absolute() && path.is_dir())
}

/// The folder a row of crumb names stands for, where the row starts at a drive and joins into a
/// folder that is there.
///
/// A crumb row may start with places that are not on the path (`This PC`, `Home`), so the path is
/// started at the first name that reads as a drive — `C:`, `C:\` or `Local Disk (C:)` — and every
/// name after it is a folder. The whole row has to join into a folder that exists: a partial join is
/// a parent folder that may hold a same-named file, and no preview is better than that.
pub(super) fn folder_from_crumb_names(names: &[&str]) -> Option<PathBuf> {
    let start = names.iter().position(|name| drive_of(name).is_some())?;
    let mut path = PathBuf::from(format!("{}\\", drive_of(names[start])?));
    for name in &names[start + 1..] {
        path.push(name.trim_matches(['\\', '/']));
    }
    path.is_dir().then_some(path)
}

/// The drive a crumb names: `C:` out of `C:`, `C:\` or a label that ends in `(C:)`.
fn drive_of(name: &str) -> Option<String> {
    let name = name.trim();
    let letter_of = |text: &str| {
        let mut chars = text.chars();
        let letter = chars.next().filter(char::is_ascii_alphabetic)?;
        (chars.next() == Some(':')).then(|| format!("{}:", letter.to_ascii_uppercase()))
    };
    let bare = name.trim_end_matches(['\\', '/']);
    if bare.chars().count() == 2 {
        return letter_of(bare);
    }
    let open = name.rfind('(')?;
    let inside = name.get(open + 1..)?.strip_suffix(')')?;
    (inside.chars().count() == 2)
        .then(|| letter_of(inside))
        .flatten()
}

/// The names a row's accessible name may stand for, longest first: the whole row, then the row up to
/// each `, ` in it from the last one back — because a row reads `name, type, size, date` and a file
/// name may hold a comma itself, so the whole name is tried before any shorter prefix of it.
pub(super) fn candidate_names(row: &str) -> Vec<&str> {
    let row = row.trim();
    let mut names: Vec<&str> = row
        .match_indices(", ")
        .map(|(at, _)| row[..at].trim())
        .filter(|name| !name.is_empty())
        .collect();
    names.push(row);
    names.reverse();
    names
}

/// The value of an edit element through the UIA Value pattern, which is how AccessKit exposes a text
/// input (its LegacyIAccessible pattern does not exist, so `element_value` answers nothing there).
fn element_edit_text(element: &IUIAutomationElement) -> Option<String> {
    unsafe {
        let pattern = element
            .GetCachedPatternAs::<IUIAutomationValuePattern>(UIA_ValuePatternId)
            .or_else(|_| {
                element.GetCurrentPatternAs::<IUIAutomationValuePattern>(UIA_ValuePatternId)
            })
            .ok()?;
        pattern
            .CachedValue()
            .or_else(|_| pattern.CurrentValue())
            .ok()
            .map(|value| value.to_string())
            .filter(|value| !value.trim().is_empty())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_row_name_gives_its_candidates_longest_first() {
        assert_eq!(
            candidate_names("a, b.txt, Text, 1 KB"),
            vec!["a, b.txt, Text, 1 KB", "a, b.txt, Text", "a, b.txt", "a"]
        );
        assert_eq!(candidate_names("plain.png"), vec!["plain.png"]);
        assert_eq!(candidate_names("  plain.png  "), vec!["plain.png"]);
    }

    #[test]
    fn a_drive_is_named_three_ways() {
        assert_eq!(drive_of("C:").as_deref(), Some("C:"));
        assert_eq!(drive_of("d:\\").as_deref(), Some("D:"));
        assert_eq!(drive_of("Local Disk (E:)").as_deref(), Some("E:"));
        assert_eq!(drive_of("Documents"), None);
    }

    #[test]
    fn a_crumb_row_joins_only_when_the_whole_row_is_a_folder() {
        let here = std::env::temp_dir();
        let drive = here.components().next().expect("a drive");
        let drive_text = drive.as_os_str().to_string_lossy();
        let drive_text = drive_text.trim_end_matches(['\\', '/']);
        let parts: Vec<String> = here
            .components()
            .skip(1)
            .map(|part| part.as_os_str().to_string_lossy().into_owned())
            .collect();
        let mut names: Vec<&str> = vec!["This PC", drive_text];
        names.extend(parts.iter().map(String::as_str));

        assert_eq!(
            folder_from_crumb_names(&names),
            Some(here.clone()),
            "a row from a drive through the folder shown joins into that folder"
        );

        let mut extra = names.clone();
        extra.push("not-a-folder-of-this-test");
        assert_eq!(
            folder_from_crumb_names(&extra),
            None,
            "a row with a trailing button is not a folder"
        );
    }

    #[test]
    fn a_folder_is_read_out_of_text_whole_or_as_a_part() {
        let here = std::env::temp_dir();
        let text = here.to_string_lossy().into_owned();
        assert_eq!(folder_in_text(&text), Some(here.clone()));
        assert_eq!(
            folder_in_text(&format!("Address: {text}")),
            Some(here.clone())
        );
        assert_eq!(
            folder_in_text(&format!("{text} - Arke")),
            Some(here.clone())
        );
        assert_eq!(folder_in_text("not a folder at all"), None);
    }

    /// **A row name with a comma in it is tried whole before any shorter prefix of it**: a folder
    /// holding both `report.png` and `report, final.png` must answer the row `report, final.png` with
    /// the file the row names, not with the shorter name a stem search would find first.
    #[test]
    fn a_row_name_with_a_comma_answers_the_longest_name_that_is_a_file() {
        let folder = std::env::temp_dir().join(format!(
            "rust-hover-preview-other-manager-comma-{}",
            std::process::id()
        ));
        let _ = std::fs::remove_dir_all(&folder);
        std::fs::create_dir_all(&folder).expect("a folder of the test's own");
        let picture = |name: &str| {
            let path = folder.join(name);
            std::fs::write(&path, b"\x89PNG\x0d\x0a\x1a\x0a").expect("a picture");
            path
        };
        let _shorter = picture("report.png");
        let longer = picture("report, final.png");

        let row = "report, final.png, PNG File, 1 KB";
        let answer = candidate_names(row)
            .into_iter()
            .find_map(|candidate| item_path_in_folder(&folder, candidate));
        assert_eq!(
            answer,
            normalize_media_path(longer),
            "the longest candidate that is a file is the row's own file"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }

    #[test]
    fn a_list_name_is_the_folder_it_shows() {
        assert!(list_name_matches_crumb("Downloads", "Downloads"));
        assert!(list_name_matches_crumb("C:\\", "C:"));
        assert!(list_name_matches_crumb("Backup (Z:)", "Backup (Z:)"));
        assert!(!list_name_matches_crumb("Downloads", "Documents"));

        let folder = std::env::temp_dir();
        let name = folder.file_name().and_then(|n| n.to_str()).unwrap_or("");
        assert!(list_name_matches_folder(name, &folder));
        assert!(!list_name_matches_folder("another-folder", &folder));
    }

    /// **A selected row of a split window answers only when its pane is the active one.** One list is
    /// the item's own and answers its selected row; with two, a row whose name is not in the active
    /// pane's folder is the other pane's and answers nothing, and two rows that both name files in the
    /// active folder are ambiguous rather than guessed.
    #[test]
    fn a_dual_pane_selection_answers_only_for_the_active_panes_file() {
        let folder = std::env::temp_dir().join(format!(
            "rust-hover-preview-dual-pane-selection-{}",
            std::process::id()
        ));
        let _ = std::fs::remove_dir_all(&folder);
        std::fs::create_dir_all(&folder).expect("a folder of the test's own");
        for name in ["one.png", "two.png"] {
            std::fs::write(folder.join(name), b"\x89PNG\x0d\x0a\x1a\x0a").expect("a picture");
        }

        assert_eq!(
            selected_row_index_of_active_pane(1, None, &["one.png"]),
            Some(0),
            "one list answers its selected row"
        );
        assert_eq!(
            selected_row_index_of_active_pane(2, Some(&folder), &["elsewhere.png", "one.png"]),
            Some(1),
            "in a split window the row that is in the active folder is the active pane's"
        );
        assert_eq!(
            selected_row_index_of_active_pane(2, Some(&folder), &["elsewhere.png"]),
            None,
            "and a row that is not in the active folder is the other pane's"
        );
        assert_eq!(
            selected_row_index_of_active_pane(2, Some(&folder), &["one.png", "two.png"]),
            None,
            "two matching rows are ambiguous and answer nothing"
        );
        assert_eq!(
            selected_row_index_of_active_pane(2, None, &["one.png"]),
            None,
            "and without the active folder a split window answers nothing"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }
}
