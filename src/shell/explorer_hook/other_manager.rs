//! GPU-drawn file managers that are not Explorer, Everything or Q-Dir: Arke, rustyfiles, and any
//! other GPUI application behind the generic switch.
//!
//! Nothing here is a Shell view or a raw list: these programs draw their own rows and expose them
//! through AccessKit's Windows UI Automation provider, so the item under the pointer is read like a
//! dialog's or folder view's (`ElementFromPoint` + walk up to the row) and the row becomes a file
//! through the folder its window shows.
//!
//! CONTRACT (folder rule): a path line or breadcrumb row is read only when drawn above the item
//! (`bounds.bottom <= item.top + 4`) and its box spans the item's horizontal centre; of those the
//! one with the largest bottom edge wins. A multi-pane, multi-column or navigation-pane window
//! shows several paths; another pane's folder could name a same-named file in the wrong folder,
//! and no preview beats a wrong file.
//!
//! CONTRACT (window-level folder): when the program states its folder on the window rather than the
//! item (Arke integration API, rustyfiles omnibar description), that answer is taken only when it
//! belongs to the item's own pane — accepted when there is at most one listbox, when
//! `HoveredItem::active_pane_vouched` is set, when the item's listbox holds the keyboard focus, or
//! (Arke) when the listbox's name matches the folder (`list_name_matches_folder`).
//!
//! GOTCHA: a row name is a hint, never a path on its own: a folder join is vouched by the file
//! itself (`item_path_in_folder` -> `normalize_media_path`), a whole-path item by
//! `resolve_media_path_from_text` (`is_media_file`). A folder that answers nothing leaves the hover
//! unanswered; Explorer's road is never touched.
//!
//! XREF: classes `src/shell/window_classes.rs::{arke_class_matches, gpui_class_matches}`; switches
//! `src/app/seam.rs::{arke_previews, rustyfiles_previews, gpui_app_previews}`, each behind its own
//! arm of `src/app/seam.rs::a_listing_is_previewed`.

use super::*;
use windows::Win32::UI::Accessibility::IUIAutomationValuePattern;
use windows::Win32::UI::WindowsAndMessaging::GetWindowRect;

/// Which GPU-drawn program a window belongs to, and the switch that answers for it.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Manager {
    /// Arke (`github.com/Koimsurai/Arke`): class `ArkeWindow` (`arke_class_matches`) + integration
    /// API (`src/shell/explorer_hook/arke.rs`); switch `arke_previews`.
    Arke,
    /// rustyfiles (`github.com/gelenmedya/rustyfiles`): stock GPUI class (`gpui_class_matches`) +
    /// process image `rustyfiles.exe`; switch `rustyfiles_previews`.
    Rustyfiles,
    /// Any other GPUI application (Zed or any GPUI program): stock GPUI class with process image
    /// other than `rustyfiles.exe`; switch `gpui_app_previews` (off by default).
    Gpui,
}

impl Manager {
    /// Whether this program's published switch (`RunFact<AtomicBool>`, lock-free) is on.
    pub(super) fn is_enabled(self) -> bool {
        match self {
            Manager::Arke => crate::app::seam::arke_previews(),
            Manager::Rustyfiles => crate::app::seam::rustyfiles_previews(),
            Manager::Gpui => crate::app::seam::gpui_app_previews(),
        }
    }
}

/// Which GPU-drawn manager the frame of `hwnd` belongs to, or `None` when it is none of them.
///
/// Cached per frame HWND for 1 s (`CACHE`, cleared wholesale at 128 entries): the hook asks this
/// every tick, and the GPUI path's process lookup
/// (`src/shell/window_classes.rs::window_process_image_matches`: `GetWindowThreadProcessId`,
/// `OpenProcess`, `QueryFullProcessImageNameW`, `CloseHandle`) must not be paid per tick.
/// WHY 1 s is safe: a window's class and owning process do not change.
/// GOTCHA: the key is the raw HWND; a handle recycled within the TTL can answer stale until the
/// entry expires or the cache is cleared at 128 entries.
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

/// Whether the frame of `hwnd` is a GPU-drawn manager whose switch is on (classification cached
/// 1 s, see `the_manager_of`). Called by `Listing::of` (`src/shell/explorer_hook/views.rs`) and
/// `src/shell/explorer_hook/ui_elements.rs::{uia_item_from_point, uia_item_from_focus}`.
pub(crate) fn a_manager_frame_is_previewed(hwnd: HWND) -> bool {
    the_manager_of(hwnd).is_some_and(Manager::is_enabled)
}

/// Minimum width of a non-Edit element that may be read as a path line.
/// UNIT: percent of the frame width (`(right - left) * 30 / 100`, min 1 px); Edit controls are
/// exempt so a narrow window's address box is still read.
const A_PATH_IS_WIDE: i32 = 30;

/// Cap on `FindAll` results read per frame walk (`read_candidates`, `selected_listbox_rows`).
/// WHY 512: a frame's title bar, sidebar, toolbar and visible rows stay inside this many elements;
/// the path bar and file list are reached before the cap.
const THE_MOST_ELEMENTS_READ: i32 = 512;

/// What one frame shows about its folders, read once per `FOLDER_PROBE_MS`.
#[derive(Clone, Default)]
pub(super) struct FolderCandidates {
    /// Elements whose text (checked in order: `FullDescription`; `Value` for Edit controls; `Name`)
    /// names an existing absolute folder, with their screen box. Non-Edit elements must span
    /// `A_PATH_IS_WIDE` percent of the frame width; Edit controls are read at any width.
    lines: Vec<(RECT, PathBuf)>,
    /// Breadcrumb link rows (hyperlinks sorted by `(top, left)`, grouped while `top` is within 8 px
    /// of the row's first top, joined left-to-right from the first drive-like label by
    /// `folder_from_crumb_names`): row box, folder, last crumb label.
    crumb_rows: Vec<(RECT, PathBuf, String)>,
    /// Folder named by the widest element whose `FullDescription` (or `Value` of an Edit) names an
    /// existing folder — rustyfiles' omnibar group description; its position is not checked.
    address_folder: Option<PathBuf>,
    /// Every List control with ARIA role `"listbox"` (AccessKit maps `ListBox` and `List` to one
    /// UIA List control type; `element_aria_role` separates file lists from sidebars): box +
    /// accessible name.
    listboxes: Vec<(RECT, String)>,
}

/// Memo of `FolderCandidates` for one frame, held in `ItemResolver::other_manager_folder`
/// (`src/shell/explorer_hook/views.rs`) for `FOLDER_PROBE_MS`
/// (`src/shell/explorer_hook/view_sort.rs`).
pub(super) struct FolderCandidatesMemo {
    /// Frame HWND as `isize` the candidates were read for.
    pub(super) frame: isize,
    pub(super) candidates: FolderCandidates,
    /// When the read finished; valid while `read_at.elapsed() < FOLDER_PROBE_MS`.
    pub(super) read_at: Instant,
}

/// Folder candidates of `frame`: the `resolver.other_manager_folder` memo when its frame matches and
/// is younger than `FOLDER_PROBE_MS`, else a fresh `read_candidates` stored there.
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

/// Read one frame's `FolderCandidates` through UI Automation: a single subtree
/// `FindAllBuildCache` over Edit/Group/Text/Document/Hyperlink/Button/List controls, capped at
/// `THE_MOST_ELEMENTS_READ`. Returns empty when the frame is invalid, `automation`/`cache` is
/// missing, or `GetWindowRect`/`ElementFromHandle`/condition setup fails.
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
    // SAFETY: the rectangle is this call's own and a handle the desktop gave out is asked about.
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
            // GOTCHA: AccessKit provides no LegacyIAccessible pattern, so `ui_elements::element_value`
            // returns None here; an Edit's text comes from the cached UIA Value pattern instead
            // (`element_edit_text`; `resolver::rebuild_automation_parts` caches `UIA_ValuePatternId`).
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
                // UNIT: non-Edit elements narrower than `wide_enough` are skipped; an Edit is still
                // read (a narrow window's address box).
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

    // Breadcrumb rows: hyperlinks sorted by (top, left), grouped when tops are within 8 px, joined
    // left-to-right by `folder_from_crumb_names`; a row that does not join to an existing folder is
    // dropped (GOTCHA: partial joins are never used).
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

/// Folder the hovered item belongs to: the nearest candidate above it (`lines`/`crumb_rows` whose
/// box spans the item's horizontal centre and `bottom <= item.top + 4`; largest bottom wins), else
/// the manager's own fallback. Rustyfiles never uses `lines`/`crumb_rows` (its address bar is the
/// only per-pane folder); Gpui has no fallback and answers `None` when no candidate matches.
fn folder_for_item(
    resolver: &ItemResolver,
    frame: HWND,
    manager: Manager,
    item: &HoveredItem,
    candidates: &FolderCandidates,
) -> Option<PathBuf> {
    let center = (item.bounds.left + item.bounds.right) / 2;
    let above_limit = item.bounds.top + 4;

    // Nearest line/crumb above the item whose box spans the item's horizontal centre (max bottom
    // wins). Rustyfiles skips both: its only folder is the active pane's address bar, read in the
    // fallback below where its pane can be checked.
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
                    // Arke split/columns views: accept a crumb row only when the item's listbox is
                    // named after the row's last crumb (`list_name_matches_crumb`); no listbox or an
                    // empty label accepts.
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
            // Single listbox -> the item's pane is the active pane. With several (split tab or
            // columns view) the window-level folder is accepted only if `active_pane_vouched`, the
            // item's listbox is the focused one, or its name matches the folder
            // (`list_name_matches_folder`).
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
            // CONTRACT: no `address_folder` -> no answer; several listboxes require the same pane
            // proof as Arke (<= 1, `active_pane_vouched`, or the focused listbox).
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

/// Whether the item's centre lies in any `FolderCandidates::listboxes` box
/// (`left..right`, `top..bottom`, right/bottom exclusive).
fn item_is_in_a_listbox(candidates: &FolderCandidates, item: RECT) -> bool {
    let center = ((item.left + item.right) / 2, (item.top + item.bottom) / 2);
    candidates.listboxes.iter().any(|(bounds, _)| {
        center.0 >= bounds.left
            && center.0 < bounds.right
            && center.1 >= bounds.top
            && center.1 < bounds.bottom
    })
}

/// Accessible name of the listbox holding `item`'s centre — the smallest by clamped area
/// (`width.max(0) * height.max(0)`), or `None` when no listbox holds the centre.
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

/// Whether the listbox holding `item`'s centre is the one the keyboard focus is in: compares the
/// smallest holding listbox against `focused_listbox(resolver, frame)` with `same_rect` (2 px
/// tolerance per edge).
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

/// Box of the listbox the keyboard focus is in, where the focused element is inside one of the
/// frame's file lists: `GetFocusedElementBuildCache`, then up to `POINTER_ITEM_ANCESTOR_LIMIT`
/// parent hops (`src/shell/explorer_hook/view_sort.rs`) looking for List control type + ARIA role
/// `"listbox"`; its bounds are returned only if its centre is inside `frame`'s window rect.
fn focused_listbox(resolver: &ItemResolver, frame: HWND) -> Option<RECT> {
    let automation = resolver.automation.as_ref()?;
    let cache = resolver.cache.as_ref()?;
    let walker = resolver.walker.as_ref()?;
    let mut frame_rect = RECT::default();
    // SAFETY: the rectangle is this call's own and a handle the desktop gave out is asked about.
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

/// Whether two boxes agree within 2 px on every edge.
fn same_rect(a: &RECT, b: &RECT) -> bool {
    (a.left - b.left).abs() <= 2
        && (a.top - b.top).abs() <= 2
        && (a.right - b.right).abs() <= 2
        && (a.bottom - b.bottom).abs() <= 2
}

/// Whether a listbox's accessible name names the folder: Arke names each file list after the folder
/// it shows. CONTRACT: empty label -> false; a drive label (`drive_of`) matches only the folder's
/// drive; otherwise the last path component is compared ASCII-case-insensitively (not the full
/// path).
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

/// Whether a breadcrumb row's last crumb is the folder the item's listbox is named after.
/// CONTRACT: empty label or empty crumb -> true (permissive; caller filters only when a listbox is
/// found); match is ASCII-case-insensitive with trailing `\`/`/` trimmed, else equal drives via
/// `drive_of`. Unlike `list_name_matches_folder`, this compares label to label, not to a `Path`.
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

/// Folder the window is showing, for the place comparison
/// (`src/shell/explorer_hook/locations.rs::anchored_view_context`).
/// CONTRACT: `None` when the frame is not a GPU-drawn manager or its switch is off. Per manager:
/// Arke -> `arke::the_folder_arke_shows` else first `crumb_rows`; Rustyfiles -> `address_folder`
/// else first `crumb_rows`; Gpui -> first `crumb_rows` else first `lines`. `lines` is never a
/// fallback for Arke or Rustyfiles.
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

/// Selected row belonging to the active pane of a GPU-drawn listing.
/// CONTRACT: `listbox_count <= 1` -> `Some` only when exactly one row was selected; several
/// listboxes (split tab) -> `active_folder` required (the window's address bar folder) and exactly
/// one row whose `candidate_names` resolves inside it (`item_path_in_folder`) is accepted; zero or
/// two-plus matches -> `None` (no guessing between panes). `rows` carries each listbox's selected
/// row from `selected_listbox_rows`.
fn the_selected_row_of_the_active_pane(
    listbox_count: usize,
    active_folder: Option<&Path>,
    rows: Vec<(RECT, String, IUIAutomationElement)>,
) -> Option<(RECT, String, IUIAutomationElement)> {
    let names: Vec<&str> = rows.iter().map(|(_, name, _)| name.as_str()).collect();
    let at = selected_row_index_of_active_pane(listbox_count, active_folder, &names)?;
    rows.into_iter().nth(at)
}

/// Index into `names` of the selected row belonging to the active pane (see
/// `the_selected_row_of_the_active_pane`): `<= 1` listbox requires `names.len() == 1`; otherwise
/// `active_folder` must exist and exactly one name must resolve through `candidate_names` +
/// `item_path_in_folder`.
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

/// Selected row of every listbox-role List control in a GPU-drawn frame, read through
/// `selected_item_of_focused_list` (UIA Selection pattern: first focused named element else first
/// named selected element). Skips non-listbox roles and nameless/container rows; capped at
/// `THE_MOST_ELEMENTS_READ`.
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

/// Selected item of a GPU-drawn manager when UIA's focused element does not name a row (fallback
/// after the focused element answered nothing; caller `uia_item_from_focus` when the focused
/// control is the window root).
///
/// GOTCHA: rustyfiles draws keyboard focus on an element with no accessible role, so GPUI's tree
/// reports no focused node and exposes no active descendant; UIA's focused element is the window
/// root. The file list is still a `ListBox` whose rows carry `aria_selected` through the Selection
/// pattern, read here by `selected_listbox_rows` + `the_selected_row_of_the_active_pane`.
///
/// CONTRACT: returns `None` unless the frame is a GPU-drawn manager whose switch is on; walks the
/// accepted row with `walk_to_item(resolver, &row, None, true, true)` and sets
/// `active_pane_vouched = true` (the selection already proved the active-pane folder).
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

/// File a hovered GPU-drawn row stands for, or `None` when nothing vouches for it.
///
/// ORDER: (1) `the_manager_of` + switch check; (2) `item.name`, `item.value`, `item.description`
/// through `resolve_media_path_from_text` (whole paths answer before any folder or listbox check);
/// (3) load `folder_candidates`; (4) Arke/Rustyfiles rows outside a listbox answer `None`;
/// (5) Arke search pane (`the_item_arke_has_under_the_pointer` normalized) when `<= 1` listbox or
/// the item is in the focused listbox; (6) empty/`is_container_name` name -> `None`;
/// (7) `folder_for_item` + longest-first `candidate_names` through `item_path_in_folder`.
/// Logs an `arke search item` or `gpui item` line via `note_pin_click!`.
pub(super) fn item_path(
    resolver: &mut ItemResolver,
    window: &ItemWindow,
    item: &HoveredItem,
) -> Option<PathBuf> {
    let frame = HWND(window.frame as *mut core::ffi::c_void);
    let manager = the_manager_of(frame)?;
    // CONTRACT: switch re-checked here, not only at classification (`the_manager_of` caches 1 s):
    // a tick classified while the switch was on must answer nothing after it is turned off.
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

    // GOTCHA: for Arke/rustyfiles a row outside every `listboxes` box is sidebar/toolbar chrome,
    // even when drawn as a list item; joining its name onto the window's folder would invent a
    // file nobody pointed at. File rows are the ones inside a listbox
    // (`FolderCandidates::listboxes`).
    if matches!(manager, Manager::Arke | Manager::Rustyfiles)
        && !item_is_in_a_listbox(&candidates, item.bounds)
    {
        return None;
    }

    // Arke search pane: `arke::the_item_arke_has_under_the_pointer` returns the selection entry
    // (already a full path) via the integration API; it is the active pane's selection, so with
    // several listboxes only the focused listbox's row may use it. Tried before the folder join;
    // `normalize_media_path` vouches for the file.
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

/// Folder named by free text: the trimmed text or one of its ` - ` / ` | ` parts, with a leading
/// `Address: ` (ASCII-case-insensitive, 9 bytes) stripped. CONTRACT: only an existing absolute
/// directory that also passes `is_valid_file_path` (no `search-ms:`/`shell:`/`::{` prefix).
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

/// Folder a breadcrumb row stands for: skips leading non-path crumbs (`This PC`, `Home`) to the
/// first drive-like label (`drive_of`: `C:`, `C:\` or `Local Disk (C:)`), starts at `<DRIVE>\` and
/// pushes every later crumb with trailing `\`/`/` stripped. CONTRACT: the whole row must join into
/// an existing directory (`is_dir`); a partial join is refused because a parent folder may hold a
/// same-named file.
pub(super) fn folder_from_crumb_names(names: &[&str]) -> Option<PathBuf> {
    let start = names.iter().position(|name| drive_of(name).is_some())?;
    let mut path = PathBuf::from(format!("{}\\", drive_of(names[start])?));
    for name in &names[start + 1..] {
        path.push(name.trim_matches(['\\', '/']));
    }
    path.is_dir().then_some(path)
}

/// Drive a crumb names: `C:` from `C:`, `C:\` or a label ending in `(C:)` — `None` otherwise.
/// CONTRACT: the drive letter must be ASCII alphabetic and is uppercased; only a bare two-char
/// name or a parenthesised two-char suffix is accepted.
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

/// Candidate file names a row's accessible name may stand for, longest first: the trimmed whole
/// row, then the trimmed prefixes before every `, `, longest to shortest. WHY: a row reads
/// `name, type, size, date` while a file name may contain `, `, so the whole name is tried before
/// any shorter prefix.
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

/// Text of an Edit element through the UIA Value pattern (cached first, then current), non-empty
/// trimmed only. WHY: AccessKit exposes text inputs through the Value pattern and implements no
/// LegacyIAccessible pattern, so `ui_elements::element_value` returns `None` for these programs.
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

    /// A row name with a comma in it is tried whole before any shorter prefix: a folder holding both
    /// `report.png` and `report, final.png` must answer the row `report, final.png` with the file the
    /// row names, not with the shorter name a stem search would find first.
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

    /// A split window's selected row answers only when its pane is the active one: with one listbox
    /// the single selected row answers; with two, a row not in the active folder is the other
    /// pane's (no answer), and two rows naming files in the active folder are ambiguous (no answer).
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
