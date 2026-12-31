//! UI Automation reads for the Explorer hook: container-name filters, the point/focus walk up to
//! the item under the pointer or keyboard focus, and the boxes an item's own text is drawn in.
//!
//! CONTRACT: element properties go through one batched `IUIAutomationCacheRequest` where the API
//! allows it (`ItemResolver::cache`; built in
//! `src/shell/explorer_hook/resolver.rs::rebuild_automation_parts`) — each `...BuildCache` call is
//! a crossing into the shell's provider, so properties are fetched together. `...Cached*` helpers
//! fall back to `Current*` for elements not read through the cache (selection-pattern elements).

use super::*;

/// Display names of Shell container/UI elements (view names, column headers, icon-size names)
/// that can never be a file's name; compared ASCII case-insensitively by `is_container_name`.
pub(super) const CONTAINER_NAMES: &[&str] = &[
    "Items View",
    "Folder View",
    "Shell Folder View",
    "ShellView",
    "UIItemsView",
    "DirectUIHWND",
    "Search Results",
    "File list",
    "Name",
    "Date modified",
    "Type",
    "Size",
    "Date",
    "Date created",
    "Details",
    "List",
    "Content",
    "Tiles",
    "Large icons",
    "Medium icons",
    "Small icons",
    "Extra large icons",
    "Item",
    "Group",
    "Header",
];

/// Substrings (lowercased before matching) that mark a shell special path rather than a file:
/// `search-ms:` results, `shell:` namespace, `::{...}` virtual-folder GUID paths.
/// Used by `is_valid_file_path`.
pub(super) const FOLDER_PATTERNS: &[&str] = &["search-ms:", "shell:", "::{"];

/// Whether `name` is a container/UI-element name rather than a file: `""` or a `CONTAINER_NAMES`
/// entry (ASCII case-insensitive).
pub(super) fn is_container_name(name: &str) -> bool {
    if name.is_empty() {
        return true;
    }
    CONTAINER_NAMES
        .iter()
        .any(|&c| name.eq_ignore_ascii_case(c))
}

/// Whether `s` is an absolute path and contains none of `FOLDER_PATTERNS` (ASCII-lowercased
/// substring match). Existence and extension are not checked here.
pub(super) fn is_valid_file_path(s: &str) -> bool {
    if s.is_empty() {
        return false;
    }
    for pattern in FOLDER_PATTERNS {
        if s.to_lowercase().contains(pattern) {
            return false;
        }
    }
    let path = PathBuf::from(s);
    path.is_absolute()
}

/// The item the pointer is over, or `None` when it is over no item.
///
/// ORDER: `src/shell/window_classes.rs::the_window_under_the_point(point)` (descends to the leaf
/// and steps off a `tooltips_class32` tooltip over the row; `#32768` menus are handled separately
/// by `popup_class_matches` in `src/shell/explorer_hook/window_state.rs::the_pick_road_answers`)
/// -> Everything frame (`everything::row_at`) -> Q-Dir pane list
/// (`q_dir::the_q_dir_list_under` -> `list_view::row_at_in_list`) -> desktop icon list
/// (`desktop::row_at`), all before `resolver.automation`/`cache` are touched. GOTCHA: Everything
/// must never be walked through UI Automation — reported to hang Everything and leave it holding
/// gigabytes (`src/shell/explorer_hook/everything.rs`) — so these list-message roads answer first.
///
/// Fallback (Explorer folder views and GPU-drawn trees): `ElementFromPointBuildCache` +
/// `walk_to_item` (start element plus at most `POINTER_ITEM_ANCESTOR_LIMIT` parent climbs). For a
/// GPU-drawn manager (`other_manager::a_manager_frame_is_previewed`), when the row walk finds
/// nothing, the element under the pointer is read as a path carrier (`a_path_carrying_item`) if
/// its box holds `point` (`left <= x < right`, `top <= y < bottom`); never for Explorer chrome.
///
/// `measure_content`: `true` reads the item's drawn text (`item_text_box`); only
/// `shell_views::avoid_box_under_cursor` passes `true` (when a preview is about to be shown). Plain
/// probes (`shell_views::resolve_file_under_cursor`, the click read in `pin_watch.rs`) pass
/// `false` and skip text measurement.
///
/// Probes: `note_probe(&PROBE_ITEM_WALKS)` once; `PROBE_ITEM_SLOWEST_MS` records the slowest walk,
/// timed from before the first provider crossing to after the answer (see
/// `src/shell/explorer_hook/probe_trace.rs`).
pub(super) fn uia_item_from_point(
    resolver: &mut ItemResolver,
    point: POINT,
    measure_content: bool,
) -> Option<HoveredItem> {
    let under = crate::shell::window_classes::the_window_under_the_point(point);
    if let Some(frame) = the_everything_frame_of(under) {
        return row_at(resolver, frame, point).map(|row| row.item());
    }

    // Q-Dir panes: list-message road like Everything (`q_dir::the_q_dir_list_under` finds the
    // `SysListView32` from the leaf under `point`); walking the pane's `#32770`/`ATL:` chrome
    // through UIA would answer the pane, not the row (`src/shell/explorer_hook/q_dir.rs`).
    if let Some(list) = the_q_dir_list_under(point) {
        return row_at_in_list(resolver, list, point).map(|row| row.item());
    }

    // Desktop icons: rows come from the desktop `SysListView32` (`desktop::row_at`), not UIA. The
    // row index is passed to `desktop::item_path`, which subtracts 1 for `IFolderView2::GetItem`
    // and verifies the name at that position (`src/shell/explorer_hook/desktop.rs`).
    if let Some(frame) = desktop::the_desktop_frame_of(under) {
        return desktop::row_at(resolver, frame, point).map(|row| row.item());
    }

    let automation = resolver.automation.as_ref()?;
    let cache = resolver.cache.as_ref()?;
    note_probe(&PROBE_ITEM_WALKS);
    let gpu_drawn = a_manager_frame_is_previewed(under);

    // WHY closure: `?` inside it returns from the closure, so every early exit still reaches
    // `note_probe_ms` below; `started` precedes the first provider crossing
    // (`ElementFromPointBuildCache`).
    let started = Instant::now();
    let found = (|| {
        let element = unsafe { automation.ElementFromPointBuildCache(point, cache) }.ok()?;
        if let Some(item) =
            walk_to_item(resolver, &element, Some(point), measure_content, gpu_drawn)
        {
            return Some(item);
        }
        // GPU-drawn managers may put a file path on a non-row element (breadcrumb, tab, text
        // line). Only when `gpu_drawn`: Explorer chrome has plenty of text and none of it is a
        // previewable file path. `a_path_carrying_item` checks description, then value, then name
        // via `locations::resolve_media_path_from_text`; the element's box must hold `point`
        // (half-open right/bottom).
        if !gpu_drawn {
            return None;
        }
        let bounds = element_bounds(&element)?;
        if bounds.left >= bounds.right
            || bounds.top >= bounds.bottom
            || point.x < bounds.left
            || point.x >= bounds.right
            || point.y < bounds.top
            || point.y >= bounds.bottom
        {
            return None;
        }
        a_path_carrying_item(&element, bounds)
    })();
    note_probe_ms(&PROBE_ITEM_SLOWEST_MS, started.elapsed());

    found
}

/// The item the keyboard is on, from the foreground window's focused element (or its list's
/// selection when the view reports the list itself as focused).
///
/// ORDER: Everything (`everything::focused_row`), desktop (`desktop::focused_row`), Q-Dir
/// (`q_dir::focused_list` -> `list_view::focused_row_in_list`) answer before UIA; never walk
/// Everything's accessibility tree (`src/shell/explorer_hook/everything.rs`; `focused_row` returns
/// the focused row, else the first selected row). Q-Dir uses the pane holding keyboard focus
/// (`GetGUIThreadInfo::hwndFocus`), not the first of the frame's four lists (`q_dir::focused_list`).
///
/// UIA road: `GetFocusedElementBuildCache`. If the focused element is a row (`ListItem`/
/// `DataItem`, or `TreeItem` when `gpu_drawn`) and its name passes
/// `focus_items::element_names_an_item` (non-empty, not in `CONTAINER_NAMES`), walk from it;
/// otherwise walk from `focus_items::selected_item_of_focused_list` (first 16 selected, named,
/// keyboard-focused first), falling back to the focused element.
///
/// GPU-drawn fallbacks when the walk finds nothing: if the focused element is the window root
/// (`UIA_WindowControlTypeId`), `other_manager::selected_item_in_gpu_frame` reads the file-list
/// pane's Selection pattern (rustyfiles draws keyboard focus on a role-less container, so UIA
/// exposes only the root); if that answers nothing, the focused/selected element itself is read by
/// `a_path_carrying_item` (path on a non-row element, see `uia_item_from_point`).
pub(super) fn uia_item_from_focus(resolver: &mut ItemResolver) -> Option<HoveredItem> {
    if let Some(frame) = the_everything_frame_of(unsafe { GetForegroundWindow() }) {
        return focused_row(resolver, frame).map(|row| row.item());
    }

    // Desktop answers from its own list's focus too (`desktop::focused_row`: focused icon, else
    // first selected icon), read through `list_view` rather than UI Automation
    // (`src/shell/explorer_hook/desktop.rs`).
    if let Some(frame) = desktop::the_desktop_frame_of(unsafe { GetForegroundWindow() }) {
        return desktop::focused_row(resolver, frame).map(|row| row.item());
    }

    // Q-Dir: the pane holding the keyboard answers which row it is on; no focused element is
    // asked for in a Q-Dir frame — the walk would climb the pane's `#32770`/`ATL:` chrome rather
    // than the row. `q_dir::focused_list` uses the focused pane, not the first of the frame's four
    // lists (other panes keep their own selections).
    if let Some(list) = q_dir::focused_list(unsafe { GetForegroundWindow() }) {
        return focused_row_in_list(resolver, list).map(|row| row.item());
    }

    let automation = resolver.automation.as_ref()?;
    let cache = resolver.cache.as_ref()?;
    note_probe(&PROBE_ITEM_WALKS);

    let started = Instant::now();
    let foreground = unsafe { GetForegroundWindow() };
    let gpu_drawn = a_manager_frame_is_previewed(foreground);
    let mut path_carrier = None;
    let mut root_focused = false;
    let found = {
        let focused = unsafe { automation.GetFocusedElementBuildCache(cache) }.ok();
        focused.and_then(|focused| {
            // A view can report the list itself as focused while its focus is on a row (search
            // results view; a GPU-drawn list is named after its folder, not "File list"): use a
            // row element with an item name directly, else the list's selection
            // (`focus_items::selected_item_of_focused_list`), else the focused element.
            let control_type = element_control_type(&focused);
            root_focused = control_type == Some(UIA_WindowControlTypeId);
            let is_row = control_type.is_some_and(|control_type| {
                control_type == UIA_ListItemControlTypeId
                    || control_type == UIA_DataItemControlTypeId
                    || (gpu_drawn && control_type == UIA_TreeItemControlTypeId)
            });
            let start = if is_row && element_names_an_item(&focused) {
                focused
            } else {
                selected_item_of_focused_list(&focused).unwrap_or(focused)
            };

            // Keyboard previews are placed from the item's text (`keyboard_avoid_box` reads the
            // region even at `Avoid Nothing`), so text is always measured here.
            if let Some(item) = walk_to_item(resolver, &start, None, true, gpu_drawn) {
                return Some(item);
            }
            if gpu_drawn {
                path_carrier = Some(start);
            }
            None
        })
    };
    let found = found.or_else(|| {
        if !gpu_drawn {
            return None;
        }
        // GPU-drawn programs may keep keyboard focus on the window root: rustyfiles draws focus
        // on a role-less container, so UIA reports the root and no active descendant, while the
        // file-list pane's Selection pattern still names the selected row
        // (`other_manager::selected_item_in_gpu_frame`). Only a root-focused element takes this
        // road; a focused control of the program's own (address/filter box) does not.
        if root_focused {
            if let Some(item) = other_manager::selected_item_in_gpu_frame(resolver, foreground) {
                return Some(item);
            }
        }
        // Keyboard may be on a GPU-drawn element that carries a file path without being a row
        // (see `uia_item_from_point`); only `gpu_drawn` listings take this road.
        let start = path_carrier?;
        a_path_carrying_item(&start, element_bounds(&start)?)
    });
    note_probe_ms(&PROBE_ITEM_SLOWEST_MS, started.elapsed());

    found
}

/// A GPU-drawn non-row element that carries a file path: checks `description`, then `value`, then
/// `name` (breadcrumb, tab, or line of text), and takes the first text for which
/// `locations::resolve_media_path_from_text` returns `Some`. The path is stored as the item's
/// `name` (the first thing `other_manager::item_path` checks); `value`/`description`/`index`/`text`
/// are `None` and `active_pane_vouched` is `false`.
fn a_path_carrying_item(element: &IUIAutomationElement, bounds: RECT) -> Option<HoveredItem> {
    let name = element_name(element).unwrap_or_default();
    let value = element_value(element);
    let description = element_description(element);
    let carrier = [
        description.as_deref(),
        value.as_deref(),
        Some(name.as_str()),
    ]
    .into_iter()
    .flatten()
    .find(|text| resolve_media_path_from_text(text).is_some())?;
    Some(HoveredItem {
        index: None,
        name: carrier.to_string(),
        value: None,
        description: None,
        bounds,
        text: None,
        native_window: element_native_window(element),
        active_pane_vouched: false,
    })
}

/// The nearest item at or above `start`, as the view reports it.
///
/// Starts where the caller's evidence does (`ElementFromPointBuildCache` for the pointer, the
/// focused element for the keyboard) and climbs `GetParentElementBuildCache` over the start
/// element plus at most `POINTER_ITEM_ANCESTOR_LIMIT` parents, returning the first
/// `item_from_element` hit (list row, data item, or tree item when `accept_tree_items`). Found
/// bounds are clipped to `view_bounds`. `None` if `resolver.cache`/`walker` is missing, a climb
/// fails, or no item is found.
pub(super) fn walk_to_item(
    resolver: &ItemResolver,
    start: &IUIAutomationElement,
    point: Option<POINT>,
    measure_content: bool,
    accept_tree_items: bool,
) -> Option<HoveredItem> {
    let cache = resolver.cache.as_ref()?;
    let walker = resolver.walker.as_ref()?;
    let mut element = start.clone();

    for _ in 0..=POINTER_ITEM_ANCESTOR_LIMIT {
        if let Some(mut item) = item_from_element(
            resolver,
            &element,
            point,
            measure_content,
            accept_tree_items,
        ) {
            // An item scrolled partly out of the view reports a box extending behind the
            // toolbar or past the window edge; clip it once to the visible container rect
            // (`view_bounds`) so the published box, avoid region, and pointer-left check see
            // only the on-screen part. `item_from_element`'s point test already ran against the
            // raw provider box.
            if let Some(view) = view_bounds(resolver, &element) {
                item.bounds = clip_box(item.bounds, view);
            }

            return Some(item);
        }

        element = unsafe { walker.GetParentElementBuildCache(&element, cache) }.ok()?;
    }

    None
}

/// The visible container rect an item is drawn in: `element_bounds` of the first ancestor of
/// `element` that is not a `UIA_GroupControlTypeId` — starts at the parent, then skips up to
/// `POINTER_ITEM_ANCESTOR_LIMIT` consecutive group ancestors.
///
/// CONTRACT: what clips `HoveredItem::bounds` in `walk_to_item`. A provider reports a scrolled
/// item's box at its full content position (behind the toolbar / past the window edge), while the
/// container the view draws items in does not scroll with them — its rect is the window items are
/// shown in, so the overlap is what is on screen. `None` when `cache`/`walker` is missing, a parent
/// read fails, or bounds cannot be read (leaves the item's own provider bounds unclipped).
pub(super) fn view_bounds(resolver: &ItemResolver, element: &IUIAutomationElement) -> Option<RECT> {
    let cache = resolver.cache.as_ref()?;
    let walker = resolver.walker.as_ref()?;
    let mut current = unsafe { walker.GetParentElementBuildCache(element, cache) }.ok()?;

    // A grouped view puts a group between the item and the list; a group scrolls with its items,
    // so it is not the visible window — climb past it, bounded by `POINTER_ITEM_ANCESTOR_LIMIT`.
    for _ in 0..POINTER_ITEM_ANCESTOR_LIMIT {
        match element_control_type(&current) {
            Some(control_type) if control_type == UIA_GroupControlTypeId => {
                current = unsafe { walker.GetParentElementBuildCache(&current, cache) }.ok()?;
            }
            _ => break,
        }
    }

    element_bounds(&current)
}

/// Intersect `bounds` with `view`: `max` left/top, `min` right/bottom. Can yield an empty rect
/// (`right <= left` or `bottom <= top`) when the item lies wholly outside the view.
pub(super) fn clip_box(bounds: RECT, view: RECT) -> RECT {
    RECT {
        left: bounds.left.max(view.left),
        top: bounds.top.max(view.top),
        right: bounds.right.min(view.right),
        bottom: bounds.bottom.min(view.bottom),
    }
}

/// The item an element is, if it is a list row (or data item; `TreeItem` only when
/// `accept_tree_items`), has non-empty bounds, and — when `point` is `Some` — its half-open box
/// holds `point` (`left <= x < right`, `top <= y < bottom`). A keyboard walk passes `point: None`.
///
/// `measure_content` reads `item_text_box` into `HoveredItem::text`; `index` comes from
/// `element_item_index`; `name` is trimmed. `active_pane_vouched` is always `false` here.
pub(super) fn item_from_element(
    resolver: &ItemResolver,
    element: &IUIAutomationElement,
    point: Option<POINT>,
    measure_content: bool,
    accept_tree_items: bool,
) -> Option<HoveredItem> {
    let control_type = element_control_type(element)?;
    let is_item = control_type == UIA_ListItemControlTypeId
        || control_type == UIA_DataItemControlTypeId
        // GPU-drawn file managers may draw rows as tree items (project panel, folder tree); only
        // those walks pass `accept_tree_items = true` (`other_manager`, GPU-drawn UIA roads).
        // Explorer's own navigation tree is never answered as an item.
        || (accept_tree_items && control_type == UIA_TreeItemControlTypeId);
    if !is_item {
        return None;
    }

    let bounds = element_bounds(element)?;
    if bounds.left >= bounds.right || bounds.top >= bounds.bottom {
        return None;
    }
    if let Some(point) = point {
        let holds_point = point.x >= bounds.left
            && point.x < bounds.right
            && point.y >= bounds.top
            && point.y < bounds.bottom;
        if !holds_point {
            return None;
        }
    }

    // Text is read only when the caller asks: `shell_views::resolve_file_under_cursor` passes
    // `measure_content = false`; `shell_views::avoid_box_under_cursor` passes `true` when a
    // preview is about to be shown; `uia_item_from_focus` and `selected_item_in_gpu_frame` pass
    // `true` because `views::HoveredItem::keyboard_avoid_box` reads the region even at
    // `Avoid Nothing`. See `item_text_box`.
    let text = measure_content
        .then(|| item_text_box(resolver, element, &bounds))
        .flatten();

    Some(HoveredItem {
        index: element_item_index(element, resolver.item_index_property),
        name: element_name(element).unwrap_or_default().trim().to_string(),
        value: element_value(element),
        description: element_description(element),
        bounds,
        text,
        native_window: element_native_window(element),
        active_pane_vouched: false,
    })
}

/// The text an item draws inside its own box, measured from its direct children; `None` when it
/// draws none (no children, non-text children, or no `automation`/`cache`).
///
/// Reads `FindAllBuildCache(TreeScope_Children, CreateTrueCondition(), cache)` in one batched
/// call; keeps children whose control type is `Edit` or `Text` (`element_is_drawn_text`) and
/// whose rect has positive width and overlaps the item box horizontally
/// (`rect.right > bounds.left && rect.left < bounds.right`; vertical overlap is NOT tested).
/// Passes the kept rects to `text_boxes` (see [`ItemText`] for what the pieces yield).
///
/// A view that draws its columns some other way (or reports no text children) yields `None`,
/// leaving avoidance measured from `HoveredItem::bounds` (`HoveredItem::avoid_box`,
/// `HoveredItem::keyboard_avoid_box`).
pub(super) fn item_text_box(
    resolver: &ItemResolver,
    element: &IUIAutomationElement,
    bounds: &RECT,
) -> Option<ItemText> {
    let automation = resolver.automation.as_ref()?;
    let cache = resolver.cache.as_ref()?;

    let mut pieces: Vec<RECT> = Vec::new();

    unsafe {
        let condition = automation.CreateTrueCondition().ok()?;
        let children = element
            .FindAllBuildCache(TreeScope_Children, &condition, cache)
            .ok()?;
        let count = children.Length().ok()?;

        for index in 0..count {
            let Ok(child) = children.GetElement(index) else {
                continue;
            };
            if !element_is_drawn_text(&child) {
                continue;
            }
            let Ok(rect) = child.CachedBoundingRectangle() else {
                continue;
            };
            if rect.right <= rect.left {
                continue;
            }
            // GOTCHA: only horizontal overlap is tested (not vertical): a child is kept when
            // `rect.right > bounds.left && rect.left < bounds.right`.
            if rect.right > bounds.left && rect.left < bounds.right {
                pieces.push(rect);
            }
        }
    }

    text_boxes(&pieces)
}

/// Aggregate an item's drawn-text rects into `ItemText`; `None` when `pieces` is empty.
/// CONTRACT:
/// - `all`: union of every piece (`min` left/top, `max` right/bottom) — `Avoid Details` region and
///   the edge where a row's content stops.
/// - `name`: leftmost piece; ties on `left` broken by smaller `top` (name above path in `Content`)
///   — `Avoid Filename Column` region and the name region for other modes.
/// - `columns`: `all.right > name.right` — anything extends right of the name piece, which
///   distinguishes a `Details`/`Content` row from a label under an icon or stacked tile lines.
pub(super) fn text_boxes(pieces: &[RECT]) -> Option<ItemText> {
    let mut all: Option<RECT> = None;
    let mut name: Option<RECT> = None;

    for rect in pieces {
        // The name is the leftmost piece; two pieces sharing a left edge (name above the path in
        // `Content`) are told apart by taking the higher (`top < current.top`).
        let is_name = match name {
            None => true,
            Some(current) => {
                rect.left < current.left || (rect.left == current.left && rect.top < current.top)
            }
        };
        if is_name {
            name = Some(*rect);
        }

        all = Some(match all {
            Some(union) => RECT {
                left: union.left.min(rect.left),
                top: union.top.min(rect.top),
                right: union.right.max(rect.right),
                bottom: union.bottom.max(rect.bottom),
            },
            None => *rect,
        });
    }

    let all = all?;
    let name = name.unwrap_or(all);

    Some(ItemText {
        all,
        name,
        columns: all.right > name.right,
    })
}

/// Whether `element` is a control whose rect counts as drawn text: UIA `Edit` or `Text` control
/// type (`element_control_type`). Icons and row containers are excluded.
pub(super) fn element_is_drawn_text(element: &IUIAutomationElement) -> bool {
    match element_control_type(element) {
        Some(control_type) => {
            control_type == UIA_EditControlTypeId || control_type == UIA_TextControlTypeId
        }
        None => false,
    }
}

/// UIA control type from the batched cache (`CachedControlType`), falling back to
/// `CurrentControlType` for elements not read through the cache request — e.g. selection-pattern
/// elements from `focus_items::selected_item_of_focused_list`. Same cached-then-current pattern as
/// the other `element_*` readers.
pub(super) fn element_control_type(element: &IUIAutomationElement) -> Option<UIA_CONTROLTYPE_ID> {
    unsafe {
        element
            .CachedControlType()
            .or_else(|_| element.CurrentControlType())
            .ok()
    }
}

pub(super) fn element_name(element: &IUIAutomationElement) -> Option<String> {
    unsafe {
        element
            .CachedName()
            .or_else(|_| element.CurrentName())
            .ok()
            .map(|name| name.to_string())
    }
}

/// The element's full description (`UIA_FullDescriptionPropertyId`, AccessKit's
/// `aria_description`), cached then current; empty/whitespace-only answers `None`. GPU-drawn
/// managers state a folder there (rustyfiles' omnibar address group; read by
/// `other_manager::folder_candidates`).
pub(super) fn element_description(element: &IUIAutomationElement) -> Option<String> {
    unsafe {
        let value = element
            .GetCachedPropertyValue(UIA_FullDescriptionPropertyId)
            .or_else(|_| element.GetCurrentPropertyValue(UIA_FullDescriptionPropertyId))
            .ok()?;
        windows::core::BSTR::try_from(&value)
            .ok()
            .map(|description| description.to_string())
            .filter(|description| !description.trim().is_empty())
    }
}

/// The element's ARIA role (`"listbox"`, `"list"`, `"button"`, ...), cached then current;
/// empty/whitespace-only answers `None`. AccessKit maps `Role::ListBox` and `Role::List` to the
/// one UIA List control type, so role `"listbox"` tells a GPU-drawn file list from a sidebar
/// (`other_manager::read_candidates`, `other_manager::focused_listbox`).
pub(super) fn element_aria_role(element: &IUIAutomationElement) -> Option<String> {
    unsafe {
        element
            .CachedAriaRole()
            .or_else(|_| element.CurrentAriaRole())
            .ok()
            .map(|role| role.to_string())
            .filter(|role| !role.trim().is_empty())
    }
}

pub(super) fn element_bounds(element: &IUIAutomationElement) -> Option<RECT> {
    unsafe {
        element
            .CachedBoundingRectangle()
            .or_else(|_| element.CurrentBoundingRectangle())
            .ok()
    }
}

pub(super) fn element_native_window(element: &IUIAutomationElement) -> isize {
    unsafe {
        element
            .CachedNativeWindowHandle()
            .or_else(|_| element.CurrentNativeWindowHandle())
            .map(|window| window.0 as isize)
            .unwrap_or_default()
    }
}

/// The legacy accessible value (`IUIAutomationLegacyIAccessiblePattern`, cached pattern then
/// current, `CachedValue` then `CurrentValue`); empty/whitespace-only answers `None`. For a search
/// result this is normally the file path (`views::HoveredItem::value`); AccessKit programs carry
/// no LegacyIAccessible pattern, so this returns `None` for GPU-drawn managers.
pub(super) fn element_value(element: &IUIAutomationElement) -> Option<String> {
    unsafe {
        let pattern = element
            .GetCachedPatternAs::<IUIAutomationLegacyIAccessiblePattern>(
                UIA_LegacyIAccessiblePatternId,
            )
            .or_else(|_| {
                element.GetCurrentPatternAs::<IUIAutomationLegacyIAccessiblePattern>(
                    UIA_LegacyIAccessiblePatternId,
                )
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

/// The view's one-based `ItemIndex` for an element, or `None`.
/// CONTRACT: `item_index_property` must be `Some` (registered in
/// `resolver::register_item_index_property`); reads `GetCachedPropertyValue` then
/// `GetCurrentPropertyValue`; accepts only `VT_I4` values > 0 (a provider with no position
/// answers 0). UNIT: one-based, matching `views::HoveredItem::index`.
pub(super) fn element_item_index(
    element: &IUIAutomationElement,
    item_index_property: Option<UIA_PROPERTY_ID>,
) -> Option<i32> {
    let property = item_index_property?;

    unsafe {
        let value = element
            .GetCachedPropertyValue(property)
            .or_else(|_| element.GetCurrentPropertyValue(property))
            .ok()?;
        let raw = value.as_raw().Anonymous.Anonymous;
        if raw.vt != VT_I4.0 {
            return None;
        }

        let index = raw.Anonymous.lVal;
        (index > 0).then_some(index)
    }
}
