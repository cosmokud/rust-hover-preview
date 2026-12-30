//! Place and path resolution for the hook: Explorer URL -> path, item text -> media path, the
//! folder a view has open, and the place a window or click describes.
//!
//! WHY the per-window folder cache (`EXPLORER_LAST_REAL_FOLDERS` in
//! `src/shell/explorer_hook/view_sort.rs`): a search view can stop exposing a parseable root, and
//! a path on a share or slow disk answers none of the shell walks; the cache avoids paying a
//! second walk for an answer already had.

use super::*;

/// Current `Avoid` mode from `CONFIG.avoid_mode` (the `avoid_mode` `config.ini` key / tray `Avoid`
/// submenu); `AvoidMode::Off` only if the config lock fails (the config default is `Filename`,
/// `DEFAULT_AVOID_MODE`).
pub(super) fn avoid_mode() -> AvoidMode {
    CONFIG
        .lock()
        .map(|config| config.avoid_mode)
        .unwrap_or(AvoidMode::Off)
}

/// Whether two paths name the same file.
///
/// CONTRACT: equal `Path`s, or equal when each UTF-16 unit is folded with `ascii_lower`; only
/// ASCII `A-Z` case is folded and separators are not normalized. WHY Windows paths are
/// case-insensitive: a listing answering `...\One.PNG` for a pin showing `...\one.png` is
/// answering with the file already on screen.
pub(super) fn same_path(a: &Path, b: &Path) -> bool {
    a == b
        || a.as_os_str()
            .encode_wide()
            .map(ascii_lower)
            .eq(b.as_os_str().encode_wide().map(ascii_lower))
}

/// ASCII-fold one UTF-16 code unit like `eq_ignore_ascii_case` folds a character (`A..=Z` ->
/// `+32`), so paths compare without allocating a `String`.
pub(super) fn ascii_lower(unit: u16) -> u16 {
    if (b'A' as u16..=b'Z' as u16).contains(&unit) {
        unit + 32
    } else {
        unit
    }
}

/// Percent-decode `s` into a `String`: `%` + two bytes parsed by `u8::from_str_radix(..., 16)`
/// becomes that byte, `+` becomes a space, anything that fails to parse (including a truncated
/// `%`) is kept literally, and non-UTF-8 output becomes U+FFFD (`String::from_utf8_lossy`).
pub(super) fn urlencoding_decode(s: &str) -> String {
    let mut bytes = Vec::with_capacity(s.len());
    let mut chars = s.as_bytes().iter().copied().peekable();

    while let Some(byte) = chars.next() {
        if byte == b'%' {
            let hi = chars.next();
            let lo = chars.next();
            if let (Some(hi), Some(lo)) = (hi, lo) {
                let hex = [hi, lo];
                if let Ok(hex_str) = std::str::from_utf8(&hex) {
                    if let Ok(decoded) = u8::from_str_radix(hex_str, 16) {
                        bytes.push(decoded);
                        continue;
                    }
                }
                bytes.push(b'%');
                bytes.push(hi);
                bytes.push(lo);
            } else {
                bytes.push(b'%');
                if let Some(hi) = hi {
                    bytes.push(hi);
                }
            }
        } else if byte == b'+' {
            bytes.push(b' ');
        } else {
            bytes.push(byte);
        }
    }

    String::from_utf8_lossy(&bytes).into_owned()
}

/// Decode up to 3 nested percent-encoded layers, stopping early when a pass makes no change.
pub(super) fn urlencoding_decode_repeated(s: &str) -> String {
    let mut current = s.to_string();
    for _ in 0..3 {
        let decoded = urlencoding_decode(&current);
        if decoded == current {
            break;
        }
        current = decoded;
    }
    current
}

pub(super) fn is_search_ms_url(url_str: &str) -> bool {
    url_str
        .trim_start()
        .to_ascii_lowercase()
        .starts_with("search-ms:")
}

/// Convert a `file:///` URL to its path with `/` replaced by `\`, or a `file://host/...` URL to a
/// UNC path `\\host\...`; then percent-decode. `None` if `url_str` has neither prefix.
pub(super) fn normalize_file_url_path(url_str: &str) -> Option<String> {
    let path = if let Some(path) = url_str.strip_prefix("file:///") {
        path.replace('/', "\\")
    } else {
        let path = url_str.strip_prefix("file://")?;
        format!("\\\\{}", path.replace('/', "\\"))
    };

    Some(urlencoding_decode(&path))
}

/// Normalize a search-root location: repeatedly percent-decode, trim, convert a `file:` URL (or
/// replace `/` with `\`), trim quotes; `None` if empty.
pub(super) fn normalize_search_location(location: &str) -> Option<String> {
    let decoded = urlencoding_decode_repeated(location);
    let location = decoded.trim();
    if location.is_empty() {
        return None;
    }

    let path = normalize_file_url_path(location).unwrap_or_else(|| location.replace('/', "\\"));
    let path = path.trim().trim_matches('"').to_string();
    if path.is_empty() {
        None
    } else {
        Some(path)
    }
}

/// Extract the `crumb=location:` / `crumb=folder:` root from a `search-ms:` URL (decoded
/// repeatedly, split on `&`), normalized by `normalize_search_location`; `None` if absent.
pub(super) fn search_ms_location_from_url(url_str: &str) -> Option<String> {
    if !is_search_ms_url(url_str) {
        return None;
    }

    let decoded_url = urlencoding_decode_repeated(url_str);
    for part in decoded_url.split('&') {
        let decoded_part = urlencoding_decode_repeated(part.trim());
        let part_lower = decoded_part.to_ascii_lowercase();

        for prefix in ["crumb=location:", "crumb=folder:"] {
            if let Some(index) = part_lower.find(prefix) {
                let location_start = index + prefix.len();
                return normalize_search_location(&decoded_part[location_start..]);
            }
        }
    }

    None
}

/// Whether `path` (trimmed) is non-empty and an existing directory on disk (`Path::is_dir`).
/// GOTCHA: filesystem stat on every call; tick-path callers rely on caches.
pub(super) fn is_usable_folder_path(path: &str) -> bool {
    let path = path.trim();
    !path.is_empty() && PathBuf::from(path).is_dir()
}

/// Turn one candidate text into a media file path: trim whitespace and quotes, normalize a
/// `file:` URL, require `is_valid_file_path`, then gate with `is_media_file` (reads the file's own
/// entry via `src/formats/head.rs::Facts::read`).
pub(super) fn resolve_media_path_candidate(text: &str) -> Option<PathBuf> {
    let candidate = text.trim().trim_matches(|c| c == '"' || c == '\'');
    if candidate.is_empty() {
        return None;
    }

    let normalized = normalize_file_url_path(candidate).unwrap_or_else(|| candidate.to_string());
    if !is_valid_file_path(&normalized) {
        return None;
    }

    let path = PathBuf::from(normalized);
    // The file's own entry is read once and decides whether there is a file to ask about at all
    // (see `src/formats/head.rs::Facts`).
    if is_media_file(&path) {
        Some(path)
    } else {
        None
    }
}

/// Find a media file path in free text (e.g. an accessible item value). Tries the whole trimmed
/// text, then scans for a drive-letter token (ASCII letter, `:`, then `\` or `/`) and tries the
/// suffix and progressively shorter prefixes (longest first) of that suffix; `None` if none is a
/// valid media file.
pub(super) fn resolve_media_path_from_text(text: &str) -> Option<PathBuf> {
    let text = text.trim();
    if text.is_empty() {
        return None;
    }

    if let Some(path) = resolve_media_path_candidate(text) {
        return Some(path);
    }

    let chars: Vec<(usize, char)> = text.char_indices().collect();
    for window in chars.windows(3) {
        let [(start, drive), (_, colon), (_, slash)] = window else {
            continue;
        };
        if !drive.is_ascii_alphabetic() || *colon != ':' || (*slash != '\\' && *slash != '/') {
            continue;
        }

        let candidate = &text[*start..];
        if let Some(path) = resolve_media_path_candidate(candidate) {
            return Some(path);
        }

        let mut ends: Vec<usize> = candidate.char_indices().map(|(idx, _)| idx).collect();
        ends.push(candidate.len());
        for end in ends.into_iter().rev() {
            if end <= 3 {
                continue;
            }
            if let Some(path) = resolve_media_path_candidate(&candidate[..end]) {
                return Some(path);
            }
        }
    }

    None
}

/// Remember `folder` as the last usable real folder for view window `hwnd`.
///
/// CONTRACT: ignores non-usable paths (`is_usable_folder_path`); when a new key would exceed
/// `EXPLORER_REAL_FOLDER_CACHE_MAX_ENTRIES` (256,
/// `src/shell/explorer_hook/view_sort.rs`), evicts one arbitrary existing key (`HashMap` order,
/// not LRU). Existing keys are overwritten without eviction; lock failure is ignored.
pub(super) fn cache_explorer_real_folder(hwnd: isize, folder: &str) {
    if !is_usable_folder_path(folder) {
        return;
    }

    if let Ok(mut cache) = EXPLORER_LAST_REAL_FOLDERS.lock() {
        if !cache.contains_key(&hwnd) && cache.len() >= EXPLORER_REAL_FOLDER_CACHE_MAX_ENTRIES {
            if let Some(old_key) = cache.keys().next().copied() {
                cache.remove(&old_key);
            }
        }
        cache.insert(hwnd, folder.to_string());
    }
}

/// Cached folder for `hwnd`, re-validated with `is_usable_folder_path` (a cached folder that no
/// longer exists is not returned); `None` if absent or the lock is poisoned.
pub(super) fn get_cached_explorer_real_folder(hwnd: isize) -> Option<String> {
    EXPLORER_LAST_REAL_FOLDERS
        .lock()
        .ok()
        .and_then(|cache| cache.get(&hwnd).cloned())
        .filter(|folder| is_usable_folder_path(folder))
}

/// Folder a view URL names: file-URL path if usable, else the `search-ms:` crumb root if usable
/// (caching the answer against `hwnd`); `None` for other URLs (non-search URLs never hit the
/// cache).
///
/// GOTCHA: Win11 search can stop exposing a parseable crumb root; a `search-ms:` URL with no
/// usable root falls back to the last usable folder cached for this exact view window.
pub(super) fn resolve_explorer_location_folder(hwnd: isize, url_str: &str) -> Option<String> {
    if let Some(path) = normalize_file_url_path(url_str) {
        if is_usable_folder_path(&path) {
            cache_explorer_real_folder(hwnd, &path);
            return Some(path);
        }
    }

    if is_search_ms_url(url_str) {
        if let Some(path) = search_ms_location_from_url(url_str) {
            if is_usable_folder_path(&path) {
                cache_explorer_real_folder(hwnd, &path);
                return Some(path);
            }
        }

        // Win11 search can stop exposing a parseable crumb root; fall back to the last usable
        // folder seen for this exact view window.
        return get_cached_explorer_real_folder(hwnd);
    }

    None
}

/// Search root for a view context, in order: resolve `location_url` via
/// `resolve_explorer_location_folder`; else `folder_path` if usable (cached against the view
/// window); else the cached folder for the view window.
pub(super) fn resolve_search_root_from_context(context: &ActiveShellViewContext) -> Option<String> {
    if let Some(url) = context.location_url.as_deref() {
        if let Some(root) = resolve_explorer_location_folder(context.shell_view_hwnd, url) {
            return Some(root);
        }
    }

    if let Some(folder) = context
        .folder_path
        .as_deref()
        .filter(|folder| is_usable_folder_path(folder))
    {
        cache_explorer_real_folder(context.shell_view_hwnd, folder);
        return Some(folder.to_string());
    }

    get_cached_explorer_real_folder(context.shell_view_hwnd)
}

pub(super) fn is_probable_search_view_context(context: &ActiveShellViewContext) -> bool {
    context
        .location_url
        .as_deref()
        .map(is_search_ms_url)
        .unwrap_or(false)
}

/// Describe the view an item is drawn in, from the views of the window it belongs to.
///
/// `window` is passed in because callers describe different items: the pointer's item (window
/// under the tick's pointer, see `PointerTick`) and the keyboard's item (window reported by its
/// provider, see `src/shell/explorer_hook/focus_items.rs::FocusedItemInfo::item_window`).
///
/// WHY no desktop-wide walk: `frame_views` returns the frame's views (kept in
/// `ItemResolver::window_views` once read while live); `ItemWindow::view_holding` picks the one
/// view whose window contains `window.drawn_in` (the showing tab), and only that view is asked to
/// `describe(want_folder)`. A window in none of the views (navigation pane, toolbar, details pane)
/// is answered with the frame's remembered view (`WindowViews::anchor`, the tab last worked in) or
/// the first view — stable while the item is fixed, so one place stays one place. No view at all
/// yields `None` (a look that answered no fact is a question to ask again; see `HoverLocation`).
///
/// Non-Shell listings branch before the views (`Listing::Dialog`, `Listing::Everything`,
/// `Listing::QDir`, `Listing::OtherManager`, `Listing::Desktop`). GOTCHA: `want_folder` gates
/// only the Shell view folder walk (`AnsweredView::describe`); the `Listing::Dialog`,
/// `Listing::QDir` and `Listing::OtherManager` branches always compute `folder_path`.
pub(super) fn anchored_view_context(
    resolver: &mut ItemResolver,
    window: ItemWindow,
    want_folder: bool,
) -> Option<ActiveShellViewContext> {
    // ORDER: read `remembered_view` before `frame_views` mutably borrows the resolver; it is
    // the anchor a probe inside none of the frame's views is answered by, and it lives in the
    // cached view set the borrow covers.
    //
    // A dialog has no Shell view/registration, so it is answered before the views are made: the
    // walk below would find nothing and a dialog's folder (which arms the folder-change gate)
    // would never be seen (see `src/shell/explorer_hook/file_dialog.rs::dialog_folder`).
    if window.is(Listing::Dialog) {
        return Some(ActiveShellViewContext {
            // No view drew it: a dialog is not a Shell view; 0 becomes `None` in
            // `view_resolver_hints`, so no stale view handle is compared after it moves on.
            shell_view_hwnd: 0,
            location_url: None,
            // GOTCHA: the folder is read even when `want_folder` is false. An Explorer view has
            // its URL (its folder walk is skipped when not asked), but a dialog answers no URL
            // and no view, so the folder is its only place fact; a look answering no fact is
            // never a change (see `HoverLocation`), which would leave a folder picked inside the
            // dialog unseen. When not asked, the read still hits the dialog folder memo
            // (`src/shell/explorer_hook/file_dialog.rs::dialog_folder`) already primed by the item
            // path the same tick asks for.
            folder_path: dialog_folder(resolver, window.frame)
                .map(|folder| folder.to_string_lossy().to_string()),
        });
    }

    // Everything's place is the frame handle only; `folder_path` must stay `None` because rows
    // span folders (each row's folder is its own), so a folder recorded as the place would make
    // every row-to-row move a place change and blink the preview (see `HoverLocation`,
    // `hover_location_changed`). The file's own path says whether the file changed.
    if window.is(Listing::Everything) {
        return Some(ActiveShellViewContext {
            // Frame rather than a view: Everything registers no Shell view; the frame is one
            // stable handle for every row drawn in it.
            shell_view_hwnd: window.frame,
            location_url: None,
            folder_path: None,
        });
    }

    // Q-Dir's place is the frame handle plus its pane's folder: unlike Everything, one pane is
    // one folder, so the frame is stable and the folder (read from the pane's address bar,
    // memoized by list) is the folder-change witness
    // (`src/shell/explorer_hook/q_dir.rs::pane_folder`).
    if window.is(Listing::QDir) {
        let list = the_q_dir_list_of(HWND(window.drawn_in as *mut core::ffi::c_void));
        return Some(ActiveShellViewContext {
            // Frame rather than a view: Q-Dir registers no Shell view; the frame is one stable
            // handle for all four panes.
            shell_view_hwnd: window.frame,
            location_url: None,
            folder_path: list
                .and_then(|list| pane_folder(resolver, list))
                .map(|folder| folder.to_string_lossy().to_string()),
        });
    }

    // A GPU-drawn file manager's place is its frame handle plus the folder its window shows, as a
    // pane's is: no Shell view is registered for its frame, and a changed folder is a changed
    // place. The folder is the active pane's where stated, else the first path line or crumb row
    // (`src/shell/explorer_hook/other_manager.rs::folder_of_window`).
    if window.is(Listing::OtherManager) {
        return Some(ActiveShellViewContext {
            shell_view_hwnd: window.frame,
            location_url: None,
            folder_path: folder_of_window(resolver, window.frame)
                .map(|folder| folder.to_string_lossy().to_string()),
        });
    }

    // The desktop is one place for every icon: its Shell view is found by desktop identity
    // rather than in the Shell window collection
    // (`src/shell/explorer_hook/desktop.rs::views_for_desktop`), and `window.frame` (root frame
    // handle) is the place identity. `folder_path` stays `None`: the desktop has no navigation
    // the folder-change gate must observe.
    if window.is(Listing::Desktop) {
        return Some(ActiveShellViewContext {
            shell_view_hwnd: window.frame,
            location_url: None,
            folder_path: None,
        });
    }

    let remembered = resolver.remembered_view(window.frame);
    let registrations = shell_window_count(resolver);

    // Timed from here through `describe`: covers `frame_views` (walk or cached lookup) and the
    // view description, not `shell_window_count` above or the remember bookkeeping below.
    let started = Instant::now();
    let views = frame_views(resolver, window.frame, registrations);
    let anchor = window.view_holding(views);
    let context = anchor
        .or_else(|| remembered.filter(|index| *index < views.len()))
        .and_then(|index| views.get(index))
        .map(|view| view.describe(want_folder));
    note_probe_ms(&PROBE_VIEW_SLOWEST_MS, started.elapsed());

    if let Some(anchor) = anchor {
        note_probe(&PROBE_VIEW_ANCHORED);
        // Remembered for probes in none of the frame's views: the tab the hand was last working
        // in.
        resolver.remember_view(window.frame, anchor);
    }

    context
}

/// Whether `child` is `ancestor` or a descendant of it, walking `GetParent` for at most 32 loop
/// iterations; false if either handle is invalid or the walk ends.
pub(super) fn hwnd_is_same_or_ancestor(child: HWND, ancestor: HWND) -> bool {
    if child.is_invalid() || ancestor.is_invalid() {
        return false;
    }

    let mut current = child;
    for _ in 0..32 {
        if current == ancestor {
            return true;
        }

        match unsafe { windows::Win32::UI::WindowsAndMessaging::GetParent(current) } {
            Ok(parent) if !parent.is_invalid() && parent != current => {
                current = parent;
            }
            _ => break,
        }
    }

    false
}

/// Whether the view under the pointer is a `search-ms:` results view, read fresh from the pointer
/// rather than from `session.hover_resolver_hints`.
///
/// WHY a second path: hints are refreshed only at the folder-probe cadence (see
/// `get_current_hover_resolver_hints`, called from `src/shell/explorer_hook/main_loop.rs`), so a
/// search opened a moment ago is seen here on the hover tick before the next hint probe. Both
/// read the same view (the one the pointer is in, via `anchored_view_context`); only the read
/// time differs.
pub(super) fn is_current_search_view_legacy(
    resolver: &mut ItemResolver,
    pointer: &PointerTick,
) -> bool {
    // `want_folder = false` skips the folder walk only for Shell views (this check uses only
    // `location_url`); the Dialog/QDir/OtherManager branches still compute `folder_path`.
    let Some(window) = item_window_of(pointer.window) else {
        return false;
    };

    anchored_view_context(resolver, window, false)
        .and_then(|context| context.location_url)
        .is_some_and(|url| is_search_ms_url(&url))
}

/// Build `HoverResolverHints` from one view description.
///
/// `is_search_view` comes from `location_url` (`is_probable_search_view_context`); `search_root` is
/// resolved only for a search view (`resolve_search_root_from_context`). `current_folder` is
/// `folder_path`, falling back to `search_root` (a results view has no folder of its own).
/// `shell_view_hwnd` is `Some` only when nonzero (a dialog answers 0).
///
/// GOTCHA: for a Shell folder view described with `want_folder = false`, `folder_path` (hence
/// `current_folder`) is `None`; the place is compared by `location_url` + `shell_view_hwnd` then
/// (see `place_of_window`). The `Listing::Dialog`, `Listing::QDir` and `Listing::OtherManager`
/// branches always carry a folder.
pub(super) fn view_resolver_hints(context: &ActiveShellViewContext) -> HoverResolverHints {
    let is_search_view = is_probable_search_view_context(context);
    let search_root = if is_search_view {
        resolve_search_root_from_context(context)
    } else {
        None
    };

    HoverResolverHints {
        // A search results view has no folder of its own; its root stands in for the folder fact.
        current_folder: context.folder_path.clone().or_else(|| search_root.clone()),
        location_url: context.location_url.clone(),
        is_search_view,
        search_root,
        shell_view_hwnd: (context.shell_view_hwnd != 0).then_some(context.shell_view_hwnd),
    }
}

/// Place hints for the view under the pointer, for location-change probes.
///
/// Returns default hints when `item_window_of(pointer.window)` or `anchored_view_context` yields
/// nothing: file resolution does not depend on hints, and a shell that describes nothing must not
/// send the hook hunting another witness. The cheap look reads the URL only
/// (`want_folder = false`); if that URL is `search-ms:`, `anchored_view_context` is asked again
/// with `want_folder = true` and the context built into hints, else the cheap context is used.
///
/// WHY the cheap look: reading a Shell view's folder is a walk through the view's objects plus
/// canonicalize/stat, paid at this probe's cadence; for a folder view the URL names the same place
/// (see `place_of_window`) and the view handle distinguishes tabs, so the folder is fetched only
/// for a search view (where it resolves the root behind the results). `Listing::Dialog`,
/// `Listing::QDir` and `Listing::OtherManager` contexts always compute their folder in
/// `anchored_view_context` regardless of `want_folder`.
pub(super) fn get_current_hover_resolver_hints(
    resolver: &mut ItemResolver,
    pointer: &PointerTick,
) -> HoverResolverHints {
    let Some(window) = item_window_of(pointer.window) else {
        return HoverResolverHints::default();
    };

    let Some(context) = anchored_view_context(resolver, window, false) else {
        return HoverResolverHints::default();
    };

    // Only a search view needs its folder: its root behind the results is resolved from the URL
    // when the URL names one, and from the folder when it does not. The cheap look has already
    // said this is a search view.
    let context = if is_probable_search_view_context(&context) {
        anchored_view_context(resolver, window, true).unwrap_or(context)
    } else {
        context
    };

    view_resolver_hints(&context)
}

/// Place of the view drawing `window`, in comparison form (`HoverLocation`): the view's URL and
/// view/frame handle, plus folder/search root where the branch provides one (see
/// `view_resolver_hints`).
///
/// The view handle is half the place because two tabs of one window are two places: two tabs can
/// show one folder, and switching between them is a move the folder alone cannot see (see
/// `hover_location_changed`).
///
/// WHY no Shell folder walk: the open folder is a shell-object walk to a filesystem path plus
/// exists/canonicalize stats, while the URL comes from the browser object the view was found
/// through without a walk and names the same place for a folder view (a search URL carries its
/// own query, from which the root is resolved). Read once per item the keyboard focus lands on,
/// and a held key can land on one every few dozen milliseconds (see
/// `src/shell/explorer_hook/focus_items.rs::focused_item_location`).
pub(super) fn place_of_window(
    resolver: &mut ItemResolver,
    window: ItemWindow,
) -> Option<HoverLocation> {
    let context = anchored_view_context(resolver, window, false)?;

    Some(HoverLocation::of(&view_resolver_hints(&context)))
}

/// Place of the view under the pointer for a click (`PendingClick::place` in
/// `src/shell/explorer_hook/pin_watch.rs`), or `None` when the pointer is in no listing or the
/// view answered no place fact (`was_answered`).
///
/// CONTRACT: an unanswered place is `None`, not an empty `HoverLocation`: the click then falls
/// back to its own look at the point and never compares against a place nobody answered (see
/// `hover_location_changed`).
pub(super) fn click_place(
    resolver: &mut ItemResolver,
    pointer: &PointerTick,
) -> Option<HoverLocation> {
    let place = place_of_window(resolver, item_window_of(pointer.window)?)?;

    place.was_answered().then_some(place)
}

/// Whether `point` lies in `(left, top, right, bottom)` with exclusive right/bottom edges, the
/// same convention as `src/ui/preview_window/pointer.rs::box_holds` / `pointer_item_holds` and
/// `src/shell/explorer_hook/list_view.rs::holds_point`. Used for hook-held boxes such as the
/// answered-item box in `ItemResolver::item_under` and the preview rect.
pub(super) fn point_in_box(point: POINT, bounds: (i32, i32, i32, i32)) -> bool {
    let (left, top, right, bottom) = bounds;
    point.x >= left && point.x < right && point.y >= top && point.y < bottom
}

/// Canonicalize `path` if `path.exists()` and `std::fs::canonicalize` succeeds (yielding the
/// verbatim `\\?\...` form); otherwise `Some(path)` unchanged; `None` if `path.exists()` is false.
/// GOTCHA: filesystem stat(s) per call.
pub(super) fn normalize_existing_path(path: PathBuf) -> Option<PathBuf> {
    if !path.exists() {
        return None;
    }

    std::fs::canonicalize(&path).ok().or(Some(path))
}

/// Validate a candidate file path and return its working form: canonicalized where
/// `std::fs::canonicalize` succeeds, else the path as given; `None` if any check fails.
///
/// ORDER: one `Facts::read` answers all checks — the file exists, `is_file`, not a cloud
/// placeholder (`needs_download`), and its kind by content (`is_media_file_with_facts`); see
/// `src/formats/head.rs::Facts`.
pub(super) fn normalize_media_path(path: PathBuf) -> Option<PathBuf> {
    // One reading of the file's own entry answers every question this asks about it: that it is
    // there, that it is a file, what version it is at (the `Key`), and whether its content is on
    // this machine. What follows is the form the rest of the app works in, and the file is not
    // asked about again for any of it (see `src/formats/head.rs::Facts`).
    let facts = crate::formats::head::Facts::read(&path)?;

    if !facts.is_file() || facts.needs_download() || !is_media_file_with_facts(&path, &facts) {
        return None;
    }

    std::fs::canonicalize(&path).ok().or(Some(path))
}

/// Path a Shell item stands for: `SIGDN_DESKTOPABSOLUTEPARSING` display name (freed with
/// `CoTaskMemFree`), then `normalize_existing_path` (canonical if it exists, `None` if not).
pub(super) fn shell_item_to_path(shell_item: &IShellItem) -> Option<PathBuf> {
    unsafe {
        let display_name = shell_item
            .GetDisplayName(SIGDN_DESKTOPABSOLUTEPARSING)
            .ok()?;
        let path_string = display_name.to_string().ok();
        CoTaskMemFree(Some(display_name.0 as *const core::ffi::c_void));
        let path_string = path_string?;

        normalize_existing_path(PathBuf::from(path_string))
    }
}

/// Folder a Shell view has open: `IShellView` -> `IFolderView` -> `IPersistFolder2::GetCurFolder`
/// PIDL -> `SHCreateItemFromIDList` -> `shell_item_to_path`, kept only if `is_dir`; lossy string.
///
/// WHY callers avoid it: crosses into the shell's objects for the view, then stats/canonicalizes
/// the path (see `get_current_hover_resolver_hints`, `place_of_window`).
pub(super) fn get_shell_view_folder_path(shell_view: &IShellView) -> Option<String> {
    let folder_view = shell_view.cast::<IFolderView>().ok()?;

    unsafe {
        let persist_folder = folder_view.GetFolder::<IPersistFolder2>().ok()?;
        let pidl = persist_folder.GetCurFolder().ok()?;
        let shell_item = SHCreateItemFromIDList::<IShellItem>(pidl).ok();
        CoTaskMemFree(Some(pidl as *const core::ffi::c_void));
        shell_item
            .and_then(|shell_item| shell_item_to_path(&shell_item))
            .filter(|path| path.is_dir())
            .map(|path| path.to_string_lossy().into_owned())
    }
}
