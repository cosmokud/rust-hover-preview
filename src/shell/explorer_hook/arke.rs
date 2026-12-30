//! Arke integration interface: the active pane's folder (and search-pane selection) queried from the
//! running Arke via `arke.exe --api -` instead of guessed from its window chrome.
//!
//! Arke (`github.com/Koimsurai/Arke`) draws its listing with GPUI in window class `ArkeWindow`.
//! `src/shell/explorer_hook/other_manager.rs` reads its rows through UI Automation, but the folder
//! is not stated plainly there: the path bar is a row of link labels (folder names) and the title
//! is a display name. Arke's integration API (`docs/integration.md` in Arke) answers one JSON
//! request on stdin with a stdout reply through the running instance's single-instance pipe; the
//! reply lists every window's tabs and panes and each pane's location.
//!
//! Callers (`src/shell/explorer_hook/other_manager.rs`): for Arke, `folder_of_window` asks
//! `the_folder_arke_shows` before its crumb fallback; `folder_for_item` tries path lines/crumbs
//! then falls back to `the_folder_arke_shows`; `item_path` asks
//! `the_item_arke_has_under_the_pointer` for a search pane.
//!
//! GOTCHA: the hook thread only reads cached state (`THE_KEPT`) and spawns background queries;
//! each query runs on background threads with `THE_API_ANSWERS_IN` timeout. A window's
//! first hover returns no folder and kicks a query; a later call returns the cached folder, and a
//! changed folder is refreshed stale-while-revalidate after `THE_ANSWER_IS_KEPT_FOR`. A dead or
//! unsupported Arke costs one abandoned query thread/child per timeout and blocks further queries
//! for that exe for `THE_RESPITE_AFTER_A_SILENCE`; it never stalls the hook loop.
//!
//! CONTRACT: API v1 is additive: unknown fields are ignored, missing fields answer `None`, and any
//! failure (spawn error, non-zero exit, empty reply, timeout, non-JSON) yields `None`.

use super::*;
use std::collections::HashMap;
use std::io::Write;
use std::os::windows::process::CommandExt;
use std::process::{Command, Stdio};
use std::sync::mpsc;
use std::time::{Duration, Instant};

/// Timeout for `ask`'s `recv_timeout`: a reply not received within 1500 ms is treated as absent.
///
/// GOTCHA: `ask` runs `run_the_query` on a second thread and does not kill or join the child on
/// timeout; that query thread and its `arke.exe` child may outlive the timeout.
const THE_API_ANSWERS_IN: Duration = Duration::from_millis(1500);

/// FRESH TTL for cached `places` and `selections` answers: an entry younger than 1500 ms is returned
/// without kicking a query. Older entries are returned once while a refresh query is kicked
/// (stale-while-revalidate); the refreshed value appears on a later call after the query completes.
const THE_ANSWER_IS_KEPT_FOR: Duration = Duration::from_millis(1500);

/// Respite after a failed/timed-out query, keyed by lowercased exe path (`exe_key`): no new query
/// for that exe until 5000 ms pass. WHY: without it a silent Arke would be spawned again on every
/// hook tick.
const THE_RESPITE_AFTER_A_SILENCE: Duration = Duration::from_secs(5);

/// `CREATE_NO_WINDOW` (`0x0800_0000`): the query is a console program started from a windowed app,
/// and a flashing console on a hover is unwanted UI.
const NO_CONSOLE_WINDOW: u32 = 0x0800_0000;

/// `state` request for folder places: all windows/tabs/panes with `selection` explicitly disabled
/// because selection arrays can run to megabytes.
const THE_STATE_REQUEST: &str = "{\"v\":1,\"cmd\":\"state\",\"selection\":false}";

/// `state` request with the `selection` key omitted (unlike `THE_STATE_REQUEST`'s explicit `false`);
/// used only for an Arke search pane, where `selection` is the one field naming the hovered item
/// (see `the_item_arke_has_under_the_pointer`).
const THE_STATE_WITH_SELECTION: &str = "{\"v\":1,\"cmd\":\"state\"}";

/// Last-answered place of one Arke window: `kind` is `location.kind` verbatim (e.g. `folder`,
/// `search`); `folder` is `location.path` only when `Path::is_dir()` is true, regardless of `kind`.
#[derive(Clone)]
struct ThePlace {
    kind: Option<String>,
    folder: Option<PathBuf>,
}

/// Shared cache/control state under one `Mutex`:
/// - `places`: frame HWND -> `(read_at, ThePlace)`; replaced wholesale on each successful places
///   reply (entries for closed windows disappear then).
/// - `selections`: frame HWND -> `(read_at, Option<PathBuf>)`; cleared when len >= 64.
/// - `silent`: lowercased exe path -> last failure instant; cleared when len >= 32.
/// - `places_in_flight` / `selections_in_flight`: global single-flight flags (at most one background
///   query of each kind at a time across all windows/exes).
///
/// WHY one lock for all fields: the same queries write them and the same tick reads them; the maps
/// are small, so one `Mutex` avoids lock-order concerns.
struct TheKept {
    places: HashMap<isize, (Instant, ThePlace)>,
    places_in_flight: bool,
    selections: HashMap<isize, (Instant, Option<PathBuf>)>,
    selections_in_flight: bool,
    silent: HashMap<String, Instant>,
}

static THE_KEPT: Lazy<Mutex<TheKept>> = Lazy::new(|| {
    Mutex::new(TheKept {
        places: HashMap::new(),
        places_in_flight: false,
        selections: HashMap::new(),
        selections_in_flight: false,
        silent: HashMap::new(),
    })
});

/// Folder shown by Arke frame `frame`, or `None` when `frame` is not an Arke frame, no answer is
/// cached yet, or the active tab/pane's `location.path` is absent or not an existing directory
/// (e.g. Home, Recycle Bin, a search, a remote location).
///
/// CONTRACT: cached answers younger than `THE_ANSWER_IS_KEPT_FOR` return without a query; older
/// cached answers are returned as-is while one places query is kicked (if none in flight and the exe
/// is not in respite); with no cached answer, returns `None` and kicks the query.
pub(super) fn the_folder_arke_shows(frame: HWND) -> Option<PathBuf> {
    if !crate::shell::window_classes::arke_class_matches(frame) {
        return None;
    }
    let key = frame.0 as isize;

    let mut fresh = None;
    let mut stale = None;
    let mut ask = false;
    if let Ok(cache) = THE_KEPT.lock() {
        if let Some((read_at, place)) = cache.places.get(&key) {
            if read_at.elapsed() < THE_ANSWER_IS_KEPT_FOR {
                fresh = Some(place.folder.clone());
            } else {
                stale = Some(place.folder.clone());
            }
        }
        ask = !cache.places_in_flight;
    }
    if let Some(folder) = fresh {
        return folder;
    }
    if ask {
        kick_the_places_query(frame);
    }
    stale.flatten()
}

/// Absolute path of the item in a search pane's `selection`, which is the one place Arke answers
/// with the hovered file itself (first `selection` entry, as a full path). `None` for non-Arke
/// frames, non-search panes, no cached selection, or a relative/non-string selection entry.
///
/// ORDER: depends on `kick_the_places_query` having cached a place whose `kind == "search"`; until
/// then returns `None` and does not kick the selection query. A folder pane is never queried because
/// its `selection` holds selected items rather than the item under the pointer.
///
/// CONTRACT: same stale-while-revalidate TTL as places; `None` can be a cached negative answer (a
/// valid reply whose active pane had no selection) for `THE_ANSWER_IS_KEPT_FOR`.
pub(super) fn the_item_arke_has_under_the_pointer(frame: HWND) -> Option<PathBuf> {
    if !crate::shell::window_classes::arke_class_matches(frame) {
        return None;
    }
    let key = frame.0 as isize;

    let mut is_search = false;
    let mut fresh = None;
    let mut stale = None;
    let mut ask = false;
    if let Ok(cache) = THE_KEPT.lock() {
        is_search = cache
            .places
            .get(&key)
            .is_some_and(|(_, place)| place.kind.as_deref() == Some("search"));
        if let Some((read_at, answer)) = cache.selections.get(&key) {
            if read_at.elapsed() < THE_ANSWER_IS_KEPT_FOR {
                fresh = Some(answer.clone());
            } else {
                stale = Some(answer.clone());
            }
        }
        ask = !cache.selections_in_flight;
    }
    if !is_search {
        return None;
    }
    if let Some(answer) = fresh {
        return answer;
    }
    if ask {
        kick_the_selection_query(frame, key);
    }
    stale.flatten()
}

/// Kick one background `arke-api-places` query for the exe behind `frame`, unless
/// `places_in_flight` or that exe is in respite. Sets `places_in_flight` under `THE_KEPT` lock
/// before spawning and clears it on spawn failure. On a reply parsed by `the_places_in`, replaces
/// `cache.places` wholesale with fresh timestamps; on no/invalid reply calls `note_a_silence`.
fn kick_the_places_query(frame: HWND) {
    let Some(exe) = crate::shell::window_classes::the_image_path_of(frame) else {
        return;
    };
    let key = exe_key(&exe);
    if let Ok(mut cache) = THE_KEPT.lock() {
        if cache.places_in_flight || in_respite(&cache, &key) {
            return;
        }
        cache.places_in_flight = true;
    }

    let exe_for_thread = exe.clone();
    let spawned = std::thread::Builder::new()
        .name("arke-api-places".to_string())
        .spawn(move || {
            let answer = ask(&exe_for_thread, THE_STATE_REQUEST);
            let Ok(mut cache) = THE_KEPT.lock() else {
                return;
            };
            cache.places_in_flight = false;
            match answer.as_deref().and_then(the_places_in) {
                Some(places) => {
                    let now = Instant::now();
                    cache.places = places
                        .into_iter()
                        .map(|(hwnd, place)| (hwnd, (now, place)))
                        .collect();
                }
                None => {
                    note_a_silence(&mut cache, &key);
                }
            }
        });
    if spawned.is_err() {
        if let Ok(mut cache) = THE_KEPT.lock() {
            cache.places_in_flight = false;
        }
    }
}

/// Kick one background `arke-api-selection` query for `frame`'s active-pane selection, unless
/// `selections_in_flight` or its exe is in respite. Stores `(now, the_selection_of(json, frame_key))`
/// for any transport reply (`Some` JSON, negative result included) and clears the map when len >= 64;
/// on no reply calls `note_a_silence` and stores nothing. Spawn failure clears `selections_in_flight`.
fn kick_the_selection_query(frame: HWND, frame_key: isize) {
    let Some(exe) = crate::shell::window_classes::the_image_path_of(frame) else {
        return;
    };
    let key = exe_key(&exe);
    if let Ok(mut cache) = THE_KEPT.lock() {
        if cache.selections_in_flight || in_respite(&cache, &key) {
            return;
        }
        cache.selections_in_flight = true;
    }

    let exe_for_thread = exe.clone();
    let spawned = std::thread::Builder::new()
        .name("arke-api-selection".to_string())
        .spawn(move || {
            let answer = ask(&exe_for_thread, THE_STATE_WITH_SELECTION);
            let selection = answer
                .as_deref()
                .and_then(|json| the_selection_of(json, frame_key));
            let Ok(mut cache) = THE_KEPT.lock() else {
                return;
            };
            cache.selections_in_flight = false;
            if answer.is_none() {
                note_a_silence(&mut cache, &key);
                return;
            }
            if cache.selections.len() >= 64 {
                cache.selections.clear();
            }
            cache
                .selections
                .insert(frame_key, (Instant::now(), selection));
        });
    if spawned.is_err() {
        if let Ok(mut cache) = THE_KEPT.lock() {
            cache.selections_in_flight = false;
        }
    }
}

fn exe_key(exe: &Path) -> String {
    exe.to_string_lossy().to_ascii_lowercase()
}

fn in_respite(cache: &TheKept, exe: &str) -> bool {
    cache
        .silent
        .get(exe)
        .is_some_and(|at| at.elapsed() < THE_RESPITE_AFTER_A_SILENCE)
}

fn note_a_silence(cache: &mut TheKept, exe: &str) {
    if cache.silent.len() >= 32 {
        cache.silent.clear();
    }
    cache.silent.insert(exe.to_string(), Instant::now());
}

/// Run `run_the_query` on a spawned `arke-api-query` thread and wait up to `THE_API_ANSWERS_IN` for
/// its `Option<String>` reply; blocks only the caller (a `kick_*` worker thread, never the hook loop).
/// Returns `None` on spawn failure, timeout/disconnect, or a `None` query result.
///
/// GOTCHA: timeout drops only the receiver; the query thread and its child process keep running
/// (not killed or joined), so the respite is what prevents piling them up.
fn ask(exe: &Path, request: &str) -> Option<String> {
    let (sender, receiver) = mpsc::channel();
    let exe = exe.to_path_buf();
    let request = request.to_string();
    let started = std::thread::Builder::new()
        .name("arke-api-query".to_string())
        .spawn(move || {
            let _ = sender.send(run_the_query(&exe, &request));
        });
    if started.is_err() {
        return None;
    }
    receiver.recv_timeout(THE_API_ANSWERS_IN).ok().flatten()
}

/// Execute `arke.exe --api -`: write `request` + newline to stdin and read JSON text from stdout.
/// Started with `CREATE_NO_WINDOW` and `stderr` nulled (an unsupported older version's complaints
/// are discarded). Returns trimmed lossy-UTF-8 stdout only for a successful exit with non-empty
/// output, else `None`.
///
/// ORDER: the stdin handle is taken and dropped at the end of its block before `wait_with_output`,
/// so the child sees EOF on stdin and cannot deadlock waiting for more input.
fn run_the_query(exe: &Path, request: &str) -> Option<String> {
    let mut child = Command::new(exe)
        .arg("--api")
        .arg("-")
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .creation_flags(NO_CONSOLE_WINDOW)
        .spawn()
        .ok()?;
    {
        let mut stdin = child.stdin.take()?;
        stdin.write_all(request.as_bytes()).ok()?;
        stdin.write_all(b"\n").ok()?;
    }
    let answer = child.wait_with_output().ok()?;
    if !answer.status.success() {
        return None;
    }
    let text = String::from_utf8_lossy(&answer.stdout).trim().to_string();
    (!text.is_empty()).then_some(text)
}

/// Parse every `windows` entry of a `state` reply into `(hwnd, ThePlace)`. `None` only when the
/// JSON is invalid or lacks a `windows` array; entries missing a parseable `hwnd` or active
/// tab/pane/location are skipped, so a valid reply with zero usable entries yields `Some(vec![])`.
fn the_places_in(json: &str) -> Option<Vec<(isize, ThePlace)>> {
    let value: serde_json::Value = serde_json::from_str(json).ok()?;
    let windows = value.get("windows")?.as_array()?;
    let mut places = Vec::new();
    for window in windows {
        let Some(hwnd) = handle_of(window) else {
            continue;
        };
        let Some(place) = the_place_of_window(window) else {
            continue;
        };
        places.push((hwnd, place));
    }
    Some(places)
}

/// Active tab's active pane location of one `state` window entry. Active tab/pane falls back to the
/// first entry when none is marked `active` (`the_active`). `kind` is copied verbatim; `folder` is
/// `location.path` only when it is an existing directory (`Path::is_dir`).
fn the_place_of_window(window: &serde_json::Value) -> Option<ThePlace> {
    let tab = the_active(window.get("tabs")?.as_array()?)?;
    let pane = the_active(tab.get("panes")?.as_array()?)?;
    let location = pane.get("location")?;
    let kind = location
        .get("kind")
        .and_then(serde_json::Value::as_str)
        .map(str::to_string);
    let folder = location
        .get("path")
        .and_then(serde_json::Value::as_str)
        .map(PathBuf::from)
        .filter(|path| path.is_dir());
    Some(ThePlace { kind, folder })
}

/// Test-only: place for the window whose `hwnd` parses to `key`, else the first window marked
/// `active` (the last-used window in Arke's reply); `None` if neither yields a place.
#[cfg(test)]
fn the_place_in(json: &str, key: isize) -> Option<ThePlace> {
    let value: serde_json::Value = serde_json::from_str(json).ok()?;
    let windows = value.get("windows")?.as_array()?;
    let window = windows
        .iter()
        .find(|window| handle_of(window) == Some(key))
        .or_else(|| windows.iter().find(|window| is_true(window, "active")))?;
    the_place_of_window(window)
}

/// First entry marked `"active": true`, else the first entry; `None` only for an empty slice.
fn the_active(entries: &[serde_json::Value]) -> Option<&serde_json::Value> {
    entries
        .iter()
        .find(|entry| is_true(entry, "active"))
        .or_else(|| entries.first())
}

fn is_true(value: &serde_json::Value, field: &str) -> bool {
    value.get(field).and_then(serde_json::Value::as_bool) == Some(true)
}

/// Parse a window handle from the reply's hex string (e.g. `"0x1A2B3C"` or bare `"FF"`): trims,
/// strips optional `0x`/`0X`, parses base 16; `None` on missing/non-string/invalid.
fn handle_of(window: &serde_json::Value) -> Option<isize> {
    let text = window.get("hwnd").and_then(serde_json::Value::as_str)?;
    let trimmed = text.trim();
    let digits = trimmed
        .strip_prefix("0x")
        .or_else(|| trimmed.strip_prefix("0X"))
        .unwrap_or(trimmed);
    isize::from_str_radix(digits, 16).ok()
}

/// First entry of the active tab/active pane's `selection` array for the window matching `key`
/// (else the first window marked `active`), as an absolute `PathBuf`; `None` on invalid JSON,
/// missing window/tab/pane/selection, non-string entry, or relative path.
fn the_selection_of(json: &str, key: isize) -> Option<PathBuf> {
    let value: serde_json::Value = serde_json::from_str(json).ok()?;
    let windows = value.get("windows")?.as_array()?;
    let window = windows
        .iter()
        .find(|window| handle_of(window) == Some(key))
        .or_else(|| windows.iter().find(|window| is_true(window, "active")))?;
    let tab = the_active(window.get("tabs")?.as_array()?)?;
    let pane = the_active(tab.get("panes")?.as_array()?)?;
    let selected = pane.get("selection")?.as_array()?.first()?;
    let path = PathBuf::from(selected.as_str()?);
    path.is_absolute().then_some(path)
}

#[cfg(test)]
mod tests {
    use super::*;

    const ONE_WINDOW: &str = r#"{"v":1,"windows":[{"hwnd":"0x1A2B3C","active":true,"tabs":[
        {"active":false,"panes":[{"active":true,"location":{"kind":"folder","path":"E:\\Backup"}}]},
        {"active":true,"panes":[
            {"active":false,"location":{"kind":"folder","path":"E:\\Other"}},
            {"active":true,"location":{"kind":"folder","path":"E:\\Work"}}]}]}]}"#;

    #[test]
    fn a_folder_is_read_from_the_active_pane_of_the_active_tab() {
        let here = std::env::temp_dir();
        let json_path = |path: &Path| path.to_string_lossy().replace('\\', "\\\\");
        let json = format!(
            r#"{{"v":1,"windows":[{{"hwnd":"0x1A2B3C","active":true,"tabs":[
                {{"active":false,"panes":[{{"active":true,"location":{{"kind":"folder","path":"{}"}}}}]}},
                {{"active":true,"panes":[
                    {{"active":false,"location":{{"kind":"folder","path":"{}"}}}},
                    {{"active":true,"location":{{"kind":"folder","path":"{}"}}}}]}}]}}]}}"#,
            json_path(&here),
            json_path(&here.join("other")),
            json_path(&here)
        );
        let place = the_place_in(&json, 0x1A2B3C).expect("a place");
        assert_eq!(place.kind.as_deref(), Some("folder"));
        assert_eq!(place.folder.as_deref(), Some(here.as_path()));
    }

    #[test]
    fn a_handle_names_its_own_window_rather_than_the_one_used_last() {
        let json = r#"{"v":1,"windows":[
            {"hwnd":"0xAA","active":true,"tabs":[{"active":true,"panes":[{"active":true,"location":{"kind":"home"}}]}]},
            {"hwnd":"0xBB","active":false,"tabs":[{"active":true,"panes":[{"active":true,"location":{"kind":"search","query":"x"}}]}]}]}"#;
        let first = the_place_in(json, 0xAA).expect("the first window");
        assert_eq!(first.kind.as_deref(), Some("home"));
        let second = the_place_in(json, 0xBB).expect("the second window");
        assert_eq!(second.kind.as_deref(), Some("search"));
        assert!(second.folder.is_none());
    }

    #[test]
    fn a_window_that_is_not_named_falls_back_to_the_one_used_last() {
        let place = the_place_in(ONE_WINDOW, 0x999999).expect("the active window");
        assert_eq!(place.kind.as_deref(), Some("folder"));
    }

    #[test]
    fn a_handle_is_read_out_of_its_hex_string() {
        let window: serde_json::Value =
            serde_json::from_str(r#"{"hwnd":"0x1A2B3C"}"#).expect("json");
        assert_eq!(handle_of(&window), Some(0x1A2B3C));
        let bare: serde_json::Value = serde_json::from_str(r#"{"hwnd":"FF"}"#).expect("json");
        assert_eq!(handle_of(&bare), Some(0xFF));
        let none: serde_json::Value = serde_json::from_str(r#"{}"#).expect("json");
        assert_eq!(handle_of(&none), None);
    }

    #[test]
    fn a_search_names_the_item_under_the_pointer() {
        let here = std::env::temp_dir().join("rhp-arke-selection.txt");
        let json = format!(
            r#"{{"v":1,"windows":[{{"hwnd":"0x10","active":true,"tabs":[{{"active":true,"panes":[
                {{"active":true,"location":{{"kind":"search","query":"x"}},"selection":["{}"]}}]}}]}}]}}"#,
            here.display().to_string().replace('\\', "\\\\")
        );
        assert_eq!(the_selection_of(&json, 0x10), Some(here.clone()));
    }

    #[test]
    fn a_reply_that_is_not_json_answers_nothing() {
        assert!(the_place_in("not json", 1).is_none());
        assert!(the_selection_of("not json", 1).is_none());
        assert!(the_place_in(r#"{"v":1}"#, 1).is_none());
        assert!(the_places_in("not json").is_none());
    }

    #[test]
    fn every_window_of_a_reply_is_read() {
        let places = the_places_in(ONE_WINDOW).expect("the reply's windows");
        assert_eq!(places.len(), 1);
        assert_eq!(places[0].0, 0x1A2B3C);
        assert_eq!(places[0].1.kind.as_deref(), Some("folder"));
    }

    #[test]
    fn the_request_is_the_documented_one() {
        assert_eq!(
            THE_STATE_REQUEST,
            "{\"v\":1,\"cmd\":\"state\",\"selection\":false}"
        );
    }
}
