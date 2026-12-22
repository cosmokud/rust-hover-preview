//! Arke's own interface: the folder a window is showing, asked of Arke rather than guessed out of
//! its window.
//!
//! Arke (github.com/Koimsurai/Arke) draws its listing with GPUI and registers the window class
//! `ArkeWindow`. Its rows are readable through UI Automation (a row carries its name and the
//! columns it shows as one string), but the folder is not a fact its path bar states plainly: the
//! path bar is a row of links whose labels are folder names, and the window title is the folder's
//! display name. The generic reader in `other_manager` can join those links into a folder where
//! the labels are the real path components; where it cannot, Arke's own integration API answers.
//!
//! The API is documented in Arke's `docs/integration.md`: one JSON request, answered by the running
//! Arke, that lists every window with its tabs and panes and the location each pane is showing. This
//! module asks it through `arke.exe --api -` — the documented command line, which reaches the running
//! Arke through its single-instance pipe — and reads the active pane's folder out of the answer.
//!
//! **Nothing here is a hover's cost.** A query runs on a thread of its own, with a timeout, and the
//! hook loop only ever reads what an earlier answer left in the cache: a window's first hover asks and
//! answers nothing that tick, the next tick reads the folder, and a folder change is picked up the
//! same way. A program that stops answering costs one abandoned thread and a pause of
//! `THE_RESPITE_AFTER_A_SILENCE`, never a stalled loop. An older Arke, one that is not running, or an
//! elevated one this process cannot query leaves the hover unanswered exactly as it was before this
//! module existed.
//!
//! **The API is version 1 and additive**: unknown fields are ignored and a missing field is no answer
//! rather than an error.

use super::*;
use std::collections::HashMap;
use std::io::Write;
use std::os::windows::process::CommandExt;
use std::process::{Command, Stdio};
use std::sync::mpsc;
use std::time::{Duration, Instant};

/// How long one query is given before its answer is treated as absent.
///
/// The call starts `arke.exe`, which hands the request to the running Arke through its
/// single-instance pipe and prints the reply. The hook loop does not wait for it: this is the
/// timeout on the thread that asked, so a program that stops answering leaves a thread and a
/// silence behind rather than a stuck tick.
const THE_API_ANSWERS_IN: Duration = Duration::from_millis(1500);

/// How long an answer stands for the window it was read from. A folder change inside a second is
/// read on the next query, which is the same order of delay the rest of this hook keeps for a place.
const THE_ANSWER_IS_KEPT_FOR: Duration = Duration::from_millis(1500);

/// How long a window that did not answer is left alone. Without it a program that stopped answering
/// would be started again on every tick, which is the one way this module could cost more than the
/// hover it serves.
const THE_RESPITE_AFTER_A_SILENCE: Duration = Duration::from_secs(5);

/// `CREATE_NO_WINDOW`: the query is a console program started from a windowed one, and a console
/// flashing on a hover is the app doing something the user did not ask for.
const NO_CONSOLE_WINDOW: u32 = 0x0800_0000;

/// The request this module makes for a folder: every window, its tabs and panes, and where each pane
/// is. The selection is left out — it can run to megabytes — except where a pane is a search, where it
/// is the one field that names the item under the pointer (see `the_item_arke_has_under_the_pointer`).
const THE_STATE_REQUEST: &str = "{\"v\":1,\"cmd\":\"state\",\"selection\":false}";
const THE_STATE_WITH_SELECTION: &str = "{\"v\":1,\"cmd\":\"state\"}";

/// What the last answer said about one window: the kind of place its active pane shows, and the
/// folder when that kind is a folder.
#[derive(Clone)]
struct ThePlace {
    kind: Option<String>,
    folder: Option<PathBuf>,
}

/// The answers kept for the windows that have been read, what is being asked now, and the programs
/// that have not answered.
///
/// One lock for all of it rather than three: they are written by the same queries and read by the
/// same tick, and the maps are small enough that one lock is the cheaper arrangement.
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

/// The folder an Arke window is showing, or nothing where the window is not Arke's, the API has not
/// answered yet, or the pane is showing something that is not a folder (Home, the Recycle Bin, a
/// search, a remote location).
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

/// The item under the pointer in a **search** pane, which is the one place Arke answers with the file
/// itself: its `selection` is the result under the cursor, as a full path. A folder pane answers its
/// selected items instead, which is not what a hover is about, so this is asked only where the place
/// read above said the pane is a search.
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

/// Ask for every window's place on a thread of its own, unless a query is already out or the program
/// is in its respite.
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

/// Ask for the active pane's selection of one window on a thread of its own, for the search pane's
/// item under the pointer.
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

/// One query, given `THE_API_ANSWERS_IN` on a thread of its own so a program that stopped answering
/// holds up nothing here. A reply that does not come back in time is `None`.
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

/// `arke.exe --api -`: the request on standard input, one line of JSON on standard output. The
/// program is started with no console of its own, and its stderr is dropped: what a version that
/// does not read the request says is not an answer to anything here.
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

/// Every window the `state` reply names, with the place its active tab's active pane shows.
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

/// The place one window of a `state` reply is showing: its active tab's active pane's location.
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

/// The place the answer names for the window with handle `key`, or for the window used last when the
/// handle is not in it: `windows` are in Z-order, so the first active one is the one the user is in.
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

/// The first entry of `entries` that is marked active, or the first entry when none is.
fn the_active(entries: &[serde_json::Value]) -> Option<&serde_json::Value> {
    entries
        .iter()
        .find(|entry| is_true(entry, "active"))
        .or_else(|| entries.first())
}

fn is_true(value: &serde_json::Value, field: &str) -> bool {
    value.get(field).and_then(serde_json::Value::as_bool) == Some(true)
}

/// The window handle a `state` reply names, read out of its hex string (`"0x1A2B3C"`).
fn handle_of(window: &serde_json::Value) -> Option<isize> {
    let text = window.get("hwnd").and_then(serde_json::Value::as_str)?;
    let trimmed = text.trim();
    let digits = trimmed
        .strip_prefix("0x")
        .or_else(|| trimmed.strip_prefix("0X"))
        .unwrap_or(trimmed);
    isize::from_str_radix(digits, 16).ok()
}

/// The item a search pane says is under the pointer: its `selection`, as a full path.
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
