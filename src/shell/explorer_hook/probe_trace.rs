//! Probe cost tracing and probe gates for the Explorer hook.
//!
//! `RHP_HOOK_TRACE` enables the cross-shell counters (`note_probe`/`note_probe_ms`) and the
//! once-a-second flush to `%TEMP%\rhp-hook-trace.log` (`hook_trace_path`/`flush_probe_counts`).
//! `RHP_PIN_TRACE` enables the pin road's lines (`note_a_pin_trace_line` -> `%TEMP%\rhp-pin-trace.log`);
//! the click trace (`note_pin_click!` -> `%TEMP%\rhp-pin-click-trace.log`) opens on
//! `RHP_HOOK_TRACE || RHP_PIN_TRACE`. Counters increment regardless of the variables.
//! Also holds the hook's probe gates (`should_probe_*`, `pointer_moved_off_the_hovered_item`,
//! `read_failure_is_the_same_item`), display-signature change detection, and `is_media_file` — the
//! gate admitting a file as previewable (probing a file no engine starts for buys nothing).

use super::*;

/// Whether `RHP_HOOK_TRACE` is set, read once (`Lazy`). Only decides whether `hook_trace_path()`
/// returns `%TEMP%\rhp-hook-trace.log`; the counters themselves always increment. WHY: a run
/// without the variable writes nothing; a measured run reads how often the kept view set answers
/// instead of a walk (`flush_probe_counts` line).
pub(super) static HOOK_TRACE: Lazy<bool> =
    Lazy::new(|| std::env::var_os("RHP_HOOK_TRACE").is_some());

/// Shell window collection walks (`shell_views::folder_views_for_window`,
/// `desktop::views_for_desktop`).
///
/// Read against `PROBE_VIEW_SETS_KEPT`: one walk crosses into the shell per Shell window the
/// desktop holds and one registration per tab, so a set re-read every probe costs in proportion
/// to open tabs; a kept set pays that once per window (see `frame_views`).
pub(super) static PROBE_VIEW_WALKS: AtomicU64 = AtomicU64::new(0);
/// Shell windows inspected inside a collection walk (`PROBE_VIEW_WALKS`); the desktop's single
/// `FindWindowSW` counts one.
pub(super) static PROBE_VIEW_WINDOWS: AtomicU64 = AtomicU64::new(0);
/// Probes answered from the kept view set without a new walk (`frame_views` kept branch).
pub(super) static PROBE_VIEW_SETS_KEPT: AtomicU64 = AtomicU64::new(0);
/// Probes where exactly one view of the kept set contains the item's (or place's) drawn-in window
/// (`ItemWindow::view_holding` in `shell_views::item_file_path` and
/// `locations::anchored_view_context`) and only that view was asked — how often tabs are told
/// apart by window rather than by asking every view.
pub(super) static PROBE_VIEW_ANCHORED: AtomicU64 = AtomicU64::new(0);
/// UI Automation item walks through a view's provider (`ui_elements::uia_item_from_point`,
/// `uia_item_from_focus`); list-view reads (Everything, Q-Dir, desktop) return before this.
pub(super) static PROBE_ITEM_WALKS: AtomicU64 = AtomicU64::new(0);
/// Pointer resolutions (`shell_views::resolve_file_under_cursor`).
pub(super) static PROBE_POINTER_RESOLUTIONS: AtomicU64 = AtomicU64::new(0);
/// Looks answered from `ItemResolver::item` (the item memo, `AnsweredItem`) without asking the
/// shell again; skipped for Everything, Q-Dir and OtherManager windows whose rows can change under
/// a parked pointer (`shell_views::get_file_under_cursor`).
pub(super) static PROBE_ITEM_MEMO_HITS: AtomicU64 = AtomicU64::new(0);

/// Slowest view read since the last flush line, in milliseconds (`note_probe_ms` max; reset by the
/// `flush_probe_counts` swap). Timed around `folder_views_for_window` in `frame_views`, and around
/// `frame_views` + `describe` in `locations::anchored_view_context`.
pub(super) static PROBE_VIEW_SLOWEST_MS: AtomicU64 = AtomicU64::new(0);

/// Slowest UI Automation item walk since the last flush line, in milliseconds. Timed apart from
/// `PROBE_VIEW_SLOWEST_MS`: one walks the shell collection (COM), the other a view's accessibility
/// provider (UIA), so cheapness of one says nothing about the other.
pub(super) static PROBE_ITEM_SLOWEST_MS: AtomicU64 = AtomicU64::new(0);

/// Increment one probe counter (Relaxed).
/// CONTRACT: counted whether or not `RHP_HOOK_TRACE` is set — one relaxed add beside
/// cross-process shell calls is free, and gating it would make counts depend on when the env var
/// was read.
pub(super) fn note_probe(counter: &AtomicU64) {
    counter.fetch_add(1, Ordering::Relaxed);
}

/// Record a duration against a slowest-so-far counter (`fetch_max`, Relaxed).
/// UNIT: whole milliseconds (`as_millis` truncated).
pub(super) fn note_probe_ms(counter: &AtomicU64, elapsed: Duration) {
    counter.fetch_max(elapsed.as_millis() as u64, Ordering::Relaxed);
}

/// Path of the probe-count log (`%TEMP%\rhp-hook-trace.log`) when `RHP_HOOK_TRACE` is set, else
/// `None`. Called once by `main_loop::run_explorer_hook` before its loop and held in a local, so
/// the temp path is not rebuilt per tick.
pub(super) fn hook_trace_path() -> Option<PathBuf> {
    HOOK_TRACE.then(|| std::env::temp_dir().join("rhp-hook-trace.log"))
}

/// Flush probe counters to `path` at most once per second (`now - *last >= 1000 ms`; `*last = now`
/// happens even when no line is written). Swaps every counter (and both slowest counters) to 0;
/// appends one line only when at least one of `walks`, `items`, `points` is non-zero — the other
/// counters are still reset. WHY once a second: this does file I/O, and a file per probe must
/// never be what makes a hover cost more.
pub(super) fn flush_probe_counts(now: Instant, last: &mut Instant, path: &Path) {
    if now.duration_since(*last) < Duration::from_millis(1000) {
        return;
    }
    *last = now;

    let walks = PROBE_VIEW_WALKS.swap(0, Ordering::Relaxed);
    let windows = PROBE_VIEW_WINDOWS.swap(0, Ordering::Relaxed);
    let kept = PROBE_VIEW_SETS_KEPT.swap(0, Ordering::Relaxed);
    let anchored = PROBE_VIEW_ANCHORED.swap(0, Ordering::Relaxed);
    let items = PROBE_ITEM_WALKS.swap(0, Ordering::Relaxed);
    let points = PROBE_POINTER_RESOLUTIONS.swap(0, Ordering::Relaxed);
    let memo = PROBE_ITEM_MEMO_HITS.swap(0, Ordering::Relaxed);
    let view_slowest = PROBE_VIEW_SLOWEST_MS.swap(0, Ordering::Relaxed);
    let item_slowest = PROBE_ITEM_SLOWEST_MS.swap(0, Ordering::Relaxed);

    if walks == 0 && items == 0 && points == 0 {
        return;
    }

    if let Ok(mut file) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(path)
    {
        use std::io::Write;
        let _ = writeln!(
            file,
            "points {points}  item walks {items} (slowest {item_slowest}ms)  view walks {walks} (windows {windows}, slowest {view_slowest}ms)  sets kept {kept}  anchored {anchored}  item memo {memo}"
        );
    }
}

/// Append one click-trace line to `%TEMP%\rhp-pin-click-trace.log`, gated on
/// `RHP_HOOK_TRACE || RHP_PIN_TRACE` (read directly with `std::env::var_os`, not via `HOOK_TRACE`,
/// so the macro works outside this module too); the line is formatted inside the guard.
///
/// WHY a second file: this is an ordered sequence (click -> retry -> answer) while
/// `rhp-hook-trace.log` is per-second counts. The counters cannot say whether a click was seen at
/// all or what the lookup made of it; a click lost to a race reads like one that never happened.
///
/// GOTCHA: the preview side also sends lines through `TrayMessage::PinClick`
/// (`src/app/seam.rs::note_a_pin_click`); this process writes those only under `RHP_PIN_TRACE`
/// (`note_a_pin_click_line`), while the macro here opens on either variable.
macro_rules! note_pin_click {
    ($($line:tt)*) => {
        // WHY env read here, not `HOOK_TRACE`: the macro is used outside this module too
        // (`main_loop.rs` dismissal/loop/hover lines, `pin_watch.rs`, `everything.rs`,
        // `file_dialog.rs`, `desktop.rs`); formatting stays inside the guard.
        // GOTCHA: `RHP_PIN_TRACE` alone also opens it, so a run traced for the pin road still
        // gets the hover lines around it.
        if std::env::var_os("RHP_HOOK_TRACE").is_some() || std::env::var_os("RHP_PIN_TRACE").is_some() {
            if let Ok(mut file) = std::fs::OpenOptions::new()
                .create(true)
                .append(true)
                .open(std::env::temp_dir().join("rhp-pin-click-trace.log"))
            {
                use std::io::Write;
                let _ = writeln!(file, $($line)*);
            }
        }
    };
}

// Re-exported so hook modules call `note_pin_click!` unqualified through the flat namespace
// (`src/shell/explorer_hook.rs` re-exports it crate-wide for the preview/pin writers too).
pub(crate) use note_pin_click;

/// Whether `RHP_PIN_TRACE` is set in this process (read on each call, no cache).
/// WHY per-process: env vars are per process; in two-process mode the preview side reads its own
/// copy (`src/ui/preview_window/pin_trace.rs::asked`) while the hook reads this one, both appending
/// to `%TEMP%\rhp-pin-trace.log` and neither asking the other whether tracing was wanted.
pub(super) fn pin_trace_asked() -> bool {
    std::env::var_os("RHP_PIN_TRACE").is_some()
}

/// Append `{secs}.{millis:03} {line}` to `%TEMP%\rhp-pin-trace.log`, flushed after each line so a
/// run that ends badly keeps what it wrote. Same file and format as the preview side's
/// `src/ui/preview_window/pin_trace.rs::write`, so a run reads one sequence.
pub(super) fn note_a_pin_trace_line(line: &str) {
    let stamp = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|elapsed| format!("{}.{:03}", elapsed.as_secs(), elapsed.subsec_millis()))
        .unwrap_or_else(|_| "-".to_string());
    if let Ok(mut file) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(std::env::temp_dir().join("rhp-pin-trace.log"))
    {
        use std::io::Write;
        let _ = writeln!(file, "{stamp} {line}");
        let _ = file.flush();
    }
}

/// Append one line sent by the preview side (`TrayMessage::PinClick(line)`, consumed in
/// `src/shell/explorer_hook/main_loop.rs::answer_what_the_preview_side_asked`), gated on
/// `pin_trace_asked()` (`RHP_PIN_TRACE` of this process).
/// GOTCHA: the sender gates on `RHP_HOOK_TRACE || RHP_PIN_TRACE` of its own process
/// (`src/app/seam.rs::note_a_pin_click`), so a message sent because the viewer saw only
/// `RHP_HOOK_TRACE` is dropped here unless this process also sees `RHP_PIN_TRACE`.
pub(super) fn note_a_pin_click_line(line: &str) {
    if pin_trace_asked() {
        note_a_pin_trace_line(line);
    }
}

/// Last path component of `path` as a lossy string, or `"-"` when it has none (e.g. a root).
/// WHY: trace lines only need the file name; the folder is common to both sides of the question.
pub(super) fn trace_name(path: &Path) -> String {
    path.file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .unwrap_or_else(|| "-".to_string())
}

/// Class name of `window` for trace lines: `"none"` for an invalid handle, `"unreadable"` when
/// `GetClassNameW` fails, else the lossy UTF-16 class name (buffer 96 `u16`).
pub(crate) fn window_class_of(window: HWND) -> String {
    if window.is_invalid() {
        return "none".to_string();
    }

    let mut buffer = [0u16; 96];
    let written = unsafe { GetClassNameW(window, &mut buffer) };
    if written <= 0 {
        return "unreadable".to_string();
    }

    String::from_utf16_lossy(&buffer[..written as usize])
}

/// Append one click-trace line from the facts the watch already read for this tick.
/// CONTRACT: `clicked` is the tick's `pick` flag — `1` only on the tick the press landed
/// (including the first pending line when a pick resolved nothing), `0` on hover looks and on
/// every pending retry tick (`PinUpdateWatch::follow`). `held_for` is `Some(age)` while a click is
/// pending (`0ms` on the first pending line), else `None`; `resolved` prints `-` when absent. A
/// press never read at all therefore produces no `clicked 1` line — only hover lines.
pub(super) fn trace_click(
    pointer: &PointerTick,
    showing: &Path,
    over_explorer: bool,
    clicked: bool,
    resolved: Option<&PathBuf>,
    offered: bool,
    held_for: Option<Duration>,
) {
    note_pin_click!(
        "click {}  fg {}  over {}  at {},{}  win {}  showing {}  resolved {}  offered {}  held {}",
        clicked as u8,
        is_foreground_explorer() as u8,
        over_explorer as u8,
        pointer.point.x,
        pointer.point.y,
        window_class_of(pointer.window),
        trace_name(showing),
        resolved.map_or_else(|| "-".to_string(), |path| trace_name(path)),
        offered as u8,
        held_for.map_or_else(|| "-".to_string(), |held| format!("{}ms", held.as_millis())),
    );
}

/// End the engines of a preview loop that stopped ticking (`main_loop::run_explorer_hook` calls
/// this once per stall when `preview_stall_ms() >= PREVIEW_STALL_MS`, until the loop ticks again).
///
/// CONTRACT: `engine_processes::terminate_all_owned()` ends `Kind::Engine` records only — never a
/// `Kind::Player` (a video/audio player is ended by its hover dismissal or the next run's reaper).
/// Returns early (no kill, no trace line) while `webview_preview::is_showing()`: a browser-drawn
/// document *is* the preview while it is up, and a stalled hook loop could not restore it.
/// Non-blocking; `note_stalled_preview` writes only when `trace` is `Some`.
pub(super) fn end_engines_of_a_stalled_preview(quiet_ms: u64, trace: Option<&Path>) {
    // GOTCHA: a showing WebView2 document lives in the viewer process;
    // `webview_preview::is_showing()` reads `crate::app::seam::ENGINE_SHOWING` (published atomic,
    // no cross-process lock). When true, end nothing: the browser window *is* the preview and a
    // stalled hook cannot bring it back.
    if webview_preview::is_showing() {
        return;
    }

    engine_processes::terminate_all_owned();
    note_stalled_preview(trace, quiet_ms);
}

/// Append `preview loop quiet {quiet_ms}ms: its engines were ended from the hook` to `path` when
/// `Some` (no-op for `None`). Called once per stall by `end_engines_of_a_stalled_preview`; one line
/// so tracing never becomes the cost it measures.
pub(super) fn note_stalled_preview(path: Option<&Path>, quiet_ms: u64) {
    let Some(path) = path else {
        return;
    };

    if let Ok(mut file) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(path)
    {
        use std::io::Write;
        let _ = writeln!(
            file,
            "preview loop quiet {quiet_ms}ms: its engines were ended from the hook"
        );
    }
}

/// Clear the two HWND-keyed caches owned here: `EXPLORER_WINDOW_CACHE` (whether an HWND is a
/// previewable listing, `focus_items::is_explorer_window`) and `EXPLORER_LAST_REAL_FOLDERS`
/// (HWND -> last usable folder, `locations.rs`; both in `view_sort.rs`).
/// Called on Explorer restart, display-signature change and place change (`main_loop`); the
/// `ItemResolver` memos (`dialog_folder`, `pane_folder`, `other_manager_folder`) are cleared
/// separately by `ItemResolver::forget_window_views`/`rebuild_shell`.
pub(super) fn clear_shell_view_probe_caches() {
    if let Ok(mut cache) = EXPLORER_WINDOW_CACHE.lock() {
        cache.clear();
    }
    if let Ok(mut cache) = EXPLORER_LAST_REAL_FOLDERS.lock() {
        cache.clear();
    }
}

/// `MONITORINFOF_PRIMARY` (0x1), not exposed as a named constant by the `windows` bindings:
/// `GetMonitorInfoW` sets it in `MONITORINFO::dwFlags` for the primary display.
pub(super) const MONITORINFOF_PRIMARY_FLAG: u32 = 0x1;

/// `EnumDisplayMonitors` callback: append one `DisplayEntry` (monitor rect, effective DPI, primary
/// flag) to the `Vec<DisplayEntry>` behind `data`.
///
/// SAFETY: `data` must point to a live `Vec<DisplayEntry>` for the whole enumeration
/// (`current_display_signature` guarantees this); returns `BOOL(1)` to continue. Skips a monitor
/// whose `GetMonitorInfoW` fails; `dpi` is 0 when `GetDpiForMonitor(MDT_EFFECTIVE_DPI)` fails.
pub(super) unsafe extern "system" fn collect_display(
    monitor: HMONITOR,
    _dc: HDC,
    _rect: *mut RECT,
    data: LPARAM,
) -> BOOL {
    let displays = &mut *(data.0 as *mut Vec<DisplayEntry>);

    let mut info = MONITORINFO {
        cbSize: std::mem::size_of::<MONITORINFO>() as u32,
        ..Default::default()
    };
    if !GetMonitorInfoW(monitor, &mut info).as_bool() {
        return BOOL(1);
    }

    let mut dpi_x = 0u32;
    let mut dpi_y = 0u32;
    let dpi = if GetDpiForMonitor(monitor, MDT_EFFECTIVE_DPI, &mut dpi_x, &mut dpi_y).is_ok() {
        dpi_x
    } else {
        0
    };
    let display = info.rcMonitor;

    displays.push(DisplayEntry {
        rect: (display.left, display.top, display.right, display.bottom),
        dpi,
        primary: info.dwFlags & MONITORINFOF_PRIMARY_FLAG != 0,
    });

    BOOL(1)
}

/// Snapshot of every display (`DisplayEntry`: rect, effective DPI, primary) for change detection;
/// `None` on enumeration failure or no displays.
pub(super) fn current_display_signature() -> Option<DisplaySignature> {
    let mut displays: Vec<DisplayEntry> = Vec::new();

    unsafe {
        // SAFETY: `data` points at `displays`, which outlives this synchronous enumeration;
        // `collect_display` only pushes into it. None/None asks for all monitors.
        let data = LPARAM(&mut displays as *mut Vec<DisplayEntry> as isize);
        if !EnumDisplayMonitors(None, None, Some(collect_display), data).as_bool() {
            return None;
        }
    }

    (!displays.is_empty()).then_some(DisplaySignature { displays })
}

/// Whether the desktop's display layout changed against a baseline: a first look (`None`) is never
/// a change; otherwise any rect, DPI or primary-flag difference.
pub(super) fn display_signature_changed(
    previous: Option<&DisplaySignature>,
    current: &DisplaySignature,
) -> bool {
    previous
        .map(|signature| signature != current)
        .unwrap_or(false)
}

/// Whether `elapsed` is `Some` and `<= limit_ms`; `None` (no recent input) is `false`.
pub(super) fn recent_elapsed_within(elapsed: Option<Duration>, limit_ms: u64) -> bool {
    elapsed
        .map(|elapsed| elapsed <= Duration::from_millis(limit_ms))
        .unwrap_or(false)
}

/// Whether keyboard-focus probing is still armed: navigation input within
/// `KEYBOARD_FOCUS_INPUT_GRACE_MS` (500 ms, `view_sort.rs`).
pub(super) fn should_probe_keyboard_focus(recent_navigation_elapsed: Option<Duration>) -> bool {
    recent_elapsed_within(recent_navigation_elapsed, KEYBOARD_FOCUS_INPUT_GRACE_MS)
}

/// Hover resolver gate: `preview_active || cursor_moved || input within
/// HOVER_RESOLVER_INPUT_GRACE_MS` (1500 ms, `view_sort.rs`).
pub(super) fn should_probe_hover_resolver(
    preview_active: bool,
    cursor_moved: bool,
    recent_input_elapsed: Option<Duration>,
) -> bool {
    preview_active
        || cursor_moved
        || recent_elapsed_within(recent_input_elapsed, HOVER_RESOLVER_INPUT_GRACE_MS)
}

pub(super) fn should_probe_stationary_hover(already_probed: bool) -> bool {
    !already_probed
}

/// Whether the cursor-preview hover read (`cursor_preview_hover`) should run this tick.
/// CONTRACT: `!pointer_frozen && (mouse_preview_active || suppress_until_cursor_leaves)`.
/// `pointer_frozen` is `is_keyboard_hover() || pointer_pause.freezes_pointer()`, so keyboard
/// previews and a frozen pointer never probe; `suppress_until_cursor_leaves` keeps probing so the
/// tick can tell when the cursor has left the preview (`over_any_preview` false clears the flag in
/// `main_loop::run_explorer_hook`).
pub(super) fn should_probe_preview_hover(
    pointer_frozen: bool,
    mouse_preview_active: bool,
    suppress_until_cursor_leaves: bool,
) -> bool {
    !pointer_frozen && (mouse_preview_active || suppress_until_cursor_leaves)
}

/// Whether the pointer has left the item the on-screen preview is about.
///
/// CONTRACT: `preview_active && !pointer_hold && !pointer_on_the_item`. `pointer_on_the_item` is
/// `preview_window::pointer_item_holds` against the published `POINTER_ITEM_BOX`
/// (`src/ui/preview_window/pointer.rs::publish_pointer_item_box`), not a move-distance threshold:
/// the threshold is deliberately coarse while the keyboard drives, so a pointer crossing to the
/// row below — another file at the same distance — would leave the old preview on screen.
/// A pointer inside the preview's hold regions (`pointer_hold`: text preview and engine page
/// regions published in `src/ui/preview_window/pointer.rs::preview_pointer_hold`; the waiting
/// hold is the hover item box `POINTER_ITEM_BOX`) has not left, whatever the item box says.
pub(super) fn pointer_moved_off_the_hovered_item(
    preview_active: bool,
    pointer_hold: bool,
    pointer_on_the_item: bool,
) -> bool {
    preview_active && !pointer_hold && !pointer_on_the_item
}

/// Whether a look that returned no file (`None`) is a failed read of the item the preview on
/// screen is about, rather than a different item the pointer moved onto.
///
/// CONTRACT: `false` when `hover_box` is `None`; otherwise true iff `published_box == hover_box`
/// and `point` is inside `hover_box` (`left <= x < right`, `top <= y < bottom`). `hover_box` is
/// `HookSession::hover_item_box` (`src/shell/explorer_hook/hook_session.rs`); `published_box` is
/// `POINTER_ITEM_BOX` from the latest look (`pointer_item_box()`).
///
/// WHY both checks: a failed read (slow shell walk, busy view) still publishes the same item box,
/// so the preview is kept and the ask retried instead of blinking off/on; an item with no preview
/// of its own (application, folder) publishes another box or none, so the old preview goes with
/// it — the published box alone is not enough because a look over a non-previewable item also
/// publishes a box.
pub(super) fn read_failure_is_the_same_item(
    hover_box: Option<(i32, i32, i32, i32)>,
    published_box: Option<(i32, i32, i32, i32)>,
    point: POINT,
) -> bool {
    let Some(hover) = hover_box else {
        return false;
    };

    let holds = point.x >= hover.0 && point.x < hover.2 && point.y >= hover.1 && point.y < hover.3;

    published_box == Some(hover) && holds
}

/// Whether `path` may be previewed at all: reads its directory entry
/// (`formats::head::Facts::read`) and delegates to `is_media_file_with_facts`. `false` when the
/// entry cannot be read.
pub(super) fn is_media_file(path: &Path) -> bool {
    match crate::formats::head::Facts::read(path) {
        Some(facts) => is_media_file_with_facts(path, &facts),
        None => false,
    }
}

/// Preview gate for a file whose `Facts` were already read (one `Facts::read` serves this and
/// `normalize_media_path`). ORDER (first match wins):
/// 1. `!facts.is_file()` -> false;
/// 2. `config.excludes(path)` -> false;
/// 3. `formats::routing::is_custom_preview(path, config)` -> true (custom preset claims by
///    extension and its program resolves, whatever content/lists say);
/// 4. `content_type::of_with_facts(path, facts, &config)`: `Content::Kind(kind)` ->
///    `kind.enabled_in(&config)`; `Content::Foreign` -> false (no kind previews it; no engine
///    starts); `Content::Unknown` -> fall through to the name;
/// 5. `formats::routing::kind_of(path, &config).is_some_and(|kind| kind.enabled_in(&config))`.
///
/// CONTRACT (locking): `CONFIG` is cloned into an owned snapshot under one short lock and the
/// guard is dropped before steps 2-5 run (a poisoned lock -> `false`). `is_custom_preview`,
/// `of_with_facts` and `kind_of` take `&config` and never lock `CONFIG`; running them against
/// the snapshot keeps the global `CONFIG` mutex off `of_with_facts`'s head-window reads and
/// `kind_of`'s `.ts`/`.mts` `File::open` probe (`src/formats/routing.rs::kind_of` INVARIANT).
/// `of_with_facts` reuses `facts`; `kind_of` passes `entry: None` and so re-reads `Facts`
/// (`kind_of_with_facts` is the no-re-read form).
///
/// XREF: the kinds' switches are the tray `Preview Types` rows (`src/config/config/setting_types.rs::PreviewType::enabled_in`);
/// content override in `src/formats/content_type.rs`.
pub(super) fn is_media_file_with_facts(path: &Path, facts: &crate::formats::head::Facts) -> bool {
    if !facts.is_file() {
        return false;
    }

    // Snapshot `CONFIG` under one short lock and drop the guard at the end of this statement:
    // steps 2-5 can read the head window (`of_with_facts` -> `window_of`) and `File::open` a
    // `.ts`/`.mts` (`kind_of` -> `video_formats::matches_any_video_list`), and the global
    // `CONFIG` mutex must never be held across file I/O. A poisoned lock rejects every file.
    let Some(config) = CONFIG.lock().ok().map(|config| config.clone()) else {
        return false;
    };

    // INVARIANT: global exclusions outrank presets, content bytes and every kind list.
    if config.excludes(path) {
        return false;
    }

    // INVARIANT: a custom preset claim (extension-only, program must resolve —
    // `routing::is_custom_preview`, `src/formats/routing.rs::custom_preset_for`) outranks content
    // and lists; a claimed file is worth a hover regardless of bytes.
    if crate::formats::routing::is_custom_preview(path, &config) {
        return true;
    }

    let content = crate::formats::content_type::of_with_facts(path, facts, &config);

    match content {
        crate::formats::content_type::Content::Kind(kind) => return kind.enabled_in(&config),
        // Content no kind previews (`Content::Foreign`): no preview, no engine.
        crate::formats::content_type::Content::Foreign => return false,
        // `Content::Unknown`: no opinion (no match, content agrees with name, unreadable head);
        // the name decides below.
        crate::formats::content_type::Content::Unknown => {}
    }

    // The router's claim order is the single source of truth (`formats::routing::kind_of` /
    // `CLAIMS`), so what this gate admits is what the loader will draw; each kind's own switch
    // (`PreviewType::enabled_in`) decides last.
    crate::formats::routing::kind_of(path, &config).is_some_and(|kind| kind.enabled_in(&config))
}
