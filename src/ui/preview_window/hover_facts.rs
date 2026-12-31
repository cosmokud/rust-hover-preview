//! Pointer-over and off-thread box facts: `HoverFacts` answers what one file is (route, list
//! claims, gates, scales, native job) from one probe; `MEASURED_BOXES`/`MEASURING` hold boxes
//! measured off the preview thread; `cursor_preview_hover` probes the visible preview surfaces.

use super::*;

/// What a box measured off the preview thread was measured against; part of the held-box key
/// (`MEASURED_BOXES`) because a box is only valid for the scope it was measured in.
#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) enum MeasureScope {
    /// Intrinsic file box: picture, design, comic plate, PDF page, SVG, font specimen, vector.
    File,
    /// Content wrapped or laid out to `cap_width x cap_height` at the given dpi/theme/font scale.
    Room {
        cap_width: u32,
        cap_height: u32,
        dpi: u32,
        /// Full height of the display the page is laid out for; text glyphs scale off this, not
        /// `dpi`, so a box measured on one monitor is not valid for another height.
        screen_height: u32,
        theme: TextTheme,
        font_scale_percent: u32,
    },
}

/// One box measured off the preview thread, keyed by `(path, version, scope)`.
pub(super) struct MeasuredBox {
    pub(super) path: PathBuf,
    pub(super) version: FileVersion,
    pub(super) scope: MeasureScope,
    /// `Some((width, height))`, or `None` when the reader has no answer — `None` is held like a
    /// box so a document that will not open is not re-read on every hover.
    pub(super) size: Option<(u32, u32)>,
}

/// Boxes measured off the preview thread, newest first (`hold_box` inserts at index 0).
///
/// WHY separate from the readers' own memos: a reader memo may drop entries wholesale, and a
/// box that fell out of one would be re-measured on the thread that draws the hover. Capped at
/// `MEASURED_BOXES_MAX_ENTRIES` (cleared wholesale on overflow) and cleared by the away flush.
pub(super) static MEASURED_BOXES: Lazy<Mutex<Vec<MeasuredBox>>> =
    Lazy::new(|| Mutex::new(Vec::new()));

/// Entries held before `hold_box` clears the table wholesale and starts again.
pub(super) const MEASURED_BOXES_MAX_ENTRIES: usize = 256;

/// Paths with a measure thread in flight (one per path, not per hover).
///
/// A hover on a file already listed waits instead of starting a second read; layout asks this
/// list (`measure_waiting`). Keyed by path only: an answer is held under the version and scope
/// it was read for (`hold_box`), so a changed version misses and is measured again.
pub(super) static MEASURING: Lazy<Mutex<Vec<PathBuf>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Entries held before `begin_measure` clears the list wholesale; in-flight reads are a handful
/// in practice — the ceiling bounds what a stuck thread costs.
pub(super) const MEASURING_MAX_ENTRIES: usize = 64;

/// Box held for `(path, version, scope)`.
/// CONTRACT: outer `None` = nothing held; `Some(None)` = a measure answered "no box" (held).
pub(super) fn held_box(
    path: &Path,
    version: &FileVersion,
    scope: &MeasureScope,
) -> Option<Option<(u32, u32)>> {
    let boxes = MEASURED_BOXES.lock().ok()?;

    boxes
        .iter()
        .find(|held| held.path == path && held.version == *version && held.scope == *scope)
        .map(|held| held.size)
}

/// Whether the held `MeasureScope::File` box for this path is `Some(None)` — the app's readers
/// answered nothing, so an engine may be owed the picture (see
/// `src/ui/preview_window/dimensions.rs::picture_box`,
/// `src/ui/preview_window/engine_render.rs::magick_render_is_due`).
/// CONTRACT: a file with no held `File` box answers `false` — a wait placed on a guess would be
/// a spinner in front of a picture that is already there.
pub(super) fn measured_as_nothing(path: &Path) -> bool {
    held_box(path, &file_version(path), &MeasureScope::File) == Some(None)
}

/// Store the box a measure answered with, replacing any entry for the same
/// `(path, version, scope)`; clears the table wholesale when it reached
/// `MEASURED_BOXES_MAX_ENTRIES`.
pub(super) fn hold_box(
    path: &Path,
    version: &FileVersion,
    scope: &MeasureScope,
    size: Option<(u32, u32)>,
) {
    let Ok(mut boxes) = MEASURED_BOXES.lock() else {
        return;
    };

    boxes.retain(|held| !(held.path == path && held.version == *version && held.scope == *scope));
    if boxes.len() >= MEASURED_BOXES_MAX_ENTRIES {
        boxes.clear();
    }

    boxes.insert(
        0,
        MeasuredBox {
            path: path.to_path_buf(),
            version: version.clone(),
            scope: scope.clone(),
            size,
        },
    );
}

/// Drop every held box for `path` so the next hover measures again.
/// Calls: `PreviewMessage::MagickReady` in `src/ui/preview_window/event_loop.rs` — a box
/// measured before the engine answered is the wait, not the developed picture; the next
/// measure reads the engine's output or the file's own size where it refused.
pub(super) fn forget_box(path: &Path) {
    let Ok(mut boxes) = MEASURED_BOXES.lock() else {
        return;
    };

    boxes.retain(|held| held.path != path);
}

/// Drop every held box; called by the away flush (`src/app/away_flush.rs::flush_the_caches`).
pub(crate) fn clear_measured_boxes() {
    if let Ok(mut boxes) = MEASURED_BOXES.lock() {
        boxes.clear();
        boxes.shrink_to_fit();
    }
}

/// Mark `path` as measuring.
/// CONTRACT: `true` = caller spawned the read and must `end_measure`; `false` = already in
/// flight or `MEASURING` poisoned.
/// GOTCHA: poisoned lock returns `false` without a read in flight, so `measured_off_the_tick`
/// hands back the wait box with nothing that will notify.
pub(super) fn begin_measure(path: &Path) -> bool {
    let Ok(mut measuring) = MEASURING.lock() else {
        return false;
    };

    if measuring.iter().any(|running| running == path) {
        return false;
    }

    if measuring.len() >= MEASURING_MAX_ENTRIES {
        measuring.clear();
    }

    measuring.push(path.to_path_buf());

    true
}

/// Clear `path` from the in-flight list (called after `hold_box`, see `spawn_measure_probe`).
pub(super) fn end_measure(path: &Path) {
    let Ok(mut measuring) = MEASURING.lock() else {
        return;
    };

    measuring.retain(|running| running != path);
}

/// Whether `path` has a measure thread in flight: layout's question for placing the wait.
///
/// Asked for the file a hover is on: `measured_off_the_tick` returns the wait box when it
/// started (or found) this path's read, and the hover is replayed when
/// `PreviewMessage::MeasureProbed` arrives. True from `begin_measure` until `end_measure`.
/// GOTCHA: locks `MEASURING`; a poisoned lock answers `false`.
pub(super) fn measure_waiting(path: &Path) -> bool {
    MEASURING
        .lock()
        .map(|measuring| measuring.iter().any(|running| running == path))
        .unwrap_or(false)
}

/// Run `measure` on its own thread, hold its answer, then notify the preview loop.
///
/// The reads behind a box can be felt (PDF engine open, archive table-of-contents walk,
/// document parse, font probe), so they run off the preview thread: the hover shows the wait
/// box and is replayed at the held box when `PreviewMessage::MeasureProbed` lands. A measure
/// whose hover moved on is not wasted — the box is held for the next hover; nothing is
/// cancelled or waited for. Same shape as `src/ui/preview_window/requests.rs::spawn_video_probe`.
///
/// INVARIANT: every spawned thread reaches `notify_measured`. A panic is caught
/// (`catch_unwind`) and becomes `None` — a held "no box" answer — because an unwind past the
/// notify would leave `path` in `MEASURING` forever: layout would keep placing the wait, and
/// the engine wait cap does not cover a measure wait (`PendingLoad::awaiting_engine` is set
/// only for video probes; see `src/ui/preview_window/load_dispatch.rs::PendingLoad`).
pub(super) fn spawn_measure_probe(
    path: PathBuf,
    version: FileVersion,
    scope: MeasureScope,
    measure: impl FnOnce() -> Option<(u32, u32)> + Send + 'static,
) {
    std::thread::spawn(move || {
        // Panic -> `None` (a held answer); must not unwind past `end_measure`/`notify_measured`
        // (see above).
        let size = std::panic::catch_unwind(std::panic::AssertUnwindSafe(measure)).unwrap_or(None);

        // ORDER: `hold_box` before `end_measure`; a hover arriving between the two finds the
        // held answer instead of starting a second read.
        hold_box(&path, &version, &scope, size);
        end_measure(&path);

        notify_measured(&path, size);
    });
}

/// Send `PreviewMessage::MeasureProbed` from the measuring thread via `send_preview`.
/// CONTRACT: `Some(box)` replays the waiting hover at it; `None` ends the wait as failed
/// (`take_the_wait_as_failed`). Handled in `src/ui/preview_window/event_loop.rs`; pin-awaiting
/// and cold-wait answers are taken by path first (`src/app/seam.rs::PreviewMessage::MeasureProbed`).
pub(super) fn notify_measured(path: &Path, size: Option<(u32, u32)>) {
    send_preview(PreviewMessage::MeasureProbed {
        path: path.to_path_buf(),
        size,
    });
}

/// Box for `(path, scope)` without reading on the preview thread: held box, else spawn
/// `measure` and return `waiting`.
///
/// `measure` is the reader's own measure — what the caller would otherwise run on its own
/// thread — held under `(path, file_version, scope)`. `waiting` is what layout places the hover
/// at until the answer lands: `(WAITING_BOX, WAITING_BOX)` for file/text/archive reads, or the
/// audio card's room so the wait does not jump when the card lands (see
/// `src/ui/preview_window/dimensions.rs::audio_box`). `PreviewMessage::MeasureProbed` replays the
/// hover at the held box (`measure_waiting`, `MeasureProbed`).
/// GOTCHA: in-flight dedup is by path only (`MEASURING`): a hover asking under another
/// scope/version while a read runs gets `waiting` without spawning and retries on a later hover.
pub(super) fn measured_off_the_tick(
    path: &Path,
    scope: MeasureScope,
    waiting: (u32, u32),
    measure: impl FnOnce() -> Option<(u32, u32)> + Send + 'static,
) -> Option<(u32, u32)> {
    let version = file_version(path);

    if let Some(held) = held_box(path, &version, &scope) {
        return held;
    }

    if begin_measure(path) {
        spawn_measure_probe(path.to_path_buf(), version, scope, measure);
    }

    Some(waiting)
}

/// Which preview surface the pointer is currently over; packed into the seam's `PREVIEW_HOVER`
/// by `src/app/seam.rs::publish_preview_cursor_hover`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct PreviewCursorHover {
    /// One of this app's preview windows: layered `PREVIEW_HWND`, the pin's own window, or a film
    /// pin host (`src/ui/preview_window/requests.rs::is_preview_window`).
    pub image: bool,
    /// Window belongs to `VIDEO_PID` or equals `VIDEO_HWND`: external player (ffplay/mpv) or f3d
    /// model window.
    pub video: bool,
    /// Engine host window (`src/engines/webview_preview/api.rs::showing_hwnd`) or a child of it. An SVG document or
    /// font specimen is treated like any other preview — arrival closes it; a running HTML page is
    /// held by its own rectangle instead (`src/ui/preview_window/pointer.rs::preview_pointer_hold`).
    pub engine: bool,
    /// Pointer hits the live custom preview: shown `HOST` rect, visible `SOURCE`, or a visible
    /// window owned by the spawned custom `.exe` (`src/ui/preview_window/custom_preview.rs::cursor_is_over_preview`).
    pub custom: bool,
    /// A custom preview is live (`src/ui/preview_window/custom_preview.rs::has_live_preview`); not part of `any()`.
    pub custom_active: bool,
    /// A Forced-placement custom preview is in its handoff/settle window
    /// (`src/ui/preview_window/custom_preview.rs::is_forced_settling`); not part of `any()`.
    pub custom_settling: bool,
}

impl PreviewCursorHover {
    pub const NONE: Self = Self {
        image: false,
        video: false,
        engine: false,
        custom: false,
        custom_active: false,
        custom_settling: false,
    };

    /// Whether any pointer-hittable surface bit is set; excludes `custom_active`/`custom_settling`.
    pub fn any(self) -> bool {
        self.image || self.video || self.engine || self.custom
    }
}

/// Probe the pointer against every preview surface this app can show; published each tick by
/// `src/ui/preview_window/event_loop.rs::publish_current_preview_hover` (the hook reads the
/// packed seam bits via `src/app/seam.rs::cursor_preview_hover`).
///
/// Fast path: returns `PreviewCursorHover::NONE` while no preview/pin window is visible and
/// no video pid/hwnd, engine host or live custom preview is present. Costs a few atomic loads
/// plus `src/ui/preview_window/pin_lifecycle.rs::is_deferred_preview_hide_pending` (a mutex probe) while no pin is up.
pub fn cursor_preview_hover() -> PreviewCursorHover {
    let preview_hwnd = PREVIEW_HWND.load(Ordering::SeqCst);
    let video_hwnd = VIDEO_HWND.load(Ordering::SeqCst);
    let video_pid = VIDEO_PID.load(Ordering::SeqCst);
    // Engine document/specimen/page lives in the engine's own host window, not `PREVIEW_HWND`.
    let engine_hwnd = webview_preview::showing_hwnd();
    let custom_active = super::custom_preview::has_live_preview();
    let custom_settling = custom_active && super::custom_preview::is_forced_settling();

    // `PREVIEW_HWND` is created once at startup and never cleared (`src/ui/preview_window/event_loop.rs`),
    // so `IsWindowVisible` — not a 0 handle — says whether the layered preview is on screen.
    //
    // GOTCHA: a pin that is its own window (`REAL_PIN_HWND`) draws while `PREVIEW_HWND` is put
    // down; without the `pin_visible` check the probe would report nothing on screen with the pin
    // in front of the user and leave the wheel to Explorer over it
    // (`src/app/seam.rs::publish_preview_under_the_pointer`).
    let pin_hwnd = pin_real_window::real_pin_window();
    let pin_visible = pin_hwnd.is_some_and(|hwnd| unsafe { IsWindowVisible(hwnd).as_bool() });
    let preview_visible = pin_visible
        || (!pin_lifecycle::is_deferred_preview_hide_pending()
            && preview_hwnd != 0
            && unsafe { IsWindowVisible(HWND(preview_hwnd as *mut _)).as_bool() });
    if !preview_visible && video_hwnd == 0 && video_pid == 0 && engine_hwnd == 0 && !custom_active {
        return PreviewCursorHover::NONE;
    }

    unsafe {
        use windows::Win32::UI::WindowsAndMessaging::{GetCursorPos, IsChild, WindowFromPoint};

        let mut cursor_pos = POINT::default();
        if GetCursorPos(&mut cursor_pos).is_err() {
            return PreviewCursorHover {
                custom_active,
                custom_settling,
                ..PreviewCursorHover::NONE
            };
        }

        let custom = custom_active && super::custom_preview::cursor_is_over_preview(cursor_pos);

        let hwnd_under_cursor = WindowFromPoint(cursor_pos);
        if hwnd_under_cursor.is_invalid() {
            return PreviewCursorHover {
                custom,
                custom_active,
                custom_settling,
                ..PreviewCursorHover::NONE
            };
        }

        let hwnd_ptr = hwnd_under_cursor.0 as isize;
        // This app's preview windows: `PREVIEW_HWND`, the pin's own window, or a film pin host
        // (`src/ui/preview_window/requests.rs::is_preview_window`).
        let image = is_preview_window(hwnd_ptr);
        // GOTCHA: WebView2 draws into a child window (one or two levels down), so the pointer is
        // rarely on the engine host itself; compare with `IsChild`, not handle equality —
        // equality alone never matched and the dismiss-on-arrival never fired.
        let engine = engine_hwnd != 0
            && (hwnd_ptr == engine_hwnd
                || IsChild(HWND(engine_hwnd as *mut _), hwnd_under_cursor).as_bool());

        // `VIDEO_HWND` hit first; the pid fallback covers any window of `VIDEO_PID` (ffplay, mpv,
        // f3d) and the race where the player window exists before `VIDEO_HWND` is stored.
        let mut video = video_hwnd != 0 && hwnd_ptr == video_hwnd;
        if !video && video_pid != 0 {
            use windows::Win32::UI::WindowsAndMessaging::GetWindowThreadProcessId;

            let mut window_pid: u32 = 0;
            GetWindowThreadProcessId(hwnd_under_cursor, Some(&mut window_pid));
            video = window_pid == video_pid;
        }

        PreviewCursorHover {
            image,
            video,
            engine,
            custom,
            custom_active,
            custom_settling,
        }
    }
}

/// Every scale a hover is laid out by, read from one `CONFIG` lock so layout and render agree;
/// falls back to the `DEFAULT_*_SCALE` constants when the lock is poisoned (`HoverScales::of`).
pub(super) fn current_hover_scales() -> HoverScales {
    CONFIG
        .lock()
        .map(|cfg| HoverScales::of(&cfg))
        .unwrap_or(HoverScales {
            picture: PreviewScale::Percent(DEFAULT_PREVIEW_SCALE_PERCENT),
            video: PreviewScale::Percent(DEFAULT_VIDEO_SCALE_PERCENT),
            animated: PreviewScale::Percent(DEFAULT_ANIMATED_SCALE_PERCENT),
            ebook: DEFAULT_EBOOK_SCALE,
            document: DEFAULT_DOCUMENT_SCALE,
            font: DEFAULT_FONT_SCALE,
            design: DEFAULT_DESIGN_SCALE,
            vector: DEFAULT_VECTOR_SCALE,
            model: DEFAULT_MODEL_SCALE,
        })
}

/// Everything one hover needs to know about the file under the hand, read once.
///
/// WHY: the six hover questions (content, name kind, video/audio/page/engine routing, measured
/// box, wait state) used to read the directory entry and lock `CONFIG` again each time —
/// around twenty `fs::metadata` calls per hover on the preview message-pump thread (a pin's
/// caption dispatches there too). `Probe` carries the single entry/front read, `route` the one
/// routing answer, and the fields beside them the list/gate/scale answers, all read from the
/// same `CONFIG` snapshot (`AppConfig::clone` under one short lock). Pinned by
/// `src/ui/preview_window/tests/hover.rs::a_hover_reads_the_files_entry_once`.
///
/// Callers without a `HoverFacts` call `HoverFacts::read(path)` (dimensions, media types, pin
/// install/swap, load dispatch, engine render, audio engine, hover session, scale): one
/// `fs::metadata` per call; head bytes and content answer hit caches keyed by file version after
/// the first read (`src/formats/head.rs::HEADS`, `src/formats/content_type/probe.rs::ANSWERS`).
///
/// GOTCHA: `read` snapshots `CONFIG` and drops the guard before any routing or file I/O, because
/// `src/formats/routing.rs::resolve` can `File::open` `.ts`/`.mts` through `claim_video` ->
/// `src/formats/video_formats.rs::matches_any_video_list` (forbidden under the lock) and
/// `src/formats/native_formats.rs::job_for` may open a picture head, archive probe or `.ai`
/// header.
pub(super) struct HoverFacts {
    pub(super) probe: crate::formats::content_type::Probe,
    /// The file's full routing answer (`src/formats/routing.rs::resolve`): bytes `content`,
    /// list-claimed `named` kind, book `page`, `drawing` half, `drawn_by`. Predicates below read
    /// these fields instead of re-deriving per-kind answers.
    pub(super) route: crate::formats::routing::Route,
    /// Name-list claims captured from the same `CONFIG` snapshot (`!excluded && <list>.claims`):
    /// `audio_named` (`AUDIO`), `archive_named` (`ARCHIVE`), `peazip_named` (`PEAZIP`), used by
    /// `is_audio`, `is_painted_page` and `engine_archive` in their `Content::Unknown` arms.
    /// Video/ffmpeg lists are not cached here: `.ts`/`.mts` need the bytes probe and `route.named`
    /// already carries the router's answer (see `is_video`).
    pub(super) audio_named: bool,
    pub(super) archive_named: bool,
    pub(super) peazip_named: bool,
    /// Tray gates (`PreviewType::enabled_in`) captured from the same `CONFIG` snapshot, checked in
    /// `is_video`, `is_a_model`, `is_audio`, and `is_text`'s `Unknown` arm. The hook admission
    /// gate asks the same switches
    /// (`src/shell/explorer_hook/probe_trace.rs::is_media_file_with_facts`).
    pub(super) video_enabled: bool,
    pub(super) model_enabled: bool,
    pub(super) audio_enabled: bool,
    pub(super) text_enabled: bool,
    /// Native reader from `native_formats::job_for(path, route.named, &config, …)`:
    /// `HoverFacts::read` calls it with the owned `CONFIG` snapshot and no lock held; it may
    /// still `File::open` (picture head, archive probe, `.ai` header). `None` when `route.named`
    /// is `None`, the kind has no native job, or `CONFIG` was poisoned.
    pub(super) native_job: Option<native_formats::NativeJob>,
    pub(super) scales: HoverScales,
    pub(super) follow_cursor: bool,
    pub(super) bypass_placement: bool,
    /// The chrome bar a hover preview wears, and how much it says after the file's name.
    pub(super) hover_chrome_bar: HoverChromeBar,
    pub(super) hover_info_mode: HoverInfoMode,
    /// Where the hover info panel goes and how its facts are arranged on each side.
    pub(super) hover_info_panel: InfoPanelStyle,
    /// UNIT: percent `0` solid..=`100` fully see-through (bar hidden), sanitized through
    /// `src/config/config/setting_types.rs::sanitize_hover_chrome_transparency`.
    pub(super) hover_chrome_transparency: u32,
}

/// Path-only form: `HoverFacts::read(path).names_another_kind(kind)` (office engine due checks;
/// see `src/ui/preview_window/engine_render.rs::office_render_is_due`).
pub(super) fn content_names_another_kind(path: &Path, kind: PreviewType) -> bool {
    HoverFacts::read(path).names_another_kind(kind)
}

impl HoverFacts {
    /// Read everything one hover of one file needs.
    ///
    /// ORDER: `Probe::read` (entry + head bytes, no lock); then one short `CONFIG` lock clones
    /// the `AppConfig` snapshot and the guard drops at the end of that statement;
    /// `src/formats/routing.rs::resolve`, the list-claim/gate/scale reads and
    /// `src/formats/native_formats.rs::job_for` all run against that owned snapshot with no lock
    /// held.
    /// GOTCHA: `src/formats/routing.rs::resolve` can `File::open` `.ts`/`.mts` (`claim_video` ->
    /// `src/formats/video_formats.rs::matches_any_video_list`) and `job_for` can open a picture
    /// head, archive probe or `.ai` header, so neither may run under the global `CONFIG` mutex.
    pub(super) fn read(path: &Path) -> Self {
        let probe = crate::formats::content_type::Probe::read(path);

        // Snapshot `CONFIG` under one short lock and release the guard at the end of this
        // statement, before any routing or file I/O: `routing::resolve` opens `.ts`/`.mts`
        // (`claim_video` -> `matches_any_video_list`) and `native_formats::job_for` may open a
        // picture head, archive probe or `.ai` header, and the global `CONFIG` mutex must never
        // be held across file I/O (`src/formats/routing.rs::resolve` INVARIANT).
        let snapshot = CONFIG.lock().map(|config| config.clone()).ok();

        let Some(config) = snapshot else {
            // Poisoned `CONFIG`: all list answers and gates false, defaults for the scales and
            // chrome, `native_job` `None`; `route` still resolves against `AppConfig::default()`.
            // NOTE: `PreviewType::enabled` falls back to `true` on a poisoned lock; the gates
            // here do not call it. Content-`Kind` predicates can still answer true (e.g.
            // `is_text` on `Kind(Text)`), so this is not "nothing is drawn".
            let route = crate::formats::routing::resolve(path, &AppConfig::default(), &probe);

            return Self {
                probe,
                route,
                audio_named: false,
                archive_named: false,
                peazip_named: false,
                video_enabled: false,
                model_enabled: false,
                audio_enabled: false,
                text_enabled: false,
                native_job: None,
                scales: current_hover_scales(),
                follow_cursor: true,
                bypass_placement: false,
                hover_chrome_bar: DEFAULT_HOVER_CHROME_BAR,
                hover_info_mode: DEFAULT_HOVER_INFO_MODE,
                hover_info_panel: InfoPanelStyle {
                    position: DEFAULT_INFO_PANEL_POSITION,
                    horizontal: DEFAULT_INFO_PANEL_HORIZONTAL,
                    vertical: DEFAULT_INFO_PANEL_VERTICAL,
                },
                hover_chrome_transparency: DEFAULT_HOVER_CHROME_TRANSPARENCY,
            };
        };

        // One routing answer for bytes and list claims together (`src/formats/routing.rs::resolve`);
        // excludes outrank content and lists inside it.
        let route = crate::formats::routing::resolve(path, &config, &probe);

        // List claims, gates and scales `route` does not carry. Every list claim is gated on
        // `!excluded`: an excluded file carries no name claim, whatever the lists say.
        let excluded = config.excludes(path);
        let audio_named = !excluded && crate::formats::lists::AUDIO.claims(path, &config);
        let archive_named = !excluded && crate::formats::lists::ARCHIVE.claims(path, &config);
        let peazip_named = !excluded && crate::formats::lists::PEAZIP.claims(path, &config);
        let video_enabled = PreviewType::Videos.enabled_in(&config);
        let model_enabled = PreviewType::Models.enabled_in(&config);
        let audio_enabled = PreviewType::Audio.enabled_in(&config);
        let text_enabled = PreviewType::Text.enabled_in(&config);
        let scales = HoverScales::of(&config);
        let follow_cursor = config.follow_cursor;
        let bypass_placement = config.bypass_placement;
        let hover_chrome_bar = config.hover_chrome_bar;
        let hover_info_mode = config.hover_info_mode;
        let hover_info_panel = InfoPanelStyle {
            position: config.hover_info_panel_position,
            horizontal: config.hover_info_panel_horizontal,
            vertical: config.hover_info_panel_vertical,
        };
        let hover_chrome_transparency = crate::config::config::sanitize_hover_chrome_transparency(
            config.hover_chrome_transparency,
        );

        // ORDER: `job_for` runs against the owned snapshot with no `CONFIG` guard held (it may
        // still `File::open`: picture head, archive probe, `.ai` offset). `probe.facts()` is the
        // entry already read, so no second `fs::metadata`. A poisoned lock (handled above) or
        // unclaimed name leaves `native_job` `None`, which `book_job` answers as `NativeJob::Pdf`
        // (`src/formats/native_formats.rs::page_job`).
        let native_job = route
            .named
            .and_then(|kind| native_formats::job_for(path, kind, &config, probe.facts()));

        Self {
            probe,
            route,
            audio_named,
            archive_named,
            peazip_named,
            video_enabled,
            model_enabled,
            audio_enabled,
            text_enabled,
            native_job,
            scales,
            follow_cursor,
            bypass_placement,
            hover_chrome_bar,
            hover_info_mode,
            hover_info_panel,
            hover_chrome_transparency,
        }
    }

    /// Effective kind for loader and layout: `Content::Kind` wins, `Foreign` -> `None`, `Unknown`
    /// -> `route.named`.
    /// Content outranks the name lists (a `.docx` holding MP4 bytes routes `Videos`), and the
    /// same answer drives measurement of a file whose bytes named nothing.
    pub(super) fn routed_kind(&self) -> Option<PreviewType> {
        match self.route.content {
            crate::formats::content_type::Content::Kind(kind) => Some(kind),
            crate::formats::content_type::Content::Foreign => None,
            crate::formats::content_type::Content::Unknown => self.route.named,
        }
    }

    /// Native reader for an `Ebook`: `NativeJob::Comic` (first plate out of the container) or
    /// `NativeJob::Pdf` (PDF engine page 1).
    /// CONTRACT: `native_job` `None` (unclaimed route, non-native kind, or poisoned `CONFIG`)
    /// falls back to `NativeJob::Pdf`, the page a book most often is
    /// (`src/formats/native_formats.rs::page_job`).
    pub(super) fn book_job(&self) -> native_formats::NativeJob {
        self.native_job.unwrap_or(native_formats::NativeJob::Pdf)
    }

    /// Whether the PeaZip listing engine handles this file: bytes `Kind(Peazip)` -> true, other
    /// kinds/`Foreign` -> false, `Unknown` -> `peazip_named` (`[peazip]` list). Same order as
    /// `src/formats/peazip_formats.rs::is_engine_archive`; a renamed engine archive answers true.
    pub(super) fn engine_archive(&self) -> bool {
        match self.route.content {
            crate::formats::content_type::Content::Kind(PreviewType::Peazip) => true,
            crate::formats::content_type::Content::Kind(_)
            | crate::formats::content_type::Content::Foreign => false,
            crate::formats::content_type::Content::Unknown => self.peazip_named,
        }
    }

    /// Whether the file's own bytes name a previewable kind *other* than `kind`
    /// (`Content::Kind(named) if named != kind`).
    ///
    /// CONTRACT: agreement (`Kind(kind)`), `Foreign` and `Unknown` all answer `false`; only a
    /// bytes-vs-name disagreement answers `true`. Engine tiers ask this before starting
    /// (`src/ui/preview_window/engine_render.rs::office_render_is_due`,
    /// `src/ui/preview_window/dimensions.rs::page_is_on_the_way`): a picture under a document's
    /// name must not launch an office render.
    pub(super) fn names_another_kind(&self, kind: PreviewType) -> bool {
        matches!(
            self.route.content,
            crate::formats::content_type::Content::Kind(named) if named != kind
        )
    }

    /// Whether the drawing half of the route is an SVG document (`Drawing::Svg`) rather than a
    /// replayed metafile/EPS.
    /// CONTRACT: name-only (`src/formats/routing.rs::drawing_of` ->
    /// `src/readers/svg_preview.rs::is_svg_file`: `svg`/`svgz`, case-insensitive); whether
    /// WebView2 actually draws it is `src/engines/webview_preview/api.rs::draws`, which
    /// `src/ui/preview_window/engine_render.rs::engine_kind_of` asks as well. GOTCHA: a non-document `.svg` is a drawing
    /// the browser refuses, never a metafile.
    pub(super) fn svg_document(&self) -> bool {
        self.route.drawing == crate::formats::routing::Drawing::Svg
    }

    /// Whether an HTML page is drawn by the WebView2 engine:
    /// `route.drawn_by == DrawnBy::WebView(WebPage::Html)` && `webview_preview::draws(path)`.
    /// CONTRACT: needs the route's web page to be HTML (named Text + HTML extension, or
    /// `Content::Kind(Text)` + HTML) AND a drawable runtime (`draws`: installed, not in
    /// standdown, `render_html` on). Name-only form for a caller without a route:
    /// `src/ui/preview_window/engine_render.rs::html_is_engine_drawn`.
    pub(super) fn html_drawn_by_the_engine(&self) -> bool {
        self.route.drawn_by
            == crate::formats::routing::DrawnBy::WebView(crate::formats::routing::WebPage::Html)
            && webview_preview::draws(self.probe.path())
    }
}

impl HoverFacts {
    /// Whether the hover preview of this file is a text page.
    ///
    /// `Content::Kind(Text)` -> true; another kind or `Foreign` -> false (the second draws
    /// nothing); `Unknown` -> `text_enabled && route.named == Some(Text)` (name lists decide in
    /// `src/formats/routing.rs::CLAIMS` order, so a name an earlier kind claims is not text).
    ///
    /// GOTCHA: `Content::Kind(Text)` ignores `text_enabled` here; only the `Unknown` arm checks
    /// the gate (the hook admission gate already refuses a disabled kind).
    ///
    /// WHY single match: an earlier hand-written exclusion chain had drifted — a text-list name
    /// also claimed by an archive or engine list was measured as text and drawn as the other
    /// kind (see `src/formats/routing.rs::CLAIMS`). No I/O or lock here: the content and list
    /// questions were answered once in `HoverFacts::read`.
    pub(super) fn is_text(&self) -> bool {
        match self.route.content {
            crate::formats::content_type::Content::Kind(PreviewType::Text) => true,
            // Another kind, or a format no kind here previews at all: neither is drawn as
            // text, and the second is drawn as nothing.
            crate::formats::content_type::Content::Kind(_)
            | crate::formats::content_type::Content::Foreign => false,
            // Name-decided kind: same table and order the hook asked (`src/formats/routing.rs::CLAIMS`); a name
            // an earlier claim owns is that earlier kind.
            crate::formats::content_type::Content::Unknown => {
                self.text_enabled && self.route.named == Some(PreviewType::Text)
            }
        }
    }

    /// Whether the preview is painted into the box it is given rather than scaled within it
    /// (`hover_load_target`'s `painted`): text, archive read in-app (`archive_named`), archive an
    /// engine listed (`engine_archive`), or an audio card (`is_audio`).
    ///
    /// CONTRACT: asked in the two places that must agree for a name-decided kind:
    /// `src/ui/preview_window/preview_scale.rs::effective_preview_scale_of` (share drawn at,
    /// after its `Content::Kind` early return) and the Show arm's `page_is_painted` ->
    /// `src/ui/preview_window/layout.rs::hover_load_target` (box handed to the loader). A kind
    /// missing from either is a page loaded against the free display room instead of its planned
    /// box (stretched to the screen — what a PeaZip-listed archive once was).
    /// GOTCHA: `archive_named` is name-only, so a `Content::Kind` file whose name is on the
    /// archive list still answers true here; `engine_archive` is the bytes-first term.
    pub(super) fn is_painted_page(&self) -> bool {
        // Engine-drawn HTML scales with the room, not painted at fixed text size: not this rule.
        if self.html_drawn_by_the_engine() {
            return false;
        }

        self.is_text() || self.archive_named || self.engine_archive() || self.is_audio()
    }

    /// Whether this file is drawn as a video: `Content::Kind(Videos)` -> true, other kinds /
    /// `Foreign` -> false, `Unknown` -> `route.named == Some(Videos)`; then `&& video_enabled`.
    ///
    /// Single answer for every video question: probe due (`video_probe_due`), measured box
    /// (`media_dimensions_of`), and whether the player takes over the window; the loader plays
    /// what the bytes name, so a picture played but awaited as a frame would never advance.
    ///
    /// `.ts`/`.mts` settle: name lists alone claim both as video, so the route's bytes probe
    /// (`src/formats/routing.rs::claim_video` with `Asked::File` ->
    /// `src/formats/video_formats.rs::matches_any_video_list`) keeps a TypeScript source out of
    /// the video path — a probe wait that never ends in a hover and a pin both.
    /// A bytes-named kind wins: a text `.dif` spreadsheet routes `Libre`, not video; a `.ts`
    /// source whose content tier is `Unknown` follows `route.named` (`Text`).
    pub(super) fn is_video(&self) -> bool {
        // Field lookup only; no probe or CONFIG lock here (see `HoverFacts`).
        let named = match self.route.content {
            crate::formats::content_type::Content::Kind(PreviewType::Videos) => true,
            // Another kind, or a format no kind here previews at all: neither is played as a
            // film, and the second is played as nothing.
            crate::formats::content_type::Content::Kind(_)
            | crate::formats::content_type::Content::Foreign => false,
            crate::formats::content_type::Content::Unknown => {
                self.route.named == Some(PreviewType::Videos)
            }
        };

        named && self.video_enabled
    }

    /// Whether this file is a model shown by the f3d viewer: `Content::Kind(Models)` -> true,
    /// other kinds / `Foreign` -> false, `Unknown` -> `route.named == Some(Models)`; then
    /// `&& model_enabled`.
    ///
    /// Same shape as `is_video`: a model is f3d's own window, so layout must know one. The
    /// routing claim already did the file work (`src/formats/routing.rs::claim_models`: `[f3d]`
    /// list, `src/formats/model_formats.rs::claims_content` on bytes, DXF needs an installed f3d); installed-f3d
    /// availability for the launch itself is `src/formats/f3d_render.rs::available`.
    pub(super) fn is_a_model(&self) -> bool {
        let named = match self.route.content {
            crate::formats::content_type::Content::Kind(PreviewType::Models) => true,
            crate::formats::content_type::Content::Kind(_)
            | crate::formats::content_type::Content::Foreign => false,
            crate::formats::content_type::Content::Unknown => {
                self.route.named == Some(PreviewType::Models)
            }
        };

        named && self.model_enabled
    }

    /// Whether this file is previewed as a sound card: gated first by `audio_enabled`, then
    /// `Content::Kind(Audio)` -> true (including an audio-only probe verdict, which overrides
    /// the cached brand kind: `src/formats/content_type/probe.rs::answered`), other kinds /
    /// `Foreign` -> false, `Unknown` -> `audio_named` (`[audio]` list).
    ///
    /// A sound is a card painted by this app, not a player window, so layout must know one.
    /// Bytes-named kinds win over the sound list: a `.mpc` holding ImageMagick MIFF cache text
    /// (`id=ImageMagick`) routes `Magick`, not `Audio`, though `[audio]` lists `mpc`.
    pub(super) fn is_audio(&self) -> bool {
        if !self.audio_enabled {
            return false;
        }

        match self.route.content {
            crate::formats::content_type::Content::Kind(PreviewType::Audio) => true,
            // Another kind, or a format no kind here previews at all: neither is drawn as a
            // card, and the second is drawn as nothing.
            crate::formats::content_type::Content::Kind(_)
            | crate::formats::content_type::Content::Foreign => false,
            crate::formats::content_type::Content::Unknown => self.audio_named,
        }
    }
}

/// A box of pixels inside a frame: `(left, top)` position and `width`/`height`, in frame
/// coordinates.
/// UNIT: pixels in frame coordinates; 4 bytes per pixel (BGRA).
///
/// The corner streaming spinner copies this box out of the frame, draws into it, and composites
/// it back at the same place (see `src/ui/preview_window/paint.rs::render_layered_preview_at`).
/// `src/ui/preview_window/loading_paint.rs::spinner_overlay_box` must equal what
/// `overlay_loading_spinner` draws and `copy_frame_box_into` copies.
#[derive(Clone, Copy)]
pub(super) struct FrameBox {
    pub(super) left: u32,
    pub(super) top: u32,
    pub(super) width: u32,
    pub(super) height: u32,
}

impl FrameBox {
    /// `width * height * 4` bytes (BGRA): scratch size for the box.
    pub(super) fn bytes(self) -> usize {
        self.width as usize * self.height as usize * 4
    }
}
