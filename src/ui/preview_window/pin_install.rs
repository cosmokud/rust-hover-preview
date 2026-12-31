//! Pinned-window media installs: `PinLoad` worker loads and answers, `swap_pinned_media` /
//! `install_pinned_media` (with `PinSwapHold` for held first frames and player handover),
//! refusal/failure marking, relayout (`PinRelayout`), and the pinned-window and cold-pin take-up
//! roads.

use super::pin_trace::note_pin_trace;
use super::*;

/// Published pinned-wait arc: `ms` since [`PIN_ARC_BASE`] at which the wait began (`PinArc::started`),
/// or `0` for no wait (`pin_arc_set` stores at least 1, so `0` is unambiguous).
///
/// WHY a global, not a `PinLoad` field: paints also run outside the loop tick (window messages
/// from caption hover call `render_layered_preview` directly), and a paint only needs to know
/// whether a wait is up and how far round it has come. The wait itself stays loop-owned
/// (`PinLoad`); written by `pin_arc_set`, read by `pin_arc_angle` and drawn by `paint_pin_spinner`
/// (`src/ui/preview_window/loading_paint.rs`).
pub(super) static PIN_ARC: AtomicU64 = AtomicU64::new(0);

/// Epoch for [`PIN_ARC`]: lazy first-touch `Instant`, so wait starts cross threads as `u64` ms
/// offsets (`Instant` cannot live in an atomic).
pub(super) static PIN_ARC_BASE: Lazy<Instant> = Lazy::new(Instant::now);

/// Install/pick coordination: in-flight file, last pick `(sequence, road)`, cold-pin debounce time.
struct PinInstallState {
    file_in_flight: Option<PathBuf>,
    pick: (u64, PickRoad),
    cold_pin_answered: Option<Instant>,
}

static PIN_INSTALL_STATE: Mutex<PinInstallState> = Mutex::new(PinInstallState {
    file_in_flight: None,
    pick: (0, PickRoad::Update),
    cold_pin_answered: None,
});

#[cfg(test)]
#[allow(dead_code)]
pub(super) fn reset_pin_install_state() {
    if let Ok(mut state) = PIN_INSTALL_STATE.lock() {
        state.file_in_flight = None;
        state.pick = (0, PickRoad::Update);
        state.cold_pin_answered = None;
    }
    crate::app::seam::publish_the_pin_file_in_flight(None);
}

/// Test seam for pin surface install/swap: forwards `box_` to `PinWindow::install_pin_surface`
/// (real impl ignores the box and calls `show_pinned_window`; `RecordedPinWindow` records it).
#[allow(dead_code)]
pub(super) fn install_pin_surface_on(window: &dyn PinWindow, box_: ScreenRegion) {
    window.install_pin_surface(box_);
}

/// Record the file the pin is loading (`None` clears), in-process and in the cross-process
/// `src/app/seam.rs::PIN_FILE_IN_FLIGHT` fingerprint (hash, not path: the Explorer hook asks
/// lock-free and cannot allocate).
///
/// Read by `src/shell/explorer_hook/pin_watch.rs` (offers no duplicate pick) and
/// `src/ui/preview_window/requests.rs::show_pinned_file`.
pub(super) fn note_the_pin_file_in_flight(path: Option<&Path>) {
    if let Ok(mut state) = PIN_INSTALL_STATE.lock() {
        state.file_in_flight = path.map(Path::to_path_buf);
    }

    crate::app::seam::publish_the_pin_file_in_flight(path);
}

/// File the pin has been asked for and is not showing yet, if any (in-process copy; cross-process
/// readers use `app::seam::pin_is_on_its_way_to`). `requests.rs::show_pinned_file` drops a duplicate
/// pick against it.
pub(super) fn pin_file_in_flight() -> Option<PathBuf> {
    PIN_INSTALL_STATE
        .lock()
        .ok()
        .and_then(|state| state.file_in_flight.clone())
}

/// How a pick reached the pin, for trace correlation only:
/// `Update` = pick with no walk step (listing click, key, cold pin);
/// `Walk` = a step of the pin's own playlist walk (`walk.is_some()` at the `event_loop.rs` pick
/// arms).
///
/// Written by `note_the_pick`; printed by `note_the_pick` / `swap_pinned_media` /
/// `install_pinned_media` trace lines.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PickRoad {
    Update,
    Walk,
}

impl PickRoad {
    /// Trace label: `PickUpdate` / `PickWalk`.
    pub(super) fn as_str(self) -> &'static str {
        match self {
            PickRoad::Update => "PickUpdate",
            PickRoad::Walk => "PickWalk",
        }
    }
}

/// Monotonic pick counter for trace correlation; `note_the_pick` takes the next number each call
/// (a box-wait pick notes once while awaiting its box and again when the retried pick starts its
/// load). `swap`/`install` trace lines for one load share a number via `the_pick`.
static PICK_SEQUENCE: AtomicU64 = AtomicU64::new(0);

/// Record `road` as the active pick with the next sequence number, trace it, and return the number.
pub(super) fn note_the_pick(road: PickRoad, path: &Path) -> u64 {
    let number = PICK_SEQUENCE.fetch_add(1, Ordering::SeqCst) + 1;
    if let Ok(mut state) = PIN_INSTALL_STATE.lock() {
        state.pick = (number, road);
    }
    note_pin_trace!(
        "pick {number} by {}: {} in flight",
        road.as_str(),
        pin_trace::path_name(path)
    );
    number
}

/// Last `(sequence, road)` set by `note_the_pick`; `(0, PickRoad::Update)` if the lock is poisoned.
pub(super) fn the_pick() -> (u64, PickRoad) {
    PIN_INSTALL_STATE
        .lock()
        .map(|state| state.pick)
        .unwrap_or((0, PickRoad::Update))
}

/// Apply a loaded `PinAnswer` to a pinned window: `PinSwap::Ready(file)` installs now,
/// `PinSwap::Holding` keeps the standing file/box until a first frame or player handover lands,
/// `PinSwap::Refused` means no preview (`refuse_pinned_media` steps the walk or queues the mark).
///
/// Runs on the preview thread and does everything that cannot run on the worker:
/// `subtitle_files::keep_extraction_for` for the incoming film, PDF viewer take-down/navigation
/// (`take_the_pinned_media_down_for_a_swap`), WebView2 navigation/hide (`webview_preview::show` /
/// `hide`), native-engine playback (`video_player::play`), external player start
/// (`start_video_playback`: ffplay/mpv for `Video`, f3d for `Model`) and sound start
/// (`start_audio_playback_at`: native engine or FFmpeg per `playing_player`).
///
/// `media == None` -> `Refused` (unreadable/cloud-only/empty decode).
///
/// Holding:
/// - `MediaType::NativeVideo`: started with `video_player::play`; `is_playing()` false ->
///   take-down + `Refused`; else `Holding` until the engine draws. WHY: installing the dark-gray
///   placeholder instead would flash it until the engine's first frame, a tick or more away.
/// - `player_coming` (`pinned_player_is_coming`) and `keeping_the_picture`
///   (`pin_film_host::the_picture_stands_to_keep`): the outgoing hosted film keeps drawing
///   (paused in place via `mpv_ipc::set_paused` when `on_the_band != 0`), then is retired by
///   `retire_replaced_player` once the incoming player is up; `Holding` makes the box change
///   hands together with the picture (`PinSwapHold`). WHY: `the_thumbnail_box` crops/fills the
///   host to the box shape, so resizing onto the old frame would keyhole or stretch it.
/// - no picture kept: `take_the_pinned_media_down_for_a_swap` first (`showing` = `pinned_path()`,
///   `coming` = the new path, so a browser can be navigated rather than closed; a collapsed pin
///   skips the take-down), then the file installs via `install_pinned_media` like a first pin.
///
/// A load that lasts past `spinner_delay_ms` paints `PinArc` over the pin's media (`PinLoad`,
/// `paint_pin_spinner`) instead of freezing the window.
pub(super) fn swap_pinned_media(answer: PinAnswer) -> PinSwap {
    let PinAnswer {
        path,
        update,
        media,
        walk,
        arc,
    } = answer;

    let content = update.content;
    let volume = update.volume;
    let width = (content.2 - content.0).max(1);
    let height = (content.3 - content.1).max(1);

    // Trace: this swap line carries the pick sequence + road of the press that caused it
    // (`PickRoad`, `note_the_pick`).
    let (pick, road) = the_pick();
    note_pin_trace!(
        "swap {pick} by {} for {}",
        road.as_str(),
        pin_trace::path_name(&path)
    );

    // No frame -> refusal: the walk steps over the file, or the mark replaces what is standing
    // when the walk is spent (`refuse_pinned_media`).
    let Some(media) = media else {
        return PinSwap::Refused { path, walk };
    };

    let mut file = PinInstallable {
        path,
        update,
        media,
        audio: None,
        walk,
    };

    // Keep only the extraction for this file: a running pass for the outgoing film is marked
    // dropped (killed within one extraction poll, private `EXTRACTION_POLL_MS` in
    // `src/ui/preview_window/subtitle_files.rs`), while a running extraction for this same file
    // stays (a pin taken up over a hover's own extraction relies on it).
    subtitle_files::keep_extraction_for(Some(&file.path));

    // How the standing media is replaced depends on whether an external player is started for
    // this file (`pinned_player_is_coming`) and whether a hosted picture stands:
    // - keeping_the_picture: leave the outgoing player running (mpv paused in place when piped)
    //   and retire it only after the incoming player starts; return `Holding` below so box +
    //   picture swap together.
    // - native video: `stop_pinned_player`, then `Holding` below while the engine draws.
    // - every other kind: take the standing media down first, because the incoming file paints
    //   itself as soon as this returns and a running player behind it would play over it.
    let player_coming = pinned_player_is_coming(file.media.media_type, &file.path);
    // The picture to keep is what the standing host registration draws, not what `VIDEO_PID` or
    // the newest launched pid names: during a step's wait the newest pid is a replacement that has
    // not drawn yet while the registration still draws the old film
    // (`pin_film_host::the_picture_stands_to_keep`). A pid-based read would keep nothing and leave
    // the player really on screen to be ended by nothing.
    let keeping_the_picture = player_coming && pin_film_host::the_picture_stands_to_keep();
    // Player whose window the standing registration draws: held paused, then retired once the
    // incoming film takes the host over (`pin_film_host::the_player_on_the_band`). `0` = a still
    // of an already-ended player (nothing to hold).
    let on_the_band = pin_film_host::the_player_on_the_band();
    if keeping_the_picture && on_the_band != 0 {
        // Pause the kept picture where it stands: mpv would otherwise draw later frames during
        // the incoming file's wait instead of freezing on the frame the user stepped away from.
        // No-op for a player without an IPC pipe (`mpv_ipc::set_paused`).
        mpv_ipc::set_paused(on_the_band, true);
    }
    if file.media.media_type.is_native_video() {
        stop_pinned_player();
    } else if !keeping_the_picture {
        // Both names because the pin is still on the outgoing file (`pinned_path()`):
        // `take_the_pinned_media_down_for_a_swap` passes them to `take_down_pinned_media` to decide
        // whether a browser is navigated rather than taken down. Collapsed pins skip the take-down.
        let showing = pinned_path().unwrap_or_else(|| file.path.clone());
        take_the_pinned_media_down_for_a_swap(&showing, &file.path);
    }

    if file.media.media_type.is_engine() {
        // Engine kinds (SVG/HTML/font specimen) draw in the shared WebView2 window: `show`
        // navigates the existing engine thread to the new file/box, not a fresh browser
        // (`restore_pin` asks it the same way).
        webview_preview::show(
            &file.path,
            webview_preview::Area {
                x: content.0,
                y: content.1,
                width,
                height,
            },
            engine_background(&file.path),
        );
    } else {
        // Non-engine kinds draw in this window here; hide the browser so a page left from a
        // previous document cannot stand over the new frame.
        webview_preview::hide();
    }

    if file.media.media_type.is_native_video() {
        // Native video: start the media engine before installing, as a hover does; a file it
        // refuses is `Refused` (walk steps over) rather than a box of placeholder pixels.
        let (video_width, video_height) = (file.media.current_width(), file.media.current_height());
        video_player::play(
            &file.path,
            video_width,
            video_height,
            volume,
            probed_picture(&file.path, video_width, video_height),
            pin_video_loops(&file.path),
        );

        if !video_player::is_playing() {
            // Engine refused the file (`is_playing()` false): no wait and no keep; take the
            // standing file down as before the hold existed (a collapsed bubble skips it via
            // `take_the_pinned_media_down_for_a_swap`) and refuse.
            let showing = pinned_path().unwrap_or_else(|| file.path.clone());
            take_the_pinned_media_down_for_a_swap(&showing, &file.path);
            return PinSwap::Refused {
                path: file.path,
                walk: file.walk,
            };
        }

        // Hold instead of installing: the loaded buffer is the engine's placeholder (right size,
        // not opaque; `take_native_video_frame` copies real frames into it on later ticks). Keep
        // the standing file/frame on screen and keep the loop's per-tick native take off it —
        // that take would write the new film into the old file's buffer at the old size
        // (`PinSwapHold`). `arc` carries into the hold so the wait stays painted over the old file.
        return PinSwap::Holding(PinSwapHold {
            file,
            arc,
            started: Instant::now(),
        });
    }

    if player_coming {
        // External player road (`Video` -> ffplay/mpv, `Model` -> f3d). A player that will not
        // start is `Refused` below; the pin keeps what it has.
        // Sweep the standing FFmpeg player first unless it is the kept picture: a survivor (dropped
        // handle, unconfirmed kill) would play over the replacement (`kill_stray_video_process`,
        // same sweep as `audio_engine::start_audio_playback_at`). `VIDEO_PID` is what the sweep
        // acts on and still names the kept picture until this start overwrites it, so a kept
        // picture must not be swept.
        if !keeping_the_picture {
            kill_stray_video_process();
        }

        // Start with the new file's own chosen subtitle track (`video_subtitles(path).chosen()`),
        // the same value the post-install take-up writes to `PinTransport::subtitle`, so player
        // and bar agree from the first frame instead of after the first seek.
        let Some(process) = start_video_playback(
            &file.path,
            content.0,
            content.1,
            width,
            height,
            0.0,
            false,
            volume,
            video_subtitles(&file.path).chosen(),
            Some(file.media.media_type),
        ) else {
            // Launch failed (`None`): nothing of the new file is shown; `Refused` steps the walk
            // over it (`refuse_pinned_media`). A kept picture this call paused resumes playing,
            // and the step's TOPMOST band hold is released with no picture coming to take it.
            if keeping_the_picture && on_the_band != 0 {
                mpv_ipc::set_paused(on_the_band, false);
            }
            // SAFETY: preview-loop thread; releases only a step's band hold and re-places the pin's own window.
            unsafe { pin_lifecycle::give_the_step_band_back() };
            return PinSwap::Refused {
                path: file.path,
                walk: file.walk,
            };
        };

        // Retire (do not end) the player whose picture is being kept: it keeps drawing on the host
        // until the incoming source takes the registration over (`retire_replaced_player`,
        // `pin_film_thumbnail::hand_the_picture_over`). `on_the_band` is that player; `VIDEO_PID`
        // may name a step's replacement that has not drawn yet.
        if keeping_the_picture && on_the_band != 0 {
            retire_replaced_player(on_the_band, process.id());
        }

        file.media.video_process = Some(process);

        // Hold the box with the picture: the host registration crops the standing frame to the
        // box shape (`the_thumbnail_box`), so resizing before the incoming source is on the host
        // would keyhole or stretch the old film into the new shape. Return `Holding`; box and
        // picture change hands together (`PinSwapHold`, `pin_film_thumbnail::hand_the_picture_over`).
        //
        // Only when a picture is kept: after a take-down the band is empty, so the file installs at
        // the new box at once (no old frame for the box to be the wrong shape for).
        if keeping_the_picture {
            return PinSwap::Holding(PinSwapHold {
                file,
                arc,
                started: Instant::now(),
            });
        }

        let _ = arc;
        return PinSwap::Ready(file);
    }

    // Sound: start position from the pin's own `Pin Mode Audio Seek`
    // (`current_pin_mode_audio_seek`, not the hover's `audio_seek`), using the probed length when
    // known (`audio_seek::start_position`). Unknown length + Middle/Random starts at 0 and records
    // the pending share in `SwappedAudio::share` for the first tick a player reports duration.
    // Level is the plan's `volume` (this pin's own `PinVolume`, same as the film road above).
    // A player that will not start (`start_audio_playback_at` false) is `Refused`; unlike the
    // hover load path, which hides the window and clears the media, the pin keeps its file and
    // the walk steps over this one.
    if file.media.media_type.is_audio() {
        let seek = current_pin_mode_audio_seek();
        let length = audio_track::playable(&file.path).and_then(|track| track.duration);
        let start = audio_seek::start_position(&file.path, seek, length);

        if !start_audio_playback_at(&file.path, &mut file.media, start, volume) {
            return PinSwap::Refused {
                path: file.path,
                walk: file.walk,
            };
        }

        // Native-engine sound (`video_process` None; FFmpeg sets it): seek to this swap's start.
        // Needed for the same-file fast path in `start_audio_playback_at`, which returns true
        // without restarting or seeking, so the bar restarts rather than continuing the old pass.
        if file.media.video_process.is_none() {
            video_player::seek(start);
        }

        // FFmpeg app-clock origin (`audio_clock`): `Some` only when FFmpeg's process exists
        // (`video_process`); native-engine sounds leave it `None` and are timed from the engine's
        // own position (`video_player::position`).
        let started = file.media.video_process.is_some().then(Instant::now);

        file.audio = Some(SwappedAudio {
            started,
            from: start,
            share: (start == 0.0
                && matches!(seek, AudioSeek::Middle | AudioSeek::Random)
                && length.is_none())
            .then_some(seek),
        });

        return PinSwap::Ready(file);
    }

    PinSwap::Ready(file)
}

/// Whether an external player will be started for this file by a swap:
/// `Video` -> `video_route(path)` is `Ffplay` or `Mpv`; `Model` -> `f3d_render::available()`;
/// all other kinds false.
///
/// WHY ask the route, not FFmpeg's install alone: on an mpv-only machine a film starts as mpv, so
/// a machine-wide "no FFmpeg" answer would take the no-player road while mpv was about to start;
/// `VideoRoute::MediaEngine` draws in-process (no external player) and `NoPreview` starts none.
/// Asked once per swap and reused for both keeping the picture and taking the standing media down
/// (`swap_pinned_media`), so the two decisions cannot disagree.
pub(super) fn pinned_player_is_coming(media_type: MediaType, path: &Path) -> bool {
    match media_type {
        MediaType::Video => matches!(video_route(path), VideoRoute::Ffplay | VideoRoute::Mpv),
        // Model: f3d's own window is shown through the pin's host on every road, so a player is
        // coming exactly when the f3d viewer is available (`f3d_player`).
        MediaType::Model => f3d_render::available(),
        _ => false,
    }
}

/// Whether FFmpeg's player (`ffplay.exe`) is usable on this machine:
/// `codecs::ffplay_available()`, overridable in tests via `stand_ffplay_in`.
///
/// WHY a wrapper: the no-FFmpeg arm cannot be reached on a machine that has FFmpeg, so tests must
/// stand the installs in; a test that also depends on the configured engine choice stands that in
/// too (`stand_video_engine_in`).
pub(super) fn ffplay_is_here() -> bool {
    #[cfg(test)]
    if let Some(answer) = ffplay_stand_in() {
        return answer;
    }

    codecs::ffplay_available()
}

/// Whether mpv is usable on this machine: `codecs::mpv_available()`, overridable in tests via
/// `stand_mpv_in`.
///
/// WHY a wrapper (same as `ffplay_is_here`): mpv routes must be testable on machines without mpv.
/// The stand-in covers only the machine's installs; a test needing mpv to win the route must also
/// stand the configured engine choice in (`stand_video_engine_in`), or the run's `config.ini`
/// decides.
pub(super) fn mpv_is_here() -> bool {
    #[cfg(test)]
    if let Some(answer) = mpv_stand_in() {
        return answer;
    }

    codecs::mpv_available()
}

/// Set or clear (`None`) the test stand-in for [`mpv_is_here`]; process-wide slot, restore after
/// the test.
#[cfg(test)]
pub(super) fn stand_mpv_in(answer: Option<bool>) {
    if let Ok(mut held) = MPV_STAND_IN.lock() {
        *held = answer;
    }
}

/// Test stand-in for [`mpv_is_here`] (`None` when unset or lock poisoned).
#[cfg(test)]
fn mpv_stand_in() -> Option<bool> {
    MPV_STAND_IN.lock().ok().and_then(|held| *held)
}

/// Test slot backing `stand_mpv_in` / `mpv_stand_in`.
#[cfg(test)]
static MPV_STAND_IN: Mutex<Option<bool>> = Mutex::new(None);

/// Test stand-in for [`ffplay_is_here`] (`None` when unset or lock poisoned).
#[cfg(test)]
fn ffplay_stand_in() -> Option<bool> {
    FFPLAY_STAND_IN.lock().ok().and_then(|held| *held)
}

/// Set or clear (`None`) the test stand-in for [`ffplay_is_here`]; process-wide slot, restore
/// after the test.
#[cfg(test)]
pub(super) fn stand_ffplay_in(answer: Option<bool>) {
    if let Ok(mut held) = FFPLAY_STAND_IN.lock() {
        *held = answer;
    }
}

/// Test slot backing `stand_ffplay_in` / `ffplay_stand_in`.
#[cfg(test)]
static FFPLAY_STAND_IN: Mutex<Option<bool>> = Mutex::new(None);

/// Clock inputs for a sound swapped into a pin, installed into the loop's `audio_*` locals.
/// `started`: FFmpeg app-clock origin (`None` for the native engine, which reports its own
/// position); `from`: start second; `share`: deferred `Middle`/`Random` seek for an unknown length
/// (resolved on the first tick `audio_clock` reports a duration; see `audio_clock`).
pub(super) struct SwappedAudio {
    pub(super) started: Option<Instant>,
    pub(super) from: f64,
    pub(super) share: Option<AudioSeek>,
}

/// Loop locals a pinned-window install writes, borrowed for one `install_pinned_media` call.
///
/// WHY a struct of borrows: an install scatters writes across loop locals because each is a fact
/// some other part of the tick reads (player window box, shown hover record, sound-card clock,
/// next `PreviewMessage::Pin` request). Bundling names the whole of what a swap reaches out of the
/// loop — `install_pinned_media`'s own arguments cannot show that a swap rewrites much of the loop.
///
/// Built by `pin_install()` in field order rather than written as a struct literal at the call
/// site, so the list is one list. Both swap outcomes (`PinSwap::Ready` on the answer tick, and a
/// `PinSwapHold` settled on a later tick) run through the same install, so a film reached by
/// pressing Next installs exactly like a listing pick (`PinSwapHold`).
pub(super) struct PinInstall<'a> {
    /// The walk a refused file is stepped on from (`pin_step_off`), and the pin's held walk
    /// updated via `install_walk(held, walk, path)` when this file is installed.
    pub(super) walk: &'a mut Option<PinStep>,
    /// Slot for the failure mark `show_pin_failure` queues when a refusal leaves no walk; caller
    /// skips queueing while a load is already in flight.
    pub(super) load: &'a mut Option<PinLoad>,
    /// When the current file's external player started: `Some` only for `MediaType::Video`, used
    /// by `pin_media_failed_before_a_frame` (`PIN_PLAYER_GIVE_UP`) to tell a refused file from a
    /// film that ended; `None` for every other kind (native video, f3d models, in-app kinds).
    pub(super) player_started: &'a mut Option<Instant>,
    /// FFmpeg sound clock origin (`None` = native-engine sound, which reports its own position);
    /// see `audio_clock`.
    pub(super) audio_started: &'a mut Option<Instant>,
    /// Seconds into the file the sound's player was started (`from` in `audio_clock`).
    pub(super) audio_start_offset: &'a mut f64,
    /// Deferred `Middle`/`Random` seek for an unknown length; resolved on the first tick
    /// `audio_clock` reports a duration (`audio_seek::start_position`).
    pub(super) audio_share_seek: &'a mut Option<AudioSeek>,
    /// Seconds a key holds a pinned sound at (`None` = not held); install always writes `None` —
    /// a hold belongs to the replaced file.
    pub(super) audio_paused: &'a mut Option<f64>,
    /// Last card repaint instant; set to `Instant::now()` so the new card paints at the next
    /// cadence check instead of waiting out the old cadence.
    pub(super) audio_repaint_at: &'a mut Instant,
    /// DPI the sound card is painted at (`PinUpdate::dpi`).
    pub(super) audio_card_dpi: &'a mut u32,
    /// Name marquee scroll state built at the new media's width (`audio_preview::NameScroll::of`).
    pub(super) audio_name_scroll: &'a mut Option<audio_preview::NameScroll>,
    /// Facts-line marquee scroll state at the same width (`audio_facts_marquee` ->
    /// `audio_preview::facts_scroll`).
    pub(super) audio_facts_scroll: &'a mut Option<audio_preview::NameScroll>,
    /// Player window box `(x, y, w, h)` in screen px while pinned: the pin's media band, re-asserted
    /// each tick.
    pub(super) video_pos: &'a mut (i32, i32, i32, i32),
    /// File an external player started by this app is playing (`MediaType::Video` only); gates the
    /// `video_start` reveal (drops a stale start) and names the film for topmost re-placement.
    pub(super) current_video_path: &'a mut Option<PathBuf>,
    /// `HoverSession::current_show`: set to the installed file's `Show` so shown-path readers
    /// (audio clock/pass ends, settings replay, `pin_what_is_on_screen`, kind-switch checks) follow
    /// the pin's file.
    pub(super) current_show: &'a mut Option<PreviewMessage>,
    /// Pin's own next-tick request: `PreviewMessage::Pin { path, rect: content, arriving: false }`,
    /// the take-up of what this install wrote.
    pub(super) request: &'a mut Option<PreviewMessage>,
}

/// Bundle the loop locals a swap writes into `PinInstall`; arguments mirror struct field order
/// one-to-one. Nothing is read or copied: each is a `&mut` borrow of a local that outlives the
/// call, and the borrow ends with it (see `PinInstall`).
#[allow(clippy::too_many_arguments)]
pub(super) fn pin_install<'a>(
    walk: &'a mut Option<PinStep>,
    load: &'a mut Option<PinLoad>,
    player_started: &'a mut Option<Instant>,
    audio_started: &'a mut Option<Instant>,
    audio_start_offset: &'a mut f64,
    audio_share_seek: &'a mut Option<AudioSeek>,
    audio_paused: &'a mut Option<f64>,
    audio_repaint_at: &'a mut Instant,
    audio_card_dpi: &'a mut u32,
    audio_name_scroll: &'a mut Option<audio_preview::NameScroll>,
    audio_facts_scroll: &'a mut Option<audio_preview::NameScroll>,
    video_pos: &'a mut (i32, i32, i32, i32),
    current_video_path: &'a mut Option<PathBuf>,
    current_show: &'a mut Option<PreviewMessage>,
    request: &'a mut Option<PreviewMessage>,
) -> PinInstall<'a> {
    PinInstall {
        walk,
        load,
        player_started,
        audio_started,
        audio_start_offset,
        audio_share_seek,
        audio_paused,
        audio_repaint_at,
        audio_card_dpi,
        audio_name_scroll,
        audio_facts_scroll,
        video_pos,
        current_video_path,
        current_show,
        request,
    }
}

/// Install `file` into the pinned window: the single install road for every swap.
///
/// Both swap outcomes land here: `PinSwap::Ready` on the tick the swap settles, and a settled
/// `PinSwapHold` (`settle_pin_swap` -> `PinSwap::Ready`) on the tick its first frame or player
/// handover arrives. Everything that makes "the pin is showing this file now" true for the rest
/// of the loop is written here once (`PinInstall`), never in two drifting copies.
///
/// ORDER: `reconcile_swap_take_up` -> pick trace + clear in-flight -> `pin_arc_set(None)` ->
/// pin walk/path/info + published pinned path -> `close_pin_volume` -> sound clock/marquees ->
/// `video_pos` / `current_video_path` / `player_started` -> scrub/index -> `CURRENT_MEDIA` ->
/// taskbar mirror -> `current_show` -> `PreviewMessage::Pin` request. The request is last so the
/// take-up it triggers reads loop state that already agrees with the window (it carries only path
/// + rect).
pub(super) fn install_pinned_media(install: PinInstall<'_>, file: PinInstallable) {
    let install_at = Instant::now();
    let PinInstallable {
        path,
        update,
        media,
        audio,
        walk,
    } = file;
    let PinUpdate { content, dpi, .. } = update;

    // Drop state belonging to the outgoing file before writing this file's: pin box request,
    // frame-hold/drag aims, scrub/index frames, superseded relaunch (`reconcile_swap_take_up`).
    reconcile_swap_take_up();

    // The file is now on screen, so nothing is in flight: clear the in-process state and the seam
    // fingerprint (`PIN_FILE_IN_FLIGHT`) so a later pick of this file is not dropped.
    let (pick, road) = the_pick();
    note_pin_trace!(
        "install {pick} by {}: {}",
        road.as_str(),
        pin_trace::path_name(&path)
    );
    note_the_pin_file_in_flight(None);

    // Wait over: clear the published arc (`pin_arc_set(None)`) — a leftover arc paints a spinner
    // for a question nobody is asking.
    pin_arc_set(None);

    // Walk/path/facts go on the pin itself (`PinUp::walk`, `pin.path`, `pin.info`), not loop
    // locals: the walk is the pin's session (next press, film end, sound end all step it), an
    // engine that never draws later fails with this walk to step on, and `step_pinned_file` reads
    // the pin's own path. `install_walk` keeps the incoming walk, or the held playlist when the
    // picked file is in its folder.

    // Caption facts for the just-installed file: the swap never runs a take-up (which normally
    // fills `pin.info`), so read directory facts and panel info here (`HoverFacts::read`,
    // `capture_pin_info_for_panel`).
    let media_type = media.media_type;
    let hover = HoverFacts::read(&path);
    let info = capture_pin_info_for_panel(
        &path,
        Some(&hover),
        Some(media_type),
        verbose_mode_wanted(),
        current_pin_info_panel_mode(),
    );

    if let Some(mut state) = pin_state() {
        if let Some(held) = state.walk_mut() {
            *held = install_walk(held.take(), walk, &path);
        }
        if let Some(pin) = state.pin_mut() {
            pin.path = path.clone();
            pin.info = info;
            // Publish the visible pin's path for cross-process readers
            // (`seam::publish_the_pinned_path`); done here because `install_pinned_media`
            // mutates `pin.path` before the queued `PreviewMessage::Pin` take-up runs
            // (`take_up_pinned_window_with_facts`, queued in
            // `src/ui/preview_window/event_loop.rs`), so the publish must happen now.
            crate::app::seam::publish_the_pinned_path(Some(pin.path.as_path()));
        }
    }

    // Close a volume popup left open over the outgoing file's box (`close_pin_volume`; the loop's
    // `PreviewMessage::PinBox` arm in `event_loop.rs` closes it on a box change too).
    close_pin_volume();

    // Sound: fill the loop's clock locals and both marquees the way the hover load path does
    // (`audio_clock`); marquee width is the new card's own width (`media.current_width()`).
    if let Some(start) = audio {
        let card_width = media.current_width();

        *install.audio_started = start.started;
        *install.audio_start_offset = start.from;
        *install.audio_share_seek = start.share;
        // Incoming sound is never held: a hold belongs to the replaced file (`audio_paused = None`).
        *install.audio_paused = None;
        *install.audio_repaint_at = Instant::now();
        *install.audio_card_dpi = dpi;
        *install.audio_name_scroll = Some(audio_preview::NameScroll::of(
            &audio_preview::name_of(&path),
            card_width,
            dpi,
            current_audio_options(),
        ));
        // Facts marquee, measured against the room the clock leaves (`audio_facts_marquee` ->
        // `audio_preview::facts_scroll`).
        let (elapsed, duration) = audio_clock(&path, start.started, start.from, None);
        *install.audio_facts_scroll =
            audio_facts_marquee(&path, elapsed, duration, card_width, dpi);
    }

    // Player window box = the pin's media band (screen px `x, y, w, h`); the tick's re-assertion
    // and topmost checks read it.
    *install.video_pos = (
        content.0,
        content.1,
        content.2 - content.0,
        content.3 - content.1,
    );
    *install.current_video_path = match media.media_type {
        MediaType::Video => Some(path.clone()),
        _ => None,
    };
    // External-player failure clock: `Some` only for `MediaType::Video`
    // (`pin_media_failed_before_a_frame`).
    *install.player_started = (media.media_type == MediaType::Video).then(Instant::now);

    // Keep the decoded run so a scrub-back drag is served without re-walking the file
    // (`pin_scrub`).
    if media.media_type.is_animation() {
        pin_scrub::remember(&path, &media.frames);
    }
    // Indexed pictures (GIF/APNG/WebP only, `is_an_indexed_picture`) get a background full-run
    // index at the loaded frame size for instant track-drag frames (`pin_index`); a box change
    // re-asks on its own road.
    //
    // Guard the whole-file `animation_frames::timeline` walk with `is_an_indexed_picture`: that
    // walk reads the file to the decode budget before knowing the frame count (measured 4.3 s for
    // a cold 1080p episode on the drawing thread), useless for films; HEIF/JXL sequences are held
    // whole by the engine (`pin_index::start` also rejects them).
    if is_an_indexed_picture(Some(media.media_type)) {
        if let Some(total) =
            crate::formats::animation_frames::timeline(&path).map(|run| run.frames())
        {
            pin_index::start(
                &path,
                media.media_type,
                total,
                (media.current_width(), media.current_height()),
            );
        }
    }
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }
    // Refresh/invalidate the cached taskbar still so a collapsed/minimized pin never shows a stale
    // aspect (`pin_taskbar_mirror::invalidate_or_refresh_pin_picture`).
    pin_taskbar_mirror::invalidate_or_refresh_pin_picture();

    // Record this file as the shown hover (`HoverSession::current_show`): audio pass ends/clock,
    // settings replay, kind-switch checks and `pin_what_is_on_screen` read it via `shown_path()`.
    *install.current_show = Some(PreviewMessage::Show(
        path.clone(),
        content.0,
        content.1,
        None,
    ));

    *install.request = Some(PreviewMessage::Pin {
        path,
        rect: content,
        // Swap install = file stepping onto a pin already up (`arriving: false`); only the pin
        // key's request (`pin_what_is_on_screen`) sets `true`. `the_pin_takes_the_file_up` refuses
        // a non-arriving install when the pin ended mid-load.
        arriving: false,
    });

    // Trace installs >= 100 ms: install runs on the drawing tick, so pair this with the loop's
    // tick trace split (`event_loop.rs`: `tick_at` -> `swap_at` -> now) to see which half cost the
    // wait.
    if install_at.elapsed().as_millis() >= 100 {
        note_pin_trace!("install took {}ms", install_at.elapsed().as_millis());
    }
}

/// Handle `PinSwap::Refused` (no preview): step the walk to its next file, or queue the failure
/// mark when the walk is spent and no load is in flight.
///
/// Refusals come from `swap_pinned_media`: `None` media, a native engine that would not start, a
/// film/model player that would not launch, or a sound whose player would not start. Clears the
/// published arc and in-flight file first; `pin_step_off` stores the next walk into `install.walk`
/// (only if the walk has a next file); if no walk remains and `install.load` is `None`,
/// `show_pin_failure` queues `PinLoad::answered` (a collapsed pin gets no mark:
/// `pin_failure_plan()` returns `None`).
///
/// Not the held-swap give-up road: an abandoned hold settles as `PinSwap::Ready`, and
/// `pin_media_failed_before_a_frame` handles a player that never drew.
///
/// `install.load` is not overwritten while a load is in flight: that load's read/decode is unpaid
/// work for a window about to show its file (`show_pin_failure`).
pub(super) fn refuse_pinned_media(install: PinInstall<'_>, path: PathBuf, walk: Option<PinStep>) {
    pin_arc_set(None);

    // Nothing is in flight for this file any more: the pin keeps what it has, and a later pick of
    // the same file is a new press, not a duplicate (`PIN_FILE_IN_FLIGHT`,
    // `pin_file_in_flight()`).
    note_the_pin_file_in_flight(None);

    pin_step_off(walk, install.walk);

    if install.walk.is_none() && install.load.is_none() {
        show_pin_failure(&path, install.load);
    }
}

/// A file a pinned window is loading, and the wait it is.
///
/// A hover load has `PendingLoad` (spinner at the pointer, generation matching for pointer
/// motion); a pin has none of that — the file was picked or stepped, not hovered. What a pin
/// needs is still a visible wait: the load runs on a worker (`pin_media_load`), the window keeps
/// its current file, and after `PinArc::spinner_delay` the arc paints over the pin's media
/// (`paint_pin_spinner`).
///
/// Keeps the picked plan (`update`), walk (`walk`) and arc (`arc`) because the answer is taken up
/// a tick or more later (`take_pin_load`); a `None` media answer is refused and the file stepped
/// off via `walk` (`PinStep`).
pub(super) struct PinLoad {
    pub(super) path: PathBuf,
    /// Plan the pick was made with (media box, dpi, display height, pin level; `PinUpdate`),
    /// stored rather than recomputed so load and answer cannot disagree.
    pub(super) update: PinUpdate,
    /// Arc painted while this load runs (start may be carried from a box wait; see `PinArc`).
    pub(super) arc: PinArc,
    /// Worker's answer receiver, read non-blocking by `take_pin_load`.
    pub(super) answer: Receiver<Option<MediaData>>,
    /// Walk this load is a step of; stepped on if the file cannot be shown (`refuse_pinned_media`).
    pub(super) walk: Option<PinStep>,
    /// Stop-flag guard for the decode, set on drop unless disarmed (`PinLoadCancel`).
    pub(super) cancel: Option<PinLoadCancel>,
}

/// Drop guard that stops a pinned-window decode when its wait is abandoned: an unanswered wait's
/// media would otherwise keep decoding (animated pictures) or park in
/// `animated::await_frame_queue_room` behind a queue nobody drains (`PinLoad`).
///
/// Drop covers every exit — window closed mid-load, newer pick replacing the load, a swap landing
/// first — without callers having to clear a flag; `disarm` is the answer-taken path.
pub(super) struct PinLoadCancel(Option<Arc<AtomicBool>>);

impl PinLoadCancel {
    pub(super) fn new(cancel: Arc<AtomicBool>) -> Self {
        Self(Some(cancel))
    }

    /// Release the flag without setting it: a taken-up answer's media owns the same flag as its
    /// stream cancel, so setting it here would stop the file just decoded (`take_pin_load`,
    /// `pin_media_load`).
    pub(super) fn disarm(mut self) {
        self.0.take();
    }
}

impl Drop for PinLoadCancel {
    fn drop(&mut self) {
        if let Some(cancel) = self.0.take() {
            cancel.store(true, Ordering::Release);
        }
    }
}

impl PinLoad {
    /// Start the worker load for a picked file and return the `PinLoad` wait.
    ///
    /// The answer comes back on a channel and is installed by the loop thread that owns the
    /// window and everything in it (`take_pin_load`). Width/height come from `update.content`
    /// (min 1 px); `PreviewScale::FitToScreen`, resume frame 0, `remember = true` (`pin_media_load`).
    pub(super) fn start(path: &Path, update: PinUpdate, walk: Option<PinStep>) -> Self {
        let width = (update.content.2 - update.content.0).max(1) as u32;
        let height = (update.content.3 - update.content.1).max(1) as u32;
        // New file: resume at frame 0 — no place from the outgoing file carries over
        // (`pin_media_load`).
        let cancel = Arc::new(AtomicBool::new(false));
        let answer = pin_media_load(
            path,
            width,
            height,
            update.dpi,
            update.screen_height,
            PreviewScale::FitToScreen,
            0,
            Arc::clone(&cancel),
            true,
        );

        PinLoad {
            path: path.to_path_buf(),
            arc: PinArc::new(),
            update,
            answer,
            walk,
            cancel: Some(PinLoadCancel::new(cancel)),
        }
    }

    /// A `PinLoad` that has already answered, for the failure mark (`show_pin_failure`).
    ///
    /// Channel is pre-filled with `Some(unplayable_media(size))` and `cancel: None` — no thread,
    /// no decode behind a cross. `take_pin_load`'s `try_recv` answers at once, so one queued
    /// before the tick's `settle_pin_swap` (the tick-start `pin_media_failed_before_a_frame` check
    /// in `event_loop.rs`) installs the same tick, before `pin_command_request` asks
    /// `pin_media_is_alive`; one queued later (`refuse_pinned_media`) waits for the next tick.
    pub(super) fn answered(path: &Path, update: PinUpdate) -> Self {
        let (answer, answers) = channel();
        let _ = answer.send(Some(unplayable_media((
            (update.content.2 - update.content.0).max(1) as u32,
            (update.content.3 - update.content.1).max(1) as u32,
        ))));

        PinLoad {
            path: path.to_path_buf(),
            arc: PinArc::new(),
            update,
            answer: answers,
            walk: None,
            // No decode behind a failure mark: no cancel guard.
            cancel: None,
        }
    }
}

/// Painted wait-arc state: when the wait began, the delay before the arc first shows, and when it
/// was last turned.
///
/// Due rule (`due`): before any turn, `started.elapsed() >= spinner_delay` (the hover's clamped
/// `spinner_delay_ms`, read by `load_spinner_delay`); after a turn, elapsed-since-turn `>=
/// SPINNER_TURN_MS` (33 ms, the same cadence as `MediaData::update_loading_frame` for
/// `MediaType::Loading`). Measuring from the last turn makes the delay expiry paint once, not
/// every tick until the cadence catches up.
pub(super) struct PinArc {
    pub(super) started: Instant,
    pub(super) spinner_delay: Duration,
    /// Time of the last turn; `None` until the arc has been published (`due` then `spun`).
    pub(super) turned: Option<Instant>,
}

impl PinArc {
    pub(super) fn new() -> Self {
        PinArc {
            started: Instant::now(),
            spinner_delay: load_spinner_delay(),
            turned: None,
        }
    }

    pub(super) fn due(&self) -> bool {
        match self.turned {
            None => self.started.elapsed() >= self.spinner_delay,
            Some(turned) => turned.elapsed() >= Duration::from_millis(u64::from(SPINNER_TURN_MS)),
        }
    }

    /// Record a turn: `due` next answers true after one `SPINNER_TURN_MS` (33 ms).
    pub(super) fn spun(&mut self) {
        self.turned = Some(Instant::now());
    }
}

/// Poll interval for `wait_for_the_whole_document`, UNIT: ms.
/// WHY: the conversion runs on the engine's worker thread and publishes into the document
/// cache; each poll is a cheap artifact/refusal check, and 100 ms bounds the lag before the
/// waiting load proceeds once the artifact lands or is refused.
const WHOLE_PDF_POLL: Duration = Duration::from_millis(100);

/// Block a pin load's thread until the whole document owed for `path` is present or refused;
/// `true` means the load may proceed, `false` means it was cancelled.
///
/// CONTRACT: gated by `pdf_viewer::whole_pdf_is_owed(path, the_pinned_document_is_full())`
/// (the pin's own document mode, not the tray setting). While true: the first pass calls
/// `pdf_viewer::request_the_whole_pdf(path)` once (the engine worker converts off-thread), then
/// polls `whole_pdf_is_owed` every `WHOLE_PDF_POLL`. Once false, `load_media` decides the
/// outcome: landed artifact -> Chromium placeholder (`a_documents_media`); refused -> fallback
/// to the hover's first-page raster (`src/ui/preview_window/load_dispatch.rs`).
///
/// GOTCHA: `cancel` (`Acquire`) is checked each poll; a cancelled wait returns `false` without
/// sending on the answer channel, so the dropped sender reads as no frame (`PinLoadCancel`,
/// `PinRelayout::cancel`).
fn wait_for_the_whole_document(path: &Path, cancel: &AtomicBool) -> bool {
    // Mode gate (pin's own `the_pinned_document_is_full`, re-read every poll): a pin in
    // Preview Mode never waits for a whole document (`whole_pdf_is_owed`).
    if !crate::engines::pdf_viewer::whole_pdf_is_owed(path, the_pinned_document_is_full()) {
        return true;
    }

    crate::engines::pdf_viewer::request_the_whole_pdf(path);

    loop {
        if cancel.load(Ordering::Acquire) {
            return false;
        }
        if !crate::engines::pdf_viewer::whole_pdf_is_owed(path, the_pinned_document_is_full()) {
            return true;
        }

        std::thread::sleep(WHOLE_PDF_POLL);
    }
}

/// Read and decode the frame a pinned window is about to show on a worker thread; returns the
/// answer channel.
///
/// Only the read/decode moves off the preview thread. The machinery that draws the file — the
/// WebView2 browser, the media engine, mpv/ffplay — belongs to the preview side and is started
/// only once the frame is in hand (`swap_pinned_media`). The pin's state is untouched while the
/// worker runs, so the current file stays on screen (under `PinArc` if the wait paints) until
/// the answer is taken up.
///
/// CONTRACT: wraps `load_media` with the same call a hover loader makes at this box. `resume_at`
/// is the 0-based `ImageFrame::file_index` to start decoding at (played pictures); `remember`
/// stores newly built frames in the image cache (`load_static_image` is cache-first either way).
/// GOTCHA: `reader_text_size()` is sampled before spawn, on the calling thread (see below).
#[allow(clippy::too_many_arguments)] // Box, dpi/screen height, scale, resume index, cancel flag, cache policy.
pub(super) fn pin_media_load(
    path: &Path,
    width: u32,
    height: u32,
    dpi: u32,
    screen_height: u32,
    scale: PreviewScale,
    resume_at: usize,
    cancel: Arc<AtomicBool>,
    remember: bool,
) -> Receiver<Option<MediaData>> {
    let (answer, answers) = channel();
    let path = path.to_path_buf();
    // Font scale of the pinned page on screen, if any (`reader_text_size`): a load started
    // while a page is up (walk step or relayout) keeps the reader's size instead of the tray's.
    // Sampled on the caller's thread because the page on screen may change before the worker runs.
    let reader_size = reader_text_size();

    std::thread::spawn(move || {
        // ORDER: the same MTA apartments the hover loader takes before its first load
        // (`spawn_load_worker`): Windows.Data.Pdf (PDF pages) and WIC (codec-decoded pictures)
        // both need one on this thread.
        pdf_preview::initialize_apartment();
        wic_image::initialize_apartment();

        // Whole-document wait before the read: what stands on screen until this load answers —
        // the outgoing file on a walk step, the cold pin's stand-in arc, or a freshly taken-up
        // pin's first page — stays the pin's, and the answer is then one swap to the whole
        // document (or the hover page). A cancelled wait sends nothing: the receiver is gone
        // with the load (`wait_for_the_whole_document`).
        if !wait_for_the_whole_document(&path, &cancel) {
            return;
        }

        // GOTCHA: a decoder panic must answer `None` (file with no preview), not take the thread
        // down; the hover loader answers the same way (`spawn_load_worker`).
        let media = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            load_media(
                &path,
                width,
                height,
                scale,
                dpi,
                screen_height,
                reader_size,
                Arc::clone(&cancel),
                resume_at,
                remember,
            )
        }))
        .unwrap_or(None);

        let _ = answer.send(media);
    });

    answers
}

/// Font scale (`font_scale_percent`) the reader has put the pinned text page at, if one is on
/// screen.
///
/// CONTRACT: reads `CURRENT_MEDIA` -> `text_state.options.font_scale_percent`; `None` when no
/// text page is installed. `pin_media_load` passes it to `load_media` so a walk step or take-up
/// keeps the reader's size; `step_pinned_text_size` (Ctrl+wheel) steps it and
/// `redraw_pinned_page` overrides it from the tray's `Font Size` row (see `keep_text_place`).
pub(super) fn reader_text_size() -> Option<u32> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .map(|state| state.options.font_scale_percent)
    })
}

/// A pinned window's load answer: file, plan, decoded frame and the walk the load was a step of.
pub(super) struct PinAnswer {
    pub(super) path: PathBuf,
    pub(super) update: PinUpdate,
    /// Decoded frame, or `None` when the file could not be read (missing, cloud-only, empty
    /// decode). The walk handles `None`, not the pin: `swap_pinned_media` refuses it and the
    /// step advances or leaves the failure mark (`PinStep`); the file on screen stays until then.
    pub(super) media: Option<MediaData>,
    pub(super) walk: Option<PinStep>,
    /// Arc painted during the load, carried into `PinSwapHold` instead of dropped: a swap held
    /// for a video's first frame is still a wait, so the arc stays over the old frame until the
    /// held install clears it (`pin_arc_set`).
    pub(super) arc: PinArc,
}

/// Non-blocking read of a decode channel: `None` when there is no channel or no answer yet
/// (`Empty` — the pin keeps showing its frame), `Some(media)` when answered, `Some(None)` when
/// the sender is gone (panic/early exit) — read as a file with no frame.
pub(super) fn answered(answer: Option<&Receiver<Option<MediaData>>>) -> Option<Option<MediaData>> {
    match answer?.try_recv() {
        Ok(media) => Some(media),
        Err(TryRecvError::Empty) => None,
        Err(TryRecvError::Disconnected) => Some(None),
    }
}

/// Take the answered load; `None` when there is no load or it is still running (the pin keeps
/// its frame and the load's `PinArc` decides whether the wait paints).
pub(super) fn take_pin_load(pin_load: &mut Option<PinLoad>) -> Option<PinAnswer> {
    let media = answered(pin_load.as_ref().map(|load| &load.answer))?;
    let mut load = pin_load.take()?;
    // Disarm before the cancel guard drops: the flag is now the installed media's own
    // `stream_cancel`; setting it would stop the file just decoded (same trap as
    // `PinRelayout::cancel`; see `PinLoadCancel`).
    if let Some(cancel) = load.cancel.take() {
        cancel.disarm();
    }

    Some(PinAnswer {
        path: load.path,
        update: load.update,
        media,
        walk: load.walk,
        arc: load.arc,
    })
}

/// Test-only take-up without hover facts: delegates to
/// `take_up_pinned_window_with_facts(path, rect, None)`; used by
/// `src/ui/preview_window/tests/ws_m_frame_truth.rs` for the frame-truth state dumps.
#[cfg(test)]
pub(super) fn take_up_pinned_window(path: &Path, rect: ScreenRegion) -> PinnedPreview {
    take_up_pinned_window_with_facts(path, rect, None)
}

/// Build the whole `PinnedPreview` for `path` at media box `rect`; the single production place
/// a pin's state is written from scratch.
///
/// CONTRACT: every take-up road calls this — the `PreviewMessage::Pin` arm in
/// `src/ui/preview_window/event_loop.rs` (hover pin-key arrival or the request
/// `install_pinned_media` queues after a swap) and `take_up_a_cold_pin` — so a swapped-in file
/// gets the same geometry and chrome as a first pin. `hover` is reused when its probe path
/// equals `path`, else `HoverFacts::read(path)` runs here.
///
/// `rect`: media box — hover preview rect on arrival, the swap's measured content box for a swap,
/// `a_cold_pins_box_of` output for a cold pin. Everything else is read from the machine
/// (`dpi_at`, `screen_height_at`, `DESKTOPS`) and the standing pin (`pin_state()`,
/// `pin_is_collapsed()`); the caller publishes the returned pin via `install(pin)`.
pub(super) fn take_up_pinned_window_with_facts(
    path: &Path,
    rect: ScreenRegion,
    hover: Option<Arc<HoverFacts>>,
) -> PinnedPreview {
    // Idempotent clear of the process-wide frame-hold flag (`PICTURE_HELD_ON_ITS_FRAME`, set by
    // a drag on a picture's track; see `hold_the_picture_on_its_frame`). Every take-up runs
    // here, including a swap onto a standing pin and the cold pin: a stale hold would freeze the
    // new played picture on its first frame.
    hold_the_picture_on_its_frame(false);

    // ORDER: stamp this pin's document mode before anything reads it (`the_pinned_document_is_full`):
    // takes a repin's one-shot ask if set, else the standing pin's mode, else the configured
    // default (`src/ui/preview_window/pin_lifecycle.rs::begin_a_take_up`).
    begin_a_take_up();

    let hover = hover
        .filter(|facts| facts.probe.path() == path)
        .unwrap_or_else(|| Arc::new(HoverFacts::read(path)));
    // One look at `CURRENT_MEDIA`: kind, and the share its card frame was painted at
    // (`MediaData::audio_scale`). The pin remembers that share for card layout/hit-testing
    // (`PinnedPreview::audio_scale`, `pinned_audio_options`); both `None` with no media.
    let (kind, audio_scale) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .map(|media| (Some(media.media_type), media.audio_scale))
        })
        .unwrap_or((None, None));
    let dpi = dpi_at(rect.0, rect.1);
    let screen_height = screen_height_at(rect.0, rect.1);
    let transport_bar = pin_transport_kind(kind);
    // Only the two browser kinds read `page_runs` (whether WebView2's page runs decides overlay
    // chrome); every other kind's `pin_overlay_chrome`/`pin_hides_chrome` answer comes from the
    // kind, so `webview_preview::page_runs` is not asked.
    let page_runs = matches!(kind, Some(MediaType::EngineSvg | MediaType::EngineFont))
        && webview_preview::page_runs(path);
    // Works because `begin_a_take_up` just stamped PIN_DOCUMENT_FULL; frame, chrome and every
    // road asking whether the band is Chromium's read it through `the_pinned_document_is_full`.
    let document_is_full = the_pinned_document_is_full();
    let overlay = pin_overlay_chrome(kind, page_runs, document_is_full);
    let hides_chrome = pin_hides_chrome(kind, page_runs, document_is_full);
    let caption = pinned_caption_height(dpi, kind);

    // Sound card layout differs from the hover card: it carries the control row in the bar's
    // line (`src/text/audio_preview/page.rs::bar_row`), so re-measure through
    // `pinned_audio_card_box` at the remembered share rather than taking the hover's box
    // (`rect` returned unchanged if the card cannot be measured).
    let rect = match kind {
        Some(MediaType::Audio) => pinned_audio_card_box(
            rect,
            path,
            dpi,
            audio_scale.unwrap_or_else(current_audio_scale),
        ),
        _ => rect,
    };

    // Clamp the *window* (media box + chrome) to the work area's top edge, then derive the
    // media box from the clamped window (`content_box_of`): a hover media box can sit flush at
    // the work-area top, where a caption above it (with the close button) would be off-screen.
    let window = clamp_pinned_box_within_top(
        pinned_window_box_of(rect, dpi, transport_bar, overlay, caption),
        dpi,
        &DESKTOPS,
    );
    let content = content_box_of(window, dpi, transport_bar, overlay, caption, 0);

    // `audio = true` for MediaType::Audio only. Selects the Volume → Audio vs Volume → Video
    // level (`pin_level_for`) and tells `pin_volume_taken_up` whether the carried `PinVolume`
    // belongs to this kind; once a pin holds one, `PinVolume` is that window's own.
    let audio_kind = matches!(kind, Some(MediaType::Audio));

    // Window-level state snapshotted from the standing pin (`None` on a first pin):
    // `(restore, chrome, volume, overlay, hides_chrome, bound)`. Carried so a take-up over
    // another pin keeps: maximize state (`restore`, which also keeps a maximized window
    // maximized across a sound card whose `PinFrame::None` has no maximize — the file after the
    // card is laid out as maximized, see `pin_update_content`), chrome visibility, per-kind
    // volume and bound (see below); `overlay`/`hides_chrome` are compared to decide whether
    // chrome is carried.

    // Playback length from the probe cache only (`video_duration` -> `cached_video_geometry`:
    // file-version metadata + geometry cache lock; no player started, no header read here; the
    // probe's header pass filled it, ffprobe or media stack). `None` for an unmeasured film —
    // the bar then has no total/playhead scale.
    let duration = video_duration(path);

    // Already-played position from the app's loop clock (`video_loop_playhead(VIDEO_PID, path)`),
    // clamped to `[0, duration]` when the length is known: a pin taken up on a film the hover
    // has been playing starts its bar/clock at that second instead of 0. The loop clock is the
    // only position for a player that reports none (`video_loop_playhead`).
    let reached = video_loop_playhead(VIDEO_PID.load(Ordering::SeqCst), path)
        .unwrap_or(0.0)
        .max(0.0);
    let reached = match duration {
        Some(duration) if duration > 0.0 => reached.min(duration),
        _ => reached,
    };

    let carried = pin_state().and_then(|pinned| {
        pinned.pin().map(|pin| {
            (
                pin.restore,
                pin.chrome,
                pin.volume,
                pin.overlay,
                pin.hides_chrome,
                pin.bound,
            )
        })
    });

    // Collapse is a fact about the window, not the file: the pick arm in
    // `src/ui/preview_window/event_loop.rs` lets a walk step through while collapsed, and
    // `show_pinned_window` early-returns for a collapsed pin, leaving the bubble up on the new file.
    let collapsed = pin_is_collapsed();

    // These two facts are cheap or off-thread: `pin_keeps_its_box_of` is a pure predicate over
    // the `HoverFacts` resolved at the top (any file/CONFIG read happened there), and
    // `ask_pin_open_with` only queues a planner job (Shell lookup runs later on the planner
    // thread in `default_app_name`). Both run for every walked file, not once per pin.
    // INVARIANT: no disk/probe/Shell work while a pin lock is held — the window proc takes the
    // pin lock on every move/press/paint (see `pin_media_is_alive` / `src/ui/preview_window/pin_window.rs::pin_state`).
    let keeps_its_box = pin_keeps_its_box_of(&hover);

    // Queue the OpenWith tooltip lookup on the pin planner thread: the button has no tooltip
    // name until `PinPlanned::OpenWith` lands and writes `pin.tooltip.default_app`
    // (`default_app_name` caches the Shell answer per format per run; see `PinTooltip`).
    ask_pin_open_with(path.to_path_buf());

    // Bound later files are fitted into: `pin_bound_after` keeps the carried bound for
    // `UntilResized`; `UseScalingSettings` passes `None` so the bound is recomputed from this
    // take-up's freshly scaled `content` (stays `None` for kinds that keep their own box).
    let bound_before = match current_pin_scaling_mode() {
        PinScalingMode::UntilResized => carried.and_then(|(.., bound)| bound),
        PinScalingMode::UseScalingSettings => None,
    };
    let bound = pin_bound_after(bound_before, keeps_its_box, content);

    note_pin_trace!(
        "take-up: {} kind {:?} rect {} window {} content {} bound-in {} bound-out {}",
        pin_trace::path_name(path),
        kind,
        pin_trace::a_box(rect),
        pin_trace::a_box(window),
        pin_trace::a_box(content),
        pin_trace::a_bound(bound_before),
        pin_trace::a_bound(bound)
    );

    // Caption/panel facts, gathered once from the hover facts and already-probed caches
    // (`capture_pin_info_for_panel`); standard mode only reads metadata/caches — verbose and
    // extended capture are gated by the requested modes.
    let info = capture_pin_info_for_panel(
        path,
        Some(hover.as_ref()),
        kind,
        verbose_mode_wanted(),
        current_pin_info_panel_mode(),
    );

    PinnedPreview {
        path: path.to_path_buf(),
        hover_facts: Some(hover),
        info,
        content,
        // Bound for files after this one (`pin_bound_after`): a carried bound wins (window's own
        // size, not this file's); with none, kinds that keep their own box (`pin_keeps_its_box_of`)
        // stay `None`, and a shaped file sets the bound to the longest side of `content` — where a
        // pin taken up on a picture gets its first bound.
        bound,
        // Zoomable pictures always start filling the window on a take-up: no zoom view is
        // carried across a swap, so a walk from a zoomed picture lands at the window's size
        // (`reset_pin_zoom` does the same on box changes).
        zoom: kind
            .is_some_and(|kind| kind.is_zoomable_picture())
            .then(|| PinZoom::filling(content)),
        restore: carried.and_then(|(restore, ..)| restore),
        dpi,
        screen_height,
        // Share this sound card was taken up at, kept for the pin's lifetime: card repaints and
        // hit tests resolve options through it (`pinned_audio_options`), so an Audio Scaling
        // config change reaches the next take-up only. Only Audio keeps a share; others get `None`.
        audio_scale: match kind {
            Some(MediaType::Audio) => audio_scale,
            _ => None,
        },
        transport_bar,
        // Player-backed bar (`pin_transport_live`): true for Video (mpv/ffplay) and NativeVideo,
        // false for played pictures, whose bar is this app's own (`transport_controllable`).
        // Feeds `BarShape::interactive`.
        transport_live: pin_transport_live(kind),
        transport_animated: is_played_picture(kind),
        // Played picture: the bar's play button is the app's own frame hold/release
        // (`hold_the_picture_on_its_frame`), not a player command; see
        // `PinnedPreview::transport_controllable`.
        transport_controllable: is_played_picture(kind),
        frame: pin_frame(kind, document_is_full),
        overlay,
        hides_chrome,
        caption,
        chrome: match carried {
            // Carry chrome when the incoming kind has the same chrome mode: `overlay` ==
            // `was_overlay` and `hides_chrome` == `was_hiding` (both derived from
            // `pin_overlay_chrome`/`pin_hides_chrome`). A step inside that mode keeps the strip
            // visibility unchanged (a pointer resting on a caption must not make it blink);
            // `until` is cleared because a test-only arrival window belongs to the file the window
            // arrived on.
            Some((_, chrome, _, was_overlay, was_hiding, _))
                if was_overlay == overlay && was_hiding == hides_chrome =>
            {
                PinChrome {
                    until: None,
                    ..chrome
                }
            }
            _ => {
                // New chrome mode (first pin, kind with different overlay/hides_chrome, no
                // carried chrome): nothing to carry from the pointer. Hides-chrome kinds start
                // hidden so no strip flashes over the new picture; the pointer asks it back
                // (`refresh_pin_chrome`). Band kinds (`!hides_chrome`) keep `PinChrome::always()`.
                if hides_chrome {
                    PinChrome::hidden()
                } else {
                    PinChrome::always()
                }
            }
        },
        collapsed,
        bubble_pause: None,
        bubble_run: false,
        hovered: None,
        pressed: None,
        last_press: None,
        // Tooltip empty until the planner answers: `ask_pin_open_with` queued `PinJob::OpenWith`,
        // and `PinPlanned::OpenWith` writes `pin.tooltip.default_app` if the pin is still on this
        // path (`default_app_name` caches per format per run).
        tooltip: PinTooltip::default(),
        dragging: None,
        transport: PinTransport {
            // Length: video duration from the cached probe (`video_duration`); for a played
            // picture from `animation_frames::timeline(path).seconds()` (cached container walk,
            // no player behind the bar).
            duration: duration.or_else(|| {
                is_played_picture(kind)
                    .then(|| {
                        crate::formats::animation_frames::timeline(path)
                            .map(|timeline| timeline.seconds())
                    })
                    .flatten()
            }),
            // Playback clock base `(now, reached)` for `MediaType::Video` only: an adopted
            // hover player may already be part-way through, and the app's loop clock is the
            // only position for a player that reports none (`PinTransport`); NativeVideo reports
            // its own position and leaves this `None`.
            started: (kind == Some(MediaType::Video)).then_some((Instant::now(), reached)),
            // Subtitle track this pin opens on: the probe's default subtitle stream
            // (`video_subtitles(path).chosen()`; `None` when none, unprobed, or Subtitles off),
            // recorded so the first relaunch/seek replays it instead of letting the player re-pick.
            subtitle: video_subtitles(path).chosen(),
            ..Default::default()
        },
        // Detected pace for a played picture from the cached container timeline
        // (`animation_frames::timeline(path).rate()`, same walk as the bar length); 0.0 otherwise
        // (`PinFps::pace` falls back to 1 fps).
        fps: PinFps {
            detected: is_played_picture(kind)
                .then(|| {
                    crate::formats::animation_frames::timeline(path).map(|timeline| timeline.rate())
                })
                .flatten()
                .unwrap_or(0.0),
            ..PinFps::default()
        },
        // Same-kind carry keeps the pin's own level (`PinVolume::audio == audio_kind`). A kind
        // change calls `pin_volume_taken_up`: level is `pin_level_for` (a kept level when one was
        // stored for the new kind and Remember Level is on for it, else the tray level for the new
        // kind), and the old level is stored for a walk back only when Remember Level is on for
        // the kind left.
        volume: match carried {
            Some((_, _, volume, ..)) if volume.audio == audio_kind => volume,
            carried => pin_volume_taken_up(carried.map(|(_, _, volume, ..)| volume), audio_kind),
        },
        audio_hovered: None,
        audio_pressed: None,
        audio_window_buttons: false,
        audio_facts_hovered: false,
        audio_facts_rect: None,
        menu: PinMenu::default(),
    }
}

/// Re-lay pinned media out for a box its window was given (resize, maximize, restore, display
/// change) or rebuilt in (take-up, zoom); returns a pending `PinRelayout` decode when one is owed.
///
/// Runs on the preview thread: the engine session (`video_player::resize`), the WebView2
/// placement ask (`webview_preview::place`) and the sound card (`relayout_audio_card`) all
/// belong to the preview loop's state. A film's host is refitted by the caller's
/// `place_pinned_siblings` -> `ensure_pinned_sibling_box`, so the Video arm returns None.
///
/// Decoding is not done here: `pin_media_load` runs `load_media` (same call as a hover loader,
/// cache-first for static pictures via `load_static_image`) on a worker thread, and
/// `take_pin_relayout` installs the answer later; the band keeps scaling the held frame into the
/// new box (`compose_media_into_band`).
/// WHY: an inline decode froze the message pump and the drag under the hand.
///
/// CONTRACT: `road` (`PinRelayoutRoad`) selects the road-specific arms — BoxChange skips Text and
/// paged Archive/Peazip (re-rendered in place by `relayout_text_for_the_box`), Zoom never decodes
/// animations, and Video/NativeVideo never restart a player — and the decode scale via
/// `the_scale_a_road_lays_out_at` (animations and Zoom `Percent(100)`, other TakeUp/BoxChange
/// `FitToScreen`).
pub(super) fn relayout_pinned_media(
    path: &Path,
    content: ScreenRegion,
    dpi: u32,
    card: Option<AudioCardClock>,
    road: PinRelayoutRoad,
) -> Option<PinRelayout> {
    let width = (content.2 - content.0).max(1) as u32;
    let height = (content.3 - content.1).max(1) as u32;
    // Full pixel height of the display the pin is on (`pinned_screen_height`); a text/archive
    // page's font scale is a share of it (`src/text/text_paint.rs::TEXT_FONT_REFERENCE_HEIGHT`).
    // No standing pin (direct test calls) falls back to that 1080-px 100% anchor.
    let screen_height =
        pinned_screen_height().unwrap_or(crate::text::text_paint::TEXT_FONT_REFERENCE_HEIGHT);

    // Snapshot `CURRENT_MEDIA` once: `kind` picks the match arm, `held` is the frame size
    // `box_is_covered` tests, `place` is the current file frame index for resume
    // (`current_frame_of_file`), `has_page` says whether an archive is already a text page
    // (`text_state`). Read before the scale because the scale depends on kind as well as road.
    let (kind, held, place, has_page) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media.as_ref().map(|media| {
                (
                    Some(media.media_type),
                    Some((media.current_width(), media.current_height())),
                    media.current_frame_of_file().unwrap_or(0),
                    // `text_state.is_some()`: a pinned archive/Peazip listing is a text page
                    // (`load_archive_preview` pinned path); the hover's painted tree is not.
                    // Only paged listings skip the BoxChange decode below.
                    media.text_state.is_some(),
                )
            })
        })
        .unwrap_or((None, None, 0, false));

    // Decode scale (`the_scale_a_road_lays_out_at`): animations always decode at Percent(100)
    // (intrinsic pixels, bounded stream budget) and Zoom also uses Percent(100) so it never
    // decodes above the file's own pixels; other TakeUp/BoxChange use FitToScreen.
    let scale = the_scale_a_road_lays_out_at(road, kind);

    // Resume place for the decode: BoxChange and an animation TakeUp carry the current file
    // frame (`current_frame_of_file`) so `keep_animation_place`/`merge_the_run` continue the run
    // instead of restarting at frame 0 (`keep_animation_place` leaves a different file's answer
    // alone). Non-animation take-ups and Zoom pass 0 (non-animation loaders ignore `resume_at`).
    let place = match road {
        PinRelayoutRoad::TakeUp if kind.is_some_and(|kind| kind.is_animation()) => place,
        PinRelayoutRoad::BoxChange => place,
        PinRelayoutRoad::TakeUp | PinRelayoutRoad::Zoom => 0,
    };

    match kind {
        Some(MediaType::Video) => {
            // Film (mpv/ffplay): drawn through the pin's film host; the Shell stretches the
            // source into whatever destination box the host reports, so a box change is only
            // the host refitted by the caller's sibling placement (`ensure_pinned_sibling_box`;
            // see `pin_film_thumbnail`). No player is ended/re-begun and no decode is owed.
            None
        }
        // NativeVideo: resize the engine session/surface to the box (`video_player::resize`);
        // the held frame buffer keeps its old dimensions — rewriting them would reinterpret
        // pixels at the wrong stride and shear rows. The band scales the held frame until the
        // next engine frame lands at the new size (`compose_media_into_band`).
        Some(MediaType::NativeVideo) => {
            video_player::resize(width, height);
            None
        }
        // EngineSvg/EngineFont: move WebView2's window (or its pending want) to the new box
        // (`webview_preview::place`); a page still arriving is moved by its want (`wanted_here`).
        Some(MediaType::EngineSvg) | Some(MediaType::EngineFont) => {
            webview_preview::place(
                path,
                webview_preview::Area {
                    x: content.0,
                    y: content.1,
                    width: width as i32,
                    height: height as i32,
                },
                engine_background(path),
            );
            None
        }
        // Audio: the card is a painted page relaid out for the box using the loop-owned clock
        // (`AudioCardClock`: player start/from, paused hold, name/facts marquee offsets, dpi,
        // chrome snapshot) and repainted in `CURRENT_MEDIA` via `relayout_audio_card`.
        Some(MediaType::Audio) => {
            let clock = card?;
            let (elapsed, duration) = audio_clock(path, clock.started, clock.from, clock.paused);

            if let Ok(mut media) = CURRENT_MEDIA.lock() {
                if let Some(media) = media.as_mut() {
                    media.relayout_audio_card(path, clock, elapsed, duration, (width, height));
                }
            }
            None
        }
        // Text BoxChange: no decode. The loop calls `relayout_text_for_the_box(content)` on the
        // same box, re-rendering in place at the reader's `first_line`, selection and font size.
        // A load here would render from line 0 (`first_line` is not a load input) and
        // `keep_text_place` only restores state, not the drawn pixels, so the next scroll would
        // jump. TakeUp still reads: the pin needs its own full-mode page with gutter
        // (`current_text_options`). Zoom never reaches Text.
        Some(MediaType::Text) if matches!(road, PinRelayoutRoad::BoxChange) => None,
        // Archive/Peazip with a text page (`has_page`) follows Text and skips BoxChange. Before
        // the pinned listing read lands, the hover media is a painted tree (`text_state: None`)
        // and falls through to the decode.
        Some(MediaType::Archive | MediaType::Peazip)
            if has_page && matches!(road, PinRelayoutRoad::BoxChange) =>
        {
            None
        }
        // Animation under Zoom: no decode — a decode starts at frame 0 and would restart the
        // animation on every notch the wheel settles at; the band stretches the held frame into
        // the zoomed box (`compose_media_into_band`). BoxChange differs: if `box_is_covered`
        // (held frame >= box) no decode, keeping both animation place and the larger pixels later
        // enlargement stretches from; otherwise the decode carries `place` across
        // (`keep_animation_place`).
        Some(kind) if kind.is_animation() && matches!(road, PinRelayoutRoad::Zoom) => None,
        // Covered box, any scaled kind: the band stretches whatever frame is there into the
        // window box, so a decode would only replace pixels the smaller box already has (and
        // decoding the small box leaves a small frame that later enlargement stretches soft; see
        // `box_is_covered`). Trade-off: a pin left smaller than its decoded frame repaints by
        // scaling a bigger frame down; upgrade to a settled-box decode if a drag ever stutters.
        Some(kind) if box_is_covered(kind, road, held, width, height) => None,
        // Full-mode document (`the_pinned_document_is_full`): Chromium's viewer holds the band
        // and lays the page out; media is the 1x1 `a_documents_media` placeholder, so a decode
        // would read the file for a frame nothing paints
        // (`src/ui/preview_window/paint.rs::the_document_holds_the_band`).
        // Preview-mode Pdf falls through to Some(_) and decodes the page raster.
        Some(MediaType::Pdf) if the_pinned_document_is_full() => None,
        // Everything else app-drawn (pictures, Pdf preview page, Office/Libre/Calibre pages,
        // comics, Design/Magick/...): read + decode on a worker thread via `pin_media_load`,
        // installed a tick or more later by `take_pin_relayout`; band scales the held frame meanwhile.
        Some(_) => {
            let cancel = Arc::new(AtomicBool::new(false));
            Some(PinRelayout {
                path: path.to_path_buf(),
                answer: pin_media_load(
                    path,
                    width,
                    height,
                    dpi,
                    screen_height,
                    scale,
                    place,
                    Arc::clone(&cancel),
                    // Cache policy: a settled Zoom frame is not stored in the shared image cache
                    // (it is sized to the zoom box and the held frame already covers smaller boxes,
                    // `box_is_covered`); hover/take-up/box-change frames stay cached.
                    !matches!(road, PinRelayoutRoad::Zoom),
                ),
                cancel: Some(cancel),
                decoded: None,
            })
        }
        None => None,
    }
}

/// Take a hovered played picture up as the pin's own: keep its frames for scrubbing, start the
/// background frame index for indexed kinds, and decode at the pin's box when the hover's run
/// cannot serve the pin as-is.
///
/// A hover's media was decoded for the hover's box and `ANIMATION_RETAINED_BYTES` room, and may
/// have stopped short or released frames. Hover frames always go to `pin_scrub::remember`;
/// GIF/APNG/WebP (`is_an_indexed_picture`) also call `pin_index::start` with the held frame
/// size; `a_pinned_picture_needs_its_own_run` decides whether a TakeUp relayout is owed (`None`
/// when the hover run is already what the pin would decode).
pub(super) fn take_up_pinned_picture(
    path: &Path,
    content: ScreenRegion,
    dpi: u32,
) -> Option<PinRelayout> {
    // Snapshot and clone under one CURRENT_MEDIA guard, then drop it before anything below:
    // `pin_scrub::remember` takes SCRUB's lock and `pin_index::start` re-locks CURRENT_MEDIA
    // (std::sync::Mutex is not reentrant); frames cloned so the guard can be released.
    let (kind, frames, held, stopped_short, released) =
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media.as_ref().map(|media| {
                (
                    media.media_type,
                    media.frames.clone(),
                    (media.current_width(), media.current_height()),
                    media.run_stopped_short(),
                    media.frames_were_released(),
                )
            })
        })?;
    if !kind.is_animation() {
        return None;
    }

    // Keep hover frames for instant scrub-back (`pin_scrub::remember`); indexed kinds also
    // start the background index walk at the held frame size (`pin_index::start` no-ops if the
    // player already holds the whole run or the run fits the budget).
    pin_scrub::remember(path, &frames);
    if is_an_indexed_picture(Some(kind)) {
        if let Some(total) =
            crate::formats::animation_frames::timeline(path).map(|run| run.frames())
        {
            pin_index::start(path, kind, total, held);
        }
    }

    let width = (content.2 - content.0).max(1) as u32;
    let height = (content.3 - content.1).max(1) as u32;
    if !a_pinned_picture_needs_its_own_run(held, (width, height), stopped_short, released) {
        return None;
    }

    relayout_pinned_media(path, content, dpi, None, PinRelayoutRoad::TakeUp)
}

/// Whether a hovered animation needs its own decode for the pin: its decode stopped short
/// (`stopped_short`: stream finished before the whole file, so `advance_frame` holds the last
/// frame waiting for frames that will never arrive), it released frames under the hover's room
/// (`released`), or a held frame is smaller than the pin's `content` band on either axis.
///
/// CONTRACT: OR of the three; false only when the media is already the run the pin would decode
/// at this size. `held`/`content` are pixels.
pub(super) fn a_pinned_picture_needs_its_own_run(
    held: (u32, u32),
    content: (u32, u32),
    stopped_short: bool,
    released: bool,
) -> bool {
    stopped_short || released || held.0 < content.0 || held.1 < content.1
}

/// Whether the frame already drawn covers the box a relayout was asked for, so no decode is owed.
///
/// CONTRACT: true only for `BoxChange`/`Zoom` roads (never `TakeUp`: `CURRENT_MEDIA` still holds the
/// file being left) and only for scaled kinds: all animated picture kinds, `StaticImage`, `Dds`,
/// `Design`, `Magick`, `Pdf`, `Office`, `Libre`, `Calibre`, `Comic`. True when `held` (current media
/// frame size) is `>=` both requested dimensions. Excluded: `Text`, `Archive`/`Peazip`, `Audio`
/// (laid out to the box in `relayout_pinned_media`, not scaled) and every other kind.
///
/// WHY: the band stretches the held frame into the box (`render_pinned_preview_at`,
/// `compose_media_into_band`); keeping the bigger frame preserves pixels the next enlargement
/// stretches from (decoding the small box leaves a thumbnail until a full decode lands).
/// GOTCHA: `Zoom` still pictures use `Percent(100)` (`the_scale_a_road_lays_out_at`); animated `Zoom`
/// already returned earlier in `relayout_pinned_media`, so it never reaches this check.
fn box_is_covered(
    kind: MediaType,
    road: PinRelayoutRoad,
    held: Option<(u32, u32)>,
    width: u32,
    height: u32,
) -> bool {
    matches!(road, PinRelayoutRoad::BoxChange | PinRelayoutRoad::Zoom)
        && matches!(
            kind,
            MediaType::AnimatedGif
                | MediaType::AnimatedApng
                | MediaType::AnimatedWebP
                | MediaType::AnimatedHeif
                | MediaType::AnimatedJxl
                | MediaType::StaticImage
                | MediaType::Dds
                | MediaType::Design
                | MediaType::Magick
                | MediaType::Pdf
                | MediaType::Office
                | MediaType::Libre
                | MediaType::Calibre
                | MediaType::Comic
        )
        && held
            .is_some_and(|(held_width, held_height)| held_width >= width && held_height >= height)
}

/// Decode scale for a relayout road and kind: `Percent(100)` for animations (every road) and for
/// `Zoom`; `FitToScreen` for `TakeUp`/`BoxChange` of every other kind.
///
/// WHY animations never decode above `Percent(100)`: frames decode per frame through the bounded
/// stream queue (`ANIMATION_QUEUE_FRAMES`, `ANIMATION_RETAINED_BYTES`); a maximized large-display box
/// would ask for millions of pixels per frame and playback would advance at decode speed instead of
/// the authored frame delay (slow motion, worst on high-DPI). The band stretches held frames into the
/// box (`compose_media_into_band`), same answer as while a still decode is in flight.
/// UNIT: `Percent(100)` = intrinsic pixels capped to fit (never above 1.0, shrinks when larger;
/// `scale_in_room`), which is also what `Zoom` uses. Other kinds keep the road's room: `TakeUp` lays
/// out for the display, `BoxChange` for the window's new box.
pub(super) fn the_scale_a_road_lays_out_at(
    road: PinRelayoutRoad,
    kind: Option<MediaType>,
) -> PreviewScale {
    // Animation: intrinsic decode scale on every road (incl. TakeUp); held frames are stretched to the
    // window (`PinRelayoutRoad`, `compose_media_into_band`).
    if kind.is_some_and(|kind| kind.is_animation()) {
        return PreviewScale::Percent(100);
    }
    match road {
        PinRelayoutRoad::Zoom => PreviewScale::Percent(100),
        PinRelayoutRoad::TakeUp | PinRelayoutRoad::BoxChange => PreviewScale::FitToScreen,
    }
}

/// Which road asked for a relayout; selects road-specific arms in `relayout_pinned_media` and the
/// decode scale in `the_scale_a_road_lays_out_at`.
///
/// Most kinds relayout the same on every road; differences: `Text` and paged `Archive`/`Peazip` skip
/// the decode on `BoxChange` (`relayout_text_for_the_box` redraws that page in place, so a read here
/// would reset it to line 0); `Audio` rebuilds its card on `BoxChange`; `Video` is a host fitted to
/// the box with no player ended (`pin_film_thumbnail`); `Zoom` decodes at `Percent(100)` and skips
/// animations.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinRelayoutRoad {
    /// Pin built/rebuilt for a file this window has not stood on: cold take-up, hover adoption, or
    /// `PreviewMessage::Pin` for a walked-to Text/Archive/Peazip/Audio file. Never covered by
    /// `box_is_covered`.
    TakeUp,
    /// Window box changed (`PinBox`: resize, maximize, restore, display change). Film host follows the
    /// box, no player ended; covered kinds decode only if the held frame does not cover the box.
    BoxChange,
    /// Wheel zoomed a picture past its window box; the box is the picture's drawn box
    /// (`pin_zoom_oversize_box`), not the window's room, and the decode scale is `Percent(100)`
    /// (`relayout_pinned_media`, `event_loop`).
    Zoom,
}

/// A relayout decode of the pin's current media running on a worker thread, owned by the loop
/// (`pin_relayout` in `src/ui/preview_window/event_loop.rs`).
///
/// No arc/spinner by design: the held frame stays on screen stretched into the new box until the
/// answer installs (`compose_media_into_band`); an indicator would claim there is nothing to show.
pub(super) struct PinRelayout {
    /// File being decoded; `take_pin_relayout` installs only when `pinned_path()` still equals this
    /// (a swap/close in between leaves a stale relayout).
    pub(super) path: PathBuf,
    /// Receiver from `pin_media_load`. Resume place is fixed at creation (`relayout_pinned_media`):
    /// `BoxChange` and animation `TakeUp` pass `current_frame_of_file`; `Zoom` and other `TakeUp` pass 0.
    pub(super) answer: Receiver<Option<MediaData>>,
    /// Decoder stop flag also handed to `pin_media_load` and kept by animated media as
    /// `stream_cancel`. MUST be taken before this relayout is dropped after install (`take_pin_relayout`):
    /// otherwise `Drop` sets the flag and stops the stream of the media it just installed (run stays on
    /// startup frames, never reaches end; see `MediaData::frame_of_file_start`).
    /// While pending, replacing/dropping the relayout sets it so a decode no longer waited on stops.
    pub(super) cancel: Option<Arc<AtomicBool>>,
    /// Answer once received, held while it trails the pin's playback place: `take_pin_relayout` pumps
    /// `sync_shared_frames` and installs only when the run reaches the current media's file place.
    pub(super) decoded: Option<MediaData>,
}

impl Drop for PinRelayout {
    /// Stop any decode/stream owned by a relayout not installed: set `cancel` if still present, then
    /// `cancel_background_work` on an uninstalled `decoded` media. Installed answers have already taken
    /// `cancel` out (`take_pin_relayout`).
    fn drop(&mut self) {
        // `cancel` is Some only while pending (installed answers took it out); set it so a superseded
        // decode exits. `decoded` is an answered run not installed; stop its background stream too.
        if let Some(cancel) = self.cancel.take() {
            cancel.store(true, Ordering::Release);
        }
        if let Some(media) = self.decoded.as_mut() {
            media.cancel_background_work();
        }
    }
}

/// Poll `pin_relayout`, install its answer when ready, and answer whether a frame was installed.
///
/// CONTRACT: true only when a new media was installed into `CURRENT_MEDIA`; caller must repaint
/// (`render_layered_preview` in `src/ui/preview_window/event_loop.rs`), because a static picture has
/// no other tick that draws the sharper frame.
/// ORDER: runs on the loop thread (`CURRENT_MEDIA` is the loop's, same rule as `swap_pinned_media`
/// answers). `keep_text_place`/`keep_animation_place` lock `CURRENT_MEDIA` internally to read the old
/// media, so they run before the explicit install lock (a mutex held twice deadlocks; see
/// `pin_media_is_alive`).
pub(super) fn take_pin_relayout(relayout: &mut Option<PinRelayout>) -> bool {
    // Poll the channel once; hold an answer in `decoded` while it trails the pin's playhead. The decode
    // began at the place the box change found the pin at, so its first frames are where the pin *was*;
    // installing immediately would rewind playback. Wait for the answer's stream to reach the place the
    // pin has played to (`sync_shared_frames` below, `keep_animation_place`).
    let Some(pending) = relayout.as_mut() else {
        return false;
    };
    if pending.decoded.is_none() {
        match answered(Some(&pending.answer)) {
            // Empty: worker still decoding; current frame stays drawn for the new box (`PinRelayout`).
            None => return false,
            Some(None) => {
                relayout.take();
                return false;
            }
            Some(Some(media)) => pending.decoded = Some(media),
        }
    }

    // Pump the answer's stream while it waits: streaming decoders hand over after
    // `ANIMATION_STARTUP_FRAMES` frames (`load_animated_gif` etc.) and nothing else drains
    // `shared_frames` until install, so `sync_shared_frames` must run here.
    if let Some(decoded) = pending.decoded.as_mut() {
        decoded.sync_shared_frames();
    }

    // Snapshot old media under one lock before the place-copy/install locks below: current playhead
    // file place (`None` if no media/non-animation), current frame size, and whether that run is short
    // (stopped short or released frames; such a run cannot continue the file, see `adds_nothing`).
    let (wanted, held, held_is_short) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media.as_ref().map(|media| {
                (
                    media.current_frame_of_file(),
                    Some((media.current_width(), media.current_height())),
                    media.run_stopped_short() || media.frames_were_released(),
                )
            })
        })
        .unwrap_or((None, None, false));

    // Installable once the answer holds the wanted place or a later one (forward skip, not rewind), or
    // is non-animated / fully loaded / there is nothing to match. Otherwise wait for its stream.
    let caught_up = pending.decoded.as_ref().is_none_or(|decoded| {
        !decoded.media_type.is_animation()
            || decoded.is_fully_loaded()
            || wanted.is_none_or(|wanted| {
                decoded
                    .frames
                    .iter()
                    .any(|frame| frame.file_index >= wanted)
            })
    });
    if !caught_up {
        // Stream finished without loading the whole file (`stream_has_finished && !is_fully_loaded`) and
        // still lacks the wanted place: no more frames will arrive. Drop the relayout (Drop sets cancel
        // and stops the decoded media); the band keeps drawing the run in hand until a later ask.
        if pending
            .decoded
            .as_ref()
            .is_some_and(|decoded| decoded.stream_has_finished() && !decoded.is_fully_loaded())
        {
            relayout.take();
        }
        return false;
    }

    let Some(mut pending) = relayout.take() else {
        return false;
    };
    let Some(media) = pending.decoded.take() else {
        return false;
    };

    // Stale answer: pin moved to another file or closed (`pinned_path` mismatch). Cancel the media and
    // return false; Drop stops the decoder. Never install over the current file.
    if pinned_path().as_deref() != Some(pending.path.as_path()) {
        let mut media = media;
        media.cancel_background_work();
        return false;
    }

    // Drop an animated answer no bigger than the frame in hand unless the held run is short: installing
    // would rewind playback to the decode's start place and restart its stream (`keep_animation_place`),
    // the snap-back/stall a box change past the file's pixels caused. The band stretches held frames
    // (`compose_media_into_band`, same answer as resized video).
    //
    // A short held run (`held_is_short`: stopped short or released frames) cannot continue the file;
    // install the answer regardless of size (`a_pinned_picture_needs_its_own_run`).
    let adds_nothing = media.media_type.is_animation()
        && !held_is_short
        && held.is_some_and(|(held_width, held_height)| {
            media.current_width() <= held_width && media.current_height() <= held_height
        });
    if adds_nothing {
        let mut media = media;
        media.cancel_background_work();
        pending.cancel.take();
        return false;
    }

    // Remove the cancel flag before the relayout is dropped: the same Arc is the installed media's
    // `stream_cancel`, so leaving it would let Drop stop the stream just installed (run stuck on its
    // startup frames; see `PinRelayout::cancel`).
    pending.cancel.take();

    let media = keep_text_place(media);
    let media = keep_animation_place(media);
    // Frames of this answer can serve later scrub seeks without re-walking the file (`pin_scrub::remember`).
    if media.media_type.is_animation() {
        pin_scrub::remember(&pending.path, &media.frames);
    }
    let Ok(mut current) = CURRENT_MEDIA.lock() else {
        return false;
    };
    // `paused` is state of the picture/file, not of the replaced media run: carry it across the relayout
    // decode (`hold_the_picture_itself`; the bar's play/pause state).
    let paused = current.as_ref().is_some_and(|existing| existing.paused);
    let mut media = media;
    media.paused = paused;
    if let Some(ref mut existing) = *current {
        existing.cancel_background_work();
    }
    *current = Some(media);
    let installed_kind = current.as_ref().map(|media| media.media_type);
    let installed_size = current
        .as_ref()
        .map(|media| (media.current_width(), media.current_height()));
    drop(current);

    // Refresh the pin index at the installed media's current box size: `pin_index::start` no-ops when
    // the installed run already holds every file place (usual after `merge_the_run`); for runs too
    // large to hold whole it builds the background index a scrub reads. Skip non-indexed kinds
    // (`is_an_indexed_picture`): `timeline` reads the whole file, too costly on a resize over a film.
    if let (Some(total), Some(kind), Some(size)) = (
        is_an_indexed_picture(installed_kind)
            .then(|| {
                crate::formats::animation_frames::timeline(&pending.path).map(|run| run.frames())
            })
            .flatten(),
        installed_kind,
        installed_size,
    ) {
        pin_index::start(&pending.path, kind, total, size);
    }

    true
}

/// Carry a pinned text page's reader place across a relayout media replacement: `first_line`,
/// `selection`, and `options.font_scale_percent` from `CURRENT_MEDIA` onto `media`.
///
/// Callers: `take_pin_relayout` (TakeUp road: hover-to-pin, walk/step onto another document). A box
/// change does not use this: `relayout_text_for_the_box` redraws the same media at the reader's line
/// and keeps its state (`src/ui/preview_window/pointer.rs`), and `relayout_pinned_media` returns None
/// for Text `BoxChange`. Without this carry a walked-to document would open at line 0.
/// UNIT: `first_line`/`selection` are document places (`Selection`), not screen points; the font size
/// is the reader's own (`step_pinned_text_size`), kept for the next file of a walk and given up only
/// by closing the pin or the tray's `Font Size` row (`redraw_pinned_page`). Lines/scrollbar fields
/// belong to the new box and stay from `media`.
///
/// Not carried on purpose: the find bar (`FindState`). A query/matches belong to the document they
/// were searched in; new media arrives closed/empty. A box change keeps the same media, so
/// `relayout_text_for_the_box` keeps the find bar.
///
/// Takes `CURRENT_MEDIA` internally; call before the explicit `CURRENT_MEDIA.lock()` in install
/// (`std::sync::Mutex` is not reentrant; a lock this thread holds is a deadlock, see
/// `pin_media_is_alive`).
pub(super) fn keep_text_place(media: MediaData) -> MediaData {
    let Ok(current) = CURRENT_MEDIA.lock() else {
        return media;
    };
    let Some(old) = current
        .as_ref()
        .and_then(|existing| existing.text_state.as_ref())
    else {
        return media;
    };

    let mut media = media;
    if let Some(state) = media.text_state.as_mut() {
        state.first_line = old.first_line;
        state.selection = old.selection;
        state.options.font_scale_percent = old.options.font_scale_percent;
    }
    media
}

/// Carry a playing animation's place and pace across a relayout media replacement: the current file
/// place (`current_frame_of_file`), elapsed wait served (`last_frame_time.elapsed()`), hand-chosen
/// pace (`AnimationPlayback::wanted`), merged old frames (`merge_the_run`) and known total frames.
///
/// Only when `media` is an animation and old media has the same `media_type`; otherwise returns
/// `media` unchanged. Decode resumes at the pin's place (`pin_media_load`); `ImageFrame::file_index`
/// identifies file places (frames may start mid-file or have released frames, so list index is not a
/// place). New media starts with `last_frame_time = Instant::now()`; subtracting the served wait keeps
/// the next frame due when it would have been without the resize (no frame delay shown twice).
/// `current_frame` becomes the first merged frame with `file_index >= wanted` (or the last frame).
/// Takes `CURRENT_MEDIA` internally; call before the explicit install lock (`keep_text_place` rule).
pub(super) fn keep_animation_place(media: MediaData) -> MediaData {
    if !media.media_type.is_animation() {
        return media;
    }
    let Ok(current) = CURRENT_MEDIA.lock() else {
        return media;
    };
    let Some(old) = current
        .as_ref()
        .filter(|old| old.media_type == media.media_type)
    else {
        return media;
    };
    let wanted = old.current_frame_of_file();
    let served = old.last_frame_time.elapsed();
    // Preserve known file length: keeps a run already holding every file place from stopping on its
    // last frame while the head-sharpening pass runs (`known_frame_count`, `has_all_file_frames`).
    let known_total = old.known_frame_count();

    let mut media = media;
    // Carry the hand-chosen pace (`AnimationPlayback::wanted`): resetting to the file's pace on every
    // scrubbed relayout would make the FPS control snap back.
    media.animation.wanted = old.animation.wanted;
    // Merge the run the pin was playing with the answer's startup frames by `file_index`: old frames
    // stay at places the answer lacks, answer frames replace matching places, sorted by `file_index`
    // (`merge_the_run`, `MediaData::sync_shared_frames`). Without it the run starts at the resumed
    // place with only `ANIMATION_STARTUP_FRAMES` frames and a scrub finds holes.
    merge_the_run(&mut media, &old.frames);
    media.known_total_frames = media.known_total_frames.or(known_total);
    media.current_frame = wanted.map_or(0, |wanted| {
        media
            .frames
            .iter()
            .position(|frame| frame.file_index >= wanted)
            .unwrap_or_else(|| media.frames.len().saturating_sub(1))
    });
    media.last_frame_time = Instant::now()
        .checked_sub(served)
        .unwrap_or_else(Instant::now);
    media
}

/// Merge the run the pin was playing (`old`) around the relayout answer's `media.frames` by
/// `file_index`, sorted by place.
///
/// CONTRACT: answer frames replace old frames with the same `file_index`; old frames stay at places
/// the answer does not have. Duplicate old `file_index` is skipped. Caller sets `current_frame`
/// afterward (`keep_animation_place`).
/// GOTCHA: returns early when either side is empty, leaving `media.frames` as-is (does not retain
/// `old` when the answer had no frames).
fn merge_the_run(media: &mut MediaData, old: &[Arc<ImageFrame>]) {
    if old.is_empty() || media.frames.is_empty() {
        return;
    }

    let mut frames: Vec<Arc<ImageFrame>> = Vec::with_capacity(old.len() + media.frames.len());
    for held in old {
        if frames
            .iter()
            .any(|frame: &Arc<ImageFrame>| frame.file_index == held.file_index)
        {
            continue;
        }
        frames.push(Arc::clone(held));
    }
    for answer_frame in media.frames.drain(..) {
        match frames
            .iter()
            .position(|held| held.file_index == answer_frame.file_index)
        {
            Some(at) => frames[at] = answer_frame,
            None => frames.push(answer_frame),
        }
    }
    frames.sort_by_key(|frame| frame.file_index);
    media.frames = frames;
}

/// Cold-pin press debounce window, UNIT: ms. `take_the_cold_pins_file` drops a second take within
/// this duration of the previous one.
///
/// WHY: the hook may count/publish one hand's press twice (key plus bound button, or one edge read on
/// two ticks), which would raise two windows/loads for one press; a real second press is far slower.
/// GOTCHA: 20 ms is not below every loop wait: `FRAME_WAIT_MS` is 16 ms (`src/ui/preview_window/tick.rs`);
/// `STATIC_PIN_WAIT_MS` is 50 ms and `PIN_TRANSPORT_REPAINT_MS` is 250 ms.
const A_COLD_PIN_PRESS_IS_ANSWERED_FOR: Duration = Duration::from_millis(20);

/// Take the file a cold pin press named from the Explorer hook's published pointer path.
/// Destructive (`crate::app::seam::take_the_pointer_file`): `None` when no path was published, or
/// when this press was already answered within `A_COLD_PIN_PRESS_IS_ANSWERED_FOR` (debounce
/// timestamp in `PIN_INSTALL_STATE.cold_pin_answered`).
/// GOTCHA: the pointer path is taken before the debounce check, so a debounced duplicate consumes it.
pub(super) fn take_the_cold_pins_file() -> Option<PathBuf> {
    let path = crate::app::seam::take_the_pointer_file()?;

    let mut state = PIN_INSTALL_STATE
        .lock()
        .unwrap_or_else(|held| held.into_inner());
    let now = Instant::now();
    if state
        .cold_pin_answered
        .is_some_and(|at| now.duration_since(at) < A_COLD_PIN_PRESS_IS_ANSWERED_FOR)
    {
        note_pin_trace!(
            "cold pin: {} is already answered by this press",
            pin_trace::path_name(&path)
        );
        return None;
    }
    state.cold_pin_answered = Some(now);
    drop(state);

    Some(path)
}

/// Whether a cold pin press may raise a window: only when `!pinned()` (no pin standing or collapsed
/// into its bubble). With a pin up the press belongs to it; see `take_up_a_cold_pin` and the
/// `PinCold` arm in `src/ui/preview_window/event_loop.rs`.
pub(super) fn a_cold_press_raises_a_window() -> bool {
    !pinned()
}

/// Take the pin up cold on `path`: no hover preview stands, so the pin is built whole at its own box
/// (pin layout rules, not hover placement).
///
/// Applies when `Preview Mode → Pin Mode Only` (hover gate off, `preview_enabled` false) or a press
/// has no hover to take up: the pin key names the file under the hand and the user asked for a pin.
/// Nothing of a hover is sized/placed/painted; the box comes from `a_cold_pins_box_of` (`pinned_room`
/// plus `pin_update_box`, same rules as swaps).
///
/// CONTRACT: only a settled box raises a window (`a_cold_pins_shape` requires `ColdPinOwed::TheFile`).
/// `TheBox`/`Nothing` returns `None` without building a window (and clears any noted next-pin document
/// mode); callers observe the wait through `waiting` (`pin_cold_wait`) and retry via
/// `take_a_cold_pins_answer`. On success installs `CURRENT_MEDIA` (engine media from
/// `pinned_engine_media` or `create_loading_media_of_kind`), takes the pin up with
/// `take_up_pinned_window_with_facts`, shows it (`hold_the_band_for_the_arrival` before
/// `show_pinned_window`), publishes the pointer hold and notes the file in flight and as a pick.
///
/// # Safety
/// `hwnd` must be a live preview/pin window owned by the calling preview-loop thread; mutates global
/// pin/`CURRENT_MEDIA` state and performs Win32 calls on `hwnd` (`pin_set_focusable`,
/// `show_pinned_window`, `publish_pointer_hold`).
pub(super) unsafe fn take_up_a_cold_pin(
    hwnd: HWND,
    path: &Path,
    at: (i32, i32),
    generation: u64,
    room: (u32, u32),
    waiting: &mut Option<PathBuf>,
) -> Option<()> {
    let hover = Arc::new(HoverFacts::read(path));
    let bounds = work_area_at(at.0, at.1);
    let dpi = dpi_at(at.0, at.1);
    let screen_height = screen_height_at(at.0, at.1);

    let measured = media_dimensions_of(&hover, path, bounds, dpi, screen_height);

    // Decide what the file is owed before building anything: `TheBox` and `Nothing` both raise no window.
    let owed = a_cold_pins_file_is_owed_of(&hover, generation, room, measured, waiting);

    note_pin_trace!(
        "cold pin: {} is owed {:?} at {},{} w/ box {}",
        pin_trace::path_name(path),
        owed,
        at.0,
        at.1,
        measured
            .map(|(width, height)| format!("{width}x{height}"))
            .unwrap_or_else(|| "-".to_string())
    );

    // Refusal (no shape): give back any document mode a repin noted for this take-up. No window is
    // built, so the `begin_a_take_up` inside `take_up_pinned_window_with_facts` never consumes it; a
    // leftover would apply to the next unrelated pin (`clear_the_next_pins_document_mode`). The
    // `PinCold` arm clears on its own refusal; this also covers the cold-wait answer path.
    let Some(shape) = a_cold_pins_shape(measured, owed) else {
        clear_the_next_pins_document_mode();
        return None;
    };

    let content = a_cold_pins_box_of(&hover, shape, bounds, dpi);
    let anticipated_kind = a_cold_pins_kind_of(&hover);
    note_pin_trace!(
        "cold pin: {} at {} on {},{} kind {:?} shape {}x{}",
        pin_trace::path_name(path),
        pin_trace::a_box(content),
        at.0,
        at.1,
        anticipated_kind,
        shape.0,
        shape.1
    );

    // Engine-drawn kinds (SVG/HTML/font) have no frames: `pinned_engine_media` supplies their
    // kind-only media here (same fallback a hover take-up makes,
    // `src/ui/preview_window/event_loop.rs`); an empty/other slot would fail `pin_media_is_alive` and
    // close the pin. Other kinds get `create_loading_media_of_kind` (arc frame carrying the anticipated
    // kind; opaque fill when the kind is Some) so take-up reads this file's chrome until the load
    // lands. Slot is overwritten whole: it held the previous hover's media.
    let stand_in = match pinned_engine_media(path) {
        Some(engine) => engine,
        None => create_loading_media_of_kind(
            (content.2 - content.0).max(1) as u32,
            (content.3 - content.1).max(1) as u32,
            anticipated_kind,
        ),
    };
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(stand_in);
    }

    let pin = take_up_pinned_window_with_facts(path, content, Some(hover));
    let kind = current_media_type();
    pin_stands_in_its_own_window(pin_should_stand_in_its_own_window(kind, path));
    install(pin);
    ask_the_bands_playlist();
    arm_pin_to_the_front();
    pin_taskbar::refresh_pin_taskbar_title();

    // Make the loop's preview window activatable so a click can focus the pin (`pin_set_focusable`
    // removes `WS_EX_NOACTIVATE`); it does not take focus until the hand presses it. A pin in its own
    // window (`pin_is_its_own_window`) is already activatable (`src/ui/preview_window/pin_real_window.rs`).
    if !pin_is_its_own_window() {
        pin_set_focusable(hwnd, true);
    }

    // Siblings (engine/player/host windows) are placed in the pin's band
    // (`place_pinned_siblings`).
    //
    // The window comes up at the press on the stand-in: arc frame for app-drawn kinds
    // (`create_loading_media_of_kind`); for an engine page `show_pinned_window` itself holds until the
    // page is on screen (`the_pins_page_is_on_the_screen`). PinLoad/install swaps the real frame in.
    //
    // ORDER: hold the arrival band before showing. `show_pinned_window` places the window in
    // `band_place()`, which reads `PIN_BAND_HELD`; a hold taken after the show would leave the
    // stand-in's first placement in the ordinary band, then raise it only later
    // (`hold_the_band_for_the_arrival`, `note_the_pin_arrived`).
    hold_the_band_for_the_arrival();
    show_pinned_window(hwnd);
    // Tell an adopted mpv whose setting governs its pin window now, as on a hover
    // (`settle_pinned_mpv_ontop`).
    settle_pinned_mpv_ontop();
    place_pinned_siblings();
    publish_pointer_hold(pinned_window());

    note_the_pin_file_in_flight(Some(path));
    note_the_pick(PickRoad::Update, path);

    Some(())
}

/// Cold pin shape: `Some(measured)` only when `owed == ColdPinOwed::TheFile`; `None` for `TheBox` or
/// `Nothing`, which raise no window (see `take_up_a_cold_pin`).
pub(super) fn a_cold_pins_shape(
    measured: Option<(u32, u32)>,
    owed: ColdPinOwed,
) -> Option<(u32, u32)> {
    measured.filter(|_| owed == ColdPinOwed::TheFile)
}

/// Test wrapper: `a_cold_pins_box_of` on freshly read `HoverFacts`.
#[cfg(test)]
pub(super) fn a_cold_pins_box(
    path: &Path,
    shape: (u32, u32),
    bounds: ScreenBounds,
    dpi: u32,
) -> ScreenRegion {
    a_cold_pins_box_of(&HoverFacts::read(path), shape, bounds, dpi)
}

/// Box a cold pin's file is taken up at: pin layout rule, not a hover placement.
///
/// `bounds` is the work area at the press/cursor display; room = `pinned_room` with chrome anticipated
/// from `a_cold_pins_kind_of(hover)` (`pin_transport_kind`, `pin_overlay_chrome` with
/// `the_take_ups_document_mode`, `pinned_caption_height`). `CURRENT_MEDIA` is not yet the stand-in
/// here; the take-up later reads chrome from that stand-in, built with the same anticipated kind.
/// Scale = `effective_preview_scale_of(hover, hover.scales)`; fits `shape` via `pin_update_box`. Kinds
/// with `pin_keeps_its_box_of` (Text, Archive/Peazip listing, Audio card) are re-centred in the room at
/// their fitted size (`centred_at`, matching `pin_update_content`).
pub(super) fn a_cold_pins_box_of(
    hover: &HoverFacts,
    shape: (u32, u32),
    bounds: ScreenBounds,
    dpi: u32,
) -> ScreenRegion {
    let path = hover.probe.path();
    let kind = a_cold_pins_kind_of(hover);
    let page_runs = matches!(kind, Some(MediaType::EngineSvg | MediaType::EngineFont))
        && webview_preview::page_runs(path);
    // Anticipated document mode: a cold pin has not written PIN_DOCUMENT_FULL yet, so ask the next
    // take-up's mode (`the_take_ups_document_mode`; no pin stands -> next take-up's). Full-mode Pdf is
    // Free (chrome in bands, room minus caption); preview-mode Pdf is Shaped (chrome overlays, room =
    // whole bounds).
    let document_is_full = the_take_ups_document_mode();
    let room = pinned_room(
        bounds,
        dpi,
        pin_transport_kind(kind),
        pin_overlay_chrome(kind, page_runs, document_is_full),
        pinned_caption_height(dpi, kind),
    );
    let scale = effective_preview_scale_of(hover, hover.scales);

    let laid_out = pin_update_box(room.region(), shape, scale);
    if pin_keeps_its_box_of(hover) {
        return centred_at(
            (laid_out.2 - laid_out.0, laid_out.3 - laid_out.1),
            ((room.left + room.right) / 2, (room.top + room.bottom) / 2),
        );
    }

    laid_out
}

/// Anticipated `MediaType` of a cold pin's file, from `HoverFacts`/router without decoding: the
/// stand-in kind for `create_loading_media_of_kind` and the chrome basis for `a_cold_pins_box_of`.
///
/// `None` when `pinned_engine_media(path)` supplies engine media directly (Vector/Text/Fonts), when
/// `hover.routed_kind()` is `None`, or when Fonts cannot be drawn by the engine (`engine_kind_of`
/// None). The stand-in kind matters because take-up reads chrome from `CURRENT_MEDIA`, not the path;
/// a wrong/absent kind measures the wrong room. `install_pinned_media` replaces the stand-in with the
/// loader's real media, so a wrong anticipation costs one take-up's chrome.
pub(super) fn a_cold_pins_kind_of(hover: &HoverFacts) -> Option<MediaType> {
    let path = hover.probe.path();
    if pinned_engine_media(path).is_some() {
        return None;
    }

    let routed = hover.routed_kind()?;

    // Only read bytes when picture scales differ (`animated_scale_for` returns `Some` only if
    // `scales.animated != scales.picture` and `image_is_animated`); the name cannot settle animation.
    if routed == PreviewType::Images && animated_scale_for(path, hover.scales).is_some() {
        return Some(MediaType::AnimatedGif);
    }

    // Browser-drawn file: same engine-kind predicate as the hover handover (`engine_kind_of`).
    match engine_kind_of(path) {
        Some(PreviewType::Vector) | Some(PreviewType::Text) => return Some(MediaType::EngineSvg),
        Some(PreviewType::Fonts) => return Some(MediaType::EngineFont),
        _ => {}
    }

    // Full-mode Document/Libre/Calibre: anticipate Pdf when a whole PDF exists (`viewer_pdf_for`) or is
    // owed (`whole_pdf_is_owed`); the pin will be Chromium-drawn with kind-only media (not the engine
    // raster) and the arc turns in the document's band while `wait_for_the_whole_document` waits.
    // Preview mode or no whole owed falls through to the match below.
    if matches!(
        routed,
        PreviewType::Document | PreviewType::Libre | PreviewType::Calibre
    ) && the_take_ups_document_mode()
        && (crate::engines::pdf_viewer::viewer_pdf_for(path).is_some()
            || crate::engines::pdf_viewer::whole_pdf_is_owed(path, the_take_ups_document_mode()))
    {
        return Some(MediaType::Pdf);
    }

    Some(match routed {
        PreviewType::Videos => match video_route(path) {
            VideoRoute::MediaEngine => MediaType::NativeVideo,
            _ => MediaType::Video,
        },
        PreviewType::Audio => MediaType::Audio,
        PreviewType::Text => MediaType::Text,
        PreviewType::Ebook => {
            if pdf_preview::is_pdf_preview(path) {
                MediaType::Pdf
            } else {
                MediaType::Comic
            }
        }
        PreviewType::Archives => MediaType::Archive,
        PreviewType::Peazip => MediaType::Peazip,
        PreviewType::Document => MediaType::Office,
        PreviewType::Libre => MediaType::Libre,
        PreviewType::Magick => MediaType::Magick,
        PreviewType::Calibre => MediaType::Calibre,
        PreviewType::Design => MediaType::Design,
        PreviewType::Vector => MediaType::Vector,
        PreviewType::Models => MediaType::Model,
        // Fonts: `engine_kind_of` above returned `EngineFont` when the engine draws it; a font this
        // machine cannot draw reaches here -> `None` (nothing here draws it).
        PreviewType::Fonts => return None,
        PreviewType::Images => {
            if dds_image::is_dds_file(path) {
                MediaType::Dds
            } else {
                MediaType::StaticImage
            }
        }
    })
}

/// Path-based entry for a cold pin's file decision: reads `HoverFacts` and delegates to
/// `a_cold_pins_file_is_owed_of`. Callers: `take_a_cold_pins_answer`, tests.
pub(super) fn a_cold_pins_file_is_owed(
    path: &Path,
    generation: u64,
    room: (u32, u32),
    measured: Option<(u32, u32)>,
    waiting: &mut Option<PathBuf>,
) -> ColdPinOwed {
    if measured.is_none() {
        *waiting = None;
        return ColdPinOwed::Nothing;
    }
    a_cold_pins_file_is_owed_of(&HoverFacts::read(path), generation, room, measured, waiting)
}

/// Decide what a cold pin's file is owed before a window exists: a file to load (`TheFile`), a box
/// (`TheBox`), or nothing here can draw (`Nothing`), and record/clear the wait in `waiting`.
///
/// A file decision, not a pin decision: works before a window; `page_is_on_the_way_with(&hover.probe)`
/// asks engine rendering (`request_engine_render`, same call a hover load makes) from the hover's
/// single probe, `video_probe_due` starts `spawn_video_probe`, `measure_waiting` reports a running
/// measurement.
/// ORDER: when `waiting == Some(path)` (this file's wait is already out) no probe/render request is
/// repeated; a fresh ask has `waiting != Some(path)`. A page counts as owed when
/// `paging && (asked || waiting == Some(path))`.
/// `measured == None` -> `Nothing`, clears `waiting`. Otherwise `TheBox` for unprobed/reading/owing
/// page; `paging` with no request taken -> `Nothing`; else `TheFile`. `waiting`: cleared for
/// `TheFile`, set to `Some(path)` for every other outcome (including `Nothing` when `measured` was
/// `Some`).
pub(super) fn a_cold_pins_file_is_owed_of(
    hover: &HoverFacts,
    generation: u64,
    room: (u32, u32),
    measured: Option<(u32, u32)>,
    waiting: &mut Option<PathBuf>,
) -> ColdPinOwed {
    let path = hover.probe.path();
    // No measured box: `Nothing`, and clear waiting (no window can be built from no shape).
    if measured.is_none() {
        *waiting = None;
        return ColdPinOwed::Nothing;
    }

    let unprobed = video_probe_due(hover);
    let paging = page_is_on_the_way_with(&hover.probe);
    let reading = measure_waiting(path);

    // Ask once per cold wait: skip probe/render requests while waiting already names this file, so
    // answers do not relaunch work already running. A fresh press (waiting None/other) asks.
    let mut asked = false;
    if waiting.as_deref() != Some(path) {
        if unprobed {
            spawn_video_probe(path.to_path_buf(), generation);
        }
        if paging {
            // Router names the reader that owes the page; same request call a hover load makes
            // (`request_engine_render`).
            asked = request_engine_render(path, generation, room).is_some();
        }
        note_pin_trace!(
            "cold pin: {} owes a box (asked {}, unprobed {}, reading {})",
            pin_trace::path_name(path),
            asked as u8,
            unprobed as u8,
            reading as u8
        );
    }

    // Page owed if this call asked it or the wait was already recorded for this path.
    let owing_a_page = paging && (asked || waiting.as_deref() == Some(path));

    let owed = if unprobed || reading || owing_a_page {
        ColdPinOwed::TheBox
    } else if paging {
        // Page routed but request took nothing (no installed reader / kind row off / not due): nothing is
        // coming, so the cold press builds no window (`a_cold_pins_shape` in `take_up_a_cold_pin`).
        ColdPinOwed::Nothing
    } else {
        ColdPinOwed::TheFile
    };

    note_pin_trace!(
        "cold pin: {} is owed {:?}",
        pin_trace::path_name(path),
        owed
    );

    match owed {
        ColdPinOwed::TheFile => *waiting = None,
        _ => *waiting = Some(path.to_path_buf()),
    }

    owed
}

/// What a cold pin's file is owed, decided before a window exists (`a_cold_pins_file_is_owed_of`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum ColdPinOwed {
    /// Box in hand: take up the pin on a stand-in and start `PinLoad` (`a_cold_pins_plan`); video/audio
    /// players start from the swap that follows (`swap_pinned_media`).
    TheFile,
    /// A measure, video probe or engine page still owes the box: no window yet; `waiting` holds the path
    /// and the loop watches `pin_cold_wait` / answers through `take_a_cold_pins_answer`.
    TheBox,
    /// Nothing draws the file and nothing is coming: no window, no failure cross (`take_up_a_cold_pin`).
    Nothing,
}

/// Load plan for a cold pin whose box is in hand (`Some(PinUpdate)`), or `None` when the cold plan is
/// `Awaiting`/absent.
/// Uses `pin_cold_update_plan` (`plan_the_pin_file(path, false)`): a pick's plan without refusing the
/// file already on screen (the cold pin already stands on its stand-in). Called after take-up installed
/// the pin; `PinLoad::start` consumes the update.
pub(super) fn a_cold_pins_plan(path: &Path) -> Option<PinUpdate> {
    match pin_cold_update_plan(&path.to_path_buf()) {
        Some(PinPlan::Show(update)) => Some(update),
        _ => None,
    }
}

/// Outcome of a cold-wait answer (`take_a_cold_pins_answer`).
///
/// `NotThisFiles`: `waiting` does not name this path; state untouched (caller leaves the answer to
/// hover handling, e.g. `note_a_page_ready`).
/// `Answered`: this file's wait was handled without a window (`!ok`, `TheBox`, `Nothing`, or a pin is
/// already up).
/// `Raised`: take-up built a pin; `answer_a_cold_wait` calls `note_the_pin_arrived` for the arrival.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum ColdPinAnswer {
    NotThisFiles,
    Answered,
    Raised,
}

impl ColdPinAnswer {
    pub(super) fn answered(self) -> bool {
        !matches!(self, Self::NotThisFiles)
    }

    pub(super) fn raised(self) -> bool {
        matches!(self, Self::Raised)
    }
}

/// Handle a wait answer for a cold pin: `path` was waiting (`waiting == Some(path)`), with `ok` from
/// the engine/measure/probe. Returns `NotThisFiles` without touching state when `waiting` names
/// another path.
///
/// `!ok`: clears `waiting`; if a pin is up queues `end_pin_state(Reason::MediaGone)`; returns
/// `Answered`. `ok`: reads the display at the cursor (`cursor_screen_point` fallback `(0, 0)`,
/// `work_area_at`, `dpi_at`, `screen_height_at`), measures `media_dimensions(path)`, re-asks
/// `a_cold_pins_file_is_owed(path, ...)`: `TheBox`/`Nothing` -> `Answered`; `TheFile` with
/// `a_cold_press_raises_a_window()` -> `take_up_a_cold_pin(hwnd, path, at, generation, ...)` and
/// `PinLoad::start` from `a_cold_pins_plan`, returning `Raised`; a pin already up -> `Answered`.
pub(super) fn take_a_cold_pins_answer(
    hwnd: HWND,
    path: &Path,
    ok: bool,
    generation: u64,
    waiting: &mut Option<PathBuf>,
    load: &mut Option<PinLoad>,
    request: &mut Option<PreviewMessage>,
) -> ColdPinAnswer {
    if waiting.as_deref() != Some(path) {
        return ColdPinAnswer::NotThisFiles;
    }

    if !ok {
        // Reader refused the file: clear the wait. A standing pin is ended with MediaGone rather than
        // left showing an arc over an answered question (`Reason::MediaGone`).
        *waiting = None;
        if pinned() {
            *request = Some(end_pin_state(Reason::MediaGone));
        }
        return ColdPinAnswer::Answered;
    }

    // Read the display at the current cursor (fallback point `(0, 0)`) with the same display helpers a
    // cold press uses (`a_cold_pins_box_of`): work area/DPI/screen height feed `media_dimensions` and
    // `a_cold_pins_file_is_owed`.
    let at = cursor_screen_point().unwrap_or_default();
    let bounds = work_area_at(at.0, at.1);
    let shape = media_dimensions(
        path,
        bounds,
        dpi_at(at.0, at.1),
        screen_height_at(at.0, at.1),
    );

    match a_cold_pins_file_is_owed(path, generation, bounds.room(), shape, waiting) {
        // Another owner still owes the box; `a_cold_pins_file_is_owed` kept `waiting = Some(path)`, so
        // the loop keeps polling `pin_cold_wait`.
        ColdPinOwed::TheBox => ColdPinAnswer::Answered,
        ColdPinOwed::Nothing => {
            if pinned() {
                *request = Some(end_pin_state(Reason::MediaGone));
            }
            ColdPinAnswer::Answered
        }
        ColdPinOwed::TheFile => {
            // Only a press with no pin up takes up a cold pin (`a_cold_press_raises_a_window`); a pin
            // already up is left as is.
            let raised_window = a_cold_press_raises_a_window().then(|| {
                // SAFETY: `hwnd` is the loop's live preview window and this runs on the loop thread;
                // `take_up_a_cold_pin` mutates loop pin state and calls Win32 on `hwnd`.
                unsafe { take_up_a_cold_pin(hwnd, path, at, generation, bounds.room(), waiting) }
            });

            // Take-up installed the pin at its box; start loading the file for that box with the cold plan.
            if matches!(raised_window, Some(Some(()))) {
                *load = a_cold_pins_plan(path).map(|update| PinLoad::start(path, update, None));
                ColdPinAnswer::Raised
            } else {
                ColdPinAnswer::Answered
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `ColdPinAnswer::{answered,raised}` truth table: `NotThisFiles` -> `(false, false)`, `Answered` ->
    /// `(true, false)`, `Raised` -> `(true, true)`.
    #[test]
    fn cold_pin_answers_map_to_their_answered_and_raised_handling() {
        let cases = [
            (ColdPinAnswer::NotThisFiles, false, false),
            (ColdPinAnswer::Answered, true, false),
            (ColdPinAnswer::Raised, true, true),
        ];
        for (answer, answered, raised) in cases {
            assert_eq!(
                answer.answered(),
                answered,
                "`{answer:?}` answered is {answered}"
            );
            assert_eq!(answer.raised(), raised, "`{answer:?}` raised is {raised}");
        }
    }

    /// `wait_for_the_whole_document`: a `-full` artifact refused (`document_cache::refuse`) or present
    /// (`document_cache::store` as `PageKind::Pdf`) makes `whole_pdf_is_owed` false, so the wait returns
    /// `true` at once without requesting a conversion. Uses a LibreOffice `-full` name (`whole_engine`;
    /// `pdf_viewer::whole_pdf_is_owed`).
    #[test]
    fn the_whole_document_wait_ends_where_the_owing_ends() {
        let folder = std::env::temp_dir().join("rust-hover-preview-document-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let cancel = AtomicBool::new(false);
        let whole =
            crate::engines::document_cache::whole_engine(OfficeEngine::LibreOffice.as_str());

        let refused = folder.join("pin-load-whole-refused.wpd");
        std::fs::write(&refused, b"a document").expect("a written document");
        crate::engines::document_cache::refuse(&refused, &whole);
        assert!(
            wait_for_the_whole_document(&refused, &cancel),
            "a whole turned down ends the wait and the load goes on to the hover's page"
        );
        crate::engines::document_cache::forget(&refused, &whole);
        let _ = std::fs::remove_file(&refused);

        let landed = folder.join("pin-load-whole-landed.wpd");
        std::fs::write(&landed, b"a document").expect("a written document");
        crate::engines::document_cache::store(
            &landed,
            &whole,
            crate::engines::document_cache::PageKind::Pdf,
            b"%PDF-1.7 the whole document",
        )
        .expect("a kept whole document");
        assert!(
            wait_for_the_whole_document(&landed, &cancel),
            "a whole in hand was never owed, and the load goes on to it"
        );
        crate::engines::document_cache::forget(&landed, &whole);
        let _ = std::fs::remove_file(&landed);
    }
}
