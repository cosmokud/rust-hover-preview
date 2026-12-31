//! `run_preview_window`: the preview window's message loop, one tick at a time.
//!
//! WHY one giant function: each match arm is one message kind the window answers and the arm
//! order is the answer order (an arm's side effects are read by the arms after it). Splitting a
//! decision (a loading pin, an ended media, a returned pointer) across helpers means telling each
//! piece what the others decided, which changes behavior. Do not extract helpers out of the tick.

use super::pin_trace::note_pin_trace;
use super::playback_trace::note_playback_trace;
use super::*;

const PREVIEW_CLASS: PCWSTR = w!("RustHoverPreviewWindow");

/// UNIT: Duration (5 s). Time nothing of this app's may be on screen before the idle GDI/layered
/// surfaces are given back (`release_idle_surfaces`); outlasts the gap between hovers and stays
/// well short of the away flush (`crate::app::away_flush::flush_the_caches`) that drops caches.
const IDLE_SURFACES_AFTER: Duration = Duration::from_secs(5);

pub fn run_preview_window() {
    // Ask the installed mpv once, on its own thread, which `--focus-on*` switch it parses
    // (`video_launch::probe_focus_on_once`); no hover waits on it.
    video_launch::probe_focus_on_once();

    // Windows.Data.Pdf page sizes and WIC picture sizes need a COM apartment on this thread
    // before the first layout asks for one.
    pdf_preview::initialize_apartment();
    wic_image::initialize_apartment();

    let (tx, rx): (Sender<PreviewMessage>, Receiver<PreviewMessage>) = channel();

    // Publish the loop's channel sender: every other thread posts `PreviewMessage` through it
    // (`app::seam::send_preview`) and the loop's `rx` below is the single reader.
    if let Ok(mut sender) = PREVIEW_SENDER.lock() {
        *sender = Some(tx);
    }

    unsafe {
        let hinstance = GetModuleHandleW(None).unwrap();

        let wc = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            style: CS_HREDRAW | CS_VREDRAW,
            lpfnWndProc: Some(window_proc),
            cbClsExtra: 0,
            cbWndExtra: 0,
            hInstance: hinstance.into(),
            hIcon: Default::default(),
            hCursor: LoadCursorW(None, IDC_ARROW).unwrap_or_default(),
            hbrBackground: Default::default(),
            lpszMenuName: PCWSTR::null(),
            lpszClassName: PREVIEW_CLASS,
            hIconSm: Default::default(),
        };

        RegisterClassExW(&wc);

        // Class for a collapsed pin's round bubble: a separate window while the collapsed pin's
        // window is hidden, drawn as a small circle wherever the user left it
        // (`pin_bubble::PIN_BUBBLE_CLASS`).
        let bubble_class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            style: CS_HREDRAW | CS_VREDRAW,
            lpfnWndProc: Some(pin_bubble_proc),
            cbClsExtra: 0,
            cbWndExtra: 0,
            hInstance: hinstance.into(),
            hIcon: Default::default(),
            hCursor: LoadCursorW(None, IDC_ARROW).unwrap_or_default(),
            hbrBackground: Default::default(),
            lpszMenuName: PCWSTR::null(),
            lpszClassName: PIN_BUBBLE_CLASS,
            hIconSm: Default::default(),
        };

        RegisterClassExW(&bubble_class);

        // Class for the taskbar stand-in a pin leaves when put away into the taskbar rather than
        // the bubble: borderless top-level, icon and title only, no frame/caption. Two forms
        // (`pin_taskbar.rs`): on-screen pin -> un-minimized and DWM-mirrored
        // (`show_pin_taskbar_mirroring`); put-away pin -> minimized with the app's still bitmap
        // forced (`show_pin_taskbar`); kept 1x1 at `TASKBAR_OFFSCREEN` as stand-in state
        // (`pin_taskbar::PIN_TASKBAR_CLASS`).
        //
        // A window class takes its icon once at RegisterClassExW time, so the app's own icon is
        // registered here (`crate::app::app_icon::app_icon`); the Shell draws the button with it.
        let taskbar_icon = crate::app::app_icon::app_icon();
        let taskbar_class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            style: CS_HREDRAW | CS_VREDRAW,
            lpfnWndProc: Some(pin_taskbar_proc),
            cbClsExtra: 0,
            cbWndExtra: 0,
            hInstance: hinstance.into(),
            hIcon: taskbar_icon,
            hCursor: LoadCursorW(None, IDC_ARROW).unwrap_or_default(),
            hbrBackground: Default::default(),
            lpszMenuName: PCWSTR::null(),
            lpszClassName: PIN_TASKBAR_CLASS,
            hIconSm: taskbar_icon,
        };

        RegisterClassExW(&taskbar_class);

        // Class for the card menu's own overlay window: a panel above the card instead of rows
        // inside it, so a menu taller than the card is not clipped by the card's edges
        // (`pin_menu_window::PIN_MENU_CLASS`).
        let menu_class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            style: CS_HREDRAW | CS_VREDRAW,
            lpfnWndProc: Some(pin_menu_proc),
            cbClsExtra: 0,
            cbWndExtra: 0,
            hInstance: hinstance.into(),
            hIcon: Default::default(),
            hCursor: LoadCursorW(None, IDC_ARROW).unwrap_or_default(),
            hbrBackground: Default::default(),
            lpszMenuName: PCWSTR::null(),
            lpszClassName: PIN_MENU_CLASS,
            hIconSm: Default::default(),
        };

        RegisterClassExW(&menu_class);

        let hwnd = CreateWindowExW(
            WS_EX_LAYERED | WS_EX_TOOLWINDOW | WS_EX_TOPMOST | WS_EX_NOACTIVATE,
            PREVIEW_CLASS,
            w!("Preview"),
            WS_POPUP,
            0,
            0,
            1,
            1,
            None,
            None,
            hinstance,
            None,
        )
        .unwrap();

        PREVIEW_HWND.store(hwnd.0 as isize, Ordering::SeqCst);

        // Path of the film the loop's current player was started for; cleared when it ends/hides.
        // Gates the `video_start` reveal (a stale player is stopped) and names the film for
        // topmost re-assertion and loop handling.
        let mut current_video_path: Option<PathBuf> = None;
        // DPI the sound card on screen is painted at: hover layout's display dpi, or the pin's dpi
        // when a card is installed into a pin (`pin_install`); its clock repaints at this scale.
        let mut audio_card_dpi = 96u32;
        // When the on-screen sound's player was started (`None` = native engine clock, no own
        // player): `audio_clock` measures FFmpeg playback from it (`from + elapsed`).
        let mut audio_started: Option<Instant> = None;
        // Start offset of the sound's player in seconds (`0.0` = file start): `audio_clock` adds
        // it to `audio_started.elapsed()` where the player reports no position.
        let mut audio_start_offset = 0.0f64;
        // Seconds a key holds a pinned sound at (`None` = not held): the card's clock reads this
        // directly and `pinned_audio_chrome` picks the play glyph from it. FFmpeg player is killed
        // to hold and restarted from this second; native engine pauses in place
        // (`toggle_pinned_audio`). `Some(0.0)` also marks a pass ended held.
        let mut audio_paused: Option<f64> = None;
        // Deferred `Volume -> Audio Seek` (`Middle`/`Random`) when the sound's length was unknown
        // at start (start was 0.0): resolved and seeked on the first tick `audio_clock` reports a
        // duration, then cleared.
        let mut audio_share_seek: Option<AudioSeek> = None;
        // Last sound-card repaint: cadence is `AUDIO_CARD_REPAINT` (250 ms) at rest, or
        // `AUDIO_NAME_REPAINT` (33 ms) while a marquee moves, a sound plays or the beat falls.
        let mut audio_repaint_at = Instant::now();
        // Last beat value the sound card's mark was drawn with: once a pause stops the pulse,
        // `audio_beat > 0.0` drives the fall via `audio_meter::beat_fade` on the repaints that
        // follow.
        let mut audio_beat = 0.0f32;
        // Name marquee scroll state of the sound card on screen; built with the card
        // (`audio_preview::NameScroll::of`) so a changed hover starts from the beginning.
        let mut audio_name_scroll: Option<audio_preview::NameScroll> = None;
        // Facts-line marquee scroll state of the same card (`audio_facts_marquee` ->
        // `audio_preview::facts_scroll`), `None` when no track; rebuilt with the card too.
        let mut audio_facts_scroll: Option<audio_preview::NameScroll> = None;
        // Screen box (`x, y, w, h`, px) of the video player window on screen: pin's content band
        // or hover layout box; used for topmost re-assertion and hosted-player reveal/place.
        let mut video_pos: (i32, i32, i32, i32) = (0, 0, 0, 0);
        let mut last_topmost_check = Instant::now();
        // Last pin repaint instant (`PIN_TRANSPORT_REPAINT_MS` 250 ms playhead cadence), shared by
        // all pin repaint roads so one tick does not double-paint.
        let mut last_pin_repaint = Instant::now();
        // UNIT: Duration (33 ms, ~30 Hz). Repaint cadence for a collapsed pin's bubble while its
        // bars move (`playing && bubble_bars_are_moving()`: sound histogram bands and a film's
        // bars change every few ms). WHY: the only window redrawn for motion alone; well under
        // the 4 Hz transport playhead (`PIN_TRANSPORT_REPAINT_MS` 250 ms). Repaint also fires on
        // playback/file change and `BUBBLE_FRAME_READY` (see bubble repaint further down).
        const BUBBLE_REPAINT: Duration = Duration::from_millis(33);
        // Play state (`bubble_is_playing`) the collapsed pin's bubble was last painted for: a
        // key-paused film sends the loop nothing, so the polled answer differing from this is a
        // repaint trigger (`bubble_is_playing`).
        let mut last_bubble_playing: Option<bool> = None;
        // File (`pinned_path`) the collapsed pin's bubble was last painted for: a walk step
        // installs a new file without touching playback, the frame slot or the bars, so the path
        // difference repaints the bubble's picture for the new file.
        let mut last_bubble_path: Option<PathBuf> = None;
        // When the collapsed pin's bubble was last painted (heartbeat `BUBBLE_REPAINT`).
        let mut last_bubble_repaint = Instant::now();

        // Load worker: `spawn_load_worker` blocks on `load_request_slot` and sends each
        // `LoadResult` on `load_tx`; the tick drains `load_rx`.
        let (load_tx, load_rx): (Sender<LoadResult>, Receiver<LoadResult>) = channel();
        let load_request_slot: LoadRequestSlot = Arc::new((Mutex::new(None), Condvar::new()));
        let load_worker = spawn_load_worker(Arc::clone(&load_request_slot), load_tx);
        // Pin planner thread: slow pin questions (folder walk, Shell file open) answered off this
        // thread so a slow caption does not take its buttons with it (`spawn_pin_planner`).
        spawn_pin_planner();
        // Pin watchdog thread: gives up on a pin whose loop stopped ticking, which the loop itself
        // cannot notice (`spawn_pin_watchdog`; 20 s `PIN_STALL_MS`, 500 ms poll).
        spawn_pin_watchdog();
        let mut current_generation: u64 = 0;
        let mut seen_config_gen: u64 = crate::app::seam::config_generation();
        let mut pending_load: Option<PendingLoad> = None;
        let mut pending_load_cancel: Option<Arc<AtomicBool>> = None;
        let mut last_stream_overlay_repaint = Instant::now();
        // Pending engine page/picture/listing for the hover: `(path, generation)` returned by the
        // request (`request_office_render` / `request_engine_render`: first due reader in the
        // kind chain - Office, LibreOffice/CLI, ImageMagick, PeaZip, Calibre). `None` = nothing
        // awaited; LibreOffice/Calibre pages are polled (`engine_page_answer`), others answer by
        // message.
        let mut page_render_pending: Option<(PathBuf, u64)> = None;
        // `(path, generation)` of a hover video whose geometry probe runs off-thread; the hover
        // waits on it and replays when the matching `VideoProbed` answer lands.
        let mut video_probe: Option<(PathBuf, u64)> = None;
        // Hover/pin-wait session state machine: current show, cached facts/scales, replay flags,
        // pin wait slots (`src/ui/preview_window/hover_session.rs::HoverSession`).
        let mut session = HoverSession::new(current_hover_scales());
        // Return a put-away pin is owed on a picked file: set when a pick names a file nothing has
        // read yet (a window opened on the pick would flash the previous file during read +
        // decode) and answered when the file is on the window (`PreviewMessage::Pin` arm calls
        // `bring_a_put_away_pin_back`). Owed to the pin, not a file: an unshowable pick is
        // stepped over and the first showable file brings the pin back (`pin_failure_plan`).
        let mut pin_return_owed = false;
        // Whether the pin was the foreground on the last tick: a focus loss is `was_in_focus &&
        // !in_focus`, so a pin taken up unfocused is not closed on arrival. Reset when a new pin
        // is installed (`pin_installed_generation`; `a_pin_lost_the_focus`).
        let mut pin_was_in_focus = false;
        // Last `seam::presses_elsewhere()` count answered (a press outside every window of ours
        // closes a pin that never held focus: `a_press_elsewhere_closes_the_pin`); re-based on
        // each take-up (`pin_presses_at_take_up`) and updated every tick regardless of the
        // `Out of Focus` setting, so turning `Close` on never replays an older press.
        let mut pin_presses_seen = crate::app::seam::presses_elsewhere();
        let mut seen_pin_take_up = pin_window::pin_take_up_generation();
        let mut seen_pin_installed = pin_window::pin_installed_generation();
        // Front debt of a pinned window that just answered a pick: the click activates the listing
        // after reaching this loop, over the pin. Holds the band for `PIN_RAISE_GRACE` (250 ms,
        // extended by a late file): `PinFrontOwed`, `keep_pin_at_the_front`.
        let mut pin_front_owed: Option<PinFrontOwed> = None;
        // File picked while the pin is a collapsed bubble: held, not shown (a bubble has no
        // surface to show it in); the pin key restores the window on it
        // (`pin_key_restores_bubble` -> `pin_swap_requested`).
        let mut pin_bubble_pick: Option<PathBuf> = None;
        // Owed cold-press promotion: `(path, pressed_at, Option<bool> carried repin mode)` for
        // the synthetic hover a cold press raised; when that hover settles the pin arrives off it
        // (frame already decoded) via `pin_what_is_on_screen`. Carried mode survives a repin
        // superseded by the press (`supersede_owed_promotions`).
        let mut cold_promote_owed: ColdPromoteOwed = None;
        // Standing document pin to be taken up again on its file through its hover, because the
        // document mode was switched from its own menu (`pin_bubble::switch_document_mode`):
        // tuple = `(path, asked_at, full_mode)`. Pin ends first (`end_pin_state(Reason::Asked)`);
        // then a synthetic hover loads the file and promotes back into a pin when it settles, with
        // the cold fallback grace. `repin_hover_raised` (next local) gates the hover raise: it is
        // raised on the tick after the end, since the end's message is the tick's newest and a
        // hover raised alongside would be overwritten. Unlike a cold press, owes no invocation
        // gate: the pin is already up and a refused new press must not strand its file.
        let mut repin_owed: Option<(PathBuf, Instant, bool)> = None;
        let mut repin_hover_raised = false;
        // Load a pinned window has in flight (`PinLoad`: path, update plan, answer receiver, arc,
        // walk, cancel): the pin keeps showing its previous file until the answer lands; the arc
        // paints after `PinArc::spinner_delay` (`paint_pin_spinner`).
        let mut pin_load: Option<PinLoad> = None;
        // Started swap of the pin's file held for the media engine's first frame (`PinSwapHold`):
        // the standing file stays on screen (at its last frame for a video) with the load's arc
        // carried over, instead of showing the empty placeholder.
        let mut pin_swap_hold: Option<PinSwapHold> = None;
        // Off-thread relayout (re-read/decode at a new box) of a pinned window's own media; the
        // pin keeps drawing the standing picture scaled into the new box until the answer lands
        // (`PinRelayout`; no arc or spinner, the file and frame are already right).
        let mut pin_relayout: Option<PinRelayout> = None;
        // Box (`ScreenRegion`) a zoomed picture was last re-laid out for: the sharp re-read is
        // asked once per settled size, not on every tick (`pin_zoom_oversize_box`).
        let mut zoom_sharpened: Option<ScreenRegion> = None;
        // Instant of the last zoom frame: `step_pin_zoom` takes elapsed seconds since it (travel
        // speeds are px/s; the tick knows its real frame gap, not a fixed cadence).
        let mut last_zoom_frame = Instant::now();
        // Sub-notch wheel travel already applied to a text page: high-resolution wheels/precision
        // touchpads report less than a notch per message; the remainder stays for the next tick so
        // no travel is truncated (whole notches = `carry / WHEEL_DELTA`, see `notch_step`).
        let mut text_scroll_carry = 0i32;
        // Target volume in wheel units (`WHEEL_DELTA` 120 = one notch = `VOLUME_WHEEL_STEP` 5
        // percent; `WHEEL_LEVEL_UNITS_PER_PERCENT` = 24) so sub-notch messages move it
        // continuously; `None` until first wheel input (`volume_after_wheel_delta`).
        let mut volume_wheel_units: Option<i64> = None;
        // Target pace in wheel units (`WHEEL_DELTA` = one notch = 1 frame/s;
        // `WHEEL_FPS_UNITS_PER_FRAME`) so sub-notch messages move it continuously; `None` until
        // first wheel input (`fps_after_wheel_delta`).
        let mut fps_wheel_units: Option<i64> = None;
        // Active walk (`PinStep`): the file the pin's caption Next/Prev walks toward and the
        // playlist it steps through. Held across ticks so an unshowable file is stepped over and
        // the next file asked on a later tick rather than stopping the walk.
        let mut pin_walk: Option<PinStep> = None;
        // Start instant of the FFmpeg player (`MediaType::Video`) behind the pinned file on
        // screen; `None` for other kinds and when no pin is up. A player dead within
        // `PIN_PLAYER_GIVE_UP` (3 s) is a refusal, not an end-of-film
        // (`pin_media_failed_before_a_frame`).
        let mut pin_player_started: Option<Instant> = None;
        // In-flight planner folder read for a walk and its arc state (`PinWait`); off-thread, held
        // across ticks. Answered by `PinAnswered`, given up after `PIN_JOB_GIVEUP` (15 s), painted
        // at the shared load-arc cadence.
        let mut pin_walk_wait: Option<PinWait> = None;
        // Arc state (`PinArc`) of the wait for a picked file's box (read, probe or engine page:
        // `pin_awaiting_box`). The pin keeps showing its current file with this arc over it; the
        // arc's `started` carries into the `PinLoad` the box lands for so the phase is continuous.
        let mut pin_box_wait: Option<PinArc> = None;
        // Whether an arc was published for a walk wait: when the wait clears, the arc is torn down
        // and repainted once instead of turning for a finished question.
        let mut pin_walk_wait_seen = false;
        // Listing pick that arrived while a hover load was in flight: held across ticks because
        // the per-tick pick slot is consumed where taken. Retried when nothing loads; the walk
        // rides in `pin_walk` (`take_pin_pick`).
        let mut pin_held_pick: Option<PathBuf> = None;
        // Started player for a video whose window is not up yet (`VideoStart`): the spinner stands
        // in for it and the media is held here rather than in `CURRENT_MEDIA`.
        let mut video_start: Option<VideoStart> = None;
        // Media-engine video whose first frame is still owed (`FirstFrameWait`): the preview is
        // revealed on the frame's arrival rather than opened on the zeroed placeholder (backdrop
        // flash); dropped when its generation/epoch goes stale.
        let mut first_frame_wait: Option<FirstFrameWait> = None;

        // `MSG` storage for the window message pump below.
        let mut msg = MSG::default();
        // Channel message the end-of-tick wait pulled (`wait_preview_channel` /
        // `wait_for_the_compositor`): drained first next tick, before channel messages.
        let mut carried_preview_msg: Option<PreviewMessage> = None;
        // Preview messages `carry_pin_drag_with_the_hand` pulled from the channel during a pinned
        // drag, in arrival order: the carry cannot act on them, so the drain takes the oldest
        // (`remove(0)`) as the tick's first message; the rest wait for later ticks.
        let mut carried_preview_messages: Vec<PreviewMessage> = Vec::new();
        // Press count (`pin_media_press_count`) already answered for engine-window presses
        // (`settle_pinned_engine_press`): a count, not a button latch, because a press+release
        // between ticks leaves nothing to latch. Re-based to the published count on every
        // take-up: the hook's count is process-wide and a stale local would swallow the next
        // pin's first press.
        let mut engine_press_seen: u64 = 0;
        // Same press count for `settle_pinned_press` (raise on a press on any preview window:
        // pin, engine page or film); re-based with `engine_press_seen` on take-up.
        let mut pin_press_seen: u64 = 0;
        // Static-tick throttle state (`STATIC_WAIT_MS` 150 ms, `STATIC_MEDIA_REFRESH_MS` 500 ms
        // backstop): whether media was dynamic at the last full look, when that look ran, and its
        // generation. A generation bump forces a full look rather than trusting the hint.
        let mut media_dynamic_hint = true;
        let mut last_full_media_check = Instant::now() - Duration::from_secs(10);
        let mut last_checked_generation: u64 = u64::MAX;
        // Pointer-hold publish throttle (`POINTER_HOLD_HEARTBEAT_MS` 500 ms): last publish instant
        // and the key it was published for, so a static preview republishes at most twice a second
        // plus immediately on a key change.
        let mut last_hold_publish = Instant::now() - Duration::from_secs(10);
        let mut last_hold_key = (false, false, false, 0u64, None);
        // When the screen became empty and whether its idle surfaces were already released: caps
        // the idle wait at `IDLE_SURFACES_AFTER` (5 s) and calls `release_idle_surfaces`.
        let mut screen_empty_since: Option<Instant> = None;
        let mut idle_surfaces_given_back = false;
        // Signal the run's readiness event (`preview_ready_event`): section joined, loop about to
        // turn, every message the tray publishes from here on is read by this viewer. The tray
        // waits on it before making the rings the road (`seam::note_the_preview_loop_is_up`).
        crate::app::seam::note_the_preview_loop_is_up();

        while RUNNING.load(Ordering::SeqCst) && !crate::app::seam::shutdown_requested() {
            // Liveness note for the Explorer hook's stall detector, once per tick whether or not
            // the tick did anything: a loop waiting on the channel for a hover is working
            // (`note_preview_alive` -> `note_the_preview_ticked`, read by `preview_stall_ms`).
            note_preview_alive();

            // Resync the preview shortcut's latch (a missed release leaves a bit standing): the
            // viewer owns the low-level mouse hook in two-process mode, so this runs here as well
            // as in `explorer_hook::main_loop::run_explorer_hook`
            // (`key_input::resync_toggle_main_down`, one atomic load when no bit is set).
            crate::shell::key_input::resync_toggle_main_down();

            // Pin liveness note (only while pinned): the pin watchdog gives up on a loop that
            // stops turning under a pin; `PIN_STALL_MS` 20 s, polled every
            // `PIN_WATCHDOG_POLL_MS` 500 ms (`spawn_pin_watchdog`).
            if pinned() {
                note_pin_alive();
            }

            // Tick start instant for the slow-tick trace (`pin_trace`, ticks >= 100 ms): split at
            // `swap_at` into swap-settle and front-work segments to show which parked the thread
            // (`note_pin_trace`, `pin_install`, take-up below).
            let tick_at = Instant::now();

            // `PreviewMessage` the pin's own roads ask for this tick (end, pick, `PinBox`, `Pin`
            // swap, walk step): merged into `latest_preview_msg` below, where it overwrites any
            // hover as the newest event.
            let mut pin_request: Option<PreviewMessage> = None;
            // Synthetic hover a cold press or repin raised this tick (`cold_promote_owed`,
            // `repin_owed`): merged into `latest_preview_msg` below unless a real hover is newer
            // (`apply_synthetic_show`).
            let mut synthetic_show: Option<PreviewMessage> = None;
            // Newest preview message this tick: written by config reload (replay/`Refresh`),
            // `pin_request` and the drain; declared here because a setting that turned must be
            // read before the presses it decides are answered.
            let mut latest_preview_msg: Option<PreviewMessage> = None;
            // File a bubble restore (`pin_key_restores_bubble`) woke on: handed to `take_pin_pick`
            // further down so it takes the ordinary pick/swap path (see `pin_bubble_pick`).
            let mut pin_swap_requested: Option<PathBuf> = None;
            // `PIN_PAINTS` count before the message pump: `the_pin_owes_a_paint` uses it so a
            // paint the pump itself triggered (resize step) is not repeated by the tick.
            let paints_before_the_pump = PIN_PAINTS.load(Ordering::Relaxed);

            // Pump queued window messages; a resize move ends the pump after one dispatch (below).
            while PeekMessageW(&mut msg, None, 0, 0, PM_REMOVE).as_bool() {
                let _ = TranslateMessage(&msg);
                DispatchMessageW(&msg);
                // Resize drag: dispatch at most one WM_MOUSEMOVE per tick, then break. A step is
                // a full band compose + window resize (`apply_pin_drag`; ~2.3 ms measured on a
                // 1920x1080 pin, pointer reports up to 1000/s), so dispatching every queued move
                // starves the tick below (playback advances only there: animation freezes until
                // release). WHY safe: Windows coalesces the remaining moves; the next tick reads
                // the live pointer (`apply_pin_drag`) and the left-behind move makes the channel
                // wait return at once (`wait_preview_channel`).
                if msg.message == WM_MOUSEMOVE && pin_is_resizing() {
                    break;
                }
            }

            // Resume from sleep (`WM_POWERBROADCAST` handler sets `RESUME_FROM_SLEEP`): DWM
            // restarted and destroyed the layered window's composition surface, so local state is
            // reset for a fresh hover; a standing pin was already asked to close by `window_proc`.
            if RESUME_FROM_SLEEP.load(Ordering::Acquire) {
                RESUME_FROM_SLEEP.store(false, Ordering::Release);
                current_generation += 1;
                pending_load = None;
                clear_load_request(&load_request_slot);
                if let Some(cancel) = pending_load_cancel.take() {
                    cancel.store(true, Ordering::Release);
                }
                current_video_path = None;
                video_pos = (0, 0, 0, 0);
                // Held-back video first frame belongs to the generation the reset dropped; its
                // media is gone, so the wait goes too.
                first_frame_wait = None;

                // Tear down the hover's media and session unless a pin owns the window a hide
                // would take down (a player left across sleep holds lost-device/DXVA resources; a
                // showing session would block away flush and idle release).
                if !pin_lifecycle::a_pin_owns_the_window_a_hide_would_take_down() {
                    if let Ok(mut current) = CURRENT_MEDIA.lock() {
                        if let Some(ref mut media) = *current {
                            media.cancel_background_work();
                            stop_video_playback(media);
                        }
                        *current = None;
                    }
                    session.on_hide();
                }

                // Release (not shut down) the browser engine: a process does not survive suspend
                // usefully and the next HTML/SVG/font hover begins a new one. A shutdown latch
                // would leave later hovers spinning for an engine never begun
                // (`webview_preview::release`).
                webview_preview::release();

                // The PDF viewer's kept WebView2 environment is a child of this process's browser,
                // ended by the release above; release its side too or it makes controllers over a
                // dead browser until TTL (`crate::engines::pdf_viewer::release`).
                crate::engines::pdf_viewer::release();

                // Warm model viewer (host, DWM thumbnail registration, trusted player) released:
                // a resume can drop the GPU device and compositor registrations
                // (`hover_film_host::release_the_warm_model`).
                hover_film_host::release_the_warm_model();

                // Meter/loopback endpoints were opened before sleep on the default output;
                // re-open them rather than answer from invalidated ones
                // (`audio_meter::release_endpoints`).
                audio_meter::release_endpoints();

                // Probe/refusal marks recorded before sleep may describe a suspend failure rather
                // than an unplayable file: clear per-file marks (`video_player::clear_playable`,
                // `imagemagick_render::clear_refused`, `peazip_render::clear_refused`). Calibre's
                // on-disk marks age out in two minutes and need none of this.
                crate::readers::video_player::clear_playable();
                crate::engines::imagemagick_render::clear_refused();
                crate::engines::peazip_render::clear_refused();

                // Re-assert layered style after DWM restart (per-pixel alpha surface needs a fresh
                // anchor). Topmost band only when a hover or a pin holding the front
                // (`pin_holds_the_front`); the one band road that does not go through the pin's
                // own raise.
                let banded = !pinned() || pin_holds_the_front();
                let ex_style = GetWindowLongPtrW(hwnd, GWL_EXSTYLE);
                SetWindowLongPtrW(
                    hwnd,
                    GWL_EXSTYLE,
                    if banded {
                        ex_style | WS_EX_LAYERED.0 as isize | WS_EX_TOPMOST.0 as isize
                    } else {
                        (ex_style | WS_EX_LAYERED.0 as isize) & !(WS_EX_TOPMOST.0 as isize)
                    },
                );
                let _ = SetWindowPos(
                    hwnd,
                    if banded { HWND_TOPMOST } else { HWND_NOTOPMOST },
                    0,
                    0,
                    0,
                    0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_FRAMECHANGED,
                );
            }

            // Snapshot for the static-tick hint (bottom of tick): a wait, generation or pin state
            // that moves during this tick may install another kind behind the hint; the tick then
            // reclassifies (`tick_has_wait` vs `tick_had_wait`, see `STATIC_WAIT_MS`).
            let tick_had_wait = pending_load.is_some()
                || pin_load.is_some()
                || pin_walk_wait.is_some()
                || video_start.is_some()
                || first_frame_wait.is_some();
            let tick_generation = current_generation;
            let tick_pinned = pinned();
            // Pin-end ask: spent either way (`swap(false)`), but ends the pin only when not
            // detached - a detached window ends only by its own roads (`crate::app::detach`;
            // writers listed at `crate::app::seam::PIN_END_REQUESTED`).
            if PIN_END_REQUESTED.swap(false, Ordering::AcqRel) && !crate::app::detach::is_detached()
            {
                pin_request = Some(end_pin_state(Reason::Asked));
            }
            // `Out of Focus -> Close`: a normal pin (not detached, not collapsed, always-on-top
            // only when `Affect Always On Top` is on) closes on either
            // - focus loss: `pin_was_in_focus` saw the pin's window in front last tick and this
            //   tick's `GetForegroundWindow` is not a window of ours (`a_pin_lost_the_focus`), so
            //   a pin taken up unfocused is not closed on arrival;
            // - press elsewhere: `presses_elsewhere` moved since the last tick, even for a pin
            //   that never held focus, so a click in the listing behind it closes it
            //   (`a_press_elsewhere_closes_the_pin`).
            // Both gated by `a_pin_may_close_out_of_focus` and only while `pin_request.is_none()`;
            // otherwise `pin_was_in_focus = false`. A new take-up rebases the press count
            // (`pin_presses_at_take_up`), so older presses never close it.
            let installed = pin_window::pin_installed_generation();
            if installed != seen_pin_installed {
                seen_pin_installed = installed;
                pin_was_in_focus = false;
            }
            let take_up = pin_window::pin_take_up_generation();
            if take_up != seen_pin_take_up {
                seen_pin_take_up = take_up;
                pin_presses_seen = pin_window::pin_presses_at_take_up();
            }
            let closing = pin_out_of_focus() == PinOutOfFocus::Close;
            let up = pinned();
            let presses_now = crate::app::seam::presses_elsewhere();
            let pressed_elsewhere = up && presses_now != pin_presses_seen;
            pin_presses_seen = presses_now;
            if closing && pin_request.is_none() && up {
                let foreground = GetForegroundWindow();
                let in_focus = a_window_of_ours(foreground);
                let collapsed = pin_is_collapsed();
                let reaches_the_pin = a_pin_may_close_out_of_focus(
                    closing,
                    crate::app::detach::is_detached(),
                    pin_always_on_top(),
                    pin_out_of_focus_affect_always_on_top(),
                );
                if a_pin_lost_the_focus(
                    reaches_the_pin,
                    true,
                    collapsed,
                    pin_was_in_focus,
                    in_focus,
                ) || a_press_elsewhere_closes_the_pin(
                    reaches_the_pin,
                    true,
                    collapsed,
                    pressed_elsewhere,
                ) {
                    pin_request = Some(end_pin_state(Reason::Closed));
                    pin_was_in_focus = false;
                } else {
                    pin_was_in_focus = in_focus && !collapsed;
                }
            } else {
                pin_was_in_focus = false;
            }
            // Hook ask: a press outside every window of ours (other app, tray, the pin's own
            // bubble) dismisses the card's menu only, pin stands; release capture and repaint
            // (`take_pin_menu_dismiss`, `release_pin_capture`).
            if take_pin_menu_dismiss() {
                release_pin_capture(hwnd);
                render_layered_preview(hwnd);
            }

            // Publish the windows a standing pin answers keys for (`PIN_KEYS_OWNER`/
            // `PIN_KEYS_VIDEO`): a `WH_KEYBOARD_LL` callback may not take a lock or walk the
            // desktop. Owner = `pinned_window()` (the activated window; the preview window when
            // the pin stands in it), 0 = no pin (`key_input::pin_owns_caret`).
            let pin_keys_owner = if pinned() {
                pinned_window().0 as u64
            } else {
                0
            };
            // Second window a press can land in, when a pin stands: the film's own hosted window
            // (`pin_film_host::the_films_own_window`, Shell-drawn), else `VIDEO_HWND` (external
            // player), always 0 when no pin.
            let pin_keys_video = if pin_keys_owner != 0 {
                pin_film_host::the_films_own_window()
                    .map_or(VIDEO_HWND.load(Ordering::SeqCst), |film| film.0 as isize)
                    as u64
            } else {
                0
            };
            crate::app::seam::publish_pin_key_owner(pin_keys_owner, pin_keys_video);
            // Topmost-pin flag for the wheel hook: a topmost pin takes the wheel wherever the
            // keyboard is (`key_input::pin_owns_foreground`); false when no pin is up.
            crate::app::seam::publish_pin_always_on_top(pin_keys_owner != 0 && pin_always_on_top());
            // `PIN_FOLLOWS_THE_LISTING`: whether a listing press in front of the pin is a pick
            // rather than a press-away (`a_pin_follows_the_listings_picks(pinned,
            // pin_update_enabled(), detached)`). A detached window follows no listing.
            crate::app::seam::publish_the_pin_follows_the_listing(
                super::pin_lifecycle::a_pin_follows_the_listings_picks(
                    pin_keys_owner != 0,
                    super::pin_lifecycle::pin_update_enabled(),
                    crate::app::detach::is_detached(),
                ),
            );
            // Publish pointer/wheel facts for the hook: `PREVIEW_UNDER_POINTER` and the packed
            // `PREVIEW_HOVER` bits from `cursor_preview_hover()` (image/video/engine/custom +
            // custom live/settling), after firing any due deferred hover hide
            // (`poll_deferred_preview_hide`). The hook dismisses a preview the pointer arrives on.
            pin_lifecycle::poll_deferred_preview_hide(Instant::now());
            publish_current_preview_hover();
            // Hook-hold inputs: `PREVIEW_SCREEN_RECT` (surface box: engine window for an engine
            // document, else pin/preview/player rect) and `ENGINE_PAGE_RUNS` (`showing_path` is an
            // engine-drawn HTML page, i.e. its scripts run).
            crate::app::seam::PREVIEW_SCREEN_RECT.publish(preview_screen_rect());
            crate::app::seam::ENGINE_PAGE_RUNS.store(
                webview_preview::showing_path().is_some_and(|path| html_is_engine_drawn(&path)),
                Ordering::Release,
            );
            // Publish the standing pin's button boxes (`publish_pin_button_boxes`): the hook tests
            // presses against them and cannot lay them out across the seam.
            publish_pin_button_boxes();
            // Publish the three wheel claim boxes from this tick (the hook takes no lock and has
            // no layout): `PIN_ZOOM_REGION`, `MODELS_BAND`, `PIN_PLAYLIST_BAND`. At most one tick
            // stale; a moving window and a turning wheel do not coincide
            // (`pin_zoom_keep_alive_try`, `the_models_band`, `pin_playlist_keep_alive_try`).
            crate::app::seam::PIN_ZOOM_REGION.publish(pin_model::pin_zoom_keep_alive_try());
            crate::app::seam::MODELS_BAND.publish(pin_model::the_models_band());
            crate::app::seam::PIN_PLAYLIST_BAND
                .publish(pin_playlist::pin_playlist_keep_alive_try());
            // Publish the pin window's box (`PIN_WINDOW_BOX`) for hook press reads and pin layout;
            // only while a pin stands (`None` otherwise), so a stale rect cannot follow
            // `pin_window::end_pin`'s withdrawal of the box.
            crate::app::seam::PIN_WINDOW_BOX.publish(if pinned() {
                preview_window_rect()
            } else {
                None
            });
            // Drain a hook-counted wheel notch over the model band (`take_the_models_notch`)
            // and hand screen point + count to the model here
            // (`f3d_player::post_a_notch_to_the_model`).
            if let Some((point, notches)) = crate::app::seam::take_the_models_notch() {
                f3d_player::post_a_notch_to_the_model(
                    POINT {
                        x: point.0,
                        y: point.1,
                    },
                    notches,
                );
            }

            // Fast generation check: serving and detached loops reload `config.ini` on a bump
            // without waiting for the 1 s mtime fallback. ORDER: before presses are drained, so a
            // press on the tick a setting turned sees the new gates.
            let current_config_gen = crate::app::seam::config_generation();
            if current_config_gen != seen_config_gen {
                seen_config_gen = current_config_gen;
                let diff = reload_config_for_event_loop();
                crate::shell::key_input::refresh();
                apply_config_reload_diff(diff, hwnd, &mut latest_preview_msg, &mut session);
            }

            // Drain preview-shortcut presses (`preview_toggle_presses_pending`): claim one at a
            // time (`claim_one_preview_toggle_press`, so a second loop/detached window cannot send
            // the same press twice), send `TrayMessage::TogglePreviewEnabled`, and requeue on a
            // failed send (ring full / fallback closed): spent only once carried (`send_tray`).
            for _ in 0..crate::app::seam::preview_toggle_presses_pending() {
                if !crate::app::seam::claim_one_preview_toggle_press() {
                    break;
                }
                if !crate::app::seam::send_tray(crate::app::seam::TrayMessage::TogglePreviewEnabled)
                {
                    crate::app::seam::requeue_one_preview_toggle_press();
                    break;
                }
            }

            // Repin ask (`seam::take_the_repin_ask`, from `pin_bubble::switch_document_mode`):
            // acts only when `pinned_path` matches. Ends the pin (`end_pin_state(Reason::Asked)`);
            // the file's synthetic hover is raised next tick (a hover is refused while a pin
            // stands, and the end message is this tick's newest). Then settles on `owed_path` ->
            // promotion, or the cold grace/fallback, without invocation gates.
            let mut repin_just_ended = false;
            if let Some((path, full)) = crate::app::seam::take_the_repin_ask() {
                if pinned() && pinned_path().as_deref() == Some(path.as_path()) {
                    repin_owed = Some((path, Instant::now(), full));
                    repin_hover_raised = false;
                    repin_just_ended = true;
                    pin_request = Some(end_pin_state(Reason::Asked));
                    // Leaving Full Mode destroys the pin's own window (`destroy_real_pin_window`):
                    // a window kept between pins carries the full pin's chrome strips, surface and
                    // taskbar still into the next pin. The hover that follows is a normal hover
                    // preview and its pin starts in a window made fresh at take-up, like a pin
                    // after a close by hand.
                    if !full {
                        pin_real_window::destroy_real_pin_window();
                    }
                }
            }
            if let Some((owed_path, owed_at, owed_full)) = repin_owed.clone() {
                if pinned() {
                    // Pin is up again (a press promoted, or another pin took over): debt dropped.
                    repin_owed = None;
                    repin_hover_raised = false;
                } else if !repin_hover_raised && !repin_just_ended {
                    let at = cursor_screen_point().unwrap_or_default();
                    synthetic_show =
                        Some(PreviewMessage::Show(owed_path.clone(), at.0, at.1, None));
                    repin_hover_raised = true;
                } else {
                    // WHY the fallback is not an `else` of the settled check: a hover settled on
                    // another file (or never settling) would stay owed forever; the hard deadline
                    // bounds it.
                    let settled = pin_what_is_on_screen(
                        session.current_show(),
                        pending_load.as_ref(),
                        a_first_frame_is_still_coming(
                            first_frame_wait.as_ref(),
                            current_generation,
                        ),
                    );
                    if settled
                        .as_ref()
                        .is_some_and(|request| pin_request_path(request) == Some(&owed_path))
                    {
                        // Note the repin mode before the request reaches the match below, so the
                        // take-up starts whole or as the page from it rather than from the setting
                        // (`note_the_next_pins_document_mode` -> `begin_a_take_up`).
                        note_the_next_pins_document_mode(owed_full);
                        pin_request = settled;
                        repin_owed = None;
                        repin_hover_raised = false;
                    } else if owed_promotion_fallback_due(
                        owed_at.elapsed(),
                        session.current_show().as_ref().and_then(show_path) != Some(&owed_path)
                            && pending_load.is_none()
                            && !measure_waiting(&owed_path)
                            && !page_is_on_the_way(&owed_path),
                    ) {
                        repin_owed = None;
                        repin_hover_raised = false;
                        note_the_next_pins_document_mode(owed_full);
                        pin_request = Some(PreviewMessage::PinCold { path: owed_path });
                    }
                }
            }

            // Owed cold-press promotion (`cold_promote_owed`): synthetic hover raised for a cold
            // press; when its file settles the pin arrives off that hover
            // (`pin_what_is_on_screen`). CONTRACT: cleared when `pinned()` or
            // `!pin_invocation_allowed()`. Settled on `owed_path` -> `pin_request = settled`,
            // noting any carried repin mode via `note_the_next_pins_document_mode`; else
            // `owed_promotion_fallback_due` (grace `OWED_PROMOTION_GRACE` 750 ms with nothing
            // waiting on `owed_path`, or hard `OWED_PROMOTION_HARD_DEADLINE` 60 s) -> `PinCold`
            // (dropped in `HoverPromotion`, no cold road). XREF: `owed_promotion_fallback_due`,
            // `supersede_owed_promotions`; a fresh press supersedes below.
            if let Some((owed_path, owed_at, owed_mode)) = cold_promote_owed.clone() {
                if pinned() || !pin_invocation_allowed() {
                    set_cold_promote_owed(&mut cold_promote_owed, None);
                } else {
                    // WHY settled check and fallback asked in turn, not in an `else` off settled: a
                    // hover settled on another file (or never settling on the owed one) leaves the
                    // ask owed forever; the hard deadline bounds the fallback either way
                    // (`owed_promotion_fallback_due`).
                    let settled = pin_what_is_on_screen(
                        session.current_show(),
                        pending_load.as_ref(),
                        a_first_frame_is_still_coming(
                            first_frame_wait.as_ref(),
                            current_generation,
                        ),
                    );
                    if settled
                        .as_ref()
                        .is_some_and(|request| pin_request_path(request) == Some(&owed_path))
                    {
                        // `settled` is a `Pin`, not a `Show`: `show_path` answers nothing, so the
                        // match goes through `pin_request_path` (else the owed press never
                        // promotes). A repin's carried mode is noted only here, at settlement:
                        // noting it at the press would leave it in `PIN_FULL_MODE_NEXT` for an
                        // earlier take-up in between (`note_the_next_pins_document_mode`).
                        if let Some(full) = owed_mode {
                            note_the_next_pins_document_mode(full);
                        }
                        pin_request = settled;
                        set_cold_promote_owed(&mut cold_promote_owed, None);
                    } else if owed_promotion_fallback_due(
                        owed_at.elapsed(),
                        session.current_show().as_ref().and_then(show_path) != Some(&owed_path)
                            && pending_load.is_none()
                            && !measure_waiting(&owed_path)
                            && !page_is_on_the_way(&owed_path),
                    ) {
                        set_cold_promote_owed(&mut cold_promote_owed, None);
                        // CONTRACT: fallback is `PinCold` (cold road).
                        // `cold_pin_invocation_allowed()` false (`HoverPromotion`) has no cold
                        // road: ask dropped (nothing alive to promote).
                        if cold_pin_invocation_allowed() {
                            if let Some(full) = owed_mode {
                                note_the_next_pins_document_mode(full);
                            }
                            pin_request = Some(PreviewMessage::PinCold { path: owed_path });
                        }
                    }
                }
            }

            // Presses are drained every tick even while the pin key is off (`take_presses`), so one
            // made while disabled is not replayed when re-enabled. GOTCHA: a detached window
            // (`crate::app::detach::is_detached`) whose pin is down for a repin (`repin_owed`)
            // ignores presses: the serving viewer owns listing hovers/cold pins; this process owns
            // only the returning window.
            let pin_presses = crate::app::seam::take_presses();
            let press_seq = crate::app::seam::pin_press_seq();
            let a_detached_repin_is_down =
                crate::app::detach::is_detached() && repin_owed.is_some();
            if pin_presses > 0 && pin_invocation_allowed() && !a_detached_repin_is_down {
                let foreground = GetForegroundWindow();
                let explorer_focused = crate::shell::window_classes::the_foreground_is_explorer();
                let shortcuts_mode = pin_shortcuts_mode();
                if pinned() {
                    // `shortcut_reach` (`shortcut_reaches_the_pin`): pin key reach to an unfocused
                    // standing pin. Mode: Global anywhere; ExplorerOnly when a listing is in front;
                    // InFocusOnly when a listing is in front + `pin_update_enabled` (Follow
                    // Selection) + item focus in the listing's file view
                    // (`crate::app::seam::the_pin_listing_item_focused`). Detached is immune;
                    // always-on-top needs `Affect Always On Top`.
                    let shortcut_reach = shortcut_reaches_the_pin(
                        shortcuts_mode,
                        explorer_focused,
                        pin_update_enabled(),
                        crate::app::seam::the_pin_listing_item_focused(),
                        crate::app::detach::is_detached(),
                        pin_always_on_top(),
                        pin_shortcuts_global_mode_affect_always_on_top(),
                    );
                    if pin_is_collapsed() {
                        // Collapsed bubble: `pin_key_restores_bubble` = collapsed, bubble not
                        // focused (`pin_bubble::bubble_is_focused`), and (listing focused outside
                        // `In-Focus Only` or `shortcut_reach`). `pin_bubble_pick` holds the
                        // listing's pick for the restore.
                        if pin_key_restores_bubble(
                            true,
                            shortcuts_mode,
                            explorer_focused,
                            shortcut_reach,
                            pin_bubble::bubble_is_focused(),
                        ) {
                            // Restore only with room for the swap this tick
                            // (`pending_load.is_none()`): a load in hand has no room; leaving
                            // `pin_bubble_pick` keeps the file for the next press.
                            if pending_load.is_none() {
                                if let Some(path) = pin_bubble_pick.take() {
                                    restore_pin(&Win32PinWindow, PinRestore::Key);
                                    pin_swap_requested = Some(path);
                                    // Listing pick is not a walk step: drop `pin_walk` so nothing
                                    // is stepped over on its account; an unshowable file keeps the
                                    // current one (see `PinStep`).
                                    pin_walk = None;
                                }
                            }
                        }
                    } else if pin_request.is_none() {
                        // Second press of the pin key closes the pin (`Reason::Closed`, same as
                        // Esc/close). A focused pin answers its own keyboard (`pinned_key_command`
                        // -> `PinCommand::PinKey`); what arrives here is a hook-counted press
                        // (mouse pin button, or key while not holding the keyboard) reached by the
                        // shortcut mode (`pin_key_closes_the_pin`).
                        let focused = the_pin_holds_the_keyboard(foreground.0 as u64);
                        let document_window_focused =
                            crate::engines::pdf_viewer::a_documents_window(foreground);
                        // Model band (focused pin, `MediaType::Model`): middle press there is f3d's
                        // pan, not the pin key (`pin_key_closes_the_pin`).
                        let model_band =
                            focused && current_media_type_try() == Some(MediaType::Model);
                        if pin_key_closes_the_pin(
                            focused,
                            shortcut_reach,
                            document_window_focused,
                            pin_shortcuts_prioritize(),
                            model_band,
                        ) {
                            pin_request = Some(end_pin_state(Reason::Closed));
                        }
                    }
                } else if matches!(
                    shortcuts_mode,
                    PinShortcutsMode::ExplorerOnly | PinShortcutsMode::InFocusOnly
                ) && !explorer_focused
                {
                    // `ExplorerOnly`/`InFocusOnly`, no pin up, press outside a listing
                    // (`explorer_focused` =
                    // `crate::shell::window_classes::the_foreground_is_explorer`): ignored. Spend
                    // the hook's cold file (`take_the_cold_pins_file`) so a later listing press
                    // cannot answer with this press's name. Listing presses still reach
                    // `pin_what_is_on_screen` in both modes.
                    let _ = take_the_cold_pins_file();
                } else if f3d_player::the_press_over_a_model_is_the_engines() {
                    // GOTCHA: a middle press over f3d's own model window is the engine's pan, not
                    // also a pin press: f3d is under the pointer and gets the press either way;
                    // pinning would answer one press twice
                    // (`f3d_player::the_press_over_a_model_is_the_engines`). No-op arm; `Space`
                    // away from the window still pins as before.
                } else if let Some(request) = custom_preview::pin_request_if_active() {
                    // Custom preview active (`pin_request_if_active` -> `PinCold`):
                    // `custom_preview::open_fully` opens it by its program (no built-in pin).
                    pin_request = Some(request);
                } else if let Some(request) = pin_what_is_on_screen(
                    session.current_show(),
                    pending_load.as_ref(),
                    a_first_frame_is_still_coming(first_frame_wait.as_ref(), current_generation),
                ) {
                    // Repin owed on this same file: this press promotes the hover the repin raised,
                    // so carry its document mode (`note_the_next_pins_document_mode`). A repin owed
                    // on another file carries nothing; the repin block above drops it once a pin is
                    // up (`pinned()`).
                    if let Some((repin_path, _, full)) = repin_owed.as_ref() {
                        if pin_request_path(&request) == Some(repin_path) {
                            note_the_next_pins_document_mode(*full);
                        }
                    }
                    pin_request = Some(request);
                } else if !cold_pin_invocation_allowed() {
                    // Promotion-only (`Hover Preview + Promotion`,
                    // `!cold_pin_invocation_allowed()`): no cold road, owed fallback included. A
                    // settled hover was answered above; a still-loading hover is re-owed the
                    // promotion off what is on screen now (`cold_promote_owed`), which the fallback
                    // then refuses. Spend the hook's cold file so a refused name cannot answer a
                    // later press.
                    let _ = take_the_cold_pins_file();
                    // Fresh press supersedes owed promotions (`supersede_owed_promotions`) and
                    // re-owes off what is on screen now; hard deadline bounds the new ask. A repin
                    // superseded on the shown file keeps its mode in the re-owed tuple
                    // (`owed_mode`), noted at settlement. Only when no pin block is up
                    // (`!the_pin_is_up()`).
                    let superseded_repin = repin_owed.clone();
                    supersede_owed_promotions(&mut cold_promote_owed, &mut repin_owed);
                    note_cold_promote_owed(&cold_promote_owed);
                    repin_hover_raised = false;
                    if !crate::app::seam::the_pin_is_up() || pinned() {
                        if let Some(shown) =
                            session.current_show().as_ref().and_then(show_path).cloned()
                        {
                            let mode = superseded_repin
                                .filter(|(repin_path, _, _)| repin_path == &shown)
                                .map(|(_, _, full)| full);
                            set_cold_promote_owed(
                                &mut cold_promote_owed,
                                Some((shown, Instant::now(), mode)),
                            );
                        }
                    }
                } else if crate::app::seam::pin_press_answered_seq() < press_seq {
                    // Cold press waits for the hook's answer before taking the pointer's file:
                    // `PIN_PRESS_SEQ` vs `PIN_PRESS_ANSWERED_SEQ`. Requeue the drained count
                    // (`requeue_presses`) so the tick the answer wakes the loop takes it again,
                    // rather than spending the press on an empty name. Reached only after
                    // pin-up/promotion/shortcut/model arms with the cold road allowed: this is the
                    // cold take-up case.
                    crate::app::seam::requeue_presses(pin_presses);
                } else if let Some(path) = take_the_cold_pins_file() {
                    // Cold press with nothing on screen: `take_the_cold_pins_file` names the file
                    // the hook resolved under the hand. Answer as a hover would be answered
                    // (`synthetic_show` at the cursor), promoted when it settles
                    // (`cold_promote_owed`): hover measure/load/cache at hover size, pin arrives
                    // off the decoded frame. `PinCold` is the fallback for files no hover settles
                    // on.
                    // A fresh press supersedes owed promotions (`supersede_owed_promotions`); a
                    // repin superseded on this file carries its mode - noted now for immediate
                    // `PinCold`, or stored in the owed tuple for settlement (`cold_promote_owed`) -
                    // so the pin comes up in the repin's mode.
                    let superseded_repin = repin_owed.clone();
                    // A press on the file an owed cold promotion is waiting for is that same ask:
                    // keep waiting for the hover to settle instead of dropping it for `PinCold`'s
                    // centred box. Another file, or the hover gone: supersede as usual
                    // (`the_press_keeps_its_owed_cold_promotion`).
                    if !the_press_keeps_its_owed_cold_promotion(
                        &cold_promote_owed,
                        session
                            .current_show()
                            .as_ref()
                            .and_then(show_path)
                            .map(|shown| shown.as_path()),
                        &path,
                    ) {
                        supersede_owed_promotions(&mut cold_promote_owed, &mut repin_owed);
                        note_cold_promote_owed(&cold_promote_owed);
                        repin_hover_raised = false;
                        if !crate::app::seam::the_pin_is_up() || pinned() {
                            if a_cold_press_raises_a_synthetic_hover(
                                session
                                    .current_show()
                                    .as_ref()
                                    .and_then(show_path)
                                    .map(|shown| shown.as_path()),
                                &path,
                            ) && !custom_preview::a_preset_claims(&path)
                            {
                                let at = cursor_screen_point().unwrap_or_default();
                                synthetic_show =
                                    Some(PreviewMessage::Show(path.clone(), at.0, at.1, None));
                                let mode = superseded_repin
                                    .filter(|(repin_path, _, _)| repin_path == &path)
                                    .map(|(_, _, full)| full);
                                set_cold_promote_owed(
                                    &mut cold_promote_owed,
                                    Some((path, Instant::now(), mode)),
                                );
                            } else {
                                // Hover already on this file but unsettled (load/first
                                // frame/screen), or a custom preset claims it: answer directly with
                                // `PinCold` over the named file, not a twin synthetic hover.
                                if let Some((_, _, full)) = superseded_repin
                                    .filter(|(repin_path, _, _)| repin_path == &path)
                                {
                                    note_the_next_pins_document_mode(full);
                                }
                                pin_request = Some(PreviewMessage::PinCold { path });
                            }
                        }
                    }
                }
            }

            // Press outside every window of ours: put the pin behind the window the press landed in
            // (`take_the_pin_behind_ask`, from the mouse hook via
            // `src/shell/explorer_hook/window_state.rs::a_press_puts_us_behind`; the ask is
            // run-wide - the window is the viewer's; a detached window answers it beside a pin).
            // CONTRACT: `lower_pinned_preview` keeps pin-mode rules - a collapsed or
            // `Always On Top` pin stays put (ask spent), `Move to Top` does not gate lowering. No
            // pin here: ask spent, nothing lowered.
            if let Some(window) = crate::app::seam::take_the_pin_behind_ask() {
                if pinned() {
                    let window = HWND(window as *mut _);
                    // GOTCHA: a desktop press (`foreground_is_the_desktop`: `Progman`/`WorkerW`)
                    // names no place to go behind - under it the pin is behind the wallpaper,
                    // unclickable. Pass null: `lower_pinned_preview` gives the band back, keeps the
                    // pin's place.
                    let place = if window.is_invalid() || foreground_is_the_desktop(window) {
                        HWND(ptr::null_mut())
                    } else {
                        window
                    };
                    note_pin_trace!(
                        "behind: a press outside our windows, going behind {:?}",
                        place
                    );
                    // GOTCHA: raw HWND read off the desktop by the hook
                    // (`take_the_pin_behind_ask`); `lower_pinned_preview` passes it to window APIs
                    // only, never dereferences it.
                    lower_pinned_preview(pinned_window(), place);
                }
            }

            if pinned() {
                // Pinned tick: answer a film's end BEFORE anything below reads the ended player as
                // failure (transport reconcile, failed-before-frame, media-alive); see
                // `loop_ended_pinned_player`. Skip while a relaunch is in flight
                // (`a_relaunch_is_in_flight`): a supersede-kill leaves the clock near the film's
                // end with no player, and a loop here would stack a second relaunch on the
                // replacement.
                if !a_relaunch_is_in_flight() {
                    // `advance_busy`: advance in flight (`pin_walk`, `pin_load`, `pin_walk_wait`,
                    // `pin_swap_hold`, awaiting-box, `pin_held_pick`); `loop_ended_pinned_player`
                    // does not ask again.
                    let advance_busy = pin_walk.is_some()
                        || pin_load.is_some()
                        || pin_walk_wait.is_some()
                        || pin_swap_hold.is_some()
                        || session.has_pin_awaiting_box()
                        || pin_held_pick.is_some();
                    loop_ended_pinned_player(
                        pin_walk_anchor(&pin_walk),
                        &mut pin_walk_wait,
                        advance_busy,
                    );
                }

                // `settle_pinned_engine_press`: the engine's band is a browser window over the pin,
                // so its presses never reach the window procedure; read the hook's press count and
                // begin the drag here.
                settle_pinned_engine_press(pinned_window(), &mut engine_press_seen);

                // `f3d_player::settle_a_models_drag`: a model turn ends on the button level, asked
                // from the tick not a window - f3d holds capture after the posted down, so this
                // app's windows may get no move/release.
                f3d_player::settle_a_models_drag();

                // `settle_pinned_press`: a press on any preview window (pin, engine page, film)
                // brings the preview forward even without foreground. Handle is `pinned_window()` -
                // real pin window when the pin is its own, else the preview window.
                settle_pinned_press(pinned_window(), &mut pin_press_seen);

                // `settle_pinned_engine_drag`: carry/release from the hook's published button
                // level, not a message - the press went to the engine's window, so no
                // `WM_LBUTTONUP` is promised; a delivered drag ends in `pinned_release`.
                settle_pinned_engine_drag(pinned_window());

                // `carry_pin_drag_with_the_hand`: while the hand moves, do not sleep; follow at
                // pointer rate (`pin_drag::Carry`, bounds `PIN_DRAG_WAIT_MS` /
                // `PIN_DRAG_HAND_RESTED`). Messages drained off `rx` go in front of this tick's
                // channel messages (`carried_preview_messages`) so a mid-drag `Close`, kind
                // switch-off or dead engine is not stuck until the drag ends.
                carried_preview_messages.extend(carry_pin_drag_with_the_hand(pinned_window(), &rx));

                // Poll for a file the pin's player died on before drawing anything
                // (`pin_media_failed_before_a_frame`; no channel message says so): the pin is not
                // coming apart, it is about to show something else. `pin_step_off` is queued here
                // so `pin_walk` is non-empty for `a_file_is_on_its_way` below (`navigating` true in
                // `pin_command_request` -> `pin_media_is_alive`).
                if let Some(failing) = pin_media_failed_before_a_frame(pin_player_started) {
                    if video_player::retry_video_only() {
                        // `retry_video_only`: rebuild picture-only (audio deselected,
                        // CONTINUE_ON_CODEC_ERROR, muted; once per session; no AC-3 decoder on
                        // Win11 24H2+). Pin keeps waiting for first frame; no step-off, no mark.
                    } else {
                        // `mark_unplayable` first (path+version key in engine `PLAYABLE`, so the
                        // next route skips the engine), then `session.clear_engine_failed` (a pin
                        // never replays it: `take_engine_failure_replay` needs `!pinned`). Step the
                        // walk over; no next file -> mark below.
                        video_player::mark_unplayable(&failing);
                        session.clear_engine_failed();

                        pin_step_off(take_pin_walk(), &mut pin_walk);

                        // Walk exhausted (or no walk): show the failure mark, not nothing queued -
                        // an empty pin window comes apart (`show_pin_failure`). `PinLoad::answered`
                        // installs this tick, before `pin_command_request` asks
                        // `pin_media_is_alive`. GOTCHA: only when
                        // `pin_walk.is_none() && pin_load.is_none()` - `pin_step_off` above queued
                        // any next file; a load in hand is work the mark would discard.
                        if pin_walk.is_none() && pin_load.is_none() {
                            show_pin_failure(&failing, &mut pin_load);
                        }
                    }
                }

                // Hook-swallowed pin keys (`take_pin_key_presses`): keys the hook took because the
                // caret was in a pin window. Map via `hook_pin_key_command` and queue with
                // `ask_pin` on the pin's own command queue (same queue as the window procedure;
                // walks land in `pin_command_request`). Find-bar keys never arrive here
                // (`crate::app::seam::publish_find_bar_up`).
                for press in crate::app::seam::take_pin_key_presses() {
                    if let Some(command) = hook_pin_key_command(press) {
                        ask_pin(command);
                    }
                }

                // Hook-swallowed Win chords (`take_pin_win_chords` -> `hook_pin_win_chord`): pin
                // minimize, move to left/right display (`src/shell/key_input.rs::pin_win_chord`,
                // `crate::app::seam::PIN_WIN_CHORDS`).
                for chord in crate::app::seam::take_pin_win_chords() {
                    if let Some(command) = hook_pin_win_chord(chord) {
                        ask_pin(command);
                    }
                }

                // `a_file_is_on_its_way`: advance in flight (`pin_walk`, `pin_load`,
                // `pin_walk_wait`, `pin_swap_hold`, awaiting-box, `pin_held_pick`). Passed as
                // `navigating` to `pin_command_request` (`pin_media_is_alive`): a refused swap
                // leaves nothing behind the window and its stopped player is not "gone"; also means
                // end of file is handled. GOTCHA: `pin_walk_wait` counts - a session is let go when
                // the walk is asked for and the swap is a folder read away. `PinLoad` (failure
                // mark) covers one tick; `Unplayable` after.
                let a_file_is_on_its_way = pin_walk.is_some()
                    || pin_load.is_some()
                    || pin_walk_wait.is_some()
                    || pin_swap_hold.is_some()
                    || session.has_pin_awaiting_box()
                    || pin_held_pick.is_some();

                if let Some(walk) = pin_command_request(
                    hwnd,
                    &mut pin_request,
                    &mut pin_walk_wait,
                    &mut audio_started,
                    &mut audio_start_offset,
                    &mut audio_paused,
                    a_file_is_on_its_way,
                    pin_walk_anchor(&pin_walk),
                ) {
                    pin_walk = Some(walk);
                }

                // Walk-answer wait give-up: clear `pin_walk_wait` after `PIN_JOB_GIVEUP` (15 s) - a
                // folder on a share that never answers ends the walk; the pin keeps the file it
                // shows. ORDER: read here, before the arc turn and the message drain
                // (`PinAnswered`): an answer landing this tick still installs, so a timed-out wait
                // does not take the walk with it.
                if pin_walk_wait
                    .as_ref()
                    .is_some_and(|wait| wait.started.elapsed() >= PIN_JOB_GIVEUP)
                {
                    pin_walk_wait = None;
                }

                // Arc teardown once: `pin_walk_wait_seen` (arc published) and no wait left -> clear
                // arc + repaint; else the pin keeps a spinner for nobody's question.
                if pin_walk_wait_seen && pin_walk_wait.is_none() {
                    pin_walk_wait_seen = false;
                    pin_arc_set(None);
                    render_layered_preview(hwnd);
                }

                // Clear `pin_bubble_pick` once the pin window is up (`!pin_is_collapsed()`): a pick
                // behind a standing pin is not owed as a later swap; a key restore shows the
                // window's current file.
                if !pin_is_collapsed() {
                    pin_bubble_pick = None;
                }

                // `settle_pinned_audio_seek`: card-bar press answered on the loop (card clock and
                // this app's player are this thread's). ORDER: before collapse, so a sound held
                // then put away parks at the asked second.
                settle_pinned_audio_seek(
                    &mut audio_started,
                    &mut audio_start_offset,
                    &mut audio_paused,
                );

                // `settle_pinned_audio_toggle` (card play/pause click) and
                // `settle_pinned_audio_volume` (knob release): player state/clock and the player a
                // level applies to are the loop's.
                settle_pinned_audio_toggle(
                    &mut audio_started,
                    &mut audio_start_offset,
                    &mut audio_paused,
                );
                settle_pinned_audio_volume();

                // `settle_bubble_playback`: holds playback on collapse, restores on restore; read
                // every tick from the two `Preview Settings → Video|Audio → Pin Mode → Pause on
                // Minimize` switches (`pin_lifecycle.rs::pin_pause_video`/`pin_pause_audio`).
                settle_bubble_playback(&mut audio_started, &mut audio_start_offset);

                // Bubble repaint (`pin_is_collapsed()`): paint when any of:
                // - playback or file changed (`bubble_is_playing()` vs `last_bubble_playing`;
                //   `pinned_path()` vs `last_bubble_path`: a walk landing behind the bubble);
                // - `BUBBLE_FRAME_READY` swapped (FFmpeg grab, live stream frame, engine frame);
                // - `due`: `playing && bubble_bars_are_moving()` and `BUBBLE_REPAINT` (33 ms).
                // WHY playback is polled from the file's player: a film paused from its own window
                // sends nothing here, so "answer differs from the drawn one" is the only signal.
                if pin_is_collapsed() {
                    let playing = bubble_is_playing();
                    let animating = playing && bubble_bars_are_moving();
                    let frame_ready = BUBBLE_FRAME_READY.swap(false, Ordering::AcqRel);
                    // `pinned_path()`: a walk answer installs a new file here; differing from
                    // `last_bubble_path` means the circle's picture is stale.
                    let showing = pinned_path();
                    let changed =
                        last_bubble_playing != Some(playing) || last_bubble_path != showing;
                    let due = animating && last_bubble_repaint.elapsed() >= BUBBLE_REPAINT;

                    // `bubble_stream::settle(playing, bubble_box_on_screen())`: reconcile the
                    // side-read frame stream for a film an external player draws (neither can hand
                    // a frame over). Driven by world state each tick, so level/seek/loop/swap/
                    // display moves need no per-event hooks.
                    bubble_stream::settle(playing, bubble_box_on_screen());

                    if changed || due || frame_ready {
                        last_bubble_playing = Some(playing);
                        last_bubble_path = showing;
                        if due {
                            last_bubble_repaint = Instant::now();
                        }

                        // Repaint the bubble's layered window (`repaint_pin_bubble`): full circle
                        // blit from this thread; no-op when no bubble is up.
                        repaint_pin_bubble();
                    }
                } else {
                    // Pin window up: drop bubble state (`last_bubble_playing/path` = None,
                    // `BUBBLE_FRAME_READY` cleared, `bubble_stream::settle(false, None)`,
                    // `BUBBLE_FRAME` = None) so a later collapse starts on its own file's frame.
                    last_bubble_playing = None;
                    last_bubble_path = None;
                    BUBBLE_FRAME_READY.store(false, Ordering::Release);
                    bubble_stream::settle(false, None);
                    if let Ok(mut frame) = BUBBLE_FRAME.lock() {
                        *frame = None;
                    }
                }

                // `settle_pinned_transport`: reconcile the bar against the running player (Video +
                // pinned): a gone player calls `PinTransport::player_gone`. `settle_pending_hold`:
                // deliver a relaunch-written hold once the new player window is up
                // (`video_key_pause()`), rebased on the player's clock (`PinTransport::held`); play
                // press takes it back (`PinTransport::released`).
                settle_pinned_transport();
                settle_pending_hold();
                // `settle_pin_duration`: mpv only (`VideoRoute::Mpv`, no `transport.duration`); ask
                // `mpv_ipc::duration(pid)` once per pid (`DURATION_ASKED`) and note
                // `video_hw::note_the_loop_length`. Never on the paint thread.
                settle_pin_duration();
                // `pin_lifecycle::settle_the_step_band_hold`: give the step's topmost band back
                // (`give_the_step_band_back`) when no picture changed hands in the player-start
                // bound (`PIN_STEP_BAND_HELD`).
                pin_lifecycle::settle_the_step_band_hold();

                // `refresh_pin_media_buttons`: taskbar hover transport buttons, shown for
                // Video/NativeVideo/Audio, pause glyph while playing. Stand-in not up -> return;
                // else add toolbar once and push only on change.

                // `sync_pin_mirror`: taskbar stand-in mirrors the pin picture; Shell asked only
                // when source window, process or client size changed. GOTCHA: an already taken
                // picture is kept until another can be taken (sources off screen on
                // display/DPI/relaunch/swap roads).
                let media_kind = current_media_type();
                refresh_pin_media_buttons(media_kind, bubble_is_playing());
                sync_pin_mirror(media_kind);

                // Ctrl+A on a pinned text page (`pinned_select_all_requested`: polled - a pin
                // nobody pressed is sent no keystroke; needs `pin_is_focused()`,
                // `has_text_document()`, no find bar) -> `select_all_text_preview`. Ctrl+C is the
                // tick below, for every preview (Info Panel then text preview).
                if pinned_select_all_requested() {
                    select_all_text_preview(hwnd);
                }

                // Ctrl+F on a focused pin (`text_find::pinned_find_requested`: press bit +
                // `CHORD_HELD`, as the hook may spend the press bit) -> `open_text_find()`: opens
                // or re-asks the bar, re-seeding the query from the page selection.
                if text_find::pinned_find_requested() {
                    text_find::open_text_find();
                }

                // `text_find::settle`: run what the bar was told since last tick (character,
                // backspace, step, switch, close, `Find Next`) so search may restyle and scroll may
                // paint.
                text_find::settle(hwnd);

                // `text_caret::settle`: page caret moves take the same road - this tick reads the
                // document and paints the frame the caret is drawn in.
                text_caret::settle(hwnd);

                // Caret blink (`text_caret::the_caret_turned`): the only page change with nothing
                // else happening; repaint twice a blink while a caret is held (`CaretBlink`).
                if text_caret::the_caret_turned() {
                    render_layered_preview(hwnd);
                }

                // `crate::app::seam::publish_find_bar_up(pinned() && text_find::is_open())` ->
                // `PIN_FIND_BAR_UP` (read by `src/shell/key_input.rs::the_find_bar_is_up`), after
                // the bar opened/settled this tick: a later hook swallows the first typed
                // character, since `WM_CHAR` exists only for a passed key-down.
                crate::app::seam::publish_find_bar_up(pinned() && text_find::is_open());
                // `publish_playlist_search_up(pinned() && pin_playlist::search_has_focus())` ->
                // `PIN_PLAYLIST_SEARCH_UP`, same reason: the hook must pass keys on before the next
                // one is typed.
                crate::app::seam::publish_playlist_search_up(
                    pinned() && pin_playlist::search_has_focus(),
                );

                // `PIN_BOX_REQUEST`: an edge-dragged window asks the loop to re-lay the media at
                // the new box. Only when `pin_request.is_none()`; else kept for next tick.
                if pin_request.is_none() {
                    let requested = PIN_BOX_REQUEST
                        .lock()
                        .ok()
                        .and_then(|mut request| request.take());
                    if let Some(content) = requested {
                        pin_request = Some(PreviewMessage::PinBox(content));
                    }
                }

                // `video_pos` (x, y, w, h) = pin's media band (`pin.content`), handed to
                // `ensure_video_window_topmost` / `bring_the_video_window_to_the_front`.
                if let Some(pinned) = pin_state() {
                    if let Some(pin) = pinned.pin() {
                        video_pos = (
                            pin.content.0,
                            pin.content.1,
                            pin.content.2 - pin.content.0,
                            pin.content.3 - pin.content.1,
                        );
                    }
                }

                // Transport bar playhead moves on its own: repaint every `PIN_TRANSPORT_REPAINT_MS`
                // (250 ms) while `transport_showing`; `last_pin_repaint` shared with the repaint
                // roads below.
                let transport_showing = pin_state()
                    .and_then(|pinned| pinned.pin().map(|pin| pin.transport_bar && !pin.collapsed))
                    .unwrap_or(false);

                if transport_showing
                    && last_pin_repaint.elapsed() >= Duration::from_millis(PIN_TRANSPORT_REPAINT_MS)
                {
                    last_pin_repaint = Instant::now();
                    render_layered_preview(hwnd);
                }

                // Film/hosted player: `pin_film_host::take_the_band_repaint` -> repaint. The only
                // paint road for a film a player draws (no app frame advances), so the wait-time
                // paint would otherwise be the last word (`the_band_owes_a_repaint`).
                if pin_film_host::take_the_band_repaint() {
                    last_pin_repaint = Instant::now();
                    render_layered_preview(hwnd);
                }

                // Pinned document band: `crate::engines::pdf_viewer::take_the_band_repaint` ->
                // repaint. The band shows the document frame
                // (`src/ui/preview_window/paint.rs::the_document_holds_the_band`); the viewer
                // thread flags a page commit/release and wakes this loop
                // (`the_band_owes_a_repaint`).
                if crate::engines::pdf_viewer::take_the_band_repaint() {
                    last_pin_repaint = Instant::now();
                    render_layered_preview(hwnd);
                }

                // Pin-load arc (`pin_load.arc.due()`): paint after `spinner_delay`, then once per
                // `SPINNER_TURN_MS` (33 ms) turn; `pin_arc_set(Some(load.arc.started))`. A pin with
                // a transport bar repaints anyway; one without has no other road.
                if let Some(load) = pin_load.as_mut().filter(|load| load.arc.due()) {
                    // Arc published on first due, not at load start: a load answering inside
                    // `spinner_delay` never shows one.
                    pin_arc_set(Some(load.arc.started));
                    load.arc.spun();

                    // Paint happened: reset `last_pin_repaint` so the transport clock does not
                    // double-paint this turn.
                    last_pin_repaint = Instant::now();

                    render_layered_preview(hwnd);
                }

                // Walk-answer wait arc (`pin_walk_wait`, same `PinArc` cadence):
                // `pin_walk_wait_seen = true` arms the teardown above; answered in the drain below,
                // given up above (`PIN_JOB_GIVEUP`).
                if let Some(wait) = pin_walk_wait.as_mut().filter(|wait| wait.due()) {
                    pin_arc_set(Some(wait.started));
                    wait.spun();
                    pin_walk_wait_seen = true;

                    last_pin_repaint = Instant::now();

                    render_layered_preview(hwnd);
                }

                // Swap hold (`pin_swap_hold.arc`, `PinSwapHold.arc`): the load's own arc carried
                // across the hold, not restarted - old file + turning arc until the engine's first
                // frame, phase continuous.
                if let Some(hold) = pin_swap_hold.as_mut().filter(|hold| hold.arc.due()) {
                    pin_arc_set(Some(hold.arc.started));
                    hold.arc.spun();

                    last_pin_repaint = Instant::now();

                    render_layered_preview(hwnd);
                }

                // Box-wait arc (`pin_box_wait`): pick waiting for its box turns the same arc.
                // Cleared once `session.pin_awaiting_box()` is None: landed -> `started` carried
                // into `pin_load.arc`; refused/overtaken -> `pin_arc_set(None)` + repaint once
                // (`wait.turned.is_some()` = arc was published).
                if pin_box_wait.is_some() && session.pin_awaiting_box().is_none() {
                    let seen = pin_box_wait
                        .take()
                        .is_some_and(|wait| wait.turned.is_some());
                    if seen {
                        pin_arc_set(None);
                        render_layered_preview(hwnd);
                    }
                }
                if let Some(wait) = pin_box_wait.as_mut().filter(|wait| wait.due()) {
                    pin_arc_set(Some(wait.started));
                    wait.spun();

                    last_pin_repaint = Instant::now();

                    render_layered_preview(hwnd);
                }
            }

            // `settle_video_retirement` runs every tick, not only pinned: a parked retirement ends
            // at once when `!pinned()`; an unconfirmed kill stays in `VIDEO_RETIREMENT` and retries
            // next tick; `settle_orphaned_video_kills` runs regardless.
            settle_video_retirement();

            // `audio_guard::tick(pin_swap_hold.is_none())`: one tick of the silent-film ladder
            // (in-place mpv rungs; `BeginAgain` returns the path ->
            // `begin_the_pinned_film_again_for_its_sound`). `may_begin_again` false during a swap
            // hold keeps the rung (`wants_again`) for a later tick.
            if let Some(film) = audio_guard::tick(pin_swap_hold.is_none()) {
                // shortcut: the relaunch can decline (pin walked off the film between read and
                // tick) after the ladder spent `BeginAgain`; ask the pin's state before recording
                // the rung.
                let _ = pin_playback::begin_the_pinned_film_again_for_its_sound(&film);
            }

            // The two settles below run every tick (not only pinned), like the retirement above:
            // each has a "pin is gone" half a later tick would never reach.

            // `pin_film_host::settle_pin_handover`: pinned film appears once its hosted player
            // draws, else tears down; a pin closed mid-wait disarms and ends the frozen hover.
            // `Failed` -> `end_pin_state(Reason::MediaGone)` unless a `pin_request` is queued.
            if matches!(
                pin_film_host::settle_pin_handover(),
                pin_film_host::PinHandover::Failed
            ) && pin_request.is_none()
            {
                pin_request = Some(end_pin_state(Reason::MediaGone));
            }

            // `keep_the_stand_in_up`: stand-in form read back each tick (Shell has its own
            // gestures: second click, `Win+M`, `Minimize`) - minimized leaves a frozen hover;
            // removed loses the button until restart. No pin -> stand-in goes.
            keep_the_stand_in_up();

            // `pin_real_window::sync_hidden_window_taskbar_when_minimized(preview)`: the hover
            // preview is `WS_EX_TOOLWINDOW`; while iconic (`Win`+`D`) it gets `WS_EX_APPWINDOW` + a
            // taskbar tab, undone when restored. Normal window: one `IsIconic`, no
            // COM/`SetWindowPos`.
            let preview = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
            if !preview.is_invalid() {
                pin_real_window::sync_hidden_window_taskbar_when_minimized(preview);
            }

            // `video_start` wait for a hover player window: spinner stands in at the pointer; on
            // arrival the frame is handed over and this window hides. A player that never came up
            // (died or outlived the start bound, `player_wait`) is ended here.
            if let Some(start) = video_start.take() {
                // Hosted hover: player is drawn in hover's own host, so the wait asks
                // `hover_film_host::the_hover_picture_is_ready` (player drawing + Shell composed
                // the host thumbnail; an uncomposed host shows black). Plain hover asks
                // `pin_film_host::the_players_window_is_up`. A hosted picture that never composes
                // times out at `player_wait`'s `VIDEO_START_WAIT_SECS` (10 s) and takes the
                // fallback launch below.
                let window_up = if start.hosted {
                    hover_film_host::the_hover_picture_is_ready(start.pid)
                } else {
                    pin_film_host::the_players_window_is_up(start.pid)
                };
                let alive = is_player_pid_alive(start.pid);

                // Every player is this app's even when the hover moved on; `current` gates reveal
                // vs ending below. A stale player is stopped; the newer hover's screen/pending
                // state is left alone.
                let current = current_video_path.as_deref() == Some(start.path.as_path());
                let outcome = if current {
                    player_wait(window_up, alive, start.started.elapsed())
                } else {
                    Some(PlayerWait::Abandoned)
                };

                match outcome {
                    Some(PlayerWait::Arrived) => {
                        // Hosted: host must go up before this app's window hides in the same tick,
                        // else the hover looks closed before the film opens (flash on a model's
                        // first hover). A reveal that fails (not composable yet) keeps
                        // `video_start` and the spinner; the wait continues.
                        let shown = !start.hosted
                            || hover_film_host::reveal_the_hover_film_host(
                                start.pid,
                                hover_film_host::the_hover_box_as_a_region(video_pos),
                            );
                        if !shown {
                            video_start = Some(start);
                        } else {
                            // Video is the preview from here: install its media, rebase loop clock
                            // to arrival, hide this window, drop pending load and pointer hold.
                            if let Ok(mut media) = CURRENT_MEDIA.lock() {
                                *media = Some(start.media);
                            }

                            // Rebase loop clock to the window-up moment so pass end/rewind measures
                            // playback, not process spawn (`rebase_video_loop_clock`; pid-guarded).
                            rebase_video_loop_clock(start.pid);

                            if start.hosted {
                                note_pin_trace!(
                                    "hover window hidden for a hosted player {}",
                                    start.pid
                                );
                            }
                            let _ = ShowWindow(hwnd, SW_HIDE);
                            pending_load = None;
                            clear_pointer_hold();
                        }
                    }
                    Some(PlayerWait::Abandoned) => {
                        // Player not coming (dead or timed out) or hover gone: end it here so no
                        // process plays behind a preview that is gone. A hosted player still alive
                        // that never drew is given one top-level relaunch without host
                        // (`the_hover_host_fallback_is_owed` is `hosted && !fell_back && alive`,
                        // gated on `current`); a second failure falls through to the end below.
                        let mut media = Some(start.media);
                        let mut relaunched = false;

                        if current
                            && the_hover_host_fallback_is_owed(start.hosted, start.fell_back, alive)
                        {
                            if let Some(held) = media.as_mut() {
                                stop_video_playback(held);
                            }
                            let (x, y, width, height) = video_pos;
                            if let Some(process) = restart_hover_video_without_a_host(
                                &start.path,
                                x,
                                y,
                                width,
                                height,
                                0.0,
                                false,
                                current_video_volume(),
                                None,
                            ) {
                                let pid = process.id();
                                let mut data = media.take().expect("the hover's media is in hand");
                                data.video_process = Some(process);
                                current_video_path = Some(start.path.clone());
                                let _ = ensure_video_window_topmost(x, y, width, height);
                                video_start = Some(VideoStart {
                                    media: data,
                                    path: start.path,
                                    pid,
                                    started: Instant::now(),
                                    hosted: false,
                                    fell_back: true,
                                });
                                relaunched = true;
                            }
                        }

                        if !relaunched {
                            if let Some(held) = media.as_mut() {
                                stop_video_playback(held);
                            }

                            if current {
                                let _ = ShowWindow(hwnd, SW_HIDE);
                                pending_load = None;
                                clear_pointer_hold();
                            }
                        }
                    }
                    // Still starting: the wait goes on, and the player stays in hand.
                    None => video_start = Some(start),
                }
            }

            // Re-assert player topmost on `topmost_cadence_ms(pinned())`: pinned 200 ms
            // (`PIN_TOPMOST_REASSERT_MS`, competes with pin window), hover 1000 ms
            // (`HOVER_TOPMOST_REASSERT_MS`; avoids 5 DWM reorders/s for a tooltip).
            // `the_video_window_is_owed_the_front` gates it. Raise hold-offs (chrome/popup/menu)
            // live in `player_order` inside `ensure_video_window_topmost`; while the volume popup
            // is open `bring_the_video_window_to_the_front` raises the pin instead (see below).
            let topmost_cadence_ms = topmost_cadence_ms(pinned());
            if pin_film_host::the_video_window_is_owed_the_front(current_video_path.as_deref())
                && !pin_is_collapsed()
                && last_topmost_check.elapsed() >= Duration::from_millis(topmost_cadence_ms)
            {
                last_topmost_check = Instant::now();

                // GOTCHA: volume popup is drawn into the pin window in the band the player window
                // stands over (both topmost; last raise wins). When `pin_volume_open()`,
                // `bring_the_video_window_to_the_front` calls `raise_pinned_window` on the pin
                // instead of `ensure_video_window_topmost`, so the slider is not covered; other
                // raise roads calling `ensure_video_window_topmost` get `PlayerOrder::Leave` from
                // `player_order`.
                video_playback::bring_the_video_window_to_the_front(video_pos);
            }

            // Loop for a player this app loops itself (relaunch on FFmpeg; mpv pipe seek + state):
            // GOTCHA: `-loop 0` cannot combine with `-ss` (ffplay wraps to the seek, not 0: an 8 s
            // clip begun at 6 s repeats its last 2.5 s forever; `video_launch::loop_is_ours`).
            // Rides the topmost tick because both ask about the player on screen. `playing` =
            // `pin_is_playing_current()` (false during a hosted handover): a held film must not
            // rewind under the hold (`VideoLoopAction::Held` rebases the clock). `film` = hover
            // `current_video_path` else `pinned_path`; end-of-file read of that film
            // (`pin_video_loops`) - mpv, not relaunched on take-up, has this tick as its only loop
            // road. Pause also passes `true` (`pin_video_pauses_at_the_top`, mpv route only):
            // rewind holds at top so the play press is a plain resume, not a seek on a stopped
            // player.
            if let Some(film) = current_video_path.clone().or_else(pinned_path) {
                let _ = video_loop_tick(
                    pin_is_playing_current(),
                    pin_video_loops(&film) || pin_video_pauses_at_the_top(&film),
                );
            }

            // `mpv_resident::tick`:
            // INVARIANT: never begins a resident (only reaps one whose process exited or whose idle
            // `MPV TTL` = `video_engine_idle` expired); `serve` starts it on the next hover, a pin
            // take-over drops the record via `a_pin_took_it_over`.
            mpv_resident::tick();

            // `hover_film_host::tick_the_warm_model`: end a warm F3D viewer once `F3D TTL`
            // (`f3d_idle`) expires or its player exited; same `EngineIdle` rule as the mpv resident
            // above.
            hover_film_host::tick_the_warm_model();

            // Reclaim keyboard for a pin that claims it but lacks focus (`pin_ask_keyboard_back`):
            // player relaunches on every navigation/seek/resize and ffplay starts activatable, so
            // an arrow press can become a seek. Skips when `Document -> Pin Mode -> Get Focused`
            // put the caret in a document band (`pdf_autofocus`).
            if pinned() {
                let _ = pin_ask_keyboard_back(hwnd);
            }

            let mut needs_repaint = false;
            // Full media look this tick (`needs_a_full_media_look`): forced by
            // `media_dynamic_hint`, an outstanding wait
            // (`pending_load`/`pin_load`/`pin_walk_wait`/`video_start`/`first_frame_wait`), a
            // generation bump (swap), or the `STATIC_MEDIA_REFRESH_MS` (500 ms) backstop that
            // catches late streaming frames.
            let need_media_check = needs_a_full_media_look(
                media_dynamic_hint,
                pending_load.is_some()
                    || pin_load.is_some()
                    || pin_walk_wait.is_some()
                    || video_start.is_some()
                    || first_frame_wait.is_some(),
                current_generation != last_checked_generation,
                last_full_media_check.elapsed(),
            );

            // Engine webview has a page up (`webview_preview::showing_path`): what was underneath
            // (this window / spinner) comes down unless pinned (a pin draws caption/chrome around
            // the browser window). Only ends a wait whose `pending_load.path == shown`; a landing
            // for a hover already left must not end the current hover's wait.
            if let Some(shown) = webview_preview::showing_path() {
                // Browser draws the page; this window draws the hover's stand-in, or the pin's
                // caption around the browser window while pinned.
                if IsWindowVisible(hwnd).as_bool() && !pinned() {
                    let _ = ShowWindow(hwnd, SW_HIDE);
                }

                let waiting_for_this = pending_load.as_ref().is_some_and(|pl| pl.path == shown);

                if waiting_for_this && pending_load.take().is_some() {
                    if let Some(cancel) = pending_load_cancel.take() {
                        cancel.store(true, Ordering::Release);
                    }
                    clear_pointer_hold();
                }
            }

            // Set inside the look below; read after it to refresh the hint.
            let mut saw_dynamic_this_tick = false;
            // Static tick skips the media mutex (`need_media_check` gates the lock).
            // ORDER: `pinned_audio_chrome` reads pin state here, before the media lock: repaint
            // paths below hold the media lock, and taking the pin lock under it is the lock-order
            // re-entrancy `toggle_pinned_playback` warns of. `!pinned()` costs one atomic read;
            // returns `None` for a collapsed pin (no card).
            let audio_chrome = pinned_audio_chrome(audio_paused);
            // Whether a sound plays behind the card (beat pulse): pinned from
            // `CardChrome::playing`; hover from `a_sound_is_playing()` (takes media lock, so asked
            // here before it). Collapsed pin has `audio_chrome == None` and `pinned()`, so false.
            let sound_playing = match audio_chrome {
                Some(chrome) => chrome.playing,
                None => !pinned() && a_sound_is_playing(),
            };
            // ORDER: facts-line marquee engaged: hover card always true; pinned reads
            // `pin.audio_facts_hovered` (`audio_facts_line_engaged`, pin lock), asked before the
            // media lock for the same `toggle_pinned_playback` lock-order reason.
            let facts_line_engaged = audio_facts_line_engaged();

            let media_lock = need_media_check.then(|| CURRENT_MEDIA.lock());
            if let Some(Ok(mut media_guard)) = media_lock {
                if let Some(ref mut media) = *media_guard {
                    saw_dynamic_this_tick = media.frames.len() > 1
                        || media.is_streaming()
                        || media.media_type.is_native_video()
                        || media.media_type.is_audio()
                        || media.media_type.is_loading()
                        || media.should_draw_streaming_overlay();
                    // Pinned animation under a hand holds its frame
                    // (`pinned() && picture_is_held_on_its_frame()`); otherwise let playback frames
                    // advance.
                    let held = pinned() && picture_is_held_on_its_frame();
                    if !held && media.advance_frame() {
                        needs_repaint = true;
                    }
                    if media.update_loading_frame() {
                        needs_repaint = true;
                    }
                    // GOTCHA: native video pulls engine frame once per tick
                    // (`take_native_video_frame` reuses placeholder buffer; one tick is the fastest
                    // it can be shown). Gate `pin_swap_hold.is_none()`: during a pin swap
                    // `CURRENT_MEDIA` still holds the old file, so taking here would write the new
                    // film's frames into the old file's buffer/size (mis-scaled);
                    // `PinSwapHold::settle` takes its own frames.
                    if media.media_type.is_native_video() && pin_swap_hold.is_none() {
                        if media.take_native_video_frame() {
                            needs_repaint = true;
                            // Same buffer feeds collapsed bubble's circle (`bubble_art`), so mark
                            // `BUBBLE_FRAME_READY`: a muted film has no clock bars repainting it
                            // (`bubble_bars_are_moving`).
                            BUBBLE_FRAME_READY.store(true, Ordering::Release);
                        } else if let Some(failing) = video_player::failing_before_a_frame()
                            .or_else(video_player::failing_path)
                        {
                            // GOTCHA: `failing_before_a_frame`: engine reported error before
                            // drawing (act this tick, no 3 s floor). Else `failing_path`: no
                            // frame/first refusal after `FIRST_FRAME_GIVE_UP` (3 s) or refusal run
                            // - probe checked decoder + converter, not the engine pipeline. With
                            // fallback player unavailable and frame still placeholder
                            // (`!current_frame_is_opaque`), try `retry_video_only` once (audio
                            // deselected, CONTINUE_ON_CODEC_ERROR, muted) so AC-3/E-AC-3 previews
                            // silently; otherwise `mark_unplayable` + `session.on_engine_failed`
                            // (replay without engine / ffplay keeps sound).
                            if !media.current_frame_is_opaque()
                                && !video_hw::a_player_fallback_is_available()
                                && video_player::retry_video_only()
                            {
                                // Retry session in hand; later ticks take its first frame into the
                                // same placeholder buffer.
                            } else {
                                video_player::mark_unplayable(&failing);
                                session.on_engine_failed(failing);
                            }
                        }
                    }
                    // Engine video pass end for pin (`pinned_native_video_end` ->
                    // `answer_native_pass_end`): Walk = next file, Hold = first frame held; read
                    // `REWIND_MARGIN_SECS` (0.1 s) before end of pass off the engine clock; Loop =
                    // Nothing.
                    if media.media_type.is_native_video() {
                        if let Some(path) = session.shown_path() {
                            answer_native_pass_end(
                                pinned_native_video_end(path),
                                path,
                                pin_walk_anchor(&pin_walk),
                                &mut pin_walk_wait,
                            );
                        }
                    }
                    // Sound card repaint cadence: at rest `AUDIO_CARD_REPAINT` (250 ms, 4 Hz for
                    // the clock); moving `AUDIO_NAME_REPAINT` (33 ms, ~30 Hz) when name/facts
                    // marquee moves, sound plays, or beat falls (`sound_playing || falling`). A
                    // card with no player behind it only pays while a marquee moves.
                    if media.media_type.is_audio() {
                        // Deferred start-position seek: `apply_seek` runs every tick so it lands
                        // once the engine has the header, not on the next 250 ms card repaint;
                        // until then the file beginning plays.
                        video_player::apply_seek();

                        // FFmpeg sound pass end on the tick exit is seen (not next 250 ms card
                        // repaint): `wrap_audio_player`. Pinned `Continue`/`Pause` return there
                        // (Walk asks next file + `PinWait`; Held leaves card 0:00); `Loop` and a
                        // hovering loop restart at 0:00 via `start_audio_playback` (hover loop off
                        // stops).
                        // GOTCHA: restart volume is `current_audio_volume()`, not pin level.
                        if let Some(path) = session.shown_path() {
                            wrap_audio_player(
                                media,
                                path,
                                &mut audio_started,
                                &mut audio_start_offset,
                                &mut audio_paused,
                                &mut pin_walk_wait,
                                pin_walk_anchor(&pin_walk),
                            );

                            // `end_a_sound_a_pin_took_up`: applies pass-end debt owed by a pin
                            // take-up at the seam (`a_sound_has_gone_round`); runs before the
                            // engine end read below so an ended player cannot answer twice.
                            end_a_sound_a_pin_took_up(
                                media,
                                path,
                                &mut audio_started,
                                &mut audio_start_offset,
                                &mut audio_paused,
                                &mut pin_walk_wait,
                                pin_walk_anchor(&pin_walk),
                            );

                            // Windows-engine sound pass end (`PinPassEnd`; the decision itself is
                            // `audio_engine::native_audio_pass_end`, which reads whether the engine
                            // session loops itself):
                            // - `Walk` (Jump): stop session (else end re-read every tick) + ask next
                            //   file + `PinWait` (same as caption Next).
                            // - `Held` (Pause): stop, `audio_paused = Some(0.0)`, dirty card: card
                            //   stands at 0:00 and its play button restarts from there.
                            // - `Wrap` (Loop) on a session begun once (hover `Audio Loop` off at
                            //   take-up, or `End of File` moved to Loop mid-pass): the engine fired
                            //   ENDED and stopped instead of wrapping; begin it again at 0:00 under
                            //   the pin's loop (true here) at the pin's own level.
                            // - `None`: nothing ended (mid-pass, not this path, or a looping engine
                            //   under Loop, which wraps itself).
                            match pinned_native_audio_end(path) {
                                Some(PinPassEnd::Walk) => {
                                    video_player::stop();
                                    ask_pin_walk(path.to_path_buf(), 1, pin_walk_anchor(&pin_walk));
                                    pin_walk_wait = Some(PinWait::new());
                                }
                                Some(PinPassEnd::Held) => {
                                    video_player::stop();
                                    audio_paused = Some(0.0);
                                    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
                                }
                                Some(PinPassEnd::Wrap) => {
                                    video_player::stop();
                                    audio_started = None;
                                    audio_start_offset = 0.0;
                                    audio_paused = None;
                                    let _ = start_audio_playback_at(
                                        path,
                                        media,
                                        0.0,
                                        pin_playback::pinned_audio_level(),
                                    );
                                    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
                                }
                                None => {}
                            }
                        }

                        // Beat band only while `sound_playing`: `current_beat_hz()` ->
                        // `BeatHz::top()` Hz or None for `off`; `audio_meter::output_beat(band)`.
                        let beat_hz = if sound_playing {
                            current_beat_hz()
                        } else {
                            None
                        };
                        // Beat fall: pulse left mid-beat decays via `beat_fade` (`BEAT_FADE` 400
                        // ms, snaps 0 below `BEAT_REST` 0.01, ~1.8 s to rest); repaints below drive
                        // it.
                        let falling = audio_beat > 0.0;
                        // Facts marquee engaged only under pointer for pin (always true on hover);
                        // disengaged scroll walks home to 0 and rests, so a card at rest stops
                        // repainting at marquee cadence (`NameScroll::set_engaged`).
                        if let Some(facts) = audio_facts_scroll.as_mut() {
                            facts.set_engaged(facts_line_engaged);
                        }
                        let cadence = match (&audio_name_scroll, &audio_facts_scroll) {
                            (Some(name), _) if name.moves() => AUDIO_NAME_REPAINT,
                            (_, Some(facts)) if facts.moves() => AUDIO_NAME_REPAINT,
                            _ if sound_playing || falling => AUDIO_NAME_REPAINT,
                            _ => AUDIO_CARD_REPAINT,
                        };

                        if audio_repaint_at.elapsed() >= cadence
                            || AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel)
                        {
                            // Elapsed since last beat paint (before resetting `audio_repaint_at`);
                            // `beat_step` clamps to 100 ms so a late tick still animates the fall.
                            let since_paint = audio_repaint_at.elapsed();
                            audio_repaint_at = Instant::now();

                            let name_offset = step_the_marquee(&mut audio_name_scroll, cadence);
                            let facts_offset = step_the_marquee(&mut audio_facts_scroll, cadence);

                            if let Some(path) = session.shown_path() {
                                let (elapsed, duration) = audio_clock(
                                    path,
                                    audio_started,
                                    audio_start_offset,
                                    audio_paused,
                                );

                                // Deferred share seek (only Middle/Random with unknown length at
                                // start): first tick with engine `duration` resolves
                                // `audio_seek::start_position` and queues `video_player::seek`. No
                                // duration yet -> ask stays pending.
                                if let (Some(seek), Some(duration)) = (audio_share_seek, duration) {
                                    audio_share_seek = None;

                                    let shared =
                                        audio_seek::start_position(path, seek, Some(duration));
                                    video_player::seek(shared);
                                }

                                // Remember position only in `Remember` mode
                                // (`position_is_remembered`: pin `Pin Mode Audio Seek`, hover
                                // `Audio Seek`); Start/Middle/Random are rules, write nothing. Card
                                // repaint is the only place the current clock is known.
                                if position_is_remembered(pinned()) {
                                    if let Some(elapsed) = elapsed {
                                        audio_seek::remember(path, elapsed);
                                    }
                                }

                                // Beat pulse: capture read (`audio_meter::output_beat`) only when
                                // `beat_hz` Some; else falling decays by `beat_fade` with
                                // `beat_step(since_paint)`; clamped step so a late tick still lands
                                // home instead of jumping to the dot.
                                let beat = match beat_hz {
                                    Some(band) => audio_meter::output_beat(band).unwrap_or(0.0),
                                    None if falling => audio_meter::beat_fade(
                                        audio_beat,
                                        audio_meter::beat_step(since_paint),
                                    ),
                                    None => 0.0,
                                };
                                // Next fall (or pause starting one) starts from this level.
                                audio_beat = beat;

                                if media.refresh_audio_card(
                                    path,
                                    elapsed,
                                    duration,
                                    audio_card_dpi,
                                    name_offset,
                                    facts_offset,
                                    audio_chrome,
                                    beat,
                                ) {
                                    needs_repaint = true;
                                }
                            }
                        }
                    }
                    // Streaming first-frame overlay spinner: repaint every 83 ms (~12 fps).
                    if media.should_draw_streaming_overlay()
                        && last_stream_overlay_repaint.elapsed() >= Duration::from_millis(83)
                    {
                        last_stream_overlay_repaint = Instant::now();
                        needs_repaint = true;
                    }
                }
            }
            // CONTRACT: pin chrome repaint; `pin_chrome_owes_a_repaint()` drains `AUDIO_CARD_DIRTY`
            // for a pinned non-Audio preview (one repaint per tick regardless of notch count).
            if pin_chrome_owes_a_repaint() {
                needs_repaint = true;
            }
            // Playlist band under pinned sound: `pin_playlist::the_tick_is_owed_a_repaint` covers
            // row rebuilds on walk move, wheel notch, marquee name, press-elsewhere blur and
            // search.
            if pin_playlist::the_tick_is_owed_a_repaint() {
                needs_repaint = true;
            }
            // Pan carried picture owes a repaint (`the_pan_owes_a_repaint`; setter
            // `a_pan_owes_a_repaint`): one paint per display frame while in flight, paced by
            // `wait_for_the_compositor`.
            if the_pan_owes_a_repaint() {
                needs_repaint = true;
            }
            if need_media_check {
                last_full_media_check = Instant::now();
                last_checked_generation = current_generation;
                media_dynamic_hint = saw_dynamic_this_tick
                    || pending_load.is_some()
                    || pin_load.is_some()
                    || pin_walk_wait.is_some()
                    || video_start.is_some()
                    || first_frame_wait.is_some();
            }
            // ORDER: first frame of native video lands this tick (`first_frame_lands` -> Some pos
            // when wait generation/epoch match, no pin, frame in hand). Computed before paint
            // because it suppresses the tick's own paint (`the_pin_owes_a_paint`) and the reveal
            // arm paints at `wait.pos` instead. `epoch` is read once for this and the arm below.
            let epoch = hidden_epoch();
            let first_frame_landed = first_frame_wait.as_ref().and_then(|wait| {
                first_frame_lands(
                    wait,
                    current_generation,
                    epoch,
                    pinned(),
                    media_holds_a_frame(),
                )
            });

            if the_pin_owes_a_paint(
                needs_repaint,
                first_frame_landed.is_some(),
                paints_before_the_pump,
            ) {
                render_layered_preview(hwnd);
            }

            // Held-back native video preview (`FirstFrameWait`): drop wait if generation/epoch
            // stale (newer hover or hide since install); once `media_holds_a_frame()`, paint at
            // layout place if this tick's reveal and raise window if still hidden (`SetWindowPos`
            // topmost + show).
            if let Some(wait) = first_frame_wait {
                if wait.generation != current_generation || wait.epoch != epoch {
                    first_frame_wait = None;
                } else if media_holds_a_frame() {
                    first_frame_wait = None;

                    // Reveal-owned paint: `first_frame_lands` returned Some, so
                    // `the_pin_owes_a_paint` skipped the tick paint; this arm paints at the hover's
                    // layout box (not the old window box) and must be the last paint before the
                    // window shows, else the window appears with the surface it still holds
                    // (previous preview, one tick early).
                    if !pinned() && first_frame_landed.is_some() {
                        render_layered_preview_at(hwnd, wait.pos.0, wait.pos.1);
                    }

                    if !IsWindowVisible(hwnd).as_bool() {
                        pin_lifecycle::cancel_deferred_preview_hide();
                        let _ = SetWindowPos(
                            hwnd,
                            HWND_TOPMOST,
                            0,
                            0,
                            0,
                            0,
                            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW,
                        );
                        let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
                    }
                }
            }

            // Engine page answer `(path, generation, ok)` held apart from hovers: Office and other
            // engines send it as a message; render-engine pages are read from the land folder
            // below; an `awaiting_render` load arm already has the answer in hand.
            let mut page_ready: Option<(PathBuf, u64, bool)> = None;

            while let Ok(result) = load_rx.try_recv() {
                // CONTRACT: drop an answer for a hover already left; `a_load_is_abandoned` = hide
                // epoch moved since load start (`HIDDEN_EPOCH`, `pl.hide_epoch`) or
                // `!pointer_on_the_hovered_item()` (`POINTER_ITEM_BOX`), except an answer owed to a
                // cold press (`answers_owed_cold_press`: `cold_promote_owed` path equals
                // `pending_load.path`): kept so its frame installs for the promotion, hover reveal
                // suppressed later by `hover_still_wanted`. Abandoned -> build nothing (no frame,
                // engine window or player) and `continue`. If the result is `pending_load`'s
                // generation and it has a `placement` (mouse hover; keyboard hover carries none,
                // and a stale answer for a dropped load must not take down twice): same take-down
                // as `Hide` - bump generation, clear request, cancel `pending_load_cancel`,
                // `take_the_hover_down` (pin-owned window kept), `session.on_hide` ->
                // `office_render::hover_ended`, `note_the_shown_hover(None)`, clear
                // `page_render_pending`. Else only drop `pending_load_cancel`.
                // WHY: a spinner left behind has no answer coming and no pointer dismissal (wait
                // holds the pointer through `POINTER_ITEM_BOX` while `WAITING_PREVIEW_HOLDING`).
                let answers_owed_cold_press =
                    cold_promote_owed.as_ref().is_some_and(|(owed, ..)| {
                        pending_load.as_ref().is_some_and(|pl| &pl.path == owed)
                    });
                if a_load_is_abandoned(
                    pending_load
                        .as_ref()
                        .is_some_and(|pl| pl.hide_epoch != hidden_epoch()),
                    !pointer_on_the_hovered_item(),
                    answers_owed_cold_press,
                ) {
                    let abandoned = pending_load.as_ref().is_some_and(|pl| {
                        pl.generation == result.generation && pl.placement.is_some()
                    });

                    pending_load = None;

                    if abandoned {
                        // GOTCHA: same take-down as `PreviewMessage::Hide`: window, media, pointer
                        // hold, request and cancel token go; `take_the_hover_down` keeps a
                        // pin-owned window (this hide predates take-up; only the pin's own end
                        // takes it down).
                        current_generation += 1;
                        clear_load_request(&load_request_slot);
                        if let Some(cancel) = pending_load_cancel.take() {
                            cancel.store(true, Ordering::Release);
                        }

                        note_pin_trace!("abandoned load hide");
                        pin_lifecycle::take_the_hover_down(
                            hwnd,
                            &mut current_video_path,
                            &mut video_pos,
                        );
                        if let Some(path) = session.on_hide() {
                            office_render::hover_ended(&path);
                        }
                        note_the_shown_hover(None);

                        page_render_pending = None;
                    } else {
                        pending_load_cancel = None;
                    }

                    continue;
                }

                if result.generation == current_generation {
                    match result.media {
                        // Engine-drawn document (SVG/font/HTML): no frame of this app's to install;
                        // hand wait to the browser (`webview_preview::show`) and keep
                        // `pending_load` armed for the page landing (`pl.engine_drawn = true`).
                        Some(media) if media.media_type.is_engine() => {
                            let mut pending = pending_load.take();
                            pending_load_cancel = None;

                            if let Some(pl) = pending.as_mut() {
                                // INVARIANT: wait is on the browser engine from here
                                // (`pl.engine_drawn` set before `show`); the loop's
                                // `take_failure_notice` ends it against the wait, since standdown
                                // makes the path answer not-engine (`can_draw` false).
                                pl.engine_drawn = true;

                                webview_preview::show(
                                    &pl.path,
                                    webview_preview::Area {
                                        x: pl.pos_x,
                                        y: pl.pos_y,
                                        width: pl.width as i32,
                                        height: pl.height as i32,
                                    },
                                    // Backdrop per page kind (`engine_background` -> `backdrop_of`:
                                    // Svg -> Vector, FontSpecimen -> Font, Html -> Html), not the
                                    // image backdrop.
                                    engine_background(&pl.path),
                                );
                            }

                            if let Ok(mut current) = CURRENT_MEDIA.lock() {
                                if let Some(ref mut existing) = *current {
                                    existing.cancel_background_work();
                                }
                                // No frame of this app's for a document: engine window draws it,
                                // spinner stands in until then; cancel previous media.
                                *current = None;
                            }

                            // Wait stays armed for the document landing: normal `spinner_due` delay
                            // applies; a fast engine draw finishes before the spinner shows.
                            pending_load = pending;
                        }
                        Some(mut media_data) => {
                            // Native video engine starts before the preview is shown: window draws
                            // its frame. Engine that will not start -> hide window, clear media and
                            // load, show no placeholder (`continue`).
                            let native_video = media_data.media_type.is_native_video();

                            if native_video {
                                let (width, height) =
                                    (media_data.current_width(), media_data.current_height());

                                // Same file already playing: keep it, only resize to the preview
                                // box (FFmpeg route reuses via `should_start_a_hover_player`).
                                if video_player::playing_path().as_deref()
                                    == Some(result.path.as_path())
                                    && video_player::is_playing()
                                {
                                    video_player::resize(width, height);
                                } else {
                                    video_player::play(
                                        &result.path,
                                        width,
                                        height,
                                        current_video_volume(),
                                        probed_picture(&result.path, width, height),
                                        pin_video_loops(&result.path),
                                    );
                                }

                                if !video_player::is_playing() {
                                    let _ = ShowWindow(hwnd, SW_HIDE);
                                    clear_pointer_hold();
                                    pending_load = None;

                                    if let Ok(mut current) = CURRENT_MEDIA.lock() {
                                        if let Some(ref mut existing) = *current {
                                            existing.cancel_background_work();
                                        }
                                        *current = None;
                                    }

                                    continue;
                                }

                                // Session already playing (same file resumed/re-shown) may have a
                                // frame: `take_native_video_frame()` here rather than waiting a
                                // tick. A fresh session returns false -> reveal held
                                // (`FirstFrameWait`).
                                media_data.take_native_video_frame();
                            }

                            // Frame in hand = native video and placeholder overwritten
                            // (`current_frame_is_opaque`); none -> nothing shown yet.
                            let video_frame_in_hand =
                                native_video && media_data.current_frame_is_opaque();

                            // Sound producer starts before the card goes up (card draws running
                            // player's clock). Failed start -> hide window, clear media and load,
                            // no card.
                            if media_data.media_type.is_audio() {
                                // ORDER: start position from tray `Volume -> Audio Seek` + file
                                // length (`audio_track::playable().duration`). Unknown length:
                                // Middle/Random give 0 now, so `audio_share_seek` defers the share
                                // seek until a player reports duration (tick above).
                                let seek = current_audio_seek();
                                let length = audio_track::playable(&result.path)
                                    .and_then(|track| track.duration);
                                let start = audio_seek::start_position(&result.path, seek, length);

                                audio_share_seek = (start == 0.0
                                    && matches!(seek, AudioSeek::Middle | AudioSeek::Random)
                                    && length.is_none())
                                .then_some(seek);

                                if !start_audio_playback(&result.path, &mut media_data, start) {
                                    let _ = ShowWindow(hwnd, SW_HIDE);
                                    clear_pointer_hold();
                                    pending_load = None;

                                    if let Ok(mut current) = CURRENT_MEDIA.lock() {
                                        if let Some(ref mut existing) = *current {
                                            existing.cancel_background_work();
                                        }
                                        *current = None;
                                    }

                                    continue;
                                }

                                // CONTRACT: FFmpeg sound clock is app-owned from player start:
                                // `audio_started` is Some iff `video_process` is Some (an engine
                                // sound keeps None and uses engine position). A decode that never
                                // got a player -> None, so card does not claim playback and
                                // `audio_seek::remember` writes nothing. Fresh start clears
                                // `audio_paused`.
                                audio_started =
                                    media_data.video_process.is_some().then(Instant::now);
                                audio_start_offset = start;
                                audio_paused = None;
                                audio_repaint_at = Instant::now();
                                // New card starts at rest: beat 0.
                                audio_beat = 0.0;
                                // Name marquee measured against the card frame just arrived (its
                                // own box); fresh scroll per card, not carried from previous hover
                                // (`audio_preview::NameScroll::of`).
                                audio_name_scroll = Some(audio_preview::NameScroll::of(
                                    &audio_preview::name_of(&result.path),
                                    media_data.current_width(),
                                    audio_card_dpi,
                                    current_audio_options(),
                                ));
                                // Facts marquee measured against room left beside the clock:
                                // scrolls rather than truncates (`audio_facts_marquee` ->
                                // `facts_scroll`).
                                let (elapsed, duration) = audio_clock(
                                    &result.path,
                                    audio_started,
                                    audio_start_offset,
                                    audio_paused,
                                );
                                audio_facts_scroll = audio_facts_marquee(
                                    &result.path,
                                    elapsed,
                                    duration,
                                    media_data.current_width(),
                                    audio_card_dpi,
                                );
                            }

                            let mw = media_data.current_width() as i32;
                            let mh = media_data.current_height() as i32;

                            // `pending` pos/size are the preview's place; spinner used
                            // `spinner_pos` (own box at pointer, `waiting_placement`). The paint
                            // below (`render_layered_preview_at` -> `UpdateLayeredWindow`) moves
                            // and sizes the window from spinner box to frame box.
                            let mut pending = pending_load
                                .take()
                                .filter(|pl| pl.generation == result.generation);
                            pending_load_cancel = None;

                            // CONTRACT: re-place pending for current cursor/DPI before paint
                            // (`follow_pointer`: layout, `Avoid` region, chrome bar/info-panel
                            // reserves, display room); same call each wait tick makes. Preview
                            // landing under the hand is dismissed by the hook's touch on the next
                            // tick; one landing clear stays. Keyboard hover has no `placement` ->
                            // no-op.
                            if let Some(pl) = pending.as_mut() {
                                if let Some(cursor) = cursor_position() {
                                    pl.follow_pointer(cursor, dpi_at(cursor.x, cursor.y));
                                }
                            }

                            // UNIT: `(width, height)` handed to `request_office_render` = pending
                            // preview box (layout fit) else media dims; slide width clamps
                            // 640..=1920 (`slide_export_width`).
                            let render_box =
                                pending.as_ref().map(|pl| (pl.width, pl.height)).unwrap_or((
                                    media_data.current_width(),
                                    media_data.current_height(),
                                ));

                            // GOTCHA: move hidden window before installing frame; crossing DPI
                            // displays sends `WM_DPICHANGED` (display reset), which would discard
                            // the new frame and strand the old display's image. The visible window
                            // is NOT moved early: a layered window stretches its current surface
                            // (spinner) to the new box until paint; `render_layered_preview_at`'s
                            // `UpdateLayeredWindow` sets place, size and surface atomically. Hidden
                            // window has nothing to show, so move it here.
                            let visible = IsWindowVisible(hwnd).as_bool();
                            if let Some(ref pl) = pending {
                                if !visible {
                                    let _ = MoveWindow(hwnd, pl.pos_x, pl.pos_y, mw, mh, false);
                                }
                            }

                            if let Ok(mut current) = CURRENT_MEDIA.lock() {
                                if let Some(ref mut existing) = *current {
                                    existing.cancel_background_work();
                                }
                                *current = Some(media_data);
                            }

                            // ORDER: paint new frame before showing (layered window keeps its
                            // surface while hidden; showing first would flash the previous preview
                            // at new pos/size). Native video with no real frame (placeholder from
                            // load, not opaque, `!video_frame_in_hand`) is not painted or shown:
                            // placeholder over the backdrop looks like a flash of the desktop; arm
                            // `first_frame_wait` and let the first-frame tick show it at layout
                            // place (`FirstFrameWait`).
                            // INVARIANT: paint and show run under `HIDDEN_EPOCH` lock so a hide
                            // cannot land between them; `hover_still_wanted` refuses both when the
                            // epoch moved (note `CURRENT_MEDIA` was installed above already).
                            {
                                let hidden = HIDDEN_EPOCH.lock().ok();
                                let wanted = pending
                                    .as_ref()
                                    .map(|pl| hover_still_wanted(&hidden, pl))
                                    .unwrap_or(true);

                                if wanted && native_video && !video_frame_in_hand {
                                    first_frame_wait = pending.as_ref().map(|pl| FirstFrameWait {
                                        generation: result.generation,
                                        epoch: pl.hide_epoch,
                                        pos: (pl.pos_x, pl.pos_y),
                                    });
                                } else if wanted {
                                    match pending.as_ref().filter(|_| visible) {
                                        Some(pl) => {
                                            render_layered_preview_at(hwnd, pl.pos_x, pl.pos_y)
                                        }
                                        None => render_layered_preview(hwnd),
                                    }

                                    if let Some(pl) = pending {
                                        pin_lifecycle::cancel_deferred_preview_hide();
                                        let _ = SetWindowPos(
                                            hwnd,
                                            HWND_TOPMOST,
                                            pl.pos_x,
                                            pl.pos_y,
                                            mw,
                                            mh,
                                            SWP_NOACTIVATE | SWP_SHOWWINDOW,
                                        );
                                        let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
                                    }
                                }
                            }

                            // Office page for an installed hover, if due (`request_office_render`:
                            // Office tier only; no held page or held page narrower than
                            // `render_box`): queued on the worker thread now, before the spinner
                            // delay runs, so the worker stays warm (see `request_office_render`).
                            page_render_pending = request_office_render(
                                &result.path,
                                result.generation,
                                render_box.0,
                                render_box.1,
                            );
                        }
                        None if result.awaiting_render => {
                            // No frame yet and a render owed (`awaiting_render`): `pending_load`
                            // stays armed so the hover is not dropped and the page has a wait to
                            // land on; the spinner still goes up via `spinner_due` after the usual
                            // `spinner_delay_ms` (same delay as every wait).
                            // UNIT: render room `(width, height)` = `PendingLoad::room` (display
                            // room), fallback `office_formats::default_page_size`; NOT the
                            // layout/spinner box (a slide exports at the width asked for; a picture
                            // developed at the room given can never be drawn larger later).
                            let (width, height) = pending_load
                                .as_ref()
                                .map(|pl| pl.room)
                                .unwrap_or_else(|| office_formats::default_page_size(&result.path));

                            // INVARIANT: every `awaiting_render` wait marks
                            // `pending_load.awaiting_engine = true`: the loader came back empty
                            // because an engine (Office/LibreOffice/ImageMagick/PeaZip/Calibre)
                            // owes a page/picture/listing. Read by the `OFFICE_RENDER_WAIT_SECS`
                            // cap and by `answer_belongs_to_the_wait`; a wait whose request was
                            // folded into another's has no answer of its own to end it (see
                            // `awaiting_engine`).
                            if let Some(pl) = pending_load.as_mut() {
                                pl.awaiting_engine = true;
                            }

                            // Ask the first due engine in the file's kind chain
                            // (`request_engine_render`: `routing::readers_for` order, installed
                            // non-refused readers; first `Some` wins and `page_render_pending`
                            // names it). Each wait is a page/picture/listing only an engine can
                            // produce; routes:
                            // - Office is notification-driven (`OfficeRenderReady`);
                            // - render engine (LibreOffice/CLI) and Calibre pages are cache files
                            //   polled by `engine_page_answer` -> `page_ready`;
                            // - ImageMagick answers by message (`MagickReady`) and develops the
                            //   picture at the room asked for (`-resize WxH>` ceiling), so `room`
                            //   is a ceiling, not a hint;
                            // - PeaZip answers by message (`PeazipReady`) with the listing.
                            let requested = request_engine_render(
                                &result.path,
                                result.generation,
                                (width, height),
                            );

                            // `requested == None` in the `awaiting_render` branch: every due engine
                            // re-checked and none asked work - the answer landed between the load
                            // and this check, or the engine refused the file (due predicates drop
                            // refused files: LibreOffice/ImageMagick/PeaZip/Calibre; MS Office
                            // answers refusal by message `OfficeRenderReady(ok=false)`). So hold
                            // `page_ready = Some((path, generation, true))`: `page_ready` below
                            // marks `page_upgrade` and replays the hover, loading the file again -
                            // with the page cached it installs; with a refusal the load comes back
                            // `None` (`take_the_wait_as_failed`). Left as a wait with nothing
                            // behind it, the spinner would stand until the
                            // `OFFICE_RENDER_WAIT_SECS` cap turned it into a failure mark for a
                            // file whose page is already in hand.
                            if requested.is_none() {
                                page_ready = Some((result.path.clone(), result.generation, true));
                            }

                            page_render_pending = requested;
                        }
                        None => {
                            // Load returned nothing and no render owed: the wait ends as the
                            // failure mark (`take_the_wait_as_failed`: cancel/clear media; cross in
                            // the wait's box if the hover is still wanted and the pointer is on the
                            // item, else hide the window), then pointer hold and cancel flag
                            // cleared.
                            take_the_wait_as_failed(hwnd, &mut pending_load);
                            clear_pointer_hold();
                            pending_load_cancel = None;
                        }
                    }
                }
            }

            // Pending load follows the pointer (`PendingLoad::follow_pointer`): placement
            // recomputed from the stored hover size, `AvoidRegion`, scale, chrome-bar/info-panel
            // reserves and the cursor's display room/dpi - nothing re-measured. Spinner box and
            // preview box are recomputed separately; spinner placement is `waiting_placement`
            // (WAITING_BOX at the pointer corner). Mouse hovers only (`placement` None for keyboard
            // hovers). `MoveWindow` only when `followed.spinner && pl.spinner_shown` and
            // `spinner_side` is unchanged; a changed side redraws the spinner
            // (`show_loading_spinner`).
            if let Some(ref mut pl) = pending_load {
                if let Some(cursor) = cursor_position() {
                    let side_before = pl.spinner_side;
                    let dpi = dpi_at(cursor.x, cursor.y);
                    let followed = pl.follow_pointer(cursor, dpi);
                    if followed.spinner && pl.spinner_shown {
                        if pl.spinner_side == side_before {
                            let _ = MoveWindow(
                                hwnd,
                                pl.spinner_pos.0,
                                pl.spinner_pos.1,
                                pl.spinner_side as i32,
                                pl.spinner_side as i32,
                                false,
                            );
                        } else {
                            // Spinner box changed size (`spinner_side` px): redraw its frame at the
                            // new size (`show_loading_spinner`).
                            show_loading_spinner(hwnd, pl);
                        }
                    }

                    // Engine-drawn wait moves the engine's wanted box
                    // (`webview_preview::wanted_here`): updates `WANTED.area` in place when the
                    // wanted path matches, no Command/re-request, so a moving pointer does not
                    // re-ask the page; `Host::show` places the page at the newest want on arrival
                    // (even before the spinner was due). Guard: only when `followed.preview`, the
                    // file is an engine kind (`engine_kind_of`), and no page is showing
                    // (`webview_preview::is_showing`) - a page already up is the preview itself and
                    // follows nothing.
                    if followed.preview
                        && engine_kind_of(&pl.path).is_some()
                        && !webview_preview::is_showing()
                    {
                        webview_preview::wanted_here(
                            &pl.path,
                            webview_preview::Area {
                                x: pl.pos_x,
                                y: pl.pos_y,
                                width: pl.width as i32,
                                height: pl.height as i32,
                            },
                        );
                    }
                }
            }

            // Spinner goes up once `spinner_due` holds: not already shown, `!upgrade`, and
            // `started.elapsed() >= spinner_delay` (`spinner_delay_ms` read at load start by
            // `load_spinner_delay`; same delay for every wait). An `upgrade` keeps the on-screen
            // frame and never shows a spinner.
            if let Some(ref mut pl) = pending_load {
                if pl.spinner_due() {
                    pl.spinner_shown = true;
                    show_loading_spinner(hwnd, pl);
                }
            }

            // Failure mark comes down after its own clock: `failure_mark_due` = `CURRENT_MEDIA` is
            // `MediaType::Unplayable` and its frame's `loading_start` is `FAILURE_MARK_MS` (3000
            // ms) old (not a loop timer; a pin's cross carries no `loading_start`). Due -> hide
            // window, `CURRENT_MEDIA = None`.
            if failure_mark_due() {
                let _ = ShowWindow(hwnd, SW_HIDE);
                if let Ok(mut current) = CURRENT_MEDIA.lock() {
                    *current = None;
                }
            }

            // Volume wheel notch: drain `PIN_VOLUME_DELTA` (signed raw wheel delta, 120 = notch;
            // sub-notch values kept). Units are wheel units (`volume_wheel_units`): 24 = 1 percent
            // (`WHEEL_LEVEL_UNITS_PER_PERCENT`), one notch = `VOLUME_WHEEL_STEP` (5) percent.
            // `wheel_base_units` picks the carry only while its rounded level still matches the pin
            // level (or a glide is pending); `volume_after_wheel_delta` adds and clamps 0..=100
            // percent; `set_pin_volume_target` starts the glide (applied stays where it was);
            // `open_pin_volume` opens the popup; `ramp_pin_volume` below moves `volume.level`
            // (drawn and told) toward it.
            let volume_delta = crate::app::seam::take_pin_volume_delta();
            if volume_delta != 0 {
                if let Some(level) = pin_volume_level() {
                    let base =
                        wheel_base_units(volume_wheel_units, level, pin_volume_target_pending());
                    let units = volume_after_wheel_delta(base, volume_delta);
                    note_playback_trace!(
                        "volume wheel base {} delta {} units {} level {}",
                        base,
                        volume_delta,
                        units,
                        level
                    );
                    volume_wheel_units = Some(units);
                    set_pin_volume_target(units);
                    open_pin_volume(pinned_window());
                }
            } else if let Some(level) = pin_volume_level() {
                // No notch this tick: a knob/tray move of `volume.level` re-bases
                // `volume_wheel_units` on it so the next notch is not applied to a stale carry.
                // Skipped while a glide target is pending (`pin_volume_target_pending`): the carry
                // is the wheel's destination, not the level it has reached so far
                // (`set_pin_volume_target`, `wheel_base_units`).
                if !pin_volume_target_pending()
                    && volume_wheel_units
                        .is_some_and(|units| volume_from_wheel_units(units) != level)
                {
                    volume_wheel_units = Some(i64::from(level) * WHEEL_LEVEL_UNITS_PER_PERCENT);
                }
            }

            // ORDER: ramp the applied level toward the wheel target (`ramp_pin_volume`) before
            // telling the engine (`flush_pin_volume_level`), so a notch is heard as a short glide,
            // not a step.
            ramp_pin_volume();

            // One engine command per tick at the latest applied level (`flush_pin_volume_level`);
            // after `PIN_VOLUME_SETTLE_TICKS` quiet ticks `settle_pin_volume_after_quiet` runs
            // `settle_pin_volume`: records the level, then tells the running player (ffplay through
            // its mixer ask, mpv/media engine re-asserted); a held film keeps it owed to its next
            // player.
            flush_pin_volume_level();
            settle_pin_volume_after_quiet();

            // FPS wheel notch: drain `PIN_FPS_DELTA` (raw wheel delta, 120 = notch = one frame;
            // `WHEEL_FPS_UNITS_PER_FRAME`). `fps_wheel_base_units` keeps the carry only while its
            // rounded pace still matches; `fps_after_wheel_delta` adds and clamps
            // 1..=`current_animated_fps_max`; `set_pin_fps_target` sets the target; `open_pin_fps`
            // opens the popup; `ramp_pin_fps` below steps the applied pace (what `PinFps::pace`
            // draws) toward it.
            let fps_delta = crate::app::seam::take_pin_fps_delta();
            if fps_delta != 0 {
                if let Some(pace) = pin_fps_pace() {
                    let base = fps_wheel_base_units(fps_wheel_units, pace);
                    let units = fps_after_wheel_delta(base, fps_delta, current_animated_fps_max());
                    note_playback_trace!(
                        "fps wheel base {} delta {} units {} pace {}",
                        base,
                        fps_delta,
                        units,
                        pace
                    );
                    fps_wheel_units = Some(units);
                    set_pin_fps_target(units);
                    open_pin_fps(pinned_window());
                }
            } else if let Some(pace) = pin_fps_pace() {
                // No wheel delta this tick: the pace moved outside the wheel (drag/press) -> re-base
                // `fps_wheel_units` on it, mirroring `fps_wheel_base_units`; skipped while
                // `pin_fps_is_moving` (unread notch or glide target pending), where the carry is
                // the wheel's destination.
                if !pin_fps_is_moving()
                    && fps_wheel_units.is_some_and(|units| fps_from_wheel_units(units) != pace)
                {
                    fps_wheel_units = Some(i64::from(pace) * WHEEL_FPS_UNITS_PER_FRAME);
                }
            }

            // ORDER: ramp the applied pace toward the wheel target (`ramp_pin_fps`) before the
            // picture is drawn; an animation gets the pace via `media.animation.wanted`.
            ramp_pin_fps();

            // Text preview wheel scroll: drain `TEXT_SCROLL_DELTA` (raw WM_MOUSEWHEEL delta, 120 =
            // one notch, positive = wheel up = toward the document start). Hook swallowed the wheel
            // so Explorer does not scroll. Whole notches (`carry / WHEEL_DELTA`) become
            // `-notches * TEXT_SCROLL_LINES_PER_NOTCH` lines (negative = up,
            // `text_scroll_target`); the sub-notch remainder stays in `text_scroll_carry` for the
            // next tick. The zoom road keeps the fraction instead of truncating (`notch_step`).
            let scroll_delta = crate::app::seam::take_text_scroll_delta();
            if scroll_delta != 0 {
                text_scroll_carry += scroll_delta;
                let notches = (text_scroll_carry / WHEEL_DELTA) as i64;
                if notches != 0 {
                    text_scroll_carry -= notches as i32 * WHEEL_DELTA;
                    let lines = -notches * TEXT_SCROLL_LINES_PER_NOTCH;
                    if let Some(first_line) = text_scroll_target(lines) {
                        scroll_text_preview(hwnd, first_line);
                    }
                }
            }

            // Selection drag carried past the box edge keeps selecting: `step_text_drag_selection`
            // scrolls the page a step in the drag's direction and grows the selection to the edge
            // line.
            step_text_drag_selection(hwnd);

            // Ctrl+wheel over a pinned page: drain `PIN_TEXT_SIZE_DELTA` (raw wheel delta, 120 =
            // notch), step the pin's text size one `FONT_SIZE_CHOICES` step in the wheel's
            // direction (signum only, so one step per tick; `step_pinned_text_size`);
            // `redraw_pinned_page` re-lays the page out in its existing box.
            let size_delta = crate::app::seam::take_text_size_delta();
            if size_delta != 0 {
                step_pinned_text_size(hwnd, size_delta.signum());
            }

            // Pinned picture wheel zoom: drain `PIN_ZOOM_DELTA` (raw wheel delta, 120 = one notch,
            // positive = zoom in) and pass `delta / WHEEL_DELTA` as a notch fraction to
            // `aim_pin_zoom`. It records the target size (`PinZoom::toward`) and anchor without
            // drawing; `step_pin_zoom` below takes the travel one frame per tick so a notch does
            // not jump. The fraction is not truncated: a high-resolution wheel reports sub-notch
            // values; `notch_step` turns them into a fractional exponent.
            let zoom_delta = crate::app::seam::take_pin_zoom_delta();
            if zoom_delta != 0 {
                aim_pin_zoom(zoom_delta as f32 / WHEEL_DELTA as f32);
            }

            // Travel clock: read and reset every tick (not only while travelling) so the first
            // frame after a notch is measured from the previous tick, not from the last zoom
            // (`step_pin_zoom`).
            let zoom_elapsed = last_zoom_frame.elapsed().as_secs_f32();
            last_zoom_frame = Instant::now();
            step_pin_zoom(zoom_elapsed);

            // Re-decode a zoomed picture's file once the wheel stops asking: an oversize box
            // (`pin_zoom_oversize_box`: drawn wider/taller than the window) is a scaled-up frame,
            // so ask `relayout_pinned_media` with `PinRelayoutRoad::Zoom` at that size once per
            // distinct box (`zoom_sharpened`). Never while a travel is in flight
            // (`pin_zoom_in_flight` resets the latch; a decode mid-travel lands into a box the hand
            // has left).
            if pin_zoom_in_flight() {
                zoom_sharpened = None;
            } else if let Some(drawn) = pin_zoom_oversize_box() {
                if zoom_sharpened != Some(drawn) {
                    if let Some((path, dpi)) = pinned_media_owner() {
                        zoom_sharpened = Some(drawn);
                        pin_relayout =
                            relayout_pinned_media(&path, drawn, dpi, None, PinRelayoutRoad::Zoom);
                    }
                }
            } else {
                // No decode owed: no pin, a kind the wheel does not zoom, or the picture fits its
                // window - clear `zoom_sharpened` so a later oversize box is asked for afresh.
                zoom_sharpened = None;
            }

            // Away memory flush (`Performance -> Memory -> Respect Away Timer`,
            // `respect_away_timer` default true): give back RAM caches a folder sweep left once the
            // run is away (`app::afk::the_run_is_away`: clock = last hover/preview/pin activity,
            // timer `afk_timer_seconds`). Cost per tick: two `CONFIG` reads (`the_flush_is_owed`
            // row check and the afk timer) plus one activity atomic; flush at most once per away
            // period (`FLUSHED_THIS_AWAY`).
            let nothing_is_on_screen = !session.is_showing()
                && pending_load.is_none()
                && !pinned()
                && !custom_preview::has_live_preview()
                && webview_preview::showing_path().is_none()
                // And a film this process's player draws in its own window (`current_video_path`):
                // a hover that just went leaves the player running a moment and its picture is on
                // screen.
                && current_video_path.is_none();

            // The gate takes the fuller answer: `nothing_is_on_screen_here` adds pin take-up in
            // flight, a deferred preview hide, custom live preview, a showing WebView page, hosted
            // player HWND/PID, visible preview window; `flush_the_memory_caches`' idle-surface and
            // unbudgeted-cache halves re-check that same answer. Passing only the loop's
            // `nothing_is_on_screen` would spend the away latch (`FLUSHED_THIS_AWAY`) on a tick
            // where those were not given back.
            let nothing_of_ours_is_on_screen = nothing_is_on_screen && nothing_is_on_screen_here();

            if !nothing_of_ours_is_on_screen {
                screen_empty_since = None;
                idle_surfaces_given_back = false;
            } else if !idle_surfaces_given_back {
                let since = *screen_empty_since.get_or_insert_with(Instant::now);
                if since.elapsed() >= IDLE_SURFACES_AFTER && release_idle_surfaces() {
                    // And the hidden custom preview host; the next hover makes it again
                    // (`custom_preview::release_the_idle_host`).
                    custom_preview::release_the_idle_host();
                    idle_surfaces_given_back = true;
                    note_pin_trace!("idle surfaces: given back after the screen was clear");
                }
            }

            if crate::app::away_flush::the_flush_is_owed(nothing_of_ours_is_on_screen) {
                crate::app::away_flush::flush_the_caches();
                note_pin_trace!("away flush: the memory caches were given back");
            } else if !crate::app::afk::the_run_is_away() {
                // User is back (`!app::afk::the_run_is_away`): `the_user_is_back` re-arms
                // `away_flush`'s per-period latch (`FLUSHED_THIS_AWAY`), so the next away period
                // flushes.
                crate::app::away_flush::the_user_is_back();
            }

            // Custom messages: arms below act on pin/tray/engine answers here;
            // Show/ShowKeyboard/Hide (plus Pin/PinCold/PinBox) hit `other`, which stores them in
            // `latest_preview_msg` (newest wins), so stale Show/Hide traffic is dropped before
            // layout.
            let mut refresh_requested = false;
            // Newest pin pick this tick (`PinUpdate`, dropped file, or box-answer retry); consumed
            // by `take_pin_pick` below.
            let mut pin_pick: Option<PathBuf> = None;
            // Whether this tick's pick was dragged onto the window (`pin_drop`) rather than picked
            // behind it: a drop is a file the user handed the window itself, so the Update
            // Preview gate in the pick arm below (`take_pin_pick`) does not hold it.
            let mut pin_pick_dropped = false;
            // File dropped on a pin (`pin_drop::take_dropped_on`, left by the window procedure;
            // same pick road as `PinUpdate`): taken before the collapse gate below so nothing of a
            // dropped file stands across a tick.
            // INVARIANT: a drop clears `pin_walk` - the walk is anchored on the on-screen file and
            // its folder; kept, the next press would step the folder the dropped file came from.
            // Dropped, the next press re-anchors on the dropped file (`pin_walk::ask_pin_walk`,
            // `pin_navigation::list_for`). A drop on a put-away (bubble) pin restores it first
            // (`restore_pin`, `PinRestore::Update`): bubble has no media band; the restore is the
            // update road (front/keyboard left where the user is), then the drop installs by the
            // ordinary pick road; the bubble's file stays painted until the dropped one is read
            // (`pin_bubble_pick`).
            let dropped = pin_drop::take_dropped_on();
            if let Some(drop) = dropped {
                pin_walk = None;
                if drop.put_away {
                    restore_pin(&Win32PinWindow, PinRestore::Update);
                }
                pin_pick_dropped = true;
                pin_pick = Some(drop.path);
            }
            // Probe answer for a hover, one-tick stash like `page_ready`: `VideoProbed` gives the
            // pin's waits first crack, else stores `(path, generation)` here when no newer message.
            let mut video_probed: Option<(PathBuf, u64)> = None;
            // Measured box for a hover, held with its `Option<(u32, u32)>`: `MeasureProbed` gives
            // the pin first crack, else stores here when no newer message
            // (`measured_off_the_tick`).
            let mut measure_probed: Option<(PathBuf, Option<(u32, u32)>)> = None;
            // Carried messages next, FIFO: the oldest carried preview message (`pin_drag::Carry`,
            // taken off the channel during a pinned drag) is this tick's first message, so a pin
            // asked to close mid-drag closes on this tick instead of waiting for the channel
            // (`carried_preview_messages.remove(0)`).
            let mut next_preview_msg = carried_preview_msg.take();
            if next_preview_msg.is_none() {
                next_preview_msg = if carried_preview_messages.is_empty() {
                    None
                } else {
                    Some(carried_preview_messages.remove(0))
                };
            }
            while let Some(preview_msg) = next_preview_msg.or_else(|| next_preview_message(&rx)) {
                next_preview_msg = None;

                match preview_msg {
                    PreviewMessage::Refresh => {
                        if custom_preview::is_showing()
                            && custom_preview::active_path().is_none_or(|path| {
                                !crate::formats::routing::is_custom_preview(
                                    &path,
                                    &crate::config::snapshot(),
                                )
                            })
                        {
                            custom_preview::hide();
                            publish_current_preview_hover();
                        }
                        if latest_preview_msg.is_none() {
                            // Painted previews (`MediaType::is_painted`: Text, Archive, Peazip,
                            // Audio) bake colors and glyphs into their frame, so `Refresh` rebuilds
                            // them from the show record (`latest_preview_msg = Some(show)`); other
                            // previews with a plain media kind fall to `refresh_requested = true`,
                            // a recomposite (`render_layered_preview`); the engine-page case is
                            // below.
                            match (
                                pinned(),
                                current_media_is_painted(),
                                session.current_show().clone(),
                            ) {
                                // Pinned: never rebuilt from the hover record - the standing pin is
                                // this app's own window and a replayed `Show` would put a hover
                                // over it (`hover_is_shown` drops hover `Show` while pinned, in the
                                // gate before the hover match below). `refresh_pin_info` reads
                                // facts a moved mode/panel now asks for; `redraw_pinned_page`
                                // re-lays a pinned text page (theme/Markdown are painted into its
                                // frame) at the reader's size; `refresh_requested = true`
                                // recomposites band+chrome (`render_layered_preview`).
                                (true, ..) => {
                                    // Mode/panel moved under a standing pin: read the facts it now
                                    // asks for off the paint (`refresh_pin_info`), redraw the page,
                                    // let the tick repaint.
                                    refresh_pin_info();
                                    redraw_pinned_page(hwnd, None);
                                    refresh_requested = true
                                }
                                (_, true, Some(show)) => latest_preview_msg = Some(show),
                                // Engine-drawn page (WebView2) has no media of this app's
                                // (`current_media_kind` None): a switch that stops the file being
                                // engine-drawn (`engine_kind_of` None) leaves nothing to
                                // recomposite (the page itself comes down via `HideHtmlPage`), so
                                // replay the hover from itself.
                                (_, false, Some(show))
                                    if current_media_kind().is_none()
                                        && show_path(&show)
                                            .and_then(|path| engine_kind_of(path))
                                            .is_none() =>
                                {
                                    latest_preview_msg = Some(show)
                                }
                                _ => refresh_requested = true,
                            }
                        }
                    }
                    PreviewMessage::RefreshTypes => {
                        // Kind switched off: a hover is replayed from its show record so layout
                        // finds no size for a disabled kind and drops it; every other preview is
                        // left as it is (a running video is not restarted by an unrelated toggle).
                        // Pin: no hover to rebuild from -> if `current_media_kind` or
                        // `engine_kind_of(shown_path)` is disabled, end the pin by its close-button
                        // road (`end_pin_state(Reason::SwitchedOff)`).
                        if pinned() {
                            let switched_off = current_media_kind()
                                .is_some_and(|kind| !kind.enabled())
                                || session
                                    .shown_path()
                                    .and_then(engine_kind_of)
                                    .is_some_and(|kind| !kind.enabled());

                            if switched_off {
                                pin_request = Some(end_pin_state(Reason::SwitchedOff));
                            }
                        } else if latest_preview_msg.is_none() {
                            match (current_media_kind(), session.current_show().clone()) {
                                (Some(kind), Some(show)) if !kind.enabled() => {
                                    latest_preview_msg = Some(show)
                                }
                                // Engine-drawn preview (WebView2 page) has no media of this app's
                                // (`current_media_kind` None), so its kind is read from the hover's
                                // file via `engine_kind_of`.
                                (None, Some(show))
                                    if show_path(&show)
                                        .and_then(|path| engine_kind_of(path))
                                        .is_some_and(|kind| !kind.enabled()) =>
                                {
                                    latest_preview_msg = Some(show)
                                }
                                _ => {}
                            }
                        }
                    }
                    // Document kind off or Office engine path changed:
                    // `office_render::stop_engines` runs here, not in the tray - the engine
                    // processes are this process's children and go whether the worker is looking or
                    // not (a worker in an uncuttable call would hold one for good). It refuses
                    // in-flight/queued whole conversions, ends owned Office processes and wakes the
                    // worker.
                    PreviewMessage::StopEngines => office_render::stop_engines(),
                    // Engine-drawn HTML page comes down here (`hide_html_page`) where page/want and
                    // pin state live; the tray has neither. `hide_html_page` no-ops while pinned (a
                    // pin's engine page ends via `RefreshTypes`), else hides the HTML want/showing
                    // (`webview_preview::hide_html_preview`).
                    PreviewMessage::HideHtmlPage => hide_html_page(),
                    // Tray wrote `config.ini`: reload this process's copy now
                    // (`reload_config_for_event_loop`) instead of waiting for the watcher's next
                    // look, or a hover arriving in between is laid out by the old value (`Scaling`
                    // share is one such). `seen_config_gen` records the generation drained;
                    // `key_input::refresh` re-binds chord tables from CONFIG;
                    // `apply_config_reload_diff` applies live diffs - volumes, pinned text font
                    // scale redraw, `Always On Top`, hover scale, metadata, presentation replay,
                    // pin Info Panel `Refresh`, language `Refresh` (`ConfigReloadDiff`).
                    PreviewMessage::ConfigChanged => {
                        seen_config_gen = crate::app::seam::config_generation();
                        let diff = reload_config_for_event_loop();
                        crate::shell::key_input::refresh();
                        apply_config_reload_diff(diff, hwnd, &mut latest_preview_msg, &mut session);
                    }
                    // Cache budget lowered: trim here, not in the tray - caches and the page a
                    // hover waits on belong to this process (`trim_caches` trims budgeted caches,
                    // releases idle surfaces if the screen is empty, trims the working set).
                    PreviewMessage::TrimCaches => trim_caches(),
                    // Player outlived its hover: this process's child, named by `VIDEO_PID`
                    // (`kill_stray_video_process` verifies image name before ending mpv/ffplay).
                    // GOTCHA: the hook's sweep runs when its own session knows of no mouse/keyboard
                    // hover and no pin is up (`src/shell/explorer_hook/main_loop.rs`); in solo pin
                    // mode a synthetic hover a press raised is invisible to it, so a film handed to
                    // FFmpeg's player for promotion would be killed before drawing.
                    // `a_stray_player_may_be_killed` also refuses while `session.is_showing()`, a
                    // load, a player start (`video_start`), a pin or a pin take-up is in flight.
                    PreviewMessage::KillStrayPlayer => {
                        if a_stray_player_may_be_killed(
                            session.is_showing(),
                            pending_load.is_some(),
                            video_start.is_some(),
                            pinned(),
                            pin_window::pin_take_up_in_flight(),
                        ) {
                            kill_stray_video_process();
                        }
                    }
                    // Mode/toggle-key pin gate turned and config reloaded: whether a pin must come
                    // down is this thread's to answer; a pin left standing by a switch turned off
                    // is a window nothing would take down - it ends by its own close-button road
                    // (`end_pin_state(Reason::SwitchedOff)`). A standing pin with `Always On Top`
                    // on or `Move to Top` off clears `PIN_FRONT_OWED`.
                    PreviewMessage::PinChanged => {
                        if pinned() {
                            if pin_always_on_top() || !pin_update_move_to_top() {
                                PIN_FRONT_OWED.store(false, Ordering::SeqCst);
                            }
                            // GOTCHA: a detached pin spends this ask without ending (as it does
                            // `PIN_END_REQUESTED`): detached pins end only by their own window's
                            // roads. A pin the gates close on in other modes ends here; the hover
                            // gate alone never closes on a pin - it is not part of
                            // `pin_gate_allows`, so a pin promoted under a hover stands when the
                            // toggle turns hovers off.
                            if !pin_invocation_allowed() && !crate::app::detach::is_detached() {
                                pin_request = Some(end_pin_state(Reason::SwitchedOff));
                            } else {
                                apply_pin_topmost_change(hwnd);
                            }
                        }
                    }
                    // Tray `Volume -> Video/Audio` row moved (`TrayVolume { audio }`):
                    // `tray_volume_moved` settles the running pin of that kind at once (detached
                    // window ignored; knob being dragged left to the hand; with no pin of that
                    // kind, matching hover ffplay mixer told; other kind untouched).
                    PreviewMessage::TrayVolume { audio } => tray_volume_moved(audio),
                    // Tray `Text -> Font Size` picked: `redraw_pinned_page(hwnd, Some(percent))`
                    // re-renders a pinned text page at `percent` (no-op without one);
                    // `set_text_font_scale` also sends `Refresh`, which rebuilds a hover at the new
                    // configured size.
                    PreviewMessage::TrayTextSize { percent } => {
                        redraw_pinned_page(hwnd, Some(percent))
                    }
                    // Engine choice moved: `forget_video_geometry` clears the probed geometry cache
                    // and `VIDEO_STREAM_FACTS`, so the next hover probes again.
                    PreviewMessage::ForgetVideoGeometry => forget_video_geometry(),
                    // Subtitles switched off (`path = None`) or kept for one film:
                    // `keep_extraction_for` -> `Slot::keep` marks the running extraction `dropped`
                    // when its path differs; the extraction thread kills its child within
                    // `EXTRACTION_POLL_MS`.
                    PreviewMessage::KeepExtraction { path } => keep_extraction_for(path.as_deref()),
                    // Explorer hook picked `path` for a standing pin (Pin Mode -> Update Preview):
                    // kept as this tick's `pin_pick` (newest wins), not handled here. A key walked
                    // down a listing sends a pick per tick; only the newest is answered below
                    // (`take_pin_pick`).
                    PreviewMessage::PinUpdate(path) => {
                        // Newer pick supersedes the box wait: `clear_pin_awaiting_box` makes the
                        // earlier file's box answer no answer to this pick, so the last file picked
                        // is the one shown (`pin_awaiting_box`).
                        session.clear_pin_awaiting_box();
                        pin_pick = Some(path);

                        // Update brings the pin forward (`Move to Top`; `arm_pin_to_the_front` sets
                        // `PIN_FRONT_OWED` when a non-topmost, non-collapsed pin may hold the
                        // front): raise here, not at install, so the pin answers the pick at once
                        // with the wait drawn in it. Keep the band when a press's front debt exists
                        // (`pin_front_owed`): the click that made the pick activates the listing
                        // after this loop reads it. Extend that grace for a late file
                        // (`extend_pin_front_owed`). No press behind it (keys, hover):
                        // `keep_the_band` false, so the raise is the band taken and given straight
                        // back (`raise_pinned_preview`).
                        arm_pin_to_the_front();
                        // Raise the pin's own window, not the loop's hover handle: for a picture
                        // pin the hover window is hidden while the pin stands, so raising it raises
                        // nothing visible (`pinned_window`).
                        raise_pinned_preview(pinned_window(), pin_front_owed.is_some());
                        extend_pin_front_owed(&mut pin_front_owed);
                    }
                    PreviewMessage::PinPress { window } => {
                        // Press in the listing behind a pin, read off the hook before the click
                        // activates the listing and before the shell names the picked file
                        // (`PinPress { window }` is the listing frame, not the foreground): the pin
                        // owes the front from here (`arm_pin_to_the_front` -> `PIN_FRONT_OWED`) and
                        // holds the band the activation cannot undo (`raise_pinned_preview` with
                        // `keep_the_band` true, `keep_pin_at_the_front`).
                        // GOTCHA: band held across the activation, not given back before it: a
                        // raise undone by the click's activation leaves the listing flashing over
                        // the pin for a tick. The press's `window` is the listing frame because the
                        // foreground is still the window the user came from (`PinFrontOwed`,
                        // `pin_press_was_not_a_pick`). `Out of Focus -> Close` is not answered
                        // here: the low-level hook's press count (`presses_elsewhere`) closes the
                        // pin earlier in the tick when that setting reaches it
                        // (`a_press_elsewhere_closes_the_pin`); this arm serves runs the setting
                        // does not close.
                        arm_pin_to_the_front();
                        raise_pinned_preview(pinned_window(), true);
                        // Both clocks start at the press's read: `until` = pick grace
                        // (`PIN_RAISE_GRACE`), `band_until` = band hold. `extend_pin_front_owed`
                        // only extends `until` for a late file, and a pick never shortens `until`
                        // (a live arrival hold keeps its longer one, `the_picks_press_debt_at`,
                        // `PinFrontOwed`); each later tick while the pin key is held during an
                        // arrival hold pushes `band_until` forward (`the_pin_key_is_down`,
                        // `a_pin_is_still_arriving`).
                        let pressed = Instant::now();
                        pin_front_owed = Some(the_picks_press_debt_at(
                            pressed,
                            HWND(window as *mut _),
                            pin_front_owed,
                        ));
                    }
                    PreviewMessage::PinNoPick { window } => {
                        // Press named no file (folder tree, row gap, toolbar): the user's click put
                        // the listing in front and the pin belongs behind it.
                        // `a_no_pick_press_ends_the_front_owed` ends the pick grace and a take-up's
                        // arrival hold alike; `lower_pinned_preview(pinned_window(), place)` gives
                        // the band back and lowers the pin behind the window the press was made in
                        // - not the foreground, which can still be the window the user came from
                        // (`pin_press_was_not_a_pick`). The lowered window is the pin's own, not
                        // the loop's hover handle (`pinned_window`). `Out of Focus -> Close` is not
                        // answered here either (see `PinPress`).
                        a_no_pick_press_ends_the_front_owed(&mut pin_front_owed);
                        // GOTCHA: the desktop is no place to lower a pin behind (bottom of z-order
                        // -> behind the wallpaper): `foreground_is_the_desktop` (Progman/WorkerW)
                        // or an invalid window hands `lower_pinned_preview` `HWND(null)` -> front
                        // debt cleared, place kept (`lower_pinned_preview`).
                        let window = HWND(window as *mut _);
                        let place = if window.is_invalid() || foreground_is_the_desktop(window) {
                            HWND(ptr::null_mut())
                        } else {
                            window
                        };
                        lower_pinned_preview(pinned_window(), place);
                    }
                    PreviewMessage::OfficeRenderReady {
                        path,
                        generation,
                        ok,
                    } => {
                        // Engine page answer. ORDER: pin first (`take_pin_engine_answer`: clears
                        // the awaiting box, retries the pick on `ok`; the swap lays the file out
                        // for the pin's own box, where a hover replay would be a second preview
                        // beside the pin); else cold pin wait (`answer_a_cold_wait`, arrival debt
                        // on window raise); else `note_a_page_ready` holds it for the hover only
                        // when the cold wait did not answer, no newer message is in hand and no
                        // page is already held. A page in the same tick as a new hover is not its
                        // answer.
                        if !take_pin_engine_answer(
                            &path,
                            ok,
                            session.pin_awaiting_box_mut(),
                            &mut pin_pick,
                        ) {
                            let cold_answer = answer_a_cold_wait(
                                hwnd,
                                &path,
                                ok,
                                current_generation,
                                session.pin_cold_wait_mut(),
                                &mut pin_load,
                                &mut pin_request,
                                &mut pin_front_owed,
                            );
                            note_a_page_ready(
                                &mut page_ready,
                                cold_answer,
                                &latest_preview_msg,
                                path,
                                generation,
                                ok,
                            );
                        }
                    }
                    PreviewMessage::VideoProbed { path, generation } => {
                        // Probe answer. ORDER: pin awaiting box first (`take_pin_awaiting_box_if`
                        // clears it and retries the pick only while pinned; a gone pin is shown
                        // nothing); else cold pin wait; else held for the hover below when no newer
                        // message - hover bookkeeping is not the pin's (`pin_awaiting_box`).
                        if session.take_pin_awaiting_box_if(&path) {
                            if pinned() {
                                pin_pick = Some(path.clone());
                            }
                        } else if session.pin_cold_wait() == Some(path.as_path()) {
                            // Cold pin's file got its box: `answer_a_cold_wait` (wraps
                            // `take_a_cold_pins_answer`) takes the pin up at it and adds arrival
                            // debt if a window was raised; the wait is over.
                            answer_a_cold_wait(
                                hwnd,
                                &path,
                                true,
                                current_generation,
                                session.pin_cold_wait_mut(),
                                &mut pin_load,
                                &mut pin_request,
                                &mut pin_front_owed,
                            );
                        } else if latest_preview_msg.is_none() && video_probed.is_none() {
                            // Held apart for the hover (one-tick stash) like a render answer: an
                            // answer about the waiting hover, not another hover; an answer the pin
                            // above took is spent on its pick.
                            video_probed = Some((path, generation));
                        }
                    }
                    PreviewMessage::VideoSubtitlesReady(path) => {
                        // Subtitle copy landed: `reload_pinned_subtitles` - an mpv pin receives it
                        // over IPC (`mpv_ipc::add_subtitles`); a non-mpv (ffplay) pin preloads it
                        // for its next relaunch; a hover is never relaunched (the next hover reads
                        // the copy). Not hover bookkeeping.
                        reload_pinned_subtitles(&path);
                    }
                    PreviewMessage::PinAnswered(answer) => {
                        // Pin planner's answers (`PinPlanned::Walk` / `OpenWith`): both dropped
                        // when no pin is up (only `pin_walk_wait` is cleared) - the wait belonged
                        // to a window that is gone.
                        if pinned() {
                            match answer {
                                // Walk is a pick road: a file the pin cannot show is stepped over
                                // (`PinStep`). `pin_walk_wait = None` unconditionally -> the arc
                                // comes down this tick whether the walk is accepted or dropped.
                                // Accepted only if the pin still stands on `walk.from()`: a walk
                                // landing after the pin moved on (listing pick, newer walk) is
                                // dropped rather than stepping from a file the pin has left.
                                PinPlanned::Walk(walk) => {
                                    pin_walk_wait = None;
                                    if pinned_path().as_deref() == Some(walk.from()) {
                                        // Playlist order goes onto the pin's own walk now, not with
                                        // the install a load away: a press during the load
                                        // re-anchors to the on-screen file in this order and steps
                                        // the same playlist (`pin_walk_synced_its_playlist`).
                                        pin_walk_synced_its_playlist(&walk);
                                        // A walk landing back on `walk.from()` asked for the order,
                                        // not a step (`ask_the_walk_again`, the band turning over):
                                        // the order is synced above either way; as a pick it would
                                        // reload the file already showing and drop that file's
                                        // in-flight load for nothing.
                                        if !pin_navigation::same_file(walk.from(), &walk.at) {
                                            pin_walk = Some(walk);
                                        }
                                    }
                                    // Pin left `walk.from()`: answer dropped, not carried onto the
                                    // file that replaced it.
                                }
                                // Hand-off button's default app name for the file the pin shows
                                // now; an answer for a file the pin has left is dropped (a wrong
                                // name is worse than none) -> `pin.tooltip.default_app`.
                                PinPlanned::OpenWith { path, name } => {
                                    if pinned_path().as_deref() == Some(path.as_path()) {
                                        if let Some(mut pinned) = pin_state() {
                                            if let Some(pin) = pinned.pin_mut() {
                                                pin.tooltip.default_app = name;
                                            }
                                        }
                                    }
                                }
                            }
                        } else {
                            pin_walk_wait = None;
                        }
                    }
                    // Sound card's playlist band turned over: re-ask the walk with no step
                    // (`ask_the_walk_again`) because `pin_navigation::nav_mode_for` changed with
                    // the band and nothing else re-reads it; the pin keeps its file.
                    PreviewMessage::PinWalkAgain => ask_the_walk_again(),
                    // Tray `Restore Pin Mode` row (this app's own press):
                    // `restore_the_pin_from_the_tray` brings the pin back over everything in
                    // whichever state it was left in and takes the keyboard.
                    PreviewMessage::PinRestore => {
                        restore_the_pin_from_the_tray(&Win32PinWindow);
                        // Paint here, not at the tick's repaint below: a restored pin comes back
                        // with the chrome its state names, and one that was up and behind owes the
                        // frame the band change left it with. `AUDIO_CARD_DIRTY` flags the
                        // sound-card repaint arm too.
                        AUDIO_CARD_DIRTY.store(true, Ordering::Release);
                        render_layered_preview(hwnd);
                    }
                    PreviewMessage::MeasureProbed { path, size } => {
                        // Pin awaiting box: `take_pin_awaiting_box_if` clears the wait; `size` is
                        // `Some` and pinned -> retry the pick; `None` -> the pin keeps its current
                        // file (no box to lay anything out with; `PinPlan::Awaiting`).
                        if session.take_pin_awaiting_box_if(&path) {
                            if size.is_some() && pinned() {
                                pin_pick = Some(path.clone());
                            }
                        } else if session.pin_cold_wait() == Some(path.as_path()) {
                            // Cold pin's file got its measure: `answer_a_cold_wait` (wraps
                            // `take_a_cold_pins_answer`) with `ok = size.is_some()`; no box at all
                            // is a file nothing here will lay out.
                            answer_a_cold_wait(
                                hwnd,
                                &path,
                                size.is_some(),
                                current_generation,
                                session.pin_cold_wait_mut(),
                                &mut pin_load,
                                &mut pin_request,
                                &mut pin_front_owed,
                            );
                        } else if latest_preview_msg.is_none() && measure_probed.is_none() {
                            // Measured box for the hover, held with the box itself:
                            // `measure_probed` below replays the hover at it, or fails the wait
                            // when the box is `None`; a box the pin took was spent on its pick
                            // (same terms as the probe's).
                            measure_probed = Some((path, size));
                        }
                    }
                    PreviewMessage::MagickReady {
                        path,
                        generation,
                        ok,
                    } => {
                        // Measured box is stale once the engine answers: drop it (`forget_box`) - a
                        // file measured before the answer was the wait for a picture, not the box
                        // the picture turned out to be.
                        forget_box(&path);

                        // Pin first (`take_pin_engine_answer`; `ok` false clears the wait without a
                        // pick); else cold wait (`answer_a_cold_wait`, arrival debt on raise); else
                        // `note_a_page_ready` holds the answer for the hover only when the cold
                        // wait did not answer, no newer message is in hand and no page is held. A
                        // refusal is the same wait answered with nothing; the hover that asked
                        // waits for a picture to place, not another hover.
                        if !take_pin_engine_answer(
                            &path,
                            ok,
                            session.pin_awaiting_box_mut(),
                            &mut pin_pick,
                        ) {
                            let cold_answer = answer_a_cold_wait(
                                hwnd,
                                &path,
                                ok,
                                current_generation,
                                session.pin_cold_wait_mut(),
                                &mut pin_load,
                                &mut pin_request,
                                &mut pin_front_owed,
                            );
                            note_a_page_ready(
                                &mut page_ready,
                                cold_answer,
                                &latest_preview_msg,
                                path,
                                generation,
                                ok,
                            );
                        }
                    }
                    PreviewMessage::PeazipReady {
                        path,
                        generation,
                        ok,
                    } => {
                        // Listing answer, same three-step fall-through as Office/Magick:
                        // `take_pin_engine_answer` -> `answer_a_cold_wait` -> `note_a_page_ready`
                        // (only when cold wait did not answer and no message/page held). What the
                        // hover waits for is a table of contents to draw a page from; `ok` false
                        // answers the wait with nothing.
                        if !take_pin_engine_answer(
                            &path,
                            ok,
                            session.pin_awaiting_box_mut(),
                            &mut pin_pick,
                        ) {
                            let cold_answer = answer_a_cold_wait(
                                hwnd,
                                &path,
                                ok,
                                current_generation,
                                session.pin_cold_wait_mut(),
                                &mut pin_load,
                                &mut pin_request,
                                &mut pin_front_owed,
                            );
                            note_a_page_ready(
                                &mut page_ready,
                                cold_answer,
                                &latest_preview_msg,
                                path,
                                generation,
                                ok,
                            );
                        }
                    }
                    other => {
                        latest_preview_msg = Some(other);
                        refresh_requested = false;
                    }
                }
            }

            // Per-tick pin chrome poll (`refresh_pin_chrome`): cursor read, not mouse messages (a
            // hidden strip is not a hit-test region, so none would come). Any changed answer ->
            // repaint + strip sync. Strip visibility is asked only when `pin.hides_chrome`; the
            // same call polls volume popup, card menu, tooltip, card/playlist hover and find.
            if pinned() {
                let changed = pin_state().and_then(|mut pinned| {
                    let pin = pinned.pin_mut()?;
                    let now = Instant::now();
                    Some(refresh_pin_chrome(pin, now, cursor_screen_point()))
                });

                if changed == Some(true) {
                    refresh_requested = true;
                    // Strips are the chrome: sync now rather than waiting for the repaint below;
                    // `sync_the_chrome_strips` places/shows them and syncs the Info Panel.
                    pin_chrome_strips::sync_the_chrome_strips();
                }

                // A chrome strip (or volume popup / card menu) stands over whatever is in the
                // band (hosted film, cover, FFmpeg player), which is top while none shows. Both
                // player raises are held off while any is up (`pin_chrome_up`, `player_order`),
                // so the pin raises itself: on the way up (hand looking for a close button) and
                // while a strip shows (mpv re-raises its own `--ontop` band over the pin; see
                // `player_stands_over_the_pin`). Once strips are gone, the next raise through
                // either caller restores order. Idempotent: asked of the standing order
                // (`player_is_under_the_pin`), not of a raise flag: the player under the pin is
                // the state both raisers put in, and this leaves it alone (`place_player_window`).
                if pin_chrome_up() {
                    // Always-On-Top pin: put back over the film each time the film re-raised
                    // itself on its band. Non-topmost pin: never raised here; the film is put
                    // under the pin instead, only when not already there
                    // (`put_player_under_the_pin`; `raise_pinned_window` re-checks
                    // `pin_holds_the_front`).
                    if pin_always_on_top() {
                        if player_stands_over_the_pin(hwnd) {
                            raise_pinned_window(hwnd);
                        }
                    } else if !player_is_under_the_pin(hwnd) {
                        put_player_under_the_pin();
                    }
                }

                // Card menu: own layered window (`render_pin_menu`), re-raised topmost and
                // repainted every tick (state-driven; not covered by the card's own repaint).
                render_pin_menu();
            }

            // External render engines (LibreOffice/CLI) and Calibre do not message completion:
            // page/refusal is a cache file polled by `engine_page_answer` (global 150 ms
            // `ENGINE_PAGE_POLL` throttle; None = nothing yet or no watched engine). Answer
            // feeds the same `page_ready` path as an Office message. Polling runs only while
            // `page_render_pending` names the file; MicrosoftOffice-tier docs answer by message
            // (`external_engine_for` yields None for them). `Some(true)` = page landed,
            // `Some(false)` = engine refused.
            if page_ready.is_none() {
                if let Some((path, generation)) = page_render_pending.as_ref() {
                    if let Some(drawn) = engine_page_answer(path) {
                        page_ready = Some((path.clone(), *generation, drawn));
                    }
                }
            }

            // Pin awaiting a box (`pin_awaiting_box`): same poll, separate slot from the hover's
            // `page_render_pending`. Answer goes to `take_pin_engine_answer` (swap pick), not to
            // a hover replay (see `PinPlan::Awaiting`).
            if let Some(path) = session.pin_awaiting_box().map(Path::to_path_buf) {
                // Either answer ends the wait: `Some(true)` -> pick the file; `Some(false)` ->
                // refusal, pin keeps its current file. `None` (message-answered engines such as
                // Office automation / ImageMagick, or poll throttled) leaves the wait standing.
                if let Some(drawn) = engine_page_answer(&path) {
                    take_pin_engine_answer(
                        &path,
                        drawn,
                        session.pin_awaiting_box_mut(),
                        &mut pin_pick,
                    );
                }
            }

            // Cold pin waiting on a cache-writing engine (`pin_cold_wait`): same poll; answer
            // goes to `answer_a_cold_wait` (wraps `take_a_cold_pins_answer`, plus arrival debt
            // via `note_the_pin_arrived` when it raises a window).
            if let Some(path) = session.pin_cold_wait().map(Path::to_path_buf) {
                if let Some(drawn) = engine_page_answer(&path) {
                    answer_a_cold_wait(
                        hwnd,
                        &path,
                        drawn,
                        current_generation,
                        session.pin_cold_wait_mut(),
                        &mut pin_load,
                        &mut pin_request,
                        &mut pin_front_owed,
                    );
                }
            }

            // Engine page answer for a hover: `(path, generation, ok)` from a message or poll.
            // Taken up only for the hover on screen or a wait `answer_belongs_to_the_wait`
            // matches; otherwise dropped and the held page released/pruned (`hover_ended`).
            if let Some((ready_path, ready_generation, ready_ok)) = page_ready {
                let shown = session.shown_path();
                let hovered =
                    ready_generation == current_generation && shown == Some(ready_path.as_path());

                // True when `page_render_pending` still names this exact path+generation;
                // only then may the stale-answer branch clear it.
                let answers_the_request =
                    page_render_pending
                        .as_ref()
                        .is_some_and(|(path, generation)| {
                            *path == ready_path && *generation == ready_generation
                        });

                // Answer for the file the shown hover is waiting on, naming an earlier
                // generation: that wait's own (engine folds same-file requests; see
                // `answer_belongs_to_the_wait`).
                let waiting_for_this_file = !hovered
                    && answer_belongs_to_the_wait(
                        &ready_path,
                        ready_ok,
                        shown,
                        pending_load.as_ref(),
                    );

                if (hovered || waiting_for_this_file) && ready_ok {
                    if latest_preview_msg.is_none() {
                        // Wait over: clear the pending request where the page is taken up.
                        page_render_pending = None;
                        // Replay the hover: measures the page, moves/resizes the window and
                        // loads it. CONTRACT: `page_upgrade` makes it KeepAndUpgrade
                        // (`on_show`): current frame stays up during decode, no spinner blink.
                        session.mark_page_upgrade(ready_path.clone());
                        // Replay a mouse hover at the current cursor
                        // (`replay_where_the_pointer_is`): the spinner followed the
                        // pointer while the render ran, so the page must not jump back.
                        latest_preview_msg =
                            replay_where_the_pointer_is(session.current_show().clone());
                    }
                    // Newer message in hand: page not shown this tick. Leave
                    // `page_render_pending` and `pending_load` standing so the next tick's
                    // poll can re-answer and the wait cap (`pending_load.started` vs
                    // `OFFICE_RENDER_WAIT_SECS`) can still end the spinner.
                } else if hovered {
                    // Refusal (`ok == false`) for the shown hover: hide/clear only if
                    // `CURRENT_MEDIA` is a loading spinner; a real frame is kept.
                    let showing_spinner = CURRENT_MEDIA
                        .lock()
                        .map(|media| {
                            media
                                .as_ref()
                                .map(|media| media.media_type.is_loading())
                                .unwrap_or(false)
                        })
                        .unwrap_or(false);
                    if showing_spinner {
                        let _ = ShowWindow(hwnd, SW_HIDE);
                        if let Ok(mut current) = CURRENT_MEDIA.lock() {
                            *current = None;
                        }
                    }
                    // End the hover wait unconditionally: a refusal can land before the
                    // spinner delay (raw with no picture, converter reads nothing), and a
                    // `pending_load` left armed would raise the spinner later for a preview
                    // that is not coming.
                    pending_load = None;
                    page_render_pending = None;
                } else {
                    // Hover gone: release the held page for this path and prune
                    // (`office_render::hover_ended` -> `document_cache::hover_ended`; drops
                    // now at budget 0). Clear `page_render_pending` only if it is this
                    // answer's; another hover's pending request stays.
                    if answers_the_request {
                        page_render_pending = None;
                    }
                    office_render::hover_ended(&ready_path);
                }
            }

            // Video probe answer (`video_probed`, one-tick stash): if `video_probe` matches
            // path+generation, clear it and replay the hover when it is still the current
            // generation and no newer message is in hand; `mark_video_replay` keeps the
            // pending load (`KeepAndUpgrade`, see `video_replay`). Non-matching answer is
            // dropped; probe cache serves the next hover regardless.
            if let Some((probed_path, probed_generation)) = video_probed {
                let waiting = video_probe.as_ref().is_some_and(|(path, generation)| {
                    *path == probed_path && *generation == probed_generation
                });

                if waiting {
                    video_probe = None;

                    if probed_generation == current_generation && latest_preview_msg.is_none() {
                        // Replay at current cursor: the spinner followed the pointer while
                        // the probe ran, so the video must too.
                        session.mark_video_replay(probed_path);
                        latest_preview_msg =
                            replay_where_the_pointer_is(session.current_show().clone());
                    }
                }
            }

            // Off-thread measure answer (`measure_probed`, one-tick stash): if the shown path
            // is this path and no newer message is in hand, `Some` box -> `mark_measure_replay`
            // + replay at cursor (`KeepAndUpgrade`); `None` -> fail the wait if `pending_load`
            // is this path (`take_the_wait_as_failed`). Answer for another shown path is
            // dropped; measured box is cached for the next hover (`measured_off_the_tick`).
            if let Some((measured_path, size)) = measure_probed {
                let waiting = session.shown_path() == Some(measured_path.as_path());

                if waiting && latest_preview_msg.is_none() {
                    if size.is_some() {
                        session.mark_measure_replay(measured_path);
                        latest_preview_msg =
                            replay_where_the_pointer_is(session.current_show().clone());
                    } else {
                        // Reader has no box for this file: end the wait as a failed hover
                        // (failure mark) instead of a spinner over nothing
                        // (`take_the_wait_as_failed`); cancel flag cleared.
                        let waiting_on_it = pending_load
                            .as_ref()
                            .is_some_and(|pl| pl.path == measured_path);

                        if waiting_on_it {
                            take_the_wait_as_failed(hwnd, &mut pending_load);
                            clear_pointer_hold();
                            pending_load_cancel = None;
                        }
                    }
                }
            }

            // Display change (`DISPLAY_RESET`, set by `WM_DISPLAYCHANGE`/`WM_DPICHANGED`):
            // window proc discarded the old frame; redraw at the new display scale by replaying
            // the hover at the cursor, or for a pin re-boxing it (`replace_pinned_window`).
            // ORDER: only when no newer message and no `pin_request`; not while dragging a pin
            // (`pin_is_dragging`); the flag is swapped only then, else left for the next tick
            // (`apply_pin_drag`).
            if latest_preview_msg.is_none()
                && pin_request.is_none()
                && !(pinned() && pin_is_dragging())
                && DISPLAY_RESET.swap(false, Ordering::AcqRel)
            {
                if pinned() {
                    // Pin is not replayed from a hover: re-box it for the display it is on
                    // (`replace_pinned_window`).
                    pin_request = replace_pinned_window();
                } else {
                    latest_preview_msg =
                        replay_where_the_pointer_is(session.current_show().clone());
                }
            }

            // Media-engine failure flag (`engine_failed`, set via `video_player::mark_unplayable`
            // when the engine accepted the probe then never drew a frame): replay the hover so
            // it is laid out with no preview; only when the shown file is the failed one and
            // no pin is up (`take_engine_failure_replay`). Under a pin the flag stays armed for
            // that file's next pin: media engine is skipped and the route falls through to the
            // next installed player (or `VideoRoute::NoPreview`).
            if latest_preview_msg.is_none() {
                if let Some(msg) = session.take_engine_failure_replay(pinned()) {
                    latest_preview_msg = replay_where_the_pointer_is(Some(msg));
                }
            }

            // WebView2 failure notice (`take_failure_notice`, one-shot): engine absent/failed
            // start, or failed to navigate the hovered file. This app draws none of it, so if
            // the hover was waiting on the engine (`pl.engine_drawn || engine_kind_of(path)`)
            // and the engine is not showing, drop the wait/spinner and hide the window.
            if latest_preview_msg.is_none() && webview_preview::take_failure_notice() {
                let waiting_on_the_engine = pending_load
                    .as_ref()
                    .is_some_and(|pl| pl.engine_drawn || engine_kind_of(&pl.path).is_some());

                if waiting_on_the_engine && !webview_preview::is_showing() {
                    pending_load = None;
                    pending_load_cancel = None;
                    let _ = ShowWindow(hwnd, SW_HIDE);
                    clear_pointer_hold();

                    if let Ok(mut current) = CURRENT_MEDIA.lock() {
                        *current = None;
                    }
                }

                // Pin whose browser failed: an EngineSvg/EngineFont pin with the engine not
                // showing would stand over an empty band (nothing to fall back to) -> end pin
                // (`Reason::MediaGone`, same as its close button; see `note_document_failed`).
                let pinned_engine_failed = pinned()
                    && matches!(
                        current_media_type(),
                        Some(MediaType::EngineSvg) | Some(MediaType::EngineFont)
                    )
                    && !webview_preview::is_showing();

                if pinned_engine_failed {
                    pin_request = Some(end_pin_state(Reason::MediaGone));
                }
            }

            // Pin picks: a file picked, dropped or walked to while pinned is swapped into the
            // pin (`Pin Mode -> Update Preview`; no hover layout or generation - media swap +
            // pin take-up, pin keeps its box, new media fitted inside; `PreviewMessage::Pin`).
            // GOTCHA: wait slots held in `HoverSession`/loop locals outlive the pin window; if
            // no pin is up, clear them all below or a closed pin's slot captures a later landing
            // meant for a pin or a hover (see `pin_awaiting_box`).
            if !pinned() {
                session.clear_pin_waits();
                // Drop in-flight pin load: its answer would install into a pin that is gone
                // (`PinLoad`; dropping `PinLoadCancel` stops the decode).
                pin_load = None;
                // Drop held swap: its engine is decoding for a closed window;
                // `abandon_pin_swap` stops that playback, `pin_arc_set(None)` clears any arc.
                abandon_pin_swap(&mut pin_swap_hold);
                pin_arc_set(None);
                // Drop pin walk (a step belongs to the window it was pressed on, not the next
                // pin) and `pin_player_started` (player-failure clock of the closed pin).
                pin_walk = None;
                pin_player_started = None;
                // Drop the walk's folder read (`PinWait`) and its seen flag; any arc it showed
                // was cleared by `pin_arc_set(None)` above.
                pin_walk_wait = None;
                pin_walk_wait_seen = false;
                // Drop pick's box wait (`PinArc`): otherwise its `started` (and already-waited
                // spinner delay) would be handed to the next pin's first pick.
                pin_box_wait = None;
                // Drop bubble pick: the key restores a bubble only on a file picked while that
                // bubble was down; cleared here too because a pin ended and another taken up in
                // the same tick is only visible here (`pin_bubble_pick`).
                pin_bubble_pick = None;
                // Drop return debt: it belongs to the closed pin's restore, not the next pin
                // (`pin_return_owed`).
                pin_return_owed = false;
                // Clear file-in-flight: the duplicate-pick proof belongs to the closed pin's
                // window (`pin_install::pin_file_in_flight()`, `note_the_pin_file_in_flight`).
                note_the_pin_file_in_flight(None);
            }

            if let Some((path, walk, user_named)) = take_pin_pick(
                &mut pin_pick,
                &mut pin_held_pick,
                &mut pin_swap_requested,
                &mut pin_walk,
                session.has_pin_awaiting_box(),
            ) {
                // Latch engine choices for a new file before measuring/probing/loading it
                // (`latch_engines_for_the_preview` -> `latch_engines`; clears video geometry
                // cache when the video/fallback choice moved). Skipped for the file already on
                // screen (walk step landing back, or held pick for a pin not yet back).
                // GOTCHA: latch happens a tick before the install, so a box change in that gap
                // relaunches the outgoing film under the new choice; move into the install if
                // ever observed.
                if pinned_path().as_deref() != Some(path.as_path()) {
                    latch_engines_for_the_preview();
                }

                session.clear_pin_waits_for_pick();
                // Drop in-flight pin load (`PinLoad`): its answer belongs to a file nobody
                // asks for now; the new plan below installs only this pick.
                pin_load = None;
                // Drop held swap (video's first frame pending) and clear the arc: the held
                // engine decodes for nobody now (`abandon_pin_swap`). The next load's
                // `video_player::play` stops any running session first.
                abandon_pin_swap(&mut pin_swap_hold);
                pin_arc_set(None);
                // Collapsed pin (bubble): a listing pick is held for the key (`pin_bubble_pick`)
                // rather than swapped in; a walk step IS swapped in while collapsed so automatic
                // advance keeps playing.
                // Exception: `Pin Mode -> Update Preview -> Move to Top` on -> update brings the
                // pin back (`an_update_brings_a_put_away_pin_back`); the pick becomes the file
                // it returns on (`pin_return_owed`). Requires no walk step and
                // `pending_load.is_none()` (same rule as the key's restore: a load in hand has
                // no room for the swap this tick).
                let the_pin_comes_back = walk.is_none()
                    && pending_load.is_none()
                    && an_update_brings_a_put_away_pin_back();

                if pinned() && pin_is_collapsed() && walk.is_none() && !the_pin_comes_back {
                    pin_bubble_pick = Some(path);
                } else if pinned() && (pin_pick_dropped || pin_update_enabled() || !user_named) {
                    if pending_load.is_some() {
                        // A hover load is still in flight (`pending_load`): hold the pick in
                        // `pin_held_pick` (restore walk into `pin_walk`), not dropped: the
                        // click/key is a one-shot press bit. It is taken up when nothing loads.
                        // Also record it in flight and note the pick road (Walk/Update).
                        let road = if walk.is_some() {
                            PickRoad::Walk
                        } else {
                            PickRoad::Update
                        };
                        pin_walk = walk;
                        pin_held_pick = Some(path.clone());
                        note_the_pin_file_in_flight(Some(&path));
                        note_the_pick(road, &path);
                    } else {
                        // Gate reached: dropped file, `Pin Mode -> Update Preview` on, or a walk
                        // step (`!user_named`; setting never gates the pin's own walk).
                        // `refused` = file cannot be shown at all (vs Awaiting = wait); only
                        // refused is stepped over by the walk below (`pin_step_off`).
                        let mut refused = false;
                        let update = match pin_update_plan(&path) {
                            Some(PinPlan::Show(update)) => Some(update),
                            // No box yet (read/probe/engine page owed): pin keeps its current
                            // file and picks this file again when the answer lands. Box read /
                            // audio probe already started in `media_dimensions` (`audio_box`);
                            // video probe and engine render are requested here (`video_probe_due`,
                            // `request_pin_engine_render`).
                            Some(PinPlan::Awaiting) => {
                                let hover = HoverFacts::read(&path);
                                if video_probe_due(&hover) {
                                    spawn_video_probe(path.clone(), current_generation);
                                }

                                // Ask the engine only where layout says a page is owed and a
                                // request can really be made (`page_is_on_the_way_with(&hover.probe)`
                                // && `request_pin_engine_render` -> Some). Otherwise the pin keeps
                                // its current file.
                                let asked = page_is_on_the_way_with(&hover.probe)
                                    && request_pin_engine_render(&path, current_generation)
                                        .is_some();

                                // What the pin is waiting for: measure read, video probe, or an
                                // engine just asked. Nothing outstanding -> answer landed between
                                // plan and ask (no engine will announce it; cf. hover
                                // `requested.is_none` arm) -> re-plan; if still nothing, refused.
                                let outstanding =
                                    measure_waiting(&path) || video_probe_due(&hover) || asked;

                                if outstanding {
                                    // INVARIANT: pin keeps its current file while this wait is out
                                    // (`mark_pin_awaiting_box`); a late box re-boxes the pin. Trace
                                    // line records path + probe flag for slow cold-file runs.
                                    note_pin_trace!(
                                        "the pin awaits the box of {} (probe {})",
                                        pin_trace::path_name(&path),
                                        video_probe_due(&hover) as u8
                                    );
                                    session.mark_pin_awaiting_box(path.clone());
                                    // Box-wait spinner (`pin_box_wait`): arm once when the wait
                                    // starts; leave standing (do not restart `started`) when a
                                    // second pick arrives while it runs.
                                    if pin_box_wait.is_none() {
                                        pin_box_wait = Some(PinArc::new());
                                    }
                                    // File awaiting a box is also the file in flight: a second
                                    // press on it is not a new pick
                                    // (`pin_install::pin_file_in_flight()`,
                                    // `src/app/seam.rs::PIN_FILE_IN_FLIGHT`).
                                    note_the_pin_file_in_flight(Some(&path));
                                    note_the_pick(
                                        if walk.is_some() {
                                            PickRoad::Walk
                                        } else {
                                            PickRoad::Update
                                        },
                                        &path,
                                    );
                                    // Park the walk (`pin_walk`), do not drop: the retried pick
                                    // when the box lands stays a step of the same playlist
                                    // (`take_pin_pick`).
                                    pin_walk = walk.clone();
                                    None
                                } else if page_is_on_the_way_with(&hover.probe) {
                                    // Layout says a page is owed but `request_pin_engine_render`
                                    // returned None (no room / no engine can be asked): nothing
                                    // is coming. `refused = true` -> walk steps over; else pin
                                    // keeps its current file.
                                    refused = true;
                                    None
                                } else {
                                    // Nothing on the way: answer landed between plan and ask.
                                    // Re-plan; `Show` proceeds, else `refused = true`.
                                    match pin_update_plan(&path) {
                                        Some(PinPlan::Show(update)) => Some(update),
                                        _ => {
                                            refused = true;
                                            None
                                        }
                                    }
                                }
                            }
                            None => {
                                // `pin_update_plan` None: file has no box/preview, or is already
                                // on screen. Step over only with a walk and a different file;
                                // otherwise keep (no mark, no step).
                                refused = walk.is_some()
                                    && pinned_path().as_deref() != Some(path.as_path());
                                None
                            }
                        };

                        if let Some(update) = update {
                            // Load runs off-thread (`PinLoad`); spinner/arc is painted over the
                            // current file. File is recorded as in flight before load start so
                            // a repeat press is a duplicate, and pick road is noted
                            // (`pin_install::note_the_pin_file_in_flight`, `note_the_pick`).
                            let road = if walk.is_some() {
                                PickRoad::Walk
                            } else {
                                PickRoad::Update
                            };
                            note_the_pin_file_in_flight(Some(&path));
                            note_the_pick(road, &path);
                            pin_load = Some(PinLoad::start(&path, update, walk));
                            // Carry `pin_box_wait.started` into the load's arc: one continuous
                            // spinner from click to install (no phase gap, delay already paid;
                            // `pin_box_wait`, `PinArc::started`).
                            if let Some(wait) = pin_box_wait.take() {
                                if let Some(load) = pin_load.as_mut() {
                                    load.arc.started = wait.started;
                                }
                            }
                        } else if refused {
                            // Refused file: step the walk over it (`pin_step_off`), do not mark.
                            // Nothing failed (current file is fine); the failure mark belongs to
                            // `PinSwap::Refused` when the walk runs out (`show_pin_failure`).
                            pin_step_off(walk, &mut pin_walk);
                        }

                        // A put-away pin owes its return on this pick. Answered at the file's
                        // take-up (below) for any new file, because `bring_a_put_away_pin_back`
                        // only restores when `pinned_path == named`; restoring on an unread pick
                        // would show the previous file first (the reported flash). Only the file
                        // already on the window can be answered here (`pin_bubble_pick`).
                        if the_pin_comes_back {
                            // Door answers immediately only for the file already on the window
                            // (`pin_update_plan` refuses it as a swap -> no load -> the take-up
                            // would never clear a debt left for it).
                            pin_return_owed = !bring_a_put_away_pin_back(&path);
                        }
                    }
                } else if pinned() {
                    // Setting refused a user-named pick: keep `pin_walk` (gate covers named
                    // file, not the playlist; next press steps the stored walk).
                    pin_walk = walk;
                }
            }

            // Pin relayout answer (`pin_relayout`): install on this thread before the swap
            // settle below, so a stale relayout cannot paint the previous file over a just
            // swapped one (`take_pin_relayout` path check refuses, but do not ask).
            // Also skipped while `pin_swap_hold` is Some: during a hold pinned_path is still the
            // old file, so the path check would pass and install a decode of the file being
            // held over; slot keeps the answer until the hold clears (`PinSwapHold`).
            if pin_swap_hold.is_none() && take_pin_relayout(&mut pin_relayout) {
                // Repaint immediately: the installed relayout frame is not on screen yet, and
                // nothing else this tick repaints a static picture (`take_pin_relayout`).
                render_layered_preview(hwnd);
            }

            let swap = settle_pin_swap(&mut pin_swap_hold, &mut pin_load);
            let swap_at = Instant::now();

            if let Some(swap) = swap {
                // `PinInstall` bundle: all loop state a swap writes, borrowed once here and
                // passed to whichever arm below installs or refuses the file (`pin_install`).
                let install = pin_install(
                    &mut pin_walk,
                    &mut pin_load,
                    &mut pin_player_started,
                    &mut audio_started,
                    &mut audio_start_offset,
                    &mut audio_share_seek,
                    &mut audio_paused,
                    &mut audio_repaint_at,
                    &mut audio_card_dpi,
                    &mut audio_name_scroll,
                    &mut audio_facts_scroll,
                    &mut video_pos,
                    &mut current_video_path,
                    session.current_show_mut(),
                    &mut pin_request,
                );

                match swap {
                    // Holding: engine started, first frame not in yet. Window/file unchanged;
                    // load's arc keeps turning over the standing file; loop's per-tick media
                    // take stays off it until the frame lands (`PinSwapHold`).
                    PinSwap::Holding(hold) => pin_swap_hold = Some(hold),
                    // Refused: unreadable/cloud-only file, or player failed to start. Walk moves to
                    // next file; if walk exhausted, show failure mark
                    // (`refuse_pinned_media` -> `pin_step_off`, `show_pin_failure`).
                    // Not a held swap whose wait gave up: an abandoned hold settles
                    // `PinSwap::Ready`, and `pin_media_failed_before_a_frame` handles a player
                    // that never drew.
                    // Collapsed pin stays collapsed: file never reached the window, mark is not
                    // a file (`pin_failure_plan` None when collapsed); walk's first showable
                    // file brings it back (`pin_return_owed`).
                    PinSwap::Refused { path, walk } => refuse_pinned_media(install, path, walk),
                    PinSwap::Ready(file) => {
                        install_pinned_media(install, file);

                        // PDF lands: re-place band siblings now that the outgoing file's
                        // viewer is gone (`take_down_pinned_media`); only
                        // `place_pinned_siblings` asks for/moves the Chromium viewer
                        // (`engines::pdf_viewer`).
                        if the_bands_pdf_viewer_is_owed() {
                            place_pinned_siblings();
                        }

                        // File is now on screen: re-arm front debt (`arm_pin_to_the_front`,
                        // `PIN_FRONT_OWED`; gated by `a_pin_may_hold_the_front`) and extend the
                        // pick grace (`extend_pin_front_owed`), since the pick click may have
                        // landed during the read.
                        arm_pin_to_the_front();
                        extend_pin_front_owed(&mut pin_front_owed);

                        // Ask chrome now for the installed file: an earlier refresh this tick
                        // saw the held/old film and kept strips down. On change, the repaint
                        // below paints the new caption and syncs the strips with the first
                        // frame (`refresh_the_pin_chrome_now`).
                        if refresh_the_pin_chrome_now() {
                            refresh_requested = true;
                        }
                    }
                }
            }

            // Engine page reveal: `show_pinned_window` refuses to show until the page has
            // presented (otherwise the Shell thumbnails the source as its window icon; see
            // `the_pins_page_is_on_the_screen`). This is the other half: when
            // `webview_preview::showing_path()` matches the pinned file, raise the window and
            // place siblings. `note_pin_page_shown` transitions once per path.
            match webview_preview::showing_path() {
                Some(shown) if pinned_path().as_deref() == Some(shown.as_path()) => {
                    if session.note_pin_page_shown(shown) {
                        // Page reveal that makes the pin's first real window
                        // (`a_revealed_page_is_an_arrival`): retake arrival hold before show
                        // (`hold_the_band_for_the_arrival`; else first frame lands in ordinary
                        // band) and begin fresh arrival debt (`note_the_pin_arrived`).
                        // Reveal over an existing window is a swap, debt is the pick's.
                        let makes_the_pins_first_window = a_revealed_page_is_an_arrival(
                            pin_real_window::real_pin_window().is_some(),
                        );
                        if makes_the_pins_first_window {
                            hold_the_band_for_the_arrival();
                        }
                        show_pinned_window(pinned_window());
                        place_pinned_siblings();
                        if makes_the_pins_first_window {
                            note_the_pin_arrived(&mut pin_front_owed);
                        }
                    }
                }
                // Not the pin's file (walk/swap in flight or page gone): clear the recorded
                // page so the pin's next page reveal raises again.
                _ => session.clear_pin_page_shown(),
            }

            // Keep the pin's window on screen (`the_pin_owes_a_show`): Win+D minimizes the
            // hover's window (not a Shell window), so restore it on the first tick after the
            // user is back in a non-desktop window (`foreground_is_the_desktop` refuses).
            // The pin's own window is left to Windows except a hidden-window safety net.
            if the_pin_owes_a_show(pinned_window(), GetForegroundWindow()) {
                show_pinned_window(pinned_window());
                // Sibling windows in the band (engine page, PDF viewer) are separate windows;
                // `show_pinned_window` raises only the pin, so place them here.
                place_pinned_siblings();
            }

            // PDF viewer still arriving for this pin (`pdf_viewer::is_arriving_for`): re-place
            // siblings every tick so it lands at the pin's current band, not the band at ask
            // time (a take-up on another file moves it; `place_pinned_siblings`).
            if the_bands_pdf_viewer_is_owed()
                && crate::engines::pdf_viewer::is_arriving_for(pinned_window().0 as isize)
            {
                place_pinned_siblings();
            }

            // Band repair: pin window and Chromium viewer are two windows on two threads; a
            // box-change road moves the pin and publishes the viewer box in a second call, so
            // a lost/stale placement leaves the viewer beside its pin until the next box change.
            // This tick asks `pdf_viewer::a_placement_is_owed` (via
            // `the_pins_document_is_not_where_it_belongs`) and re-places.
            // Also covers `Document -> Pin Mode -> Full Mode` toggled under a standing pin,
            // both directions (viewer owed or viewer must be let go).
            if the_pins_document_is_not_where_it_belongs() {
                place_pinned_siblings();
            }

            // Page thumbnail registration missing/stale/refused (`the_band_is_owed_a_page`):
            // a stationary pin makes no new placement, and a refused DWM registration is not
            // retried elsewhere, so the band would show desktop through it. Re-place siblings.
            if pin_page_thumbnail::the_band_is_owed_a_page() {
                place_pinned_siblings();
            }

            // Pick grace (`PIN_RAISE_GRACE`): the pick's click belongs to this loop before
            // Explorer activates the listing, which then raises over an unheld pin
            // (`keep_pin_at_the_front`). While the pin key is still down during an arrival
            // hold, push `band_until` forward each tick (hand = clock; grace starts at key-up;
            // `A_PRESS_BAND_IS_HELD_FOR` bounds a missed release; `the_pin_key_is_down`).
            // One `Instant::now()` reading is shared by the grace extension and the demotions
            // below (`the_band_is_nobodys` reads `band_until`).
            let tick_now = Instant::now();
            if crate::app::seam::the_pin_key_is_down()
                && a_pin_is_still_arriving(pin_front_owed.as_ref(), tick_now)
            {
                if let Some(owed) = pin_front_owed.as_mut() {
                    // Only `band_until` (grace) moves; `until` (arrival hold) is already long
                    // (`PinFrontOwed`). Keeps the band while the key is held.
                    owed.band_until = tick_now + PIN_RAISE_GRACE;
                }
            }

            // Once-per-tick settle of the "following band" hold (`PIN_FOLLOWING_BAND`): held while
            // the pin may follow the front listing and the press/pick debt handed in here has not
            // reached `band_until` (`the_band_is_nobodys`); otherwise given back (see
            // `settle_the_following_band`, `pin_holds_the_band_to_follow`).
            pin_lifecycle::settle_the_following_band(pin_front_owed, tick_now);

            keep_pin_at_the_front(
                pinned_window(),
                &mut pin_front_owed,
                tick_now,
                GetForegroundWindow(),
            );

            // Demote a following pin when the band is nobody's (`the_band_is_nobodys`) and a
            // foreign app is in front (not ours, not Explorer): `lower_pinned_preview` puts the pin
            // behind it. Desktop front -> pass null HWND: band returns but the pin keeps its place
            // (below the desktop is under the wallpaper; see `foreground_is_the_desktop`).
            // Always-On-Top pins skip this (the band is the setting's). A pick's grace is not cut
            // short: the foreground before listing activation is still the window the user came
            // from, and `the_band_is_nobodys` asks the band clock, not the debt (see
            // `pin_holds_the_front`).
            if the_band_is_nobodys(pin_front_owed, tick_now)
                && !pin_always_on_top()
                && pin_holds_the_front()
            {
                let foreground = GetForegroundWindow();
                if !foreground.is_invalid()
                    && !foreground_is_ours(foreground)
                    && !crate::shell::window_classes::the_foreground_is_explorer()
                {
                    if foreground_is_the_desktop(foreground) {
                        lower_pinned_preview(pinned_window(), HWND(ptr::null_mut()));
                    } else {
                        lower_pinned_preview(pinned_window(), foreground);
                    }
                }
            }

            // Band repair: a pin with no front owed (`!pin_holds_the_front`) and Always-On-Top off
            // that still sits in the topmost band gets HWND_NOTOPMOST here (`band_place` asks the
            // same at placement). A debt ending on its clock returns the band through
            // `give_the_band_back` (`keep_pin_at_the_front`), and a following band through
            // `settle_the_following_band`; this repair covers a debt ended by a road other than
            // its clock (a press on the pin's chrome, the setting turned off), where nothing else
            // is ticking to notice and the pin would stay over every app until the next press.
            // Covers the loop's window, the pin's window, the host that holds a pair's band and the
            // engine's page window; the pin's own window is the case that matters (see
            // `PinFrontOwed`, `give_the_band_back`).
            if pinned()
                && the_band_is_nobodys(pin_front_owed, tick_now)
                && !pin_always_on_top()
                && !pin_holds_the_front()
            {
                // Band hold is over: clear the flag so the next placement asks the setting again
                // (`PIN_BAND_HELD`).
                PIN_BAND_HELD.store(false, Ordering::SeqCst);
                // Both windows of a host/chrome pair are demoted: the band lives on the host
                // (Windows carries the owned chrome with it), and the chrome itself can hold a
                // stale band because `Always On Top` is its setting (see
                // `pin_film_host::the_pin_window_that_holds_the_band`).
                for window in [
                    hwnd,
                    pinned_window(),
                    pin_film_host::the_pin_window_that_holds_the_band(pinned_window()),
                    // Engine page window (WebView2) holds its own band; left topmost it floats over
                    // every app even after the pin is demoted.
                    HWND(webview_preview::showing_hwnd() as *mut _),
                ] {
                    if window_holds_the_topmost_band(window) {
                        let _ = SetWindowPos(
                            window,
                            HWND_NOTOPMOST,
                            0,
                            0,
                            0,
                            0,
                            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                        );
                    }
                }
            }

            // Pin trace (tick >= 100 ms): `tick_at -> swap_at` (swap settle), then `swap_at -> now`
            // (front work since). UNIT: ms. A burst of presses after a silent tick means the
            // preview thread was parked in one of these segments (see `tick_at`).
            if pin_trace::wanted() && tick_at.elapsed().as_millis() >= 100 {
                note_pin_trace!(
                    "tick slow: {}ms to the swap's settle, {}ms to the front's work (pin {})",
                    swap_at.duration_since(tick_at).as_millis(),
                    swap_at.elapsed().as_millis(),
                    pinned() as u8
                );
            }

            // Synthetic hover a cold press raised this tick (`cold_promote_owed`): installed unless
            // the newest message is already `Show`/`ShowKeyboard` (both-modes hook show is the same
            // hover; solo pin mode sends none). Any non-hover message (`Hide`, `ConfigChanged`,
            // `Refresh`) is overwritten, or the cold ask would wait out its grace/hard deadline for
            // a dropped hover (see `apply_synthetic_show`).
            apply_synthetic_show(&mut latest_preview_msg, synthetic_show.take());

            // Pin's own request (key/button/media gone) is the newest event and overwrites any
            // hover; it goes through the same match as a hover, which shows/hides the window
            // (`PreviewMessage::Pin`).
            if let Some(request) = pin_request.take() {
                latest_preview_msg = Some(request);
            }

            // INVARIANT: nothing is shown as a hover while pinned, including hovers replayed out of
            // the record of what is pinned; pin-owned messages pass. Gate lives here as well as at
            // the hook's doors (see `hover_is_shown`).
            if let Some(message) = latest_preview_msg.as_ref() {
                if !hover_is_shown(message, pinned()) {
                    latest_preview_msg = None;
                }
            }

            // Show point re-read from the cursor here, before layout: the box avoids the hand that
            // asked for the hover, not the sampled point it was measured from
            // (`replay_where_the_pointer_is`).
            if let Some(preview_msg) = replay_where_the_pointer_is(latest_preview_msg) {
                // Set in the Show/ShowKeyboard arms, consumed by the shared load path after the
                // match.
                let mut show_path: Option<PathBuf> = None;
                let mut show_layout: Option<PreviewLayout> = None;
                let mut show_spinner_layout: Option<PreviewLayout> = None;
                let mut show_placement: Option<HoverPlacement> = None;
                let mut show_chrome_bar = HoverChromeBar::None;
                let mut show_info_panel: Option<hover_chrome::HoverInfoPanelContext> = None;
                let mut show_is_video: bool = false;
                // Model drawn by an installed f3d; same class of answer as `show_is_video`: the
                // picture lives in a player's own window, not a frame of this app's (`f3d_player`).
                let mut show_is_model: bool = false;
                // Video probe not answered yet: the hover is the wait (`video_probe_due`).
                let mut show_video_probe: bool = false;
                // Box measure still reading the file: the hover is the wait (`measure_waiting`).
                let mut show_measure_probe: bool = false;
                let mut show_requested = false;
                let mut show_bypass_placement = false;
                let mut preview_scale = current_hover_scales().picture;
                let mut show_dpi = 96u32;
                // Full monitor pixel height on the hover's display; text glyph size is a share of
                // it (`TextMetrics::for_screen_height`).
                let mut show_screen_height = crate::text::text_paint::TEXT_FONT_REFERENCE_HEIGHT;
                // Display work-area room (NOT this hover's layout box) for an engine that must draw
                // before the file can be measured; a waiting hover's layout is only the spinner
                // corner (`PendingLoad::room`, `ScreenBounds::room`).
                let mut show_room: Option<(u32, u32)> = None;
                let mut show_facts: Option<Arc<HoverFacts>> = None;
                // A hover is a preview built from nothing (the file is about to be laid out, loaded
                // and played, or the wait for it is): latch engine choices here so later questions
                // about this preview ignore tray rows moved mid-preview
                // (`latch_engines_for_the_preview`). Only `Show`/`ShowKeyboard` begin a hover;
                // hovers are refused while pinned (`show_preview`) and a pin adopts the hover's
                // player/frame instead of rebuilding it.
                let begins_a_hover = matches!(
                    preview_msg,
                    PreviewMessage::Show(..) | PreviewMessage::ShowKeyboard(..)
                );
                if begins_a_hover {
                    latch_engines_for_the_preview();
                }

                let show_snapshot = begins_a_hover.then(|| preview_msg.clone());

                match preview_msg {
                    PreviewMessage::Show(path, x, y, avoid) => {
                        crate::app::afk::note_activity();
                        note_the_shown_hover(Some(&path));
                        show_requested = true;
                        // Custom preset claims the file: its program's window is the picture,
                        // DWM-thumbnailed into a host of this app's; nothing to lay out or paint
                        // here (`custom_preview`). `true` = consumed.
                        if custom_preview::show(
                            &path,
                            custom_preview::Where::Pointer {
                                cursor: (x, y),
                                avoid,
                            },
                        ) {
                            hover_chrome::clear();
                            publish_current_preview_hover();
                            continue;
                        }
                        // Anchor the hover's origin (pointer): the hold region of a scrollable
                        // preview stretches back to here so the pointer can travel between origin
                        // and preview without losing it (`set_text_scroll_anchor`).
                        set_text_scroll_anchor(x, y);

                        let bounds = work_area_at(x, y);
                        let dpi = dpi_at(x, y);
                        let screen_height = screen_height_at(x, y);
                        // One file read + one config read for the whole arm: the six questions
                        // below use the returned facts instead of re-reading the path (~20
                        // fs::metadata calls per hover before; see `HoverFacts`).
                        let hover = Arc::new(HoverFacts::read(&path));
                        let follow_cursor = hover.follow_cursor;
                        let bypass_placement = hover.bypass_placement;
                        preview_scale = effective_preview_scale_of(&hover, hover.scales);

                        // Engine-produced result still pending (`page_is_on_the_way_with`:
                        // Office doc with no page yet, or a due libre/magick/peazip/calibre
                        // render): measured box is `WAITING_BOX`, so the hover is laid out as the
                        // spinner at the pointer's corner (`at_the_pointer_corner`); the
                        // engine-ready replay lays it out again at the real box. Reuses the
                        // hover's single probe (`hover.probe`), so no extra `Probe::read` is
                        // spent.
                        let waiting_spinner = page_is_on_the_way_with(&hover.probe);

                        // Video probe not answered yet: no shape to lay out as a video, so the
                        // hover is the spinner at the pointer's corner and is replayed when
                        // `VideoProbed` lands (`video_probe_due`).
                        let probing = video_probe_due(&hover);

                        if let Some(orig_dims) =
                            media_dimensions_of(&hover, &path, bounds, dpi, screen_height)
                        {
                            // Measure started by this layout is still reading: place the wait at
                            // the pointer's corner like every other wait (`measure_waiting`,
                            // `measured_off_the_tick`).
                            let measuring = measure_waiting(&path);
                            show_is_model = hover.is_a_model();
                            let is_video = hover.is_video() || show_is_model;
                            let mut placement = HoverPlacement {
                                orig_dims,
                                avoid,
                                follow_cursor,
                                bypass_placement,
                                preview_scale,
                                at_the_pointer_corner: waiting_spinner || probing || measuring,
                            };
                            let placed = compute_mouse_layout(x, y, placement, bounds, dpi);
                            if let Some(layout) = placed {
                                let (layout, text_size) = text_preview_layout(
                                    &hover,
                                    &path,
                                    layout,
                                    bounds,
                                    screen_height,
                                    |size| {
                                        compute_mouse_layout(
                                            x,
                                            y,
                                            HoverPlacement {
                                                orig_dims: size,
                                                ..placement
                                            },
                                            bounds,
                                            dpi,
                                        )
                                    },
                                );
                                // CONTRACT: `text_preview_layout` re-places a text page at the
                                // width its box came out with and returns the wrapped size; the
                                // landed frame is taller by the rows long lines wrap into. Store it
                                // in `placement.orig_dims` so the wait re-places from that size
                                // rather than using the display's own height, which would step the
                                // wait around the name.
                                if let Some(size) = text_size {
                                    placement.orig_dims = size;
                                }
                                let layout = hover_chrome::apply_bar_layout(
                                    layout,
                                    hover.hover_chrome_bar,
                                    dpi,
                                );
                                let info_panel = hover_chrome::prepare(&path, &hover, dpi);
                                let layout = hover_chrome::apply_info_panel_layout(
                                    layout,
                                    bounds,
                                    info_panel.as_ref(),
                                );
                                show_chrome_bar = hover.hover_chrome_bar;
                                show_info_panel = info_panel;
                                show_is_video = is_video;
                                show_video_probe = probing;
                                show_measure_probe = measuring;
                                // DPI of the hover's display: the sound card is painted and its
                                // clock repainted at this.
                                audio_card_dpi = dpi;
                                show_layout = Some(layout);
                                show_placement = Some(placement);
                                show_bypass_placement =
                                    bypass_placement && !placement.at_the_pointer_corner;
                                // Wait box is the spinner's own at the pointer, whatever the
                                // preview's own place came out at (`waiting_placement`).
                                show_spinner_layout = compute_mouse_layout(
                                    x,
                                    y,
                                    waiting_placement(placement),
                                    bounds,
                                    dpi,
                                );
                                show_path = Some(path);
                                show_dpi = dpi;
                                show_screen_height = screen_height;
                                show_room = Some(bounds.room());
                                show_facts = Some(hover);
                            }
                        }
                    }
                    PreviewMessage::ShowKeyboard(path, il, it, ir, ib, avoid, columns) => {
                        crate::app::afk::note_activity();
                        note_the_shown_hover(Some(&path));
                        show_requested = true;
                        // Item rect is inside the Explorer window, so its centre resolves to that
                        // window's monitor.
                        let center = ((il + ir) / 2, (it + ib) / 2);
                        set_text_scroll_anchor(center.0, center.1);
                        // Keyboard arm answers a custom preset like the pointer arm: the program
                        // window is the picture (`custom_preview`); `true` = consumed.
                        if custom_preview::show(
                            &path,
                            custom_preview::Where::Item {
                                rect: (il, it, ir, ib),
                                avoid,
                                columns,
                            },
                        ) {
                            hover_chrome::clear();
                            publish_current_preview_hover();
                            continue;
                        }

                        let bounds = work_area_at(center.0, center.1);
                        let dpi = dpi_at(center.0, center.1);
                        let screen_height = screen_height_at(center.0, center.1);
                        // One `HoverFacts::read` for the whole arm, as in the pointer arm above.
                        let hover = Arc::new(HoverFacts::read(&path));
                        let follow_cursor = hover.follow_cursor;
                        let bypass_placement = hover.bypass_placement;
                        preview_scale = effective_preview_scale_of(&hover, hover.scales);

                        if let Some(orig_dims) =
                            media_dimensions_of(&hover, &path, bounds, dpi, screen_height)
                        {
                            show_is_model = hover.is_a_model();
                            let is_video = hover.is_video() || show_is_model;
                            let placement = KeyboardPlacement {
                                item_rect: (il, it, ir, ib),
                                avoid,
                                columns,
                                orig_dims,
                                follow_cursor,
                                bypass_placement,
                                preview_scale,
                            };
                            if let Some(layout) = compute_keyboard_layout(placement, bounds, dpi) {
                                let (layout, _) = text_preview_layout(
                                    &hover,
                                    &path,
                                    layout,
                                    bounds,
                                    screen_height,
                                    |size| {
                                        compute_keyboard_layout(
                                            KeyboardPlacement {
                                                orig_dims: size,
                                                ..placement
                                            },
                                            bounds,
                                            dpi,
                                        )
                                    },
                                );
                                let layout = hover_chrome::apply_bar_layout(
                                    layout,
                                    hover.hover_chrome_bar,
                                    dpi,
                                );
                                let info_panel = hover_chrome::prepare(&path, &hover, dpi);
                                let layout = hover_chrome::apply_info_panel_layout(
                                    layout,
                                    bounds,
                                    info_panel.as_ref(),
                                );
                                show_chrome_bar = hover.hover_chrome_bar;
                                show_info_panel = info_panel;
                                show_is_video = is_video;
                                show_video_probe = video_probe_due(&hover);
                                show_measure_probe = measure_waiting(&path);
                                audio_card_dpi = dpi;
                                show_layout = Some(layout);
                                show_bypass_placement = bypass_placement;
                                // No pointer for a wait here: the spinner is the arc's own
                                // `WAITING_BOX` placed beside the item by
                                // `compute_keyboard_layout`, like the preview.
                                show_spinner_layout = compute_keyboard_layout(
                                    KeyboardPlacement {
                                        orig_dims: (
                                            office_preview::WAITING_BOX,
                                            office_preview::WAITING_BOX,
                                        ),
                                        bypass_placement: false,
                                        preview_scale: PreviewScale::Percent(100),
                                        ..placement
                                    },
                                    bounds,
                                    dpi,
                                );
                                show_path = Some(path);
                                show_dpi = dpi;
                                show_screen_height = screen_height;
                                show_room = Some(bounds.room());
                                show_facts = Some(hover);
                            }
                        }
                    }
                    PreviewMessage::Hide => {
                        crate::app::afk::note_activity();
                        note_the_shown_hover(None);
                        hover_chrome::dismiss_hover();
                        // Custom preview's host belongs to this hover too and goes with it
                        // (`custom_preview::hide`).
                        custom_preview::hide();
                        publish_current_preview_hover();
                        // A pin standing in its own window is not this hover: a `Hide` can already
                        // be queued before the take-up lands and must not clear the pin's
                        // media/window (see `take_the_hover_down`,
                        // `a_pin_owns_the_window_a_hide_would_take_down`); only the pin's own end
                        // closes it.
                        note_pin_trace!("hover hide");
                        pin_lifecycle::take_the_hover_down(
                            hwnd,
                            &mut current_video_path,
                            &mut video_pos,
                        );

                        // Drop the in-flight hover load: bump generation, cancel the request and
                        // its cancel flag.
                        current_generation += 1;
                        pending_load = None;
                        clear_load_request(&load_request_slot);
                        if let Some(cancel) = pending_load_cancel.take() {
                            cancel.store(true, Ordering::Release);
                        }

                        // Departed path comes from `HoverSession::on_hide()` (`shown_path` of the
                        // show being taken down; a `Hide` carries no path and `show_path` is unset
                        // here). `office_render::hover_ended` drops the held page at a zero cache
                        // budget and prunes instead of waiting for the next render.
                        if let Some(path) = session.on_hide() {
                            office_render::hover_ended(&path);
                        }

                        page_render_pending = None;
                    }
                    PreviewMessage::Refresh => {
                        render_layered_preview(hwnd);
                    }
                    // RefreshTypes: handled in the receive loop above (replays the hover from its
                    // record, or ends a pin whose kind was switched off); never reaches here as
                    // itself.
                    PreviewMessage::RefreshTypes => {}
                    // PinChanged: handled above (reads the new config; ends a pin if the gates now
                    // close on it, else `apply_pin_topmost_change`).
                    PreviewMessage::PinChanged => {}
                    // TrayVolume: handled above (`tray_volume_moved` applies the level to the
                    // standing pin's player); not a hover, no layout.
                    PreviewMessage::TrayVolume { .. } => {}
                    // TrayTextSize: handled above (`redraw_pinned_page` lays the pinned page out on
                    // the loop thread); not a hover, no layout.
                    PreviewMessage::TrayTextSize { .. } => {}
                    // ForgetVideoGeometry / KeepExtraction: same thin calls as the receive loop
                    // above (the tray row's switch has no pin half here); neither is a hover's, so
                    // no layout.
                    PreviewMessage::ForgetVideoGeometry => forget_video_geometry(),
                    PreviewMessage::KeepExtraction { path } => keep_extraction_for(path.as_deref()),
                    // StopEngines / HideHtmlPage / TrimCaches / KillStrayPlayer: tray switch/budget
                    // asks handled above (engines, caches, page); not hovers, no layout.
                    // ConfigChanged likewise: the receive loop above reloads this process's config
                    // copy; not a hover, no layout here.
                    PreviewMessage::StopEngines
                    | PreviewMessage::HideHtmlPage
                    | PreviewMessage::TrimCaches
                    | PreviewMessage::ConfigChanged
                    | PreviewMessage::KillStrayPlayer => {}
                    // `Pin`: hover promoted to a pinned window. Media stays; the window grows
                    // around it by the caption above and the transport bar below where the kind has
                    // one. Overlay-chrome kinds need no room for it: the window IS the media box
                    // and overlay chrome is opt-in (`pin_overlay_chrome`).
                    PreviewMessage::Pin {
                        path,
                        rect,
                        arriving,
                    } => {
                        // Custom preset file: the pin key means open in the preset's program (as
                        // the listing would), not pin a picture of it; `custom_preview::open_fully`
                        // promotes/relaunches the program and the hover goes.
                        if custom_preview::open_fully(&path) {
                            hover_chrome::clear();
                            // No take-up follows, so a repin's noted document mode is cleared here
                            // rather than leaking onto the next pin
                            // (`clear_the_next_pins_document_mode`).
                            clear_the_next_pins_document_mode();
                            publish_current_preview_hover();
                            if pinned() {
                                request_pin_end();
                            }
                            continue;
                        }
                        // CONTRACT: `the_pin_takes_the_file_up` == `arriving || pinned()`.
                        // A file landing after the pin ended must not re-create it (the take-up
                        // writes pin state whole; the watchdog can end a hung pin on another thread
                        // between pick and install). An arriving pin key press has no pin standing
                        // yet by definition and must still be accepted.
                        if !the_pin_takes_the_file_up(arriving) {
                            hover_chrome::clear();
                            note_pin_trace!(
                                "pin install dropped: {} was installed with no pin standing",
                                pin_trace::path_name(&path)
                            );
                            session.clear_pin_awaiting_box();
                            clear_the_next_pins_document_mode();
                            continue;
                        }
                        // Hand hover chrome to the pin; a persisted `Info Panel` stays as stand-in
                        // until the pin's own panel is painted, so the panel's place never drops to
                        // the desktop during the handover (`hover_chrome::hand_over_to_pin`).
                        hover_chrome::hand_over_to_pin();

                        // GOTCHA: no pin is up until the window is built, so a hide posted during
                        // the take-up (middle-click's own, listing activation, focus move) would
                        // stop the media the pin is inheriting and freeze the press frame. The
                        // `PinnedTakeUp` guard makes the take-up count as pin-up for `hide_preview`
                        // until dropped.
                        let _take_up_in_flight = pin_window::PinnedTakeUp::begin();

                        // A fresh take-up waits for no earlier file's box; drop any stale
                        // `pin_awaiting_box`.
                        session.clear_pin_awaiting_box();

                        // Reset press-tracking to the hook's published press count. Both are locals
                        // of the loop, so without this a press counted while an earlier pin was up
                        // stayed "already seen" past the pin boundary and the next pin swallowed
                        // its first press/drag. Snapshot, not zero: zero is a count no press has
                        // reached and would replay a press from the window the pin replaced (same
                        // bug from the other end). The Shell side solved the same shape with a
                        // destructive drain.
                        engine_press_seen = pin_media_press_count();
                        pin_press_seen = pin_media_press_count();

                        // Drop the hover's inherited wait: a pin refuses hovers at every door and
                        // this loop drops their messages (`hover_is_shown`), so a pending load
                        // would never be taken up. Left armed it is worse than useless: it holds
                        // the next pick from the listing and restores the old preview every tick
                        // (`Pin Mode -> Update Preview` looks broken and eats the first click).
                        // Same teardown as `Hide`: bump generation (drops late answers) and clear
                        // the load request.
                        //
                        // CONTRACT: set the cancel flag only if a load was still in hand
                        // (`awaited`); the flag a hover load carries is the very `Arc<AtomicBool>`
                        // the installed media holds as `MediaData::stream_cancel`. Setting it after
                        // the answer landed stops the animation on screen and freezes the press
                        // frame.
                        let awaited = pending_load.take();
                        current_generation += 1;
                        clear_load_request(&load_request_slot);
                        if let Some(cancel) = pending_load_cancel.take() {
                            if awaited.is_some() {
                                cancel.store(true, Ordering::Release);
                            }
                        }

                        // Engine-drawn kinds (SVG page, font specimen, HTML page) have no media of
                        // this app's: the slot holds None or the spinner that stood in for the page
                        // (its landing never clears it). A pin on either would have no kind -> no
                        // frame/transport, and `pin_media_is_alive` would take the window straight
                        // down. Install the engine kind here (as `swap_pinned_media` does) only if
                        // the engine draws this file and the slot does not already hold an engine
                        // kind.
                        if !current_media_type().is_some_and(|kind| kind.is_engine()) {
                            if let Some(media) = pinned_engine_media(&path) {
                                if let Ok(mut current) = CURRENT_MEDIA.lock() {
                                    *current = Some(media);
                                }
                            }
                        }

                        // Chromium-drawn documents (full mode; `chromium_draws` ==
                        // `viewer_pdf_for(&path).is_some()`) have no frame of this app's either: a
                        // pin taken up from a hover would carry the hover's raster of page one,
                        // which the standing document covers and `the_document_holds_the_band`
                        // forbids painting. Their media is the kind alone (`a_documents_media`, a
                        // 1x1 frame). Kinds named here are the ones that arrive as that raster:
                        // Pdf, Office, Libre, Calibre. Mode asked is the take-up's own
                        // (`the_take_ups_document_mode`): the standing pin's on a swap, the next
                        // take-up's mode (setting or repin ask) when none stands -- the same
                        // decision `begin_a_take_up` makes.
                        let document_is_full = the_take_ups_document_mode();
                        if matches!(
                            current_media_type(),
                            Some(
                                MediaType::Pdf
                                    | MediaType::Office
                                    | MediaType::Libre
                                    | MediaType::Calibre
                            )
                        ) && document_is_full
                            && crate::engines::pdf_viewer::viewer_pdf_for(&path).is_some()
                        {
                            if let Ok(mut current) = CURRENT_MEDIA.lock() {
                                *current = Some(a_documents_media());
                            }
                        }

                        // GOTCHA/ORDER: release any pointer capture from a drag on this window
                        // BEFORE the take-up replaces the pin state: `ReleaseCapture` delivers
                        // `WM_CAPTURECHANGED` back into this thread's window procedure, which takes
                        // the pin lock, so releasing while holding that lock (or after the drag
                        // state is gone) deadlocks or leaves capture to this window. Stands in for
                        // the release that is never coming (`release_pin_capture`,
                        // `pinned_release`).
                        release_pin_capture(hwnd);

                        // Build the pin whole (caption room, frame, transport for the new file)
                        // through the same call for both roads: a swap installs with a pin standing
                        // (`arriving` false), a hover take-up arrives with none (`arriving` true).
                        // See `take_up_pinned_window_with_facts`, `the_pin_takes_the_file_up`.
                        if pin_trace::wanted() && tick_at.elapsed().as_millis() >= 100 {
                            note_pin_trace!(
                                "tick slow: {}ms to the take-up of {}",
                                tick_at.elapsed().as_millis(),
                                pin_trace::path_name(&path)
                            );
                        }
                        let take_up_at = Instant::now();
                        let pin =
                            take_up_pinned_window_with_facts(&path, rect, session.facts_for(&path));
                        let content = pin.content;
                        if pin_trace::wanted() && tick_at.elapsed().as_millis() >= 100 {
                            note_pin_trace!(
                                "tick slow: the box took {}ms to build, {}ms from the tick's own start",
                                take_up_at.elapsed().as_millis(),
                                tick_at.elapsed().as_millis()
                            );
                        }

                        // Kind on screen, read back from `CURRENT_MEDIA` rather than carried out of
                        // the take-up: it is the kind the file was installed as, used to choose the
                        // take-up relayout below.
                        let kind = CURRENT_MEDIA
                            .lock()
                            .ok()
                            .and_then(|media| media.as_ref().map(|media| media.media_type));

                        // Decided once here and written via `pin_stands_in_its_own_window`, never
                        // asked of the media again: every kind stands in the pin's own window
                        // except a MediaEngine-route video (drawn into this app's surface);
                        // placeholders ask the file's route. Engine windows are placed in the pin's
                        // band (see `pin_should_stand_in_its_own_window`).
                        pin_stands_in_its_own_window(pin_should_stand_in_its_own_window(
                            kind, &path,
                        ));

                        // Hosted film (mpv/ffplay in this pin's host): record it as the pin's film,
                        // not the hover's, since the tick's place-and-show reads this and a late
                        // `Hide` can empty the hover bookkeeping
                        // (`the_video_window_is_owed_the_front`). `video_pos` = `rect`, the band
                        // this take-up just gave the window.
                        if pin_film_host::the_film_is_shown_in_a_host(&path, None) {
                            current_video_path = Some(path.clone());
                            video_pos = (rect.0, rect.1, rect.2 - rect.0, rect.3 - rect.1);
                        }

                        // `install` publishes PIN_UP only after writing the state it publishes
                        // (`pin_window::install`).
                        install(pin);

                        // A band left open from the previous pin survives into this one: ask the
                        // new pin's walk for its playlist now (not on the first Next), so the band
                        // draws the folder it walks rather than the single row the pin stands on;
                        // only for a sound card with no walk yet (`ask_the_bands_playlist`).
                        ask_the_bands_playlist();

                        // A pin taken up owes the front from the moment it is up: the picking click
                        // activates the listing, which would sit over an ordinary-band pin for at
                        // least a frame (`PIN_FRONT_OWED`, `arm_pin_to_the_front`).
                        arm_pin_to_the_front();

                        // Collapsed pin's taskbar stand-in names the pin's file; the file just
                        // changed and `show_pinned_window` refuses a collapsed pin, so refresh the
                        // title here or the button keeps the old name
                        // (`pin_taskbar::refresh_pin_taskbar_title`).
                        pin_taskbar::refresh_pin_taskbar_title();

                        // A pin comes up under a pointer that may be inside a name being renamed:
                        // it may take focus but is not given it until pressed; it holds no keyboard
                        // yet, so nothing to clear (`pin_set_focusable`). A pin in its own window
                        // leaves the preview window untouched: the hover window must stay
                        // non-activatable, and `pin_real_window` was created activatable.
                        if !pin_is_its_own_window() {
                            pin_set_focusable(hwnd, true);
                        }

                        // Adopted hover player whose film's subtitle copy is already ready but
                        // predates the player: `reload_adopted_subtitles` hands an mpv the file
                        // over IPC, else preloads the copy for the next ffplay relaunch. The ready
                        // message already fired before the pin existed, so this is the only
                        // correction point; a copy still in progress lands later by message.
                        reload_adopted_subtitles(&path);

                        // Text is the kind a pin changes rather than frames: pinned, it comes up in
                        // full mode (scrollbar, selection, copy keys; `current_text_options`) and
                        // is laid out again, which can only be asked once the pin is up because
                        // pinned state is what full mode reads. Archive and Peazip listings are the
                        // same page: the hover's painted tree becomes a text listing laid out here.
                        //
                        // Audio card is the other relayout: `pinned_audio_card_box` re-measures the
                        // card for the pin and the card must be drawn into that box, not the
                        // hover's.
                        if matches!(
                            kind,
                            Some(MediaType::Text | MediaType::Archive | MediaType::Peazip)
                        ) {
                            if let Some((path, dpi)) = pinned_media_owner() {
                                // TakeUp road: relayout for the file the pin now shows; assigning
                                // `pin_relayout` drops any older in-flight relayout.
                                pin_relayout = relayout_pinned_media(
                                    &path,
                                    content,
                                    dpi,
                                    None,
                                    PinRelayoutRoad::TakeUp,
                                );
                            }
                        } else if kind == Some(MediaType::Audio) {
                            if let Some((path, _)) = pinned_media_owner() {
                                // The hover was already playing this sound; no player starts here.
                                // `take_up_pinned_audio` restarts it only when the hover's loop
                                // rule differs from the pin's (a player that loops itself has no
                                // pass end for the pin's `End of File`), else owes a pass-end at
                                // the seam.
                                take_up_pinned_audio(
                                    &path,
                                    &mut audio_started,
                                    &mut audio_start_offset,
                                    audio_paused,
                                );

                                // Record the facts-line row while the card's clock is in hand:
                                // pointer hit-testing over the facts line reads it instead of
                                // laying a card out on every move (`note_audio_facts_rect`).
                                let (elapsed, duration) = audio_clock(
                                    &path,
                                    audio_started,
                                    audio_start_offset,
                                    audio_paused,
                                );
                                note_audio_facts_rect(
                                    &path,
                                    elapsed,
                                    duration,
                                    (content.2 - content.0).max(1) as u32,
                                    audio_card_dpi,
                                );

                                let card = AudioCardClock {
                                    started: audio_started,
                                    from: audio_start_offset,
                                    paused: audio_paused,
                                    name_offset: audio_name_scroll
                                        .as_ref()
                                        .map(|scroll| scroll.offset())
                                        .unwrap_or(0),
                                    facts_offset: audio_facts_scroll
                                        .as_ref()
                                        .map(|scroll| scroll.offset())
                                        .unwrap_or(0),
                                    dpi: audio_card_dpi,
                                    chrome: pinned_audio_chrome(audio_paused),
                                };

                                pin_relayout = relayout_pinned_media(
                                    &path,
                                    content,
                                    audio_card_dpi,
                                    Some(card),
                                    PinRelayoutRoad::TakeUp,
                                );
                            }
                        } else if arriving && kind.is_some_and(|kind| kind.is_animation()) {
                            if let Some((path, dpi)) = pinned_media_owner() {
                                // Animation is the kind whose hover media may not be playable
                                // as-is: decoded under the hover's room and box, drawn in the pin's
                                // band at the pin's budget. `take_up_pinned_picture` keeps the
                                // hover frames for scrubbing, builds the indexed run at the hover
                                // media's held frame size, and re-decodes only if the run stopped
                                // short, was released, or is smaller than the band.
                                pin_relayout = take_up_pinned_picture(&path, content, dpi);
                            }
                        }

                        // A put-away pin's return debt from the pick is answered here, after the
                        // take-up installed the file and the show paints it:
                        // `bring_a_put_away_pin_back` only restores a collapsed pin whose update
                        // names the file now on the window, so it comes back on the named file, not
                        // the previous one. The debt is read and cleared either way; every other
                        // case (walk step, never-away pin, first take-up) only needs
                        // `show_pinned_window` below.
                        let came_back = pin_return_owed && bring_a_put_away_pin_back(&path);
                        pin_return_owed = false;
                        // ORDER: hold the band for an arriving pin before its window is shown:
                        // `show_pinned_window` places it in the band `band_place` names, so a hold
                        // taken after is a first frame in the ordinary band
                        // (`hold_the_band_for_the_arrival`).
                        if arriving {
                            hold_the_band_for_the_arrival();
                        }
                        if !came_back {
                            show_pinned_window(hwnd);
                        }

                        // An mpv adopted by the pin is told the pin's band rule now
                        // (`pin_holds_the_front`: Always On Top or held following band), not the
                        // hover's preview band. Asked after the show: a deferred take-up keeps the
                        // hover playing on screen, which still holds the preview band
                        // (`settle_pinned_mpv_ontop`, `mpv_ipc::set_ontop`).
                        settle_pinned_mpv_ontop();

                        place_pinned_siblings();
                        publish_pointer_hold(pinned_window());

                        // Whole-document conversion owed behind the first page
                        // (`pdf_viewer::whole_pdf_is_owed`, true only in full mode): the hover paid
                        // for page one only, so the pin stands on it (arc turns after the spinner
                        // delay) while `PinLoad` runs `wait_for_the_whole_document`. Landed -> one
                        // swap to the whole document; refused -> the page again (no visible swap).
                        // Asked only when `pin_load.is_none()`: a take-up following a swap's
                        // install is that install's own answer, and `whole_pdf_is_owed` is false
                        // either way by then.
                        if pin_load.is_none()
                            && crate::engines::pdf_viewer::whole_pdf_is_owed(
                                &path,
                                the_pinned_document_is_full(),
                            )
                        {
                            let update = PinUpdate {
                                content,
                                dpi: dpi_at(content.0, content.1),
                                screen_height: screen_height_at(content.0, content.1),
                                volume: pinned_level(drawn_as_audio(&path)),
                            };
                            pin_load = Some(PinLoad::start(&path, update, None));
                        }

                        // GOTCHA: a middle-click on a file row is also a click in Explorer (selects
                        // and activates the listing), and that activation lands after the show
                        // above; an ordinary-band pin would sit under the listing until the next
                        // press. A Space take-up is no click, nothing follows it. So an arriving
                        // pin holds the band across the press that made it and owes its front on
                        // the long arrival clock: band back on `PIN_RAISE_GRACE`, answer chased for
                        // `A_PRESS_BAND_IS_HELD_FOR` (`PinFrontOwed`, `the_arrival_debt_at`,
                        // `keep_pin_at_the_front`). Always-On-Top pins own their band already.
                        if arriving {
                            note_the_pin_arrived(&mut pin_front_owed);
                        }
                    }
                    // `PinCold`: pin key with no preview on screen (nothing hovered, or
                    // `preview_enabled` off means a run that never hovers) is the user naming the
                    // file under the hand; the pin comes up cold on it (`take_up_a_cold_pin`).
                    // Nothing is gated on `Pin Mode -> Update Preview`: that row governs a pin
                    // following the listing's picks, not a user-named file.
                    PreviewMessage::PinCold { path } => {
                        // Custom preset file: opened by its program, not pinned
                        // (`custom_preview::open_fully`).
                        if custom_preview::open_fully(&path) {
                            clear_the_next_pins_document_mode();
                            continue;
                        }
                        let at = cursor_screen_point().unwrap_or_default();
                        // A press while a pin stands (including a cold wait still out) is a press
                        // over the standing pin, not a second window; for a wait still out, the
                        // named file is what the answer lands on (`a_cold_press_raises_a_window`,
                        // `pin_cold_wait`).
                        if !a_cold_press_raises_a_window() {
                            clear_the_next_pins_document_mode();
                            continue;
                        }

                        let room = work_area_at(at.0, at.1).room();
                        if take_up_a_cold_pin(
                            hwnd,
                            &path,
                            at,
                            current_generation,
                            room,
                            session.pin_cold_wait_mut(),
                        )
                        .is_some()
                        {
                            // Cold road is an arrival too: the click activates the listing after
                            // the show, so the pin holds the band and owes the front as a hover
                            // take-up does (`note_the_pin_arrived`).
                            note_the_pin_arrived(&mut pin_front_owed);
                            // Load the file on its own thread as a swap does: the window is already
                            // up and the arc turns until the frame lands (`PinLoad`,
                            // `pin_media_load`).
                            if let Some(update) = a_cold_pins_plan(&path) {
                                pin_load = Some(PinLoad::start(&path, update, None));
                            }
                        } else {
                            // Cold take-up refused before building a window (no shape), so
                            // `begin_a_take_up` never consumed a repin's noted mode: clear it here
                            // (and in `take_up_a_cold_pin` for its other caller) so the next pin
                            // starts in the setting's mode (`clear_the_next_pins_document_mode`).
                            clear_the_next_pins_document_mode();
                        }
                    }
                    // `PinBox`: pinned window got a new box (maximize, restore, resize, display
                    // change). Media is laid out again at the new size and the window re-shown
                    // around the result.
                    PreviewMessage::PinBox(content) => {
                        // Popups belong to the old box: put the volume popup and the FPS panel away
                        // rather than leave them floating over media that moved out from under them
                        // (`close_pin_fps`).
                        close_pin_volume();
                        close_pin_fps();

                        let card = AudioCardClock {
                            started: audio_started,
                            from: audio_start_offset,
                            paused: audio_paused,
                            name_offset: audio_name_scroll
                                .as_ref()
                                .map(|scroll| scroll.offset())
                                .unwrap_or(0),
                            facts_offset: audio_facts_scroll
                                .as_ref()
                                .map(|scroll| scroll.offset())
                                .unwrap_or(0),
                            dpi: audio_card_dpi,
                            chrome: pinned_audio_chrome(audio_paused),
                        };

                        if let Some((path, dpi)) = pinned_media_owner() {
                            // BoxChange starts a relayout and drops any older one (the newest box
                            // is the only one worth decoding; the decoded frame in hand is
                            // stretched into the new box meanwhile).
                            pin_relayout = relayout_pinned_media(
                                &path,
                                content,
                                dpi,
                                Some(card),
                                PinRelayoutRoad::BoxChange,
                            );
                        }
                        // Text is the one kind a box lays out for (not scales):
                        // `relayout_text_for_the_box` draws the page again for the new box ahead of
                        // the show, keeping scroll line and selection; every other kind is
                        // stretched from the frame in hand. A page's box change owes no read behind
                        // it: a read starts at the document's first line and would land over the
                        // line just drawn (`relayout_pinned_media` BoxChange arm).
                        relayout_text_for_the_box(content);
                        show_pinned_window(hwnd);
                        place_pinned_siblings();
                        publish_pointer_hold(hwnd);
                    }
                    // OfficeRenderReady: handled above (pin answer, cold-wait answer, else
                    // `page_ready` replay of the waiting hover).
                    PreviewMessage::OfficeRenderReady { .. } => {}
                    // VideoProbed: handled above (pin/cold-wait answer, else `video_probed`
                    // replay).
                    PreviewMessage::VideoProbed { .. } => {}
                    // MeasureProbed: handled above (pin/cold-wait answer, else `measure_probed`
                    // replay; a `None` size ends the wait).
                    PreviewMessage::MeasureProbed { .. } => {}
                    // MagickReady: handled above (pin/cold-wait answer, else `page_ready` replay).
                    PreviewMessage::MagickReady { .. } => {}
                    // PeazipReady: handled above (same pin/cold-wait/`page_ready` replay path as
                    // OfficeRenderReady).
                    PreviewMessage::PeazipReady { .. } => {}
                    // VideoSubtitlesReady: handled above (`reload_pinned_subtitles` gives the copy
                    // to a pinned player: mpv over IPC, else preload for its next relaunch); not a
                    // hover.
                    PreviewMessage::VideoSubtitlesReady(_) => {}
                    // PinUpdate: handled above (pin pick/swap path); a pinned file change, not a
                    // hover, so nothing to lay out here (`PreviewMessage::PinUpdate`).
                    PreviewMessage::PinUpdate(_) => {}
                    PreviewMessage::PinPress { .. } | PreviewMessage::PinNoPick { .. } => {}
                    // `PreviewMessage::PinAnswered`: the planner's walk answer, acted on above
                    // where the pin is; not a hover.
                    PreviewMessage::PinAnswered(_) => {}
                    // `PreviewMessage::PinWalkAgain`: band turned over/shuffled;
                    // `ask_the_walk_again` runs above, no layout here.
                    PreviewMessage::PinWalkAgain => {}
                    // `PreviewMessage::PinRestore`: tray `Restore Pin Mode` row; answered above
                    // (`restore_the_pin_from_the_tray`), not a hover.
                    PreviewMessage::PinRestore => {}
                }

                // Shared Show/ShowKeyboard load and display path.
                if let (Some(path), Some(layout)) = (show_path, show_layout) {
                    let pos_x = layout.pos_x;
                    let pos_y = layout.pos_y;
                    let media_width = layout.preview_w as i32;
                    let media_height = layout.preview_h as i32;
                    let max_width = layout.max_width;
                    let max_height = layout.max_height;
                    let preview_w = layout.preview_w;
                    let preview_h = layout.preview_h;

                    // UNIT: `room` is the display work-area room, not the layout's box: a wait is
                    // laid out as the spinner's corner, which for a picture developed at display
                    // size would cap its size (see `PendingLoad::room`).
                    let room = show_room.unwrap_or((max_width, max_height));

                    // Wait box while loading: the spinner's own box at the pointer
                    // (`waiting_placement`), not the preview's; with no spinner layout (no room
                    // anywhere) fall back to the preview box rather than showing no wait at all.
                    let (spinner_x, spinner_y, spinner_side) = match show_spinner_layout {
                        Some(spinner) => (spinner.pos_x, spinner.pos_y, spinner.preview_w),
                        None => (pos_x, pos_y, preview_w),
                    };

                    // `upgrading` (from `HoverSession::on_show`): what is already on screen for
                    // this file stays up while the new load runs and is replaced when it lands.
                    // Also true for a `Show` with no replay flag for the same file (repeat message,
                    // late answer, display refresh): tearing down first blinks the video frame or
                    // spinner.
                    //
                    // CONTRACT: only the layout position and the landing frame belong to this call.
                    let painted = show_facts
                        .as_deref()
                        .map_or_else(|| page_is_painted(&path), HoverFacts::is_painted_page);
                    let upgrading = session
                        .on_show(
                            show_snapshot,
                            show_facts,
                            &path,
                            pending_load.as_ref().map(|load| load.path.as_path()),
                            current_media_type().is_some_and(|kind| !kind.is_loading()),
                        )
                        .is_upgrade();

                    // `hover_load_target`: painted kinds (`HoverFacts::is_painted_page`: text,
                    // archive, audio) load into the planned preview box at `preview_scale`, and the
                    // returned frame sizes the window; other kinds load into
                    // `max_width x max_height`, except bypass placement and opaque chrome bar
                    // (planned box, `FitToScreen`).
                    let (load_width, load_height, load_preview_scale) = hover_load_target(
                        &layout,
                        preview_scale,
                        painted,
                        show_bypass_placement,
                        show_chrome_bar,
                    );

                    // Video route is asked at the fork below, not here: this branch is only the
                    // probe wait, and `spawn_video_probe` already asks the route off-thread
                    // (`media_engine_plays` warms the per-file memo), so asking here would open the
                    // media engine on the drawing thread.
                    //
                    // Routes: `MediaEngine` -> ordinary load, frames drawn by this app's window (a
                    // pin of one resizes/maximizes in that window); `Ffplay`/`Mpv` -> player branch
                    // below; `NoPreview` -> `load_video_thumbnail` answers `None`.
                    if show_video_probe || show_measure_probe {
                        // Probe wait (`show_video_probe` = `video_probe_due`, `show_measure_probe`
                        // = `measure_waiting`): no shape/box yet, so show the spinner at the
                        // pointer and replay the hover when the answer lands.
                        //
                        // Probes run off-thread: `spawn_video_probe` (geometry + route; two
                        // external processes on the FFmpeg route) and
                        // `hover_facts::spawn_measure_probe` (a file read).
                        //
                        // A replay carries the wait's clock (`PendingLoad.started`) and
                        // `spinner_shown`, so `spinner_delay_ms` does not restart and the spinner
                        // does not blink.
                        let waiting = pending_load.take();
                        let (started, spinner_shown, upgrade) = match (upgrading, waiting) {
                            (true, Some(pl)) => (pl.started, pl.spinner_shown, true),
                            _ => (Instant::now(), false, false),
                        };

                        current_generation += 1;
                        let gen = current_generation;
                        clear_load_request(&load_request_slot);
                        if let Some(cancel) = pending_load_cancel.take() {
                            cancel.store(true, Ordering::Release);
                        }

                        if !upgrade {
                            // Non-upgrade: tear down what was on screen before the wait goes up --
                            // cancel/stop `CURRENT_MEDIA`, clear `current_video_path`/`video_pos`,
                            // hide the webview window and this window.
                            if let Ok(mut media_guard) = CURRENT_MEDIA.lock() {
                                if let Some(ref mut media) = *media_guard {
                                    media.cancel_background_work();
                                    stop_video_playback(media);
                                }
                                // Clear media immediately so old pixels never flash while the new
                                // target is measured.
                                *media_guard = None;
                            }

                            if current_video_path.is_some() {
                                current_video_path = None;
                                video_pos = (0, 0, 0, 0);
                            }

                            webview_preview::hide();

                            let _ = ShowWindow(hwnd, SW_HIDE);
                        }

                        pending_load = Some(PendingLoad {
                            generation: gen,
                            hide_epoch: hidden_epoch(),
                            path: path.clone(),
                            started,
                            pos_x,
                            pos_y,
                            width: preview_w,
                            height: preview_h,
                            room,
                            spinner_shown,
                            spinner_delay: load_spinner_delay(),
                            spinner_pos: (spinner_x, spinner_y),
                            spinner_side,
                            placement: show_placement,
                            hover_chrome_bar: show_chrome_bar,
                            hover_info_panel: show_info_panel.clone(),
                            upgrade,
                            // `awaiting_engine: show_video_probe`: a video probe waits on something
                            // outside this side, so the loop's `OFFICE_RENDER_WAIT_SECS` cap is a
                            // second line behind `VIDEO_PROBE_TIMEOUT_SECS` (see
                            // `PendingLoad::awaiting_engine`).
                            //
                            // A box measure is not marked: its read finishes (see
                            // `measured_off_the_tick`).
                            awaiting_engine: show_video_probe,
                            engine_drawn: false,
                        });
                        // Only a video probe is started here; a box measure already spawned its own
                        // thread (see `measured_off_the_tick`).
                        if show_video_probe {
                            video_probe = Some((path.clone(), gen));
                            spawn_video_probe(path, gen);
                        }
                    } else if show_is_video
                        && (show_is_model
                            || matches!(video_route(&path), VideoRoute::Ffplay | VideoRoute::Mpv))
                    {
                        // Cancel any in-flight load and bump generation before starting the player.
                        current_generation += 1;
                        pending_load = None;
                        clear_load_request(&load_request_slot);
                        if let Some(cancel) = pending_load_cancel.take() {
                            cancel.store(true, Ordering::Release);
                        }

                        let no_cancel = Arc::new(AtomicBool::new(false));
                        if let Some(media_data) = load_media(
                            &path,
                            load_width,
                            load_height,
                            load_preview_scale,
                            show_dpi,
                            show_screen_height,
                            // Hover load: no reader-sized page, so `text_font_scale_percent = None`
                            // -> configuration's `Font Size` (`text_font_scale_percent`, tray
                            // `Text -> Font Size`) (see `load_media`).
                            None,
                            no_cancel,
                            // `resume_at = 0`: begin at the file's first frame.
                            0,
                            // `remember = true`: cache the hover's frame in the image cache.
                            true,
                        ) {
                            // Player branch (`show_is_video` and model or `Ffplay`/`Mpv`): the
                            // player draws in its own window, so the spinner at the pointer stands
                            // in from the first tick (`spinner_delay: Duration::ZERO`) and goes
                            // when the player's window arrives (see `VideoStart`, `player_wait`); a
                            // replay is already that wait.
                            //
                            // GOTCHA: skip `ShowWindow(hwnd, SW_HIDE)` for a model
                            // (`!upgrading && !show_is_model`): a model's picture is f3d's own
                            // hidden window adopted into the host (see `f3d_player`); hiding the
                            // preview window here closed it and reopened the spinner a tick later
                            // (two flashes). The spinner stays at the pointer until the host is
                            // ready.
                            if !upgrading && !show_is_model {
                                let _ = ShowWindow(hwnd, SW_HIDE);
                            }

                            let should_start = hover_film_host::should_start_a_hover_player(
                                &path,
                                current_video_path.as_deref(),
                                is_video_process_running(),
                            );

                            if should_start {
                                if let Ok(mut media_guard) = CURRENT_MEDIA.lock() {
                                    if let Some(ref mut media) = *media_guard {
                                        media.cancel_background_work();
                                        stop_video_playback(media);
                                    }
                                }

                                // `kill_stray_video_process`: a previous player can outlive its
                                // stop (dropped handle or unconfirmed kill); end it before the new
                                // one takes the screen.
                                kill_stray_video_process();

                                let video_process = start_hover_video_playback(
                                    &path,
                                    pos_x,
                                    pos_y,
                                    media_width,
                                    media_height,
                                    0.0,
                                    false,
                                    current_video_volume(),
                                    // `subtitle = None`: hover shows the player's own default track
                                    // (`SubtitleStreams::chosen` = first stream recorded at probe),
                                    // so any relaunch reaches the same track; only a pin remembers
                                    // its own (`next_subtitle`).
                                    None,
                                    // `kind`: `Some(MediaType::Model)` for a model (f3d viewer);
                                    // `None` asks the media on screen's kind (see `f3d_player`).
                                    show_is_model.then_some(MediaType::Model),
                                );
                                let pid = video_process
                                    .as_ref()
                                    .map(|player| player.id())
                                    .unwrap_or(0);

                                current_video_path = Some(path.clone());
                                video_pos = (pos_x, pos_y, media_width, media_height);
                                let _ = ensure_video_window_topmost(
                                    pos_x,
                                    pos_y,
                                    media_width,
                                    media_height,
                                );

                                let mut data = media_data;
                                data.video_process = video_process;

                                if pid != 0 {
                                    // `PendingLoad` for a starting player:
                                    // `spinner_delay: Duration::ZERO` so the spinner is due on the
                                    // first tick -- the player's window is a process away and
                                    // nothing under the spinner can arrive sooner (see
                                    // `spinner_due`).
                                    video_start = Some(VideoStart {
                                        media: data,
                                        path: path.clone(),
                                        pid,
                                        started: Instant::now(),
                                        hosted:
                                            hover_film_host::the_hover_player_was_begun_in_the_host(
                                                pid,
                                            ),
                                        fell_back: false,
                                    });
                                    pending_load = Some(PendingLoad {
                                        generation: current_generation,
                                        hide_epoch: hidden_epoch(),
                                        path: path.clone(),
                                        started: Instant::now(),
                                        pos_x,
                                        pos_y,
                                        width: media_width as u32,
                                        height: media_height as u32,
                                        room,
                                        spinner_shown: false,
                                        spinner_delay: Duration::ZERO,
                                        spinner_pos: (spinner_x, spinner_y),
                                        spinner_side,
                                        placement: show_placement,
                                        hover_chrome_bar: show_chrome_bar,
                                        hover_info_panel: show_info_panel.clone(),
                                        upgrade: false,
                                        awaiting_engine: false,
                                        engine_drawn: false,
                                    });
                                } else if let Ok(mut current) = CURRENT_MEDIA.lock() {
                                    // Player failed to start (pid 0): keep only the placeholder
                                    // media in `CURRENT_MEDIA`, arm no `VideoStart`/`PendingLoad`;
                                    // nothing of this app's is shown for it.
                                    *current = Some(data);
                                }
                            } else {
                                video_pos = (pos_x, pos_y, media_width, media_height);
                                // `should_start == false`: a player is already running for this
                                // file, or a model is kept warm.
                                //
                                // A warm model (`hover_film_host::the_warm_model_is_back`) is
                                // re-shown in its host at `video_pos`, not relaunched; hide this
                                // window in the same tick so there is no spinner between the two
                                // hovers.
                                let back = show_is_model
                                    && hover_film_host::the_warm_model_is_back(
                                        &path,
                                        hover_film_host::the_hover_box_as_a_region(video_pos),
                                    );
                                if back {
                                    note_pin_trace!("hover window hidden for a warm model");
                                    let _ = ShowWindow(hwnd, SW_HIDE);
                                }
                                let _ = ensure_video_window_topmost(
                                    pos_x,
                                    pos_y,
                                    media_width,
                                    media_height,
                                );
                            }
                        }
                    } else {
                        // Everything else loads asynchronously through this app's loaders (images,
                        // text, archives, audio, engine pages, native video).
                        if current_video_path.is_some() {
                            if let Ok(mut media_guard) = CURRENT_MEDIA.lock() {
                                if let Some(ref mut media) = *media_guard {
                                    media.cancel_background_work();
                                    stop_video_playback(media);
                                }
                            }
                            current_video_path = None;
                            video_pos = (0, 0, 0, 0);
                        }

                        // A non-engine preview is drawn here: hide any engine (webview) window
                        // still up before this one goes up.
                        if engine_kind_of(&path).is_none() {
                            webview_preview::hide();
                        }

                        if let Some(cancel) = pending_load_cancel.take() {
                            cancel.store(true, Ordering::Release);
                        }
                        if !upgrading {
                            if let Ok(mut media_guard) = CURRENT_MEDIA.lock() {
                                if let Some(ref mut media) = *media_guard {
                                    media.cancel_background_work();
                                    // Non-upgrade: stop what is being replaced before dropping it.
                                    // A sound's player is this process's own and this thread's
                                    // alone, so dropping the media without `stop_video_playback`
                                    // lets it play on with nothing able to stop it.
                                    //
                                    // GOTCHA: the message drain keeps only the newest hover message
                                    // (`latest_preview_msg = Some(other)`), so a keyboard preview's
                                    // `Hide` + `Show` pair never reaches the hide road.
                                    stop_video_playback(media);
                                }
                                // Clear immediately so old pixels never flash while the new target
                                // is decoded.
                                *media_guard = None;
                            }
                            let _ = ShowWindow(hwnd, SW_HIDE);
                        }

                        // Queue the background load; the spinner follows once `spinner_due` says
                        // the wait is worth showing.
                        current_generation += 1;
                        let gen = current_generation;
                        let load_cancel = Arc::new(AtomicBool::new(false));
                        pending_load_cancel = Some(Arc::clone(&load_cancel));
                        pending_load = Some(PendingLoad {
                            generation: gen,
                            hide_epoch: hidden_epoch(),
                            path: path.clone(),
                            started: Instant::now(),
                            pos_x,
                            pos_y,
                            width: preview_w,
                            height: preview_h,
                            room,
                            spinner_shown: false,
                            spinner_delay: load_spinner_delay(),
                            spinner_pos: (spinner_x, spinner_y),
                            spinner_side,
                            placement: show_placement,
                            hover_chrome_bar: show_chrome_bar,
                            hover_info_panel: show_info_panel.clone(),
                            upgrade: upgrading,
                            awaiting_engine: false,
                            engine_drawn: false,
                        });

                        queue_load_request(
                            &load_request_slot,
                            LoadRequest {
                                generation: gen,
                                path,
                                max_width: load_width,
                                max_height: load_height,
                                preview_scale: load_preview_scale,
                                dpi: show_dpi,
                                screen_height: show_screen_height,
                                cancel: Arc::clone(&load_cancel),
                            },
                        );
                    }
                } else if show_requested {
                    // Show/ShowKeyboard had no layout/path: treat as Hide so stale async loads
                    // cannot resurrect old previews.
                    hover_chrome::clear();
                    current_generation += 1;
                    pending_load = None;
                    clear_load_request(&load_request_slot);
                    if let Some(cancel) = pending_load_cancel.take() {
                        cancel.store(true, Ordering::Release);
                    }

                    let _ = ShowWindow(hwnd, SW_HIDE);
                    webview_preview::hide();

                    if let Ok(mut current) = CURRENT_MEDIA.lock() {
                        if let Some(ref mut media) = *current {
                            media.cancel_background_work();
                            stop_video_playback(media);
                        }
                        *current = None;
                    }
                    current_video_path = None;
                    video_pos = (0, 0, 0, 0);
                    let _ = session.on_hide();
                    note_the_shown_hover(None);
                    page_render_pending = None;
                }
            } else if refresh_requested {
                render_layered_preview(hwnd);
            }

            // Ctrl+C copies the selection: persistent Info Panel first (its selection is the most
            // recent the reader made), else the text preview. Polled because the preview never
            // takes focus; the `GetAsyncKeyState` just-pressed bit is read once, so the first ask
            // consumes it. Select All is also a chord (`Ctrl`+`A`, polled above) and a menu item.
            if pin_info_panel::copy_requested() {
                pin_info_panel::copy_selection();
            } else if text_preview_copy_requested() {
                copy_text_preview(hwnd);
            }

            // Page-wait cap is read against the hover on screen, not remembered: a render that
            // outlived its hover is dropped from `page_render_pending` here and its page stays in
            // the engine cache (Office tier and render engine alike).
            let shown_path = session.shown_path().map(Path::to_path_buf);

            // Wait age (against `OFFICE_RENDER_WAIT_SECS`) and whether the wait is on an engine at
            // all.
            let (waited, awaiting_engine) = pending_load
                .as_ref()
                .map(|pl| {
                    (
                        pl.started.elapsed() >= Duration::from_secs(OFFICE_RENDER_WAIT_SECS),
                        pl.awaiting_engine,
                    )
                })
                .unwrap_or((false, false));

            let render_wait = page_render_pending.as_ref().map(|(path, generation)| {
                *generation == current_generation && shown_path.as_deref() == Some(path.as_path())
            });

            // A request for a hover that has gone is no longer waited for: the engine keeps the
            // page and the next hover reads it. A wait the hover on screen is still in is left
            // standing.
            if render_wait == Some(false) {
                page_render_pending = None;
            }

            // End a detached viewer process once its standalone pin closes; keep it alive while
            // `repin_owed` still owes a repin.
            detach_open::settle(repin_owed.is_some());

            // Cap reached (`waited && awaiting_engine`): end the wait with the failure mark
            // (`take_the_wait_as_failed`) and drop the pending render request. The engine render
            // keeps running and caches its page for the next hover; only the engine itself can
            // report a real render failure (remembered per file).
            //
            // WHY read the wait, not the request: an engine answers a file once, so a hover whose
            // request was folded into one in flight has no request left; a request-based cap would
            // leave its spinner up for good (see `awaiting_engine`).
            if waited && awaiting_engine {
                page_render_pending = None;
                // Cap is the loop giving up, not the engine answering: `take_the_wait_as_failed`
                // ends the wait as every failure does; a page still coming stays cached for the
                // next hover.
                take_the_wait_as_failed(hwnd, &mut pending_load);
                if let Some(cancel) = pending_load_cancel.take() {
                    cancel.store(true, Ordering::Release);
                }
            }

            // Publish the pointer hold region from a key rather than every paint: the window moves
            // when a frame installs and the Explorer hook reads the region each tick. Key =
            // (showing, pending_load, pinned, generation, pinned window box); a slow heartbeat
            // (`POINTER_HOLD_HEARTBEAT_MS`) plus immediate publish on key change avoids per-tick
            // locks and `GetWindowRect`.
            let hold_key = (
                session.is_showing(),
                pending_load.is_some(),
                pinned(),
                current_generation,
                // The pinned window box is in the key so a carry/resize under a still hand is
                // published on the tick that sees it, not at the heartbeat an otherwise idle tick
                // would sleep out (see `the_wait_a_tick_takes`).
                pinned_window_box().map(|(window, _, _)| window),
            );
            let heartbeat_due =
                last_hold_publish.elapsed() >= Duration::from_millis(POINTER_HOLD_HEARTBEAT_MS);
            // Heartbeat skips an empty screen whose hold is already clear (`IsWindowVisible` +
            // clear would find nothing).
            if hold_key != last_hold_key
                || (heartbeat_due && !(nothing_of_ours_is_on_screen && pointer_hold_is_clear()))
            {
                publish_pointer_hold(hwnd);
                last_hold_publish = Instant::now();
                last_hold_key = hold_key;
            }

            // Fire a deferred hover-preview hide (1 frame, `DEFERRED_PREVIEW_HIDE_DELAY`) once its
            // deadline passes.
            pin_lifecycle::poll_deferred_preview_hide(Instant::now());

            // Keep the hover's chrome bar on whatever window the hover shows in; hide it when the
            // hover goes or a pin/take-up or custom preview takes the screen.
            hover_chrome::sync();

            if !session.is_showing() && pending_load.is_none() {
                // Idle wait (`nothing_on_screen`): wait on the preview channel
                // (`wait_preview_channel`) for up to `IDLE_WAIT_MS`, so a hover is answered on
                // arrival and the interval is only a ceiling on polled work/window-message wake
                // latency; input wakes the wait at once, so a drag never queues behind it.
                let mut wait_ms = wait_before_the_next_tick(true, false, pinned());
                // A repin's synthetic hover fires on the tick after the pin ends: wake at
                // `FRAME_WAIT_MS`, not the idle wait.
                if repin_owed.is_some() {
                    wait_ms = wait_ms.min(FRAME_WAIT_MS);
                }
                if custom_preview::is_settling() {
                    wait_ms = wait_ms.min(FRAME_WAIT_MS);
                }
                if let Some(rem) = pin_lifecycle::deferred_preview_hide_remaining_ms(Instant::now())
                {
                    wait_ms = wait_ms.min(rem);
                }
                // The idle surface release (`IDLE_SURFACES_AFTER`, 5 s) owes its own deadline: cap
                // the wait at its remaining time so GDI surfaces are returned promptly while
                // `screen_empty_since` is pending.
                if let Some(since) = screen_empty_since.filter(|_| !idle_surfaces_given_back) {
                    let remaining = IDLE_SURFACES_AFTER.saturating_sub(since.elapsed());
                    wait_ms = wait_ms.min(remaining.as_millis().max(1) as u64);
                }
                carried_preview_msg = wait_preview_channel(&rx, wait_ms);
            } else {
                // On-screen wait band comes from `wait_before_the_next_tick` (frame cadence when
                // moving, static channel wait otherwise, shorter pinned static ceiling); input
                // wakes the wait at once (see `wait_preview_channel`).
                //
                // Reclassify when a wait ended, generation moved, or pin state changed: set
                // `media_dynamic_hint` so a newly installed animation does not wait for the
                // `STATIC_MEDIA_REFRESH_MS` backstop.
                let tick_has_wait = pending_load.is_some()
                    || pin_load.is_some()
                    || pin_walk_wait.is_some()
                    || video_start.is_some()
                    || first_frame_wait.is_some();
                if (tick_had_wait && !tick_has_wait)
                    || current_generation != tick_generation
                    || pinned() != tick_pinned
                {
                    media_dynamic_hint = true;
                }
                // Wheel travel (`pin_zoom_in_flight`) is animated: keep the frame cadence while it
                // lasts; the tick after it lands drops back to the normal wait.
                let travelling = pin_zoom_in_flight();
                // Pan (`pin_is_panning`): picture moving inside its window; pace by display frames,
                // not pointer reports (a 1000 Hz mouse would otherwise compose a band per sample;
                // see `a_pan_owes_a_repaint`).
                let panning = pin_is_panning();
                // Volume glide (`pin_volume_is_moving`) and FPS glide (`pin_fps_is_moving`) are
                // animated: keep the frame cadence. The pin's static wait is 50 ms
                // (`STATIC_PIN_WAIT_MS`) vs `FRAME_WAIT_MS` 16 ms, so the glide would step coarser.
                let moving = media_dynamic_hint
                    || tick_has_wait
                    || travelling
                    || panning
                    || pin_volume_is_moving()
                    || pin_fps_is_moving();
                // A question out on another thread or in an engine folder keeps the short pinned
                // cadence while pending: relayout, swap hold for a player's first frame, video
                // probe, page render.
                let pending = pin_relayout.is_some()
                    || pin_swap_hold.is_some()
                    || video_probe.is_some()
                    || page_render_pending.is_some()
                    // Grace deadlines the next tick must return for: `pin_front_owed`,
                    // `cold_promote_owed`, `repin_owed`.
                    || pin_front_owed.is_some()
                    || cold_promote_owed.is_some()
                    || repin_owed.is_some();
                // Idle pin: nothing moving/pending and `the_pin_asks_the_pointer()` false ->
                // `the_wait_a_tick_takes` sleeps at `STATIC_PIN_IDLE_WAIT_MS` (1.5 s) instead of
                // the 50 ms pinned cadence (e.g. detached windows).
                let mut wait_ms = the_wait_a_tick_takes(
                    wait_before_the_next_tick(false, moving, pinned()),
                    moving,
                    pinned(),
                    pending,
                    pinned() && !moving && !pending && the_pin_asks_the_pointer(),
                );
                if custom_preview::is_settling() {
                    wait_ms = wait_ms.min(FRAME_WAIT_MS);
                }
                if let Some(rem) = pin_lifecycle::deferred_preview_hide_remaining_ms(Instant::now())
                {
                    wait_ms = wait_ms.min(rem);
                }
                // Travel/pan wait is paced by the compositor (`wait_for_the_compositor`):
                // `DwmFlush` returns at the display period (6.94 ms at 144 Hz) vs 27.8 ms for a
                // `FRAME_WAIT_MS` sleep. For a pan the flush also blocks pointer input, so queued
                // moves coalesce to where the hand is now.
                carried_preview_msg = if travelling || panning {
                    wait_for_the_compositor(&rx, wait_ms)
                } else {
                    wait_preview_channel(&rx, wait_ms)
                };
            }
        }

        // Tear down the bubble HWND before exiting so no popup window leaks.
        pin_lifecycle::flush_deferred_preview_hide();
        let _ = destroy_pin_bubble();

        // Loop exit = process ending (`RUNNING` false or tray shutdown): clear `RUNNING` and wake
        // the pin watchdog, no-activate monitor and pin planner instead of letting them time out or
        // block forever.
        RUNNING.store(false, Ordering::SeqCst);
        super::tick::wake_pin_watchdog();
        super::ffplay_window::wake_noactivate_monitor();
        super::pin_walk::stop_the_pin_planner();

        // Stop the loader worker: set cancel, clear the request slot, notify the condvar, join.
        if let Some(cancel) = pending_load_cancel.take() {
            cancel.store(true, Ordering::Release);
        }
        clear_load_request(&load_request_slot);
        let (_, cvar) = &*load_request_slot;
        cvar.notify_all();
        let _ = load_worker.join();
    }
}

/// Step a card marquee by one repaint and return its offset: 0 when absent or fitted
/// (`audio_preview::NameScroll`).
///
/// Name and facts line are two `NameScroll`s stepped by this function: same speed and end holds,
/// different text and measured room.
fn step_the_marquee(scroll: &mut Option<audio_preview::NameScroll>, cadence: Duration) -> i32 {
    match scroll {
        Some(scroll) => {
            scroll.advance(Instant::now(), cadence);
            scroll.offset()
        }
        None => 0,
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct ConfigReloadDiff {
    video_volume_changed: bool,
    audio_volume_changed: bool,
    text_font_scale_changed: Option<u32>,
    pin_always_on_top_changed: bool,
    scales_changed: bool,
    /// Whether a pixel-affecting metadata family (`formats::metadata::Settings::pixel_key`:
    /// exif/xmp/icc) changed: the old frame's cache key is stale, so the hover is replayed.
    metadata_changed: bool,
    /// Whether a hover presentation setting moved (`hover_chrome_bar`, `hover_info_mode`,
    /// `hover_chrome_transparency`, `hover_info_panel_*`): the hover's chrome/layout changes, so
    /// the hover on screen is replayed.
    hover_presentation_changed: bool,
    /// Whether `language` changed: `lang::sync_to` has re-resolved this process's table and the UI
    /// is drawn again (`PreviewMessage::Refresh`); a detached viewer only hears of the change here.
    /// An unchanged setting is a no-op.
    language_changed: bool,
    after_scales: HoverScales,
}

/// Reload `CONFIG` from disk (poisoned lock recovered via `into_inner`) and report live-applicable
/// diffs. `pdf_full_mode` reloads with the rest but is not a live diff: it is read at a pin's
/// take-up/end only, never applied under a standing pin (see `the_pinned_document_is_full`).
fn reload_config_for_event_loop() -> ConfigReloadDiff {
    reload_config_under(&CONFIG)
}

/// `reload_config_for_event_loop` against a caller-provided lock: `CONFIG` in production, a
/// test-owned lock for poison recovery (see
/// `reload_config_detects_live_diffs_and_recovers_from_poisoned_lock`). GOTCHA: poisoning the
/// shared `CONFIG` would make every later test in the binary answer `PoisonError`.
fn reload_config_under(config: &Mutex<crate::config::config::AppConfig>) -> ConfigReloadDiff {
    let mut config = config.lock().unwrap_or_else(|e| e.into_inner());
    let before_language = config.language.clone();
    let before_text_font = config.text_font_scale_percent;
    let before_topmost = pin_always_on_top_for(&config);
    let before_metadata = crate::formats::metadata::Settings::of(&config).pixel_key();
    let before_hover_presentation = (
        config.hover_info_mode,
        config.hover_chrome_bar,
        crate::config::config::sanitize_hover_chrome_transparency(config.hover_chrome_transparency),
        config.hover_info_panel_persist_in_pin_mode,
        config.hover_info_panel_position,
        config.hover_info_panel_horizontal,
        config.hover_info_panel_vertical,
    );
    let before_scales = (
        HoverScales::of(&config),
        config.text_scale,
        config.audio_scale,
    );

    let (video_volume_changed, audio_volume_changed) =
        config.reload_from_disk_keeping_our_own_levels();

    let after_text_font = config.text_font_scale_percent;
    let after_topmost = pin_always_on_top_for(&config);
    let after_metadata = crate::formats::metadata::Settings::of(&config).pixel_key();
    let after_hover_presentation = (
        config.hover_info_mode,
        config.hover_chrome_bar,
        crate::config::config::sanitize_hover_chrome_transparency(config.hover_chrome_transparency),
        config.hover_info_panel_persist_in_pin_mode,
        config.hover_info_panel_position,
        config.hover_info_panel_horizontal,
        config.hover_info_panel_vertical,
    );
    let after_hover_scales = HoverScales::of(&config);
    let after_scales = (after_hover_scales, config.text_scale, config.audio_scale);
    // Re-resolve language from this process's snapshot: the tray's store is already updated; a
    // detached viewer's store is its own and only hears of the change here. Unchanged setting =
    // no-op.
    crate::lang::sync_to(&config.language);
    let language_changed = config.language != before_language;

    ConfigReloadDiff {
        video_volume_changed,
        audio_volume_changed,
        text_font_scale_changed: (after_text_font != before_text_font).then_some(after_text_font),
        pin_always_on_top_changed: after_topmost != before_topmost,
        scales_changed: after_scales != before_scales,
        metadata_changed: after_metadata != before_metadata,
        hover_presentation_changed: after_hover_presentation != before_hover_presentation,
        language_changed,
        after_scales: after_hover_scales,
    }
}

unsafe fn apply_pin_topmost_change(hwnd: HWND) {
    // Detached window: latch the effective answer now so a later `Shared Across Windows` off keeps
    // the current value (see `pin_always_on_top_for`) instead of reverting to the detach-time
    // answer.
    if crate::app::detach::is_detached() {
        crate::app::detach::remember_the_detached_windows_always_on_top(pin_always_on_top());
    }
    place_the_pin_where_the_setting_names();
    pin_film_host::the_button_follows_the_setting();
    // `Always On Top` never removes the taskbar button; both settings keep one (see
    // `the_button_follows_the_setting`).
    show_pin_taskbar();
    place_pinned_siblings();
    settle_pinned_mpv_ontop();
    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
    render_layered_preview(hwnd);
    settle_the_pin_after_the_setting_moved();
}

unsafe fn apply_config_reload_diff(
    diff: ConfigReloadDiff,
    hwnd: HWND,
    latest_preview_msg: &mut Option<PreviewMessage>,
    session: &mut HoverSession,
) {
    // Kept engines (Office render, hover webview, PDF viewer) wait on idle deadlines, not polls:
    // wake them so a moved TTL/away setting is re-read.
    crate::engines::office_render::wake();
    webview_preview::wake();
    crate::engines::pdf_viewer::wake();

    if diff.video_volume_changed {
        tray_volume_moved(false);
    }
    if diff.audio_volume_changed {
        tray_volume_moved(true);
    }
    if let Some(percent) = diff.text_font_scale_changed {
        redraw_pinned_page(hwnd, Some(percent));
    }
    if diff.pin_always_on_top_changed && pinned() {
        if pin_always_on_top() || !pin_update_move_to_top() {
            PIN_FRONT_OWED.store(false, Ordering::SeqCst);
        }
        apply_pin_topmost_change(hwnd);
    }
    if let Some(replay) = session.on_config_changed(
        diff.scales_changed || diff.metadata_changed,
        diff.after_scales,
        pinned(),
    ) {
        if latest_preview_msg.is_none() {
            *latest_preview_msg = Some(replay);
        }
    }
    // Replay a hover when its chrome bar / verbosity / language / metadata settings moved, so the
    // bar and the opaque-bar media box are built from the new settings (facts carry the translated
    // kind and enabled metadata rows). A pin keeps its own chrome; its `pin_info_mode` is refreshed
    // via `Refresh`.
    if (diff.hover_presentation_changed || diff.language_changed || diff.metadata_changed)
        && !pinned()
        && latest_preview_msg.is_none()
    {
        if let Some(show) = session.current_show().clone() {
            *latest_preview_msg = Some(show);
        }
    }
    // A standing pin keeps its caption chrome, but the persisted Info Panel follows hover settings
    // (position, columns, persistence, verbosity): replay `Refresh` so the pin repaints and
    // refreshes panel facts.
    if diff.hover_presentation_changed && pinned() && latest_preview_msg.is_none() {
        *latest_preview_msg = Some(PreviewMessage::Refresh);
    }
    // Language moved: every label in this process (pin chrome, menus, cards, hover chrome) must
    // repaint. Same road the tray's `set_language` takes with `Refresh` after `ConfigChanged`
    // (`src/shell/tray/commands/setters.rs::set_language`); a hand-edited `config.ini` reaches a
    // detached viewer only here.
    if diff.language_changed && latest_preview_msg.is_none() {
        *latest_preview_msg = Some(PreviewMessage::Refresh);
    }
}

fn publish_current_preview_hover() {
    let preview_hover = cursor_preview_hover();
    crate::app::seam::publish_preview_under_the_pointer(preview_hover.any());
    crate::app::seam::publish_preview_cursor_hover(preview_hover);
}

/// Whether the tick's newest message is already a hover (`Show`/`ShowKeyboard`); a synthetic hover
/// would be its twin.
fn latest_is_a_hover(message: &Option<PreviewMessage>) -> bool {
    matches!(
        message,
        Some(PreviewMessage::Show(..) | PreviewMessage::ShowKeyboard(..))
    )
}

/// Apply a cold press's synthetic hover only when raised and when the tick's newest message is not
/// already a hover; otherwise leave the newest message (including a `Hide`) untouched.
fn apply_synthetic_show(latest: &mut Option<PreviewMessage>, synthetic: Option<PreviewMessage>) {
    if let Some(synthetic) = synthetic {
        if !latest_is_a_hover(latest) {
            *latest = Some(synthetic);
        }
    }
}

/// Whether a cold press raises a synthetic hover for `path`: true iff the hover on screen is not
/// already `path` (`shown != Some(path)`). No mode/gate check here; the caller gates.
fn a_cold_press_raises_a_synthetic_hover(shown: Option<&Path>, path: &Path) -> bool {
    shown != Some(path)
}

/// Owed cold-press promotion: `(path, pressed_at, Option<bool> carried repin mode)` (see
/// `cold_promote_owed`).
type ColdPromoteOwed = Option<(PathBuf, Instant, Option<bool>)>;

/// Whether the hook's stray-player sweep may end the recorded player: only when nothing of this
/// preview is using one -- no hover showing, no load or player start in flight, no pin, no take-up
/// in flight.
fn a_stray_player_may_be_killed(
    preview_is_showing: bool,
    load_in_hand: bool,
    player_starting: bool,
    pinned: bool,
    take_up_in_flight: bool,
) -> bool {
    !(preview_is_showing || load_in_hand || player_starting || pinned || take_up_in_flight)
}

/// Whether a held-back video first frame is still for this generation
/// (`FirstFrameWait::generation`).
fn a_first_frame_is_still_coming(wait: Option<&FirstFrameWait>, generation: u64) -> bool {
    wait.is_some_and(|wait| wait.generation == generation)
}

/// Whether a pin-key press on `path` matches a cold promotion already owed while `path` is the
/// hover on screen: keep waiting for that hover to settle instead of superseding onto the cold
/// road.
fn the_press_keeps_its_owed_cold_promotion(
    owed: &ColdPromoteOwed,
    shown: Option<&Path>,
    path: &Path,
) -> bool {
    owed.as_ref()
        .is_some_and(|(owed_path, _, _)| owed_path == path)
        && shown == Some(path)
}

/// Publish whether a cold press is owed a promotion, for the hook's held-back one-shot hide (see
/// `COLD_PIN_PROMOTION_OWED`).
fn note_cold_promote_owed(cold_promote_owed: &ColdPromoteOwed) {
    crate::app::seam::publish_cold_pin_promotion_owed(cold_promote_owed.is_some());
}

/// Replace the owed cold promotion and publish its state.
fn set_cold_promote_owed(cold_promote_owed: &mut ColdPromoteOwed, owed: ColdPromoteOwed) {
    *cold_promote_owed = owed;
    note_cold_promote_owed(cold_promote_owed);
}

/// Whether a load answer is abandoned (hide moved epoch or pointer left the item), except a load
/// answering an owed cold press: kept so its frame installs for the promotion; only the hover
/// reveal is suppressed.
fn a_load_is_abandoned(
    hide_epoch_moved: bool,
    pointer_left: bool,
    answers_owed_cold_press: bool,
) -> bool {
    !answers_owed_cold_press && (hide_epoch_moved || pointer_left)
}

/// Hold a page-shaped answer not consumed by a cold wait for the hover: only when `cold_answer` was
/// not this cold pin's, no newer message is in hand and no page is already held. One choke point
/// for the three page doors.
fn note_a_page_ready(
    page_ready: &mut Option<(PathBuf, u64, bool)>,
    cold_answer: ColdPinAnswer,
    latest_preview_msg: &Option<PreviewMessage>,
    path: PathBuf,
    generation: u64,
    ok: bool,
) {
    if !cold_answer.answered() && latest_preview_msg.is_none() && page_ready.is_none() {
        *page_ready = Some((path, generation, ok));
    }
}

/// Take a deferred cold pin's answer and, if it raised a window, record the arrival (band hold +
/// front debt) through one choke point; every answer door goes through here (see
/// `take_a_cold_pins_answer`, `note_the_pin_arrived`).
#[allow(clippy::too_many_arguments)] // One parameter per reading the cold answer already takes.
fn answer_a_cold_wait(
    hwnd: HWND,
    path: &Path,
    ok: bool,
    generation: u64,
    waiting: &mut Option<PathBuf>,
    load: &mut Option<PinLoad>,
    request: &mut Option<PreviewMessage>,
    pin_front_owed: &mut Option<PinFrontOwed>,
) -> ColdPinAnswer {
    let cold_answer = take_a_cold_pins_answer(hwnd, path, ok, generation, waiting, load, request);
    if cold_answer.raised() {
        note_the_pin_arrived(pin_front_owed);
    }
    cold_answer
}

/// Arrival debt from `pressed`: `until` = long press band (`A_PRESS_BAND_IS_HELD_FOR`),
/// `band_until` = press grace (`PIN_RAISE_GRACE`), `arriving: true` (see `PinFrontOwed`).
fn the_arrival_debt_at(pressed: Instant, listing: HWND) -> PinFrontOwed {
    PinFrontOwed {
        until: pressed + A_PRESS_BAND_IS_HELD_FOR,
        band_until: pressed + PIN_RAISE_GRACE,
        listing,
        arriving: true,
    }
}

/// Whether an engine page reveal makes the pin's first window (`!has_a_real_pin_window`): it is an
/// arrival and retakes the hold/debt; a reveal over a standing pin window is a swap.
fn a_revealed_page_is_an_arrival(has_a_real_pin_window: bool) -> bool {
    !has_a_real_pin_window
}

/// Whether `owed` is an arrival hold still running (`arriving && now < until`, see
/// `A_PRESS_BAND_IS_HELD_FOR`).
fn a_pin_is_still_arriving(owed: Option<&PinFrontOwed>, now: Instant) -> bool {
    owed.is_some_and(|owed| owed.arriving && now < owed.until)
}

/// Debt from a pick's press: `PIN_RAISE_GRACE` from `pressed`, except that a live arrival hold
/// keeps its longer `until` (`a_pin_is_still_arriving`) while `band_until` still uses the pick's
/// grace. A pick must not shorten an arrival hold: the click activating the listing lands after the
/// raise (see `PinFrontOwed`).
fn the_picks_press_debt_at(
    pressed: Instant,
    listing: HWND,
    prior: Option<PinFrontOwed>,
) -> PinFrontOwed {
    let grace = pressed + PIN_RAISE_GRACE;
    match prior {
        Some(owed) if a_pin_is_still_arriving(Some(&owed), pressed) => PinFrontOwed {
            until: owed.until.max(grace),
            band_until: grace,
            listing,
            arriving: true,
        },
        _ => PinFrontOwed {
            until: grace,
            band_until: grace,
            listing,
            arriving: false,
        },
    }
}

/// A `PinNoPick` press ends any front debt, arrival hold included: the hold covers only the press
/// that raised the pin; `lower_pinned_preview` then puts the pin behind the pressed window.
fn a_no_pick_press_ends_the_front_owed(pin_front_owed: &mut Option<PinFrontOwed>) {
    *pin_front_owed = None;
}

/// An arriving pin (hover take-up, cold take-up that raised a window, or a page reveal that is its
/// first window) holds the band and owes the front: `raise_pinned_preview(pinned_window(), true)`,
/// then an arrival debt on the long clock (`the_arrival_debt_at`).
///
/// WHY: a middle press activates the listing after the raise; a `Space` take-up is no click.
/// `Always On Top` pins own their band already.
fn note_the_pin_arrived(pin_front_owed: &mut Option<PinFrontOwed>) {
    unsafe { raise_pinned_preview(pinned_window(), true) };
    let pressed = Instant::now();
    // Listing the press landed in: asked via `the_listing_a_take_up_was_pressed_in` (foreground
    // unless ours/empty -> pin).
    let listing = the_listing_a_take_up_was_pressed_in(pinned_window());
    let owed = the_arrival_debt_at(pressed, listing);
    note_pin_trace!(
        "take-up holds the band for the arrival's long clock, listing {}",
        pin_trace::window_name(listing)
    );
    *pin_front_owed = Some(owed);
}

#[cfg(test)]
mod pin_arrival_tests {
    use super::*;

    /// Arrival debt: front owed on `A_PRESS_BAND_IS_HELD_FOR`, band returned on `PIN_RAISE_GRACE`;
    /// both start at `pressed`.
    #[test]
    fn an_arriving_pin_holds_the_band_for_the_long_clock_and_gives_it_back_on_the_grace() {
        let pressed = Instant::now();
        let listing = HWND(ptr::null_mut());
        let owed = the_arrival_debt_at(pressed, listing);

        assert_eq!(owed.until, pressed + A_PRESS_BAND_IS_HELD_FOR);
        assert_eq!(owed.band_until, pressed + PIN_RAISE_GRACE);
        assert!(owed.listing == listing);
        assert!(
            owed.arriving,
            "and the debt is the arrival hold every road reads as one"
        );
    }

    /// A page revealed as the pin's first window begins the arrival again (hold + fresh debt) even
    /// past the take-up's long clock; a page over a standing pin window is a swap and keeps the
    /// pick's debt.
    #[test]
    fn a_revealed_page_begins_the_arrival_only_when_no_pin_window_stands() {
        assert!(
            a_revealed_page_is_an_arrival(false),
            "a reveal with no pin window of its own makes the pin's first window"
        );
        assert!(
            !a_revealed_page_is_an_arrival(true),
            "a reveal over a standing pin window is a swap, not an arrival"
        );

        let listing = HWND(ptr::null_mut());
        let taken_up = Instant::now();
        let revealed = taken_up + A_PRESS_BAND_IS_HELD_FOR + Duration::from_millis(1);
        let take_up_debt = the_arrival_debt_at(taken_up, listing);
        let revealed_debt = the_arrival_debt_at(revealed, listing);
        assert!(
            !a_pin_is_still_arriving(Some(&take_up_debt), revealed),
            "the take-up's arrival clock has run out by a page revealed late"
        );
        assert!(
            a_pin_is_still_arriving(Some(&revealed_debt), revealed),
            "and the arrival debt begun at the reveal is live from that moment"
        );
        assert_eq!(
            revealed_debt.until,
            revealed + A_PRESS_BAND_IS_HELD_FOR,
            "on the same long arrival clock the take-up began"
        );
    }

    /// A pick's press inside a live arrival hold keeps the arrival's `until` (`arriving: true`)
    /// while using its own grace for `band_until`; after the hold ends it is a plain pick debt.
    /// Prevents shortening the band across the listing activation click.
    #[test]
    fn a_picks_press_does_not_shorten_an_arrivals_hold() {
        let pressed = Instant::now();
        let listing = HWND(ptr::null_mut());
        let arrival = the_arrival_debt_at(pressed, listing);

        let picked_inside_the_hold =
            the_picks_press_debt_at(pressed + PIN_RAISE_GRACE, listing, Some(arrival));
        assert_eq!(
            picked_inside_the_hold.until, arrival.until,
            "the arrival's long clock is not cut down to a pick's grace"
        );
        assert!(
            picked_inside_the_hold.arriving,
            "and the debt is still the arrival hold"
        );
        assert_eq!(
            picked_inside_the_hold.band_until,
            pressed + PIN_RAISE_GRACE + PIN_RAISE_GRACE,
            "while the band keeps the new press's own grace"
        );

        let after_the_hold = arrival.until + Duration::from_millis(1);
        let picked_after = the_picks_press_debt_at(after_the_hold, listing, Some(arrival));
        assert_eq!(
            picked_after.until,
            after_the_hold + PIN_RAISE_GRACE,
            "a pick after the arrival hold has ended starts its own grace"
        );
        assert!(
            !picked_after.arriving,
            "and it is a pick's debt rather than an arrival's"
        );
    }

    /// A `PinNoPick` press ends a live arrival hold too: the hold covers the press that raised the
    /// pin, not the user's next click in the listing, so the debt is cleared and
    /// `lower_pinned_preview` lowers the pin.
    #[test]
    fn a_no_pick_press_ends_an_arrivals_hold() {
        let pressed = Instant::now();
        let listing = HWND(ptr::null_mut());
        let arrival = the_arrival_debt_at(pressed, listing);

        assert!(
            a_pin_is_still_arriving(Some(&arrival), pressed + PIN_RAISE_GRACE),
            "the arrival hold is live inside its long clock"
        );

        let mut owed = Some(arrival);
        a_no_pick_press_ends_the_front_owed(&mut owed);
        assert!(
            owed.is_none(),
            "a press that names no file ends the arrival's debt, so the pin goes behind the listing"
        );

        let picks = PinFrontOwed {
            until: pressed + PIN_RAISE_GRACE,
            band_until: pressed + PIN_RAISE_GRACE,
            listing,
            arriving: false,
        };
        let mut owed = Some(picks);
        a_no_pick_press_ends_the_front_owed(&mut owed);
        assert!(
            owed.is_none(),
            "and a pick's own grace is ended the same way"
        );
    }
}

#[cfg(test)]
mod synthetic_hover_tests {
    use super::*;

    /// A cold press's synthetic hover is kept over other tick messages (`Hide`, `ConfigChanged`,
    /// `Refresh`) unless the tick already has a hover; `latest_is_a_hover` is the guard.
    #[test]
    fn a_synthetic_hover_is_kept_unless_the_tick_already_has_a_hover() {
        let path = std::path::PathBuf::from("listing/a file.png");
        let show = PreviewMessage::Show(path.clone(), 10, 20, None);
        let keyboard = PreviewMessage::ShowKeyboard(path, 10, 20, 1, 2, None, false);

        assert!(!latest_is_a_hover(&None));
        assert!(!latest_is_a_hover(&Some(PreviewMessage::Hide)));
        assert!(!latest_is_a_hover(&Some(PreviewMessage::Refresh)));
        assert!(latest_is_a_hover(&Some(show)));
        assert!(latest_is_a_hover(&Some(keyboard)));
    }

    /// An absent synthetic hover does not swallow a hook `Hide`: `apply_synthetic_show` only writes
    /// when `Some`.
    #[test]
    fn a_pending_hide_survives_an_absent_synthetic_hover() {
        let mut latest = Some(PreviewMessage::Hide);
        apply_synthetic_show(&mut latest, None);
        assert!(matches!(latest, Some(PreviewMessage::Hide)));
    }

    /// A synthetic hover overrides a stale `Hide` on the same tick.
    #[test]
    fn a_synthetic_hover_overrides_a_pending_hide() {
        let path = std::path::PathBuf::from("listing/a file.png");
        let synthetic = PreviewMessage::Show(path.clone(), 10, 20, None);
        let mut latest = Some(PreviewMessage::Hide);
        apply_synthetic_show(&mut latest, Some(synthetic));
        assert!(matches!(latest, Some(PreviewMessage::Show(ref p, ..)) if *p == path));
    }

    /// A synthetic hover never replaces an existing hover.
    #[test]
    fn a_synthetic_hover_keeps_an_existing_hover() {
        let path = std::path::PathBuf::from("listing/a file.png");
        let existing = PreviewMessage::Show(path.clone(), 10, 20, None);
        let synthetic =
            PreviewMessage::Show(std::path::PathBuf::from("listing/other.png"), 30, 40, None);
        let mut latest = Some(existing);
        apply_synthetic_show(&mut latest, Some(synthetic));
        assert!(matches!(latest, Some(PreviewMessage::Show(ref p, ..)) if *p == path));
    }

    /// A synthetic hover fills an empty tick.
    #[test]
    fn a_synthetic_hover_fills_an_empty_tick() {
        let path = std::path::PathBuf::from("listing/a file.png");
        let synthetic = PreviewMessage::Show(path.clone(), 10, 20, None);
        let mut latest = None;
        apply_synthetic_show(&mut latest, Some(synthetic));
        assert!(matches!(latest, Some(PreviewMessage::Show(ref p, ..)) if *p == path));
    }

    /// A cold press takes the synthetic road unless the hover on screen is already that file's. The
    /// predicate takes no mode/gate (`Both` with the hover gate off reaches it as `PinOnly` does);
    /// another file's hover is replaced.
    #[test]
    fn a_cold_press_with_nothing_on_screen_always_takes_the_synthetic_road() {
        let path = std::path::PathBuf::from("listing/a film.mp4");
        let other = std::path::PathBuf::from("listing/another film.mp4");
        assert!(a_cold_press_raises_a_synthetic_hover(None, &path));
        assert!(!a_cold_press_raises_a_synthetic_hover(Some(&path), &path));
        assert!(a_cold_press_raises_a_synthetic_hover(Some(&other), &path));
    }

    /// A press on the file a cold press already owes keeps that owed promotion (the synthetic hover
    /// is still settling: video probe/first frame, engine page); superseding would take the cold
    /// road's centred box. Another file, a gone hover, or no ask owed supersedes as before.
    #[test]
    fn a_press_on_the_file_a_cold_press_already_owes_keeps_its_owed_promotion() {
        let path = std::path::PathBuf::from("listing/a film.mp4");
        let other = std::path::PathBuf::from("listing/another film.mp4");
        let owed: ColdPromoteOwed = Some((path.clone(), Instant::now(), None));

        assert!(
            the_press_keeps_its_owed_cold_promotion(&owed, Some(path.as_path()), &path),
            "the same file still on screen keeps the ask the hover is settling"
        );
        assert!(
            !the_press_keeps_its_owed_cold_promotion(&owed, Some(other.as_path()), &path),
            "a press over another file supersedes the old ask"
        );
        assert!(
            !the_press_keeps_its_owed_cold_promotion(&owed, None, &path),
            "a hover that has gone does not keep the ask"
        );
        assert!(
            !the_press_keeps_its_owed_cold_promotion(&None, Some(path.as_path()), &path),
            "nothing owed is nothing kept"
        );
        assert!(
            !the_press_keeps_its_owed_cold_promotion(
                &Some((other.clone(), Instant::now(), None)),
                Some(path.as_path()),
                &path
            ),
            "an ask owed on another file is not this press's"
        );
    }

    /// A player the preview is using is not a stray: the hook's sweep fires while its hover session
    /// knows nothing (every synthetic hover in solo pin mode), so a showing preview, load, player
    /// start, pin or take-up blocks it.
    #[test]
    fn a_stray_player_is_killed_only_when_no_preview_is_using_one() {
        assert!(a_stray_player_may_be_killed(
            false, false, false, false, false
        ));
        for (showing, load, starting, pinned, take_up) in [
            (true, false, false, false, false),
            (false, true, false, false, false),
            (false, false, true, false, false),
            (false, false, false, true, false),
            (false, false, false, false, true),
        ] {
            assert!(
                !a_stray_player_may_be_killed(showing, load, starting, pinned, take_up),
                "a player in use is not stray (showing {showing}, load {load}, starting {starting}, \
                 pinned {pinned}, take-up {take_up})"
            );
        }
    }

    /// A first-frame wait belongs only to the current hover generation; an older wait cannot hold a
    /// pin back.
    #[test]
    fn only_the_current_hovers_first_frame_wait_holds_a_pin_back() {
        let wait = FirstFrameWait {
            generation: 7,
            epoch: 0,
            pos: (0, 0),
        };
        assert!(a_first_frame_is_still_coming(Some(&wait), 7));
        assert!(!a_first_frame_is_still_coming(Some(&wait), 8));
        assert!(!a_first_frame_is_still_coming(None, 7));
    }

    /// An owed cold press keeps its frame wanted because the hook drops its held-back hide: the
    /// hide count stays equal (`a_hide_moved_the_epoch` false) so the reveal matches; a hide that
    /// ran moves it and drops the frame.
    #[test]
    fn an_owed_cold_press_keeps_its_frame_wanted_while_the_hook_hide_is_dropped() {
        assert!(!a_hide_moved_the_epoch(7, 7));
        assert!(a_hide_moved_the_epoch(8, 7));
    }

    /// A load answering an owed cold press is kept past hide/pointer leave (`a_load_is_abandoned`
    /// false); an ordinary hover load is abandoned exactly when the epoch moved or the pointer
    /// left.
    #[test]
    fn an_owed_cold_press_keeps_its_load_past_a_hide_or_pointer_leave() {
        for (hide_epoch_moved, pointer_left) in
            [(false, false), (true, false), (false, true), (true, true)]
        {
            assert!(
                !a_load_is_abandoned(hide_epoch_moved, pointer_left, true),
                "a load answering an owed cold press is kept (epoch moved {hide_epoch_moved}, \
                 pointer left {pointer_left})"
            );
            assert_eq!(
                a_load_is_abandoned(hide_epoch_moved, pointer_left, false),
                hide_epoch_moved || pointer_left,
                "an ordinary hover load is abandoned exactly when the hide moved the epoch \
                 or the pointer left"
            );
        }
    }
}

#[cfg(test)]
mod config_reload_tests {
    use super::*;
    use crate::config::config::{ConfigFolderOfItsOwn, PreviewScale};

    #[test]
    fn reload_config_detects_live_diffs_and_recovers_from_poisoned_lock() {
        let _folder = ConfigFolderOfItsOwn::take();

        // The poisoned lock is this test's own, not the shared `CONFIG`: poisoning `CONFIG` made
        // every later test in the binary answer `PoisonError` (see `reload_config_under`).
        let config = std::sync::Arc::new(Mutex::new(crate::config::config::AppConfig::load()));

        // Seed initial state in the lock and on disk.
        {
            let mut cfg = config.lock().unwrap_or_else(|e| e.into_inner());
            cfg.text_font_scale_percent = 100;
            cfg.pin_always_on_top = true;
            cfg.pdf_full_mode = true;
            cfg.preview_scale = PreviewScale::Percent(100);
            cfg.save();
        }

        // Write updated values to disk only (simulates another process).
        let mut disk_cfg = config.lock().unwrap_or_else(|e| e.into_inner()).clone();
        disk_cfg.text_font_scale_percent = 150;
        disk_cfg.pin_always_on_top = false;
        disk_cfg.pdf_full_mode = false;
        disk_cfg.preview_scale = PreviewScale::Percent(50);
        disk_cfg.save();

        // Poison the lock to exercise recovery instead of a silent drop.
        let poisoning = std::sync::Arc::clone(&config);
        let _ = std::thread::spawn(move || {
            let _guard = poisoning.lock().unwrap_or_else(|e| e.into_inner());
            panic!("intentional poison for reload recovery test");
        })
        .join();
        assert!(
            config.is_poisoned(),
            "the lock the reload is handed should be poisoned"
        );

        let diff = reload_config_under(&config);
        assert_eq!(diff.text_font_scale_changed, Some(150));
        assert!(diff.pin_always_on_top_changed);
        assert!(diff.scales_changed);

        // The lock holds the reloaded values.
        let reloaded = config.lock().unwrap_or_else(|e| e.into_inner()).clone();
        assert_eq!(reloaded.text_font_scale_percent, 150);
        assert!(!reloaded.pin_always_on_top);
        assert!(!reloaded.pdf_full_mode);
        assert_eq!(reloaded.preview_scale, PreviewScale::Percent(50));
    }

    /// A detached window follows a global `pin_always_on_top` flip only when
    /// `Shared Across Windows` is on; with the row off its remembered value stands. Toggling the
    /// row itself moves the effective value when they differ.
    #[test]
    fn a_detached_window_follows_the_setting_only_when_affect_detached_window_is_on() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let _folder = ConfigFolderOfItsOwn::take();

        struct AWindowOfItsOwnNoLonger;
        impl Drop for AWindowOfItsOwnNoLonger {
            fn drop(&mut self) {
                crate::app::detach::forget_this_window_is_its_own();
            }
        }
        crate::app::detach::this_window_is_its_own();
        let _flipped = AWindowOfItsOwnNoLonger;

        let settings = |affect: bool, global: bool| crate::config::config::AppConfig {
            pin_always_on_top: global,
            pin_always_on_top_affect_detached_window: affect,
            ..crate::config::config::AppConfig::default()
        };
        let reload = |local: bool,
                      in_memory: crate::config::config::AppConfig,
                      on_disk: crate::config::config::AppConfig| {
            crate::app::detach::remember_the_detached_windows_always_on_top(local);
            on_disk.save();
            let config = std::sync::Arc::new(Mutex::new(in_memory));
            let diff = reload_config_under(&config);
            let reloaded = config.lock().unwrap_or_else(|e| e.into_inner()).clone();
            (diff, reloaded)
        };

        // Row off: a global flip leaves the effective value unchanged.
        let (diff, reloaded) = reload(false, settings(false, true), settings(false, false));
        assert!(
            !diff.pin_always_on_top_changed,
            "a detached window with Shared Across Windows off ignores a global flip"
        );
        assert!(
            !reloaded.pin_always_on_top,
            "while its copy of the setting moved"
        );
        assert!(!pin_always_on_top_for(&reloaded));

        // Row on: the same flip reaches the detached window.
        let (diff, reloaded) = reload(false, settings(true, true), settings(true, false));
        assert!(
            diff.pin_always_on_top_changed,
            "with Shared Across Windows on the global flip reaches the detached window"
        );
        assert!(!reloaded.pin_always_on_top);
        assert!(!pin_always_on_top_for(&reloaded));

        // Row toggle moves the effective value when the global setting and the window's stored
        // answer differ.
        let (diff, reloaded) = reload(false, settings(false, true), settings(true, true));
        assert!(
            diff.pin_always_on_top_changed,
            "switching Shared Across Windows on brings the global answer to a window that differs"
        );
        assert!(reloaded.pin_always_on_top_affect_detached_window);
        assert!(pin_always_on_top_for(&reloaded));

        let (diff, reloaded) = reload(false, settings(true, true), settings(false, true));
        assert!(
            diff.pin_always_on_top_changed,
            "and switching it off returns the window to its own stored answer"
        );
        assert!(!reloaded.pin_always_on_top_affect_detached_window);
        assert!(!pin_always_on_top_for(&reloaded));
    }

    /// `pdf_full_mode` is where a pin's mode starts, not a live change under a standing pin. A
    /// reload finding it off (tray toggle: `CONFIG` + disk already off; external edit: `CONFIG`
    /// stale, file off) updates the process's copy and leaves the standing pin's mode and a noted
    /// next-take-up mode untouched. The next pin reads it at a pin's end
    /// (`forget_the_pins_document_mode`) and at a take-up with no pin standing.
    #[test]
    fn a_full_mode_change_reaches_the_next_pin_and_leaves_a_standing_one_alone() {
        let _folder = ConfigFolderOfItsOwn::take();
        let setting_was = crate::config::snapshot().pdf_full_mode;
        let fact_was = the_pinned_document_is_full();
        clear_the_next_pins_document_mode();

        let hwnd = HWND(0x1000 as *mut _);
        let mut latest_preview_msg: Option<PreviewMessage> = None;
        let mut session = HoverSession::new(current_hover_scales());

        // In-process shape: `CONFIG` and disk already off, as the tray toggle leaves them.
        {
            let mut cfg = CONFIG.lock().unwrap_or_else(|e| e.into_inner());
            cfg.pdf_full_mode = false;
            cfg.save();
        }
        set_the_pins_document_full(true);
        note_the_next_pins_document_mode(true);

        let diff = reload_config_for_event_loop();
        // SAFETY: the dummy `hwnd` is never dereferenced -- this reload reports no diff that
        // touches a window, so `apply_config_reload_diff` only updates in-hand state.
        unsafe { apply_config_reload_diff(diff, hwnd, &mut latest_preview_msg, &mut session) };
        assert!(
            the_pinned_document_is_full(),
            "the standing pin keeps the mode it was taken up in"
        );
        assert!(
            the_next_take_ups_document_mode(),
            "and a mode noted for a take-up in flight is not given back by the row"
        );
        assert!(
            !crate::config::snapshot().pdf_full_mode,
            "while this process's copy of the setting holds the value the reload found"
        );

        // A pin ending re-reads the setting and a take-up with no pin standing starts from it: only
        // the next pin sees the row.
        clear_the_next_pins_document_mode();
        forget_the_pins_document_mode();
        assert!(
            !the_pinned_document_is_full(),
            "the pin's mode put back where no pin stands is the setting as it now reads"
        );
        assert!(
            !the_next_take_ups_document_mode(),
            "and the next take-up starts as the page the setting names"
        );

        // External-edit shape, reversed: `CONFIG` stale at off, disk on -> next pin starts whole,
        // standing pin keeps its page.
        {
            let mut cfg = CONFIG.lock().unwrap_or_else(|e| e.into_inner());
            cfg.pdf_full_mode = false;
        }
        {
            let mut disk_cfg = crate::config::snapshot();
            disk_cfg.pdf_full_mode = true;
            disk_cfg.save();
        }
        set_the_pins_document_full(false);

        let diff = reload_config_for_event_loop();
        // SAFETY: as above -- the dummy handle rides a diff with nothing to place.
        unsafe { apply_config_reload_diff(diff, hwnd, &mut latest_preview_msg, &mut session) };
        assert!(
            !the_pinned_document_is_full(),
            "the standing pin keeps its page however the setting now reads"
        );
        assert!(
            the_next_take_ups_document_mode(),
            "and the next take-up starts whole at the setting's new value"
        );

        forget_the_pins_document_mode();
        assert!(
            the_pinned_document_is_full(),
            "and a pin ending reads the setting back into the mode the next pin starts from"
        );

        clear_the_next_pins_document_mode();
        set_the_pins_document_full(fact_was);
        {
            let mut cfg = CONFIG.lock().unwrap_or_else(|e| e.into_inner());
            cfg.pdf_full_mode = setting_was;
            cfg.save();
        }
    }

    /// A fresh document pin in a solo pin mode starts as the single fast page unless
    /// `Solo Pin Mode` is on. Solo gates (`AppConfig::only_a_hand_invoked_pin_is_available`):
    /// `Both` with hover gate off + pin gate standing, or `PinOnly` with pin gate standing. A
    /// standing pin's menu mode note still forces whole. Outside the gates: `Full Mode` decides.
    #[test]
    fn a_fresh_document_pin_in_solo_pin_mode_starts_as_the_page_unless_solo_pin_mode_is_on() {
        use crate::config::config::PreviewMode;

        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let _folder = ConfigFolderOfItsOwn::take();
        let was = crate::config::snapshot();
        let fact_was = the_pinned_document_is_full();
        clear_the_next_pins_document_mode();
        assert!(
            !pinned(),
            "no pin stands, so a take-up below starts a fresh pin rather than keeping one's mode"
        );

        let set =
            |mode: PreviewMode, preview_enabled: bool, pin_enabled: bool, solo_pin_mode: bool| {
                let mut cfg = CONFIG.lock().unwrap_or_else(|e| e.into_inner());
                cfg.preview_mode = mode;
                cfg.preview_enabled = preview_enabled;
                cfg.pin_enabled = pin_enabled;
                cfg.solo_pin_mode = solo_pin_mode;
                cfg.pdf_full_mode = true;
            };

        // Both + Enable Preview off + pin gate standing = solo pin mode: fresh pin starts as the
        // single page.
        set(PreviewMode::Both, false, true, false);
        forget_the_pins_document_mode();
        assert!(!the_pinned_document_is_full());
        assert!(!the_next_take_ups_document_mode());
        begin_a_take_up();
        assert!(
            !the_pinned_document_is_full(),
            "a fresh pin in Both Mode with the hover gate off starts as the single page"
        );

        // A pin's own menu ask (`note_the_next_pins_document_mode(true)`) still starts whole with
        // Solo Pin Mode off.
        note_the_next_pins_document_mode(true);
        begin_a_take_up();
        assert!(
            the_pinned_document_is_full(),
            "a pin's own menu ask to switch whole still takes it whole with Full Mode in Solo Pin Mode off"
        );
        clear_the_next_pins_document_mode();

        // `Full Mode in Solo Pin Mode` on: `Full Mode` decides as before.
        set(PreviewMode::Both, false, true, true);
        forget_the_pins_document_mode();
        assert!(the_pinned_document_is_full());
        assert!(the_next_take_ups_document_mode());
        begin_a_take_up();
        assert!(
            the_pinned_document_is_full(),
            "Full Mode in Solo Pin Mode on keeps the previous Full Mode start"
        );

        // `PinOnly` with pin gate standing is the other solo pin mode.
        set(PreviewMode::PinOnly, true, true, false);
        forget_the_pins_document_mode();
        assert!(!the_pinned_document_is_full());
        assert!(!the_next_take_ups_document_mode());
        begin_a_take_up();
        assert!(
            !the_pinned_document_is_full(),
            "Pin Mode Only pins start as the single page with Full Mode in Solo Pin Mode off"
        );

        // Outside solo gates (Both + hover gate standing): `Full Mode` decides a fresh pin as
        // before.
        set(PreviewMode::Both, true, true, false);
        forget_the_pins_document_mode();
        assert!(the_pinned_document_is_full());
        begin_a_take_up();
        assert!(
            the_pinned_document_is_full(),
            "outside solo pin mode Full Mode decides a fresh pin as it always did"
        );

        clear_the_next_pins_document_mode();
        set_the_pins_document_full(fact_was);
        {
            let mut cfg = CONFIG.lock().unwrap_or_else(|e| e.into_inner());
            cfg.preview_mode = was.preview_mode;
            cfg.preview_enabled = was.preview_enabled;
            cfg.pin_enabled = was.pin_enabled;
            cfg.solo_pin_mode = was.solo_pin_mode;
            cfg.pdf_full_mode = was.pdf_full_mode;
            cfg.save();
        }
    }
}
