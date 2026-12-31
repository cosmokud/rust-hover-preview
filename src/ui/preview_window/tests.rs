use super::*;
use crate::app::seam::{PIN_BUBBLE_HWND, PIN_MENU_HWND};
use crate::config::config::{PinNavFileTypes, DEFAULT_FONT_SCALE_PERCENT};
use std::cell::Cell;
// `VK_SPACE` maps to `PinCommand::TogglePlayback`; repeats are dropped
// (`src/ui/preview_window/window_proc.rs::pinned_key_down_command`: a held Space returns None)
// and Win+Space still yields `TogglePlayback`
// (`src/ui/preview_window/window_proc.rs::pinned_key_message_command`), unlike the Win+arrow chords.
use windows::Win32::UI::Input::KeyboardAndMouse::VK_SPACE;
// Input for the ignored probes: real `SendInput` (`src/ui/preview_window/tests/probes.rs::send_inputs`)
// because a drag is a sequence of moves delivered to whatever window is under the pointer.
// `send_pointer_to`, `send_left_button`, `send_pin_key` and `send_a_key` are its callers.
use windows::Win32::UI::Input::KeyboardAndMouse::{
    SendInput, INPUT, INPUT_0, INPUT_TYPE, MOUSEEVENTF_ABSOLUTE, MOUSEEVENTF_LEFTDOWN,
    MOUSEEVENTF_LEFTUP, MOUSEEVENTF_MOVE, MOUSEINPUT, MOUSE_EVENT_FLAGS,
};
// Window creation, ex-style layering and teardown for `a_window_of_the_suite` and its test.
use windows::Win32::Foundation::HINSTANCE;
use windows::Win32::UI::WindowsAndMessaging::{
    DestroyWindow, GetLayeredWindowAttributes, SetLayeredWindowAttributes,
    LAYERED_WINDOW_ATTRIBUTES_FLAGS, LWA_ALPHA, WINDOW_EX_STYLE, WINDOW_STYLE,
};

/// Stand a local pin showing `path` for other modules' tests that ask what this process shows
/// (`src/ui/preview_window/requests.rs::a_local_preview_shows`); `None` takes the pin down.
pub(crate) fn stand_the_local_pin_showing(path: Option<&Path>) {
    match path {
        Some(path) => stand_pin(Some(PinnedPreview {
            path: path.to_path_buf(),
            ..PinnedPreview::for_test()
        })),
        None => stand_pin(None),
    }
}

/// Test display: 1000x800 at the origin.
fn bounds() -> ScreenBounds {
    ScreenBounds {
        left: 0,
        top: 0,
        right: 1000,
        bottom: 800,
    }
}

/// `RecordedPinWindow` standing at `box_` with pointer at its top-left, for press/drag tests;
/// `box_` is also the live `window_box` `begin_pin_drag` reads, never the pin's remembered box
/// (`src/ui/preview_window/pin_drag.rs::begin_pin_drag`).
fn a_window_at(box_: ScreenRegion) -> RecordedPinWindow {
    RecordedPinWindow::with(0x1000, Some((box_.0, box_.1)), Some(box_))
}

/// `RecordedPinWindow` for restore tests: records the window's foreground/caret calls instead of
/// acting on a real window (`restore_pin` with `PinRestore::Pressed` calls `pin_take_focus`).
fn a_restored_window() -> RecordedPinWindow {
    RecordedPinWindow::new(PREVIEW_HWND.load(Ordering::SeqCst))
}

/// Serializes tests that publish pointer state: `POINTER_ITEM_BOX` and `POINTER_HOLD_REGIONS` are
/// process-global, so concurrent tests answer each other's questions.
static POINTER_STAND_IN: Mutex<()> = Mutex::new(());

fn layout(pos_x: i32, pos_y: i32, width: u32, height: u32) -> PreviewLayout {
    PreviewLayout {
        pos_x,
        pos_y,
        max_width: width,
        max_height: height,
        preview_w: width,
        preview_h: height,
    }
}

/// DPI placement figures assume: 96 (100%), where `logical_px` returns physical pixels unchanged.
const TEST_DPI: u32 = 96;

/// UNIT: px. Screen height test text is drawn at = `TEXT_FONT_REFERENCE_HEIGHT` (1080), where
/// `TextMetrics::for_screen_height` scale is 1.0 at 100%
/// (`src/text/text_paint.rs::TextMetrics::for_screen_height`).
const TEST_SCREEN_HEIGHT: u32 = crate::text::text_paint::TEXT_FONT_REFERENCE_HEIGHT;

/// `avoiding_text` placement keeping the preview off item text `name` (`AvoidRegion::text`), with
/// the mouse-hover pointer standoff gap and optional `cursor` the ways out stay clear of.
fn placed(
    placement: PreviewLayout,
    media: (u32, u32),
    name: (i32, i32, i32, i32),
    cursor: Option<(i32, i32)>,
    bounds: ScreenBounds,
) -> PreviewLayout {
    placed_off(placement, media, AvoidRegion::text(name), cursor, bounds)
}

/// `placed` with an explicit `AvoidRegion` (`AvoidRegion::text` or `AvoidRegion::column`, which
/// `avoiding_text` treats differently).
fn placed_off(
    placement: PreviewLayout,
    media: (u32, u32),
    region: AvoidRegion,
    cursor: Option<(i32, i32)>,
    bounds: ScreenBounds,
) -> PreviewLayout {
    avoiding_text(
        placement,
        media,
        PreviewScale::Percent(100),
        Clearance {
            text: Some(region),
            gap: logical_px(TEST_DPI, POINTER_STANDOFF_PIXELS),
            cursor,
        },
        bounds,
        TEST_DPI,
    )
}

/// `HoverScales` at the app's default shares; a test about one scale overrides that field only.
fn hover_scales() -> HoverScales {
    HoverScales {
        picture: PreviewScale::Percent(DEFAULT_PREVIEW_SCALE_PERCENT),
        video: PreviewScale::Percent(DEFAULT_VIDEO_SCALE_PERCENT),
        animated: PreviewScale::Percent(DEFAULT_ANIMATED_SCALE_PERCENT),
        ebook: DEFAULT_EBOOK_SCALE,
        document: DEFAULT_DOCUMENT_SCALE,
        font: DEFAULT_FONT_SCALE,
        design: DEFAULT_DESIGN_SCALE,
        vector: DEFAULT_VECTOR_SCALE,
        model: DEFAULT_MODEL_SCALE,
    }
}

/// Write a minimal PNG (signature, IHDR 1x1 8-bit RGBA, IDAT, IEND, valid chunk CRCs); with
/// `animated`, an `acTL` chunk (and a filler `fcTL`) goes ahead of IDAT.
/// `src/formats/head.rs::png_is_animated` walks chunk headers only and tests for `acTL` before
/// `IDAT`/`IEND` (CRCs and pixels are never read), which is what separates the APNG and still
/// routes.
fn write_test_png(path: &Path, animated: bool) {
    let mut bytes = Vec::new();
    bytes.extend_from_slice(&[0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A]);

    // IHDR: 1x1, 8-bit, colour type 6 (RGBA).
    push_png_chunk(
        &mut bytes,
        *b"IHDR",
        &[0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0],
    );

    if animated {
        // acTL: 2 frames, 0 plays. `png_is_animated` matches the chunk type only.
        push_png_chunk(&mut bytes, *b"acTL", &[0, 0, 0, 2, 0, 0, 0, 0]);
        // Filler `fcTL` body (28 bytes, not APNG's 26; nothing parses it — readers walk chunk
        // headers by length only).
        push_png_chunk(
            &mut bytes,
            *b"fcTL",
            &[
                0, 0, 0, 0, // APNG sequence_number 0
                0, 0, 0, 1, 0, 0, 0, 1, // width 1, height 1
                0, 0, 0, 0, 0, 0, // x offset 0, first half of y offset 0
                0, 0, 0, 1, 0, 0, 0, 1, // rest of y offset, delay 1/0, dispose 0, blend 1
                0, 0, // 2 bytes past APNG's 26-byte fcTL
            ],
        );
    }

    push_png_chunk(
        &mut bytes,
        *b"IDAT",
        &[0x78, 0x01, 0x63, 0x00, 0x00, 0x00, 0x02, 0x00, 0x01],
    );
    push_png_chunk(&mut bytes, *b"IEND", &[]);

    std::fs::write(path, bytes).expect("a written PNG");
}

/// Append one PNG chunk: big-endian body length, 4-byte type, body, big-endian CRC-32 of
/// type+body.
fn push_png_chunk(bytes: &mut Vec<u8>, kind: [u8; 4], body: &[u8]) {
    bytes.extend_from_slice(&(body.len() as u32).to_be_bytes());
    bytes.extend_from_slice(&kind);
    bytes.extend_from_slice(body);
    bytes.extend_from_slice(&crc32(&[&kind, body].concat()).to_be_bytes());
}

/// Standard CRC-32 (reflected polynomial `0xEDB8_8320`, init/final xor `0xFFFF_FFFF`), table-less
/// byte loop; fixture use only.
fn crc32(bytes: &[u8]) -> u32 {
    let mut crc = 0xFFFF_FFFFu32;
    for byte in bytes {
        crc ^= *byte as u32;
        for _ in 0..8 {
            crc = if crc & 1 != 0 {
                (crc >> 1) ^ 0xEDB8_8320
            } else {
                crc >> 1
            };
        }
    }
    !crc
}

/// A pin standing a sound's card: the fields every sound-card question gates on
/// (`src/ui/preview_window/pin_lifecycle.rs::pin_shows_an_audio_card`: `!collapsed &&
/// !transport_bar && !overlay && frame == PinFrame::None`), read off the pin instead of the media
/// kind so no media is needed; also `hides_chrome = false`, `chrome = PinChrome::always()`,
/// `caption` = 0 for `Audio`.
fn sound_pin() -> PinnedPreview {
    let mut pin = PinnedPreview {
        overlay: false,
        hides_chrome: false,
        caption: pinned_caption_height(96, Some(MediaType::Audio)),
        content: (100, 100, 500, 300),
        ..PinnedPreview::for_test()
    };
    pin.chrome = PinChrome::always();
    pin.transport_bar = false;
    pin.frame = PinFrame::None;

    pin
}

/// Stands `pin_pause_video`/`pin_pause_audio` (`Pause on Minimize` under
/// `Preview Settings → Video → Pin Mode` and `Preview Settings → Audio → Pin Mode`) and forces
/// `normalize_volume = false`; restores all three on drop — the guard pattern (see
/// `CardFontSettings` in `src/ui/preview_window/tests/pin_cards.rs`).
///
/// Switches are set explicitly (callers pass the pair they exercise), never read off the machine.
/// `normalize_volume` is forced off because a measured gain reroutes any probed file to FFmpeg
/// (`src/ui/preview_window/audio_engine.rs::player_for_gain` / `playing_player`).
struct PausePreviewSettings {
    video: bool,
    audio: bool,
    normalize: bool,
}

impl PausePreviewSettings {
    /// Stand the two pause switches at `video`/`audio`, `normalize_volume` off; returns the
    /// previous settings for `Drop`.
    fn stood_at(video: bool, audio: bool) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = PausePreviewSettings {
            video: config.pin_pause_video,
            audio: config.pin_pause_audio,
            normalize: config.normalize_volume,
        };
        config.pin_pause_video = video;
        config.pin_pause_audio = audio;
        // A measured gain puts any probed file on FFmpeg's player (`playing_player`), so
        // normalization is forced off rather than left to the machine.
        config.normalize_volume = false;

        was
    }
}

impl Drop for PausePreviewSettings {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.pin_pause_video = self.video;
            config.pin_pause_audio = self.audio;
            config.normalize_volume = self.normalize;
        }
    }
}

/// Stands `config.pin_minimize_to` (`PinMinimizeTo::Bubble` | `Taskbar`, the minimize button's
/// target) and restores it on drop — the guard pattern (see `PausePreviewSettings`). One enum
/// field carries the whole menu radio state.
struct PinMinimizeToPutBack(PinMinimizeTo);

impl PinMinimizeToPutBack {
    fn put(target: PinMinimizeTo) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = config.pin_minimize_to;
        config.pin_minimize_to = target;

        Self(was)
    }
}

impl Drop for PinMinimizeToPutBack {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.pin_minimize_to = self.0;
        }
    }
}

/// Stands `pin_double_click_center` and `pin_double_click_reset_size` and restores them on drop —
/// the guard pattern (see `PausePreviewSettings`).
///
/// Both are stood because `pin_double_click_reset_size` is read only while
/// `pin_double_click_center` is on (`src/ui/preview_window/pin_input.rs::press_carries_the_pin`).
struct DoubleClickSettings {
    center: bool,
    reset: bool,
}

impl DoubleClickSettings {
    fn stood_at(center: bool, reset: bool) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = DoubleClickSettings {
            center: config.pin_double_click_center,
            reset: config.pin_double_click_reset_size,
        };
        config.pin_double_click_center = center;
        config.pin_double_click_reset_size = reset;

        was
    }
}

impl Drop for DoubleClickSettings {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.pin_double_click_center = self.center;
            config.pin_double_click_reset_size = self.reset;
        }
    }
}

/// Stands `config.pdf_full_mode` (`Preview Settings → Document → Pin Mode → Full Mode`) and the
/// standing pin's `PIN_DOCUMENT_FULL` (`set_the_pins_document_full`), restoring both on drop —
/// the guard pattern (see `PausePreviewSettings`).
///
/// The row decides whether a pinned PDF's band is Chromium's viewer or this app's single page
/// (`src/ui/preview_window/paint.rs::the_document_holds_the_band`), so a paint test must set both.
struct PdfFullMode(bool, bool);

impl PdfFullMode {
    fn stood_at(full: bool) -> Self {
        // Both layers: the config setting take-up reads, and the standing pin's own mode
        // (`PIN_DOCUMENT_FULL`), which paint asks via `the_pinned_document_is_full`
        // (`the_document_holds_the_band`).
        let pin_was = the_pinned_document_is_full();
        set_the_pins_document_full(full);
        if let Ok(mut config) = crate::CONFIG.lock() {
            let was = config.pdf_full_mode;
            config.pdf_full_mode = full;
            return Self(was, pin_was);
        }

        Self(full, pin_was)
    }
}

impl Drop for PdfFullMode {
    fn drop(&mut self) {
        set_the_pins_document_full(self.1);
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.pdf_full_mode = self.0;
        }
    }
}

/// Stands `config.preview_scale` and restores it on drop (same guard pattern as
/// `DoubleClickSettings`); tests that ask for a size read it against this share.
struct PictureScale {
    was: PreviewScale,
}

impl PictureScale {
    fn stood_at(scale: PreviewScale) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = std::mem::replace(&mut config.preview_scale, scale);

        Self { was }
    }
}

impl Drop for PictureScale {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.preview_scale = self.was;
        }
    }
}

/// Overlay-chrome picture pin over `PinnedPreview::for_test()` defaults: `bound` = longest content
/// side, `content` and `chrome` as given; window box == media box.
/// GOTCHA: `zoom` stays the `for_test` default (`PinZoom::filling((0, 0, 100, 100))`, centre
/// `(50, 50)`) even when `content` is another box; callers assert the window box / `drawn` only.
fn overlay_pin(content: ScreenRegion, chrome: PinChrome) -> PinnedPreview {
    PinnedPreview {
        bound: Some((content.2 - content.0).max(content.3 - content.1).max(1)),
        content,
        chrome,
        ..PinnedPreview::for_test()
    }
}

/// `pin` with a settled `PinZoom` `scale` times its content, no pan, centred on `content`
/// (`PinZoom::still`); `scale > 1.0` leaves the picture larger than its window, the pan-able
/// state (`src/ui/preview_window/pin_input.rs::begin_pin_pan`).
fn with_pin_zoom(pin: PinnedPreview, scale: f32) -> PinnedPreview {
    let (width, height) = region_size(pin.content);

    PinnedPreview {
        zoom: Some(PinZoom::still(
            (width as f32 * scale, height as f32 * scale),
            (0.0, 0.0),
            centred_on(pin.content),
        )),
        ..pin
    }
}

fn edge(left: bool, top: bool, right: bool, bottom: bool) -> PinResize {
    PinResize {
        left,
        top,
        right,
        bottom,
    }
}

/// Display box every resize test drags inside (1200x900), passed as `PinSpace::room` unchanged;
/// `PinSpace::caption`/`transport` are separate fields used by `pinned_window_box_of` /
/// `content_box_of` (`src/ui/preview_window/pin_geometry.rs::resize_pinned_content`).
fn drag_room() -> ScreenBounds {
    ScreenBounds {
        left: 0,
        top: 0,
        right: 1200,
        bottom: 900,
    }
}

/// Media box from dragging `edge` of the 400x300 box `(400, 300, 800, 600)` (centred in
/// `drag_room()`), shaped frame, non-overlay (`dragged_from`).
fn dragged(edge: PinResize, dx: i32, dy: i32) -> ScreenRegion {
    dragged_from((400, 300, 800, 600), PinFrame::Shaped, edge, dx, dy)
}

fn dragged_from(
    content: ScreenRegion,
    frame: PinFrame,
    edge: PinResize,
    dx: i32,
    dy: i32,
) -> ScreenRegion {
    dragged_overlay(content, frame, edge, dx, dy, false)
}

/// Full drag helper: `overlay` selects chrome-over-media framing — `content_box_of` returns the
/// window box unchanged for overlay (window == media) and subtracts caption/transport otherwise
/// (see `PinSpace`, `src/ui/preview_window/pin_geometry.rs::resize_pinned_content`).
fn dragged_overlay(
    content: ScreenRegion,
    frame: PinFrame,
    edge: PinResize,
    dx: i32,
    dy: i32,
    overlay: bool,
) -> ScreenRegion {
    let window = resize_pinned_content(
        PinSpace {
            content,
            room: drag_room(),
            overlay,
            transport: false,
            // Caption for a non-sound kind (`None` -> `pinned_caption_height` = 30 logical px);
            // Audio has none.
            caption: pinned_caption_height(96, None),
        },
        edge,
        dx,
        dy,
        96,
        frame,
    );

    content_box_of(
        window,
        96,
        false,
        overlay,
        pinned_caption_height(96, None),
        0,
    )
}

/// Whether some thread holds the room (`the_room_to_itself`): set true on acquire, cleared in
/// `RoomToItself::drop`; pair with `THIS_THREAD_TOOK_THE_ROOM` to detect re-entry.
static THE_ROOM_IS_TAKEN: AtomicBool = AtomicBool::new(false);

/// Ledger of every window of the suite's own made and not yet put away, with the test that made
/// it: the count `the_room_to_itself` reads on acquire.
///
/// WHY not mutual exclusion alone: the flake was measured not to be two tests at once but a
/// suite window outliving its test — a real `1920` by `1080` window left on the desktop when a
/// test dropped its handle, which the window picker prefers (largest visible window of the
/// target pid; `src/ui/preview_window/ffplay_window.rs::enum_windows_callback`, and the suite is
/// one pid) over the smaller window the next test just made. The question is what the previous
/// holder left behind, not who else is inside.
///
/// Windows go in at `a_window_of_the_suite_kept_back_in` (every suite road funnels through it)
/// and out at `put_away_a_window_of_the_suite`. `the_room_to_itself` fails the next test with a
/// message naming the maker; `RoomToItself::drop` clears leftovers on unwind.
///
/// `SuiteWindow::hwnd` is `isize` because `HWND` is a raw pointer and the ledger is a shared
/// `static`.
static THE_WINDOWS_OF_THE_SUITE: Mutex<Vec<SuiteWindow>> = Mutex::new(Vec::new());

/// Name of the test that held the room before the current holder, for the tripwire message.
static THE_TEST_THAT_HELD_THE_ROOM: Mutex<Option<String>> = Mutex::new(None);

/// One window of the suite's own: its handle as `isize` (`HWND` is a raw pointer) and the test
/// that made it.
struct SuiteWindow {
    hwnd: isize,
    made_by: String,
}

/// Test name libtest gave this thread: libtest names each parallel test thread after the test,
/// so this is the test's own path; a single-threaded run answers `main` for all. That is why
/// the ledger records the maker at window creation and the tripwire names the test as the
/// suite named it, rather than claiming a holder it cannot know.
fn the_test_this_thread_is_running() -> String {
    std::thread::current().name().map_or_else(
        || String::from("a thread of the suite's own it did not name"),
        String::from,
    )
}

thread_local! {
    /// Whether *this* thread holds the room. `std::sync::Mutex` is not re-entrant, so a second
    /// take on the same thread would block forever; `the_room_to_itself` asserts on this flag
    /// (together with `THE_ROOM_IS_TAKEN`) before locking.
    static THIS_THREAD_TOOK_THE_ROOM: Cell<bool> = const { Cell::new(false) };
}

/// The room a window test takes to be alone in, held for the test body: one process, real
/// windows, one thumbnail record.
///
/// Process-global state shared by tests: the thumbnail record (`THUMBNAIL`, `SOURCE`, the
/// registration/unregistration counters in `src/ui/preview_window/pin_film_thumbnail.rs`),
/// `VIDEO_PID`/`VIDEO_HWND`, `CURRENT_MEDIA`, and process-lifetime threads looping while
/// `crate::RUNNING` is true (`src/ui/preview_window/tick.rs::spawn_pin_watchdog`,
/// `src/ui/preview_window/load_dispatch.rs::spawn_load_worker`,
/// `src/ui/preview_window/pin_walk.rs::spawn_pin_planner`). The window picker also prefers the
/// largest visible window of the target pid (`src/ui/preview_window/ffplay_window.rs::enum_windows_callback`), so a
/// leftover 1920x1080 stand-in beats the 320x240 window this test just made.
///
/// A test that stands a window up, paints one of the app's, enumerates the desktop's, or writes
/// any of those records takes the room on the first line of its body and holds it to the end.
/// Pure arithmetic tests take nothing and stay parallel.
///
/// INVARIANT: one lock behind the room (`src/ui/preview_window/pin_window.rs::PIN_TESTS_ONE_AT_A_TIME`);
/// a second mutex over the same state would let two tests each believe they are alone. This
/// wrapper adds the holder name, poison read-through (`into_inner`; the lock guards only test
/// order, not state) and the leftover-window tripwire.
///
/// INVARIANT: not re-entrant and never taken from a helper — a second take on a holding thread
/// would deadlock; it panics via `two_window_tests_at_once` instead. A helper receives the guard
/// from the test.
///
/// # Panics
///
/// If this thread is already inside the room (`two_window_tests_at_once`), or if the previous
/// holder left suite windows behind (`a_window_of_the_suite_outlived_its_test`; the leftovers
/// are destroyed before the panic).
pub(crate) fn the_room_to_itself() -> RoomToItself {
    // Asked before locking: a second take on the same thread would block forever on
    // `std::sync::Mutex`; this check costs nothing and names the case.
    let inside_and_it_is_this_thread =
        THE_ROOM_IS_TAKEN.load(Ordering::SeqCst) && THIS_THREAD_TOOK_THE_ROOM.with(Cell::get);
    assert!(
        !inside_and_it_is_this_thread,
        "{}",
        two_window_tests_at_once()
    );

    let _room = pin_window::PIN_TESTS_ONE_AT_A_TIME
        .lock()
        .unwrap_or_else(|held| held.into_inner());

    // The tripwire: what the previous holder left standing. Read with the room held and before
    // this test records itself as holder (`THE_TEST_THAT_HELD_THE_ROOM` still holds the previous
    // test, and nothing below is marked taken if this panics; the unwind drops the room guard).
    let left_behind = the_windows_of_the_suite_left_behind();
    if !left_behind.is_empty() {
        let message = a_window_of_the_suite_outlived_its_test(
            &left_behind,
            &the_test_that_held_the_room_last(),
        );
        // Report on this test and destroy the leftovers before panicking: left standing, they
        // would trip every later window test with the same message about an ended test.
        put_away_the_windows_left_behind(&left_behind);
        panic!("{message}");
    }
    THE_TEST_THAT_HELD_THE_ROOM
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .replace(the_test_this_thread_is_running());

    THE_ROOM_IS_TAKEN.store(true, Ordering::SeqCst);
    THIS_THREAD_TOOK_THE_ROOM.with(|inside| inside.set(true));

    RoomToItself { _room }
}

/// Guard returned by `the_room_to_itself`; held for the test body and released on scope exit,
/// including panic unwind (whose `Drop` also destroys leftover suite windows).
pub(crate) struct RoomToItself {
    /// The exclusion itself, never read: dropping the field releases the mutex. Rust runs
    /// `RoomToItself::drop` before dropping fields, so `THE_ROOM_IS_TAKEN` /
    /// `THIS_THREAD_TOOK_THE_ROOM` are cleared while the lock is still held — no test can see
    /// the room marked taken after release.
    _room: MutexGuard<'static, ()>,
}

impl Drop for RoomToItself {
    fn drop(&mut self) {
        // A test that panicked never reaches the put-away calls it still owed: destroy those
        // windows and clear the ledger while unwinding, so the failure stays its own and the next
        // test takes a clean room. A normal return that forgets a window is still caught by the
        // tripwire in `the_room_to_itself`.
        if std::thread::panicking() {
            let left_behind = the_windows_of_the_suite_left_behind();
            put_away_the_windows_left_behind(&left_behind);
        }
        THIS_THREAD_TOOK_THE_ROOM.with(|inside| inside.set(false));
        THE_ROOM_IS_TAKEN.store(false, Ordering::SeqCst);
    }
}

/// Destroy every window still in the ledger and clear it. Only for a test already unwinding or
/// the tripwire about to fail: a test whose body panics never reaches its put-away calls, and
/// leftovers would make the tripwire blame every later test for them (see
/// `THE_WINDOWS_OF_THE_SUITE`). A graceful return that forgets a window is caught, not cleared
/// here.
fn put_away_the_windows_left_behind(left_behind: &[SuiteWindow]) {
    for window in left_behind {
        // SAFETY: the window was made by `a_window_of_the_suite` and is still in the ledger.
        let _ = unsafe { DestroyWindow(HWND(window.hwnd as *mut core::ffi::c_void)) };
    }
    THE_WINDOWS_OF_THE_SUITE
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .clear();
}

/// Tripwire message for a second take on a thread already inside the room (two tests at once or
/// a re-entrant take; the room is not re-entrant and helpers must not take it).
fn two_window_tests_at_once() -> String {
    String::from(
        "two window tests are running at once, or one is taking the room to itself twice: the \
         room was asked for on a thread already inside it. The suite is one process with real \
         windows and one record of the thumbnail the Shell is drawing, so two of these at once is \
         two tests asserting about each other's windows. And this lock is not re-entrant: a helper \
         that takes the room from inside a test that holds it stands the suite still for ever \
         rather than failing here, so take it on the first line of the test's own body and hand the \
         guard to any helper that needs it.",
    )
}

/// Tripwire message for suite windows the previous holder left standing: names the previous
/// holder, the count, the makers and handles, and the put-away call that would have avoided it.
/// The caller destroys the leftovers before panicking, so later tests do not trip on the same
/// window.
fn a_window_of_the_suite_outlived_its_test(left_behind: &[SuiteWindow], previous: &str) -> String {
    let made_by: Vec<&str> = left_behind
        .iter()
        .map(|window| window.made_by.as_str())
        .collect();
    let handles: Vec<String> = left_behind
        .iter()
        .map(|window| format!("0x{:x}", window.hwnd))
        .collect();

    format!(
        "a window of the suite's own outlived the test that made it: {} still standing on the \
         desktop when this test took the room, and the test that held the room last was `{previous}`. \
         Made by {made_by:?}, at {handles:?}. Serialising the window tests does not answer this and \
         was measured not to: the flake is not two tests running at once, it is one of these left \
         behind — a real 1920 by 1080 window of the desktop's where a test dropped the handle \
         instead of destroying it — and the picker that chooses a film's source prefers the largest \
         window it can see, so the next test's smaller window loses to a dead test's. Put the window \
         away before the test that made it ends: \
         `preview_window::tests::put_away_a_window_of_the_suite(hwnd)`, which destroys the window \
         and takes it out of the count this tripwire reads. The caller destroys these leftovers \
         before panicking, so later window tests will not trip on them: no failure after this one \
         is this leak still standing. The test named above is still the one to fix. If the window \
         is meant to outlive the test rather than to be put away, say so here rather than leaving \
         it unsaid: no window is allowed to outlive its test today.",
        left_behind.len()
    )
}

/// Assert message for making a suite window without the room held by this thread
/// (`a_window_of_the_suite_kept_back_in`).
fn a_window_of_the_suite_outside_the_room() -> String {
    String::from(
        "a window of the suite's own was made outside the room to itself: the test that makes one \
         takes `the_room_to_itself` on the first line of its body, before anything touches the \
         desktop, the thumbnail record or a player. A window of the suite's own is a window of the \
         desktop's that outlives the test when its handle is dropped rather than destroyed, and the \
         picker that chooses the source prefers the largest window it can see, so one of these made \
         outside the room is handed to whichever test is next to enumerate the desktop — which is \
         two window tests asserting about each other's windows.",
    )
}

/// A window of the suite's own: made, shown, invisible (`WS_POPUP`, layered, alpha 0).
///
/// Tests asking the desktop about a window (z-order, visible/erase region, on-screen state) need
/// a window that IS on the desktop: one at a far-off-screen box (`NOWHERE`) has no visible
/// region to be asked about, and a never-shown window covers nothing. It must stay unseen and
/// never take the caret from the user's window.
///
/// Mechanics: `WS_EX_LAYERED` plus whole-window `LWA_ALPHA` 0
/// (`keep_a_window_of_the_suite_unseen`) makes the compositor draw nothing while
/// `IsWindowVisible` is true and z-order/visible region are real; `WS_EX_NOACTIVATE` +
/// `SW_SHOWNOACTIVATE` (`show_a_window_of_the_suite`) keep it from activating; `WS_EX_TOOLWINDOW`
/// keeps taskbar button and Alt+Tab entry out.
///
/// GOTCHA: it does not answer the hit test — a layered window at alpha 0 is skipped by
/// `WindowFromPoint`, which returns whatever is behind it. The one test that asks that gives the
/// app's menu window alpha 1/255 instead
/// (`src/ui/preview_window/tests/pin_menu.rs::a_standing_menu`).
///
/// GOTCHA: never create with `WS_VISIBLE` — a visible top-level window activates at creation
/// (activation, not the box, takes the keyboard); create hidden, apply unseen, show unactivated.
/// `tests/no_window_reaches_the_desktop.rs` scans test-module source for this.
///
/// `extra` is ORed on top of `WS_EX_LAYERED | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW` and the style
/// gets `WS_POPUP` (e.g. `WS_EX_TOPMOST` for a player stand-in).
/// `a_window_of_the_suite_of` takes an explicit `hinstance`; `a_window_of_the_suite_kept_back`
/// returns the window hidden for a caller that shows it itself.
///
/// GOTCHA: layered children (`WS_CHILD` + `WS_EX_LAYERED`) need the manifest's supportedOS
/// declaration — pre-Win8 semantics refuse them (error 87; see `build.rs` and
/// `src/ui/preview_window/pin_chrome_strips.rs::take_the_strips_up`). These suite windows are
/// top-level; a real pin window built in a test gets its layered strips the same way the app
/// does.
pub(super) unsafe fn a_window_of_the_suite(
    extra: WINDOW_EX_STYLE,
    class: PCWSTR,
    style: WINDOW_STYLE,
    box_: ScreenRegion,
) -> HWND {
    // SAFETY: the class is one this process registered, and the window is the caller's to put away
    // with `put_away_a_window_of_the_suite`.
    unsafe {
        a_window_of_the_suite_of(
            GetModuleHandleW(None)
                .expect("the module's own handle")
                .into(),
            extra,
            class,
            style,
            box_,
        )
    }
}

/// `a_window_of_the_suite` with an explicit `HINSTANCE` (the only caller passes the module
/// handle). The erase probe in `src/ui/preview_window/tests/pin_film_host_window.rs` registers a
/// class with its own `lpfnWndProc` in the module instance and calls
/// `a_window_of_the_suite_kept_back_in` with that handle.
pub(super) unsafe fn a_window_of_the_suite_of(
    hinstance: HINSTANCE,
    extra: WINDOW_EX_STYLE,
    class: PCWSTR,
    style: WINDOW_STYLE,
    box_: ScreenRegion,
) -> HWND {
    let hwnd = unsafe { a_window_of_the_suite_kept_back_in(hinstance, extra, class, style, box_) };
    // SAFETY: the window is the suite's own, and showing it unactivated is what puts it on the
    // desktop without taking the caret out of whatever the user is typing in.
    unsafe { show_a_window_of_the_suite(hwnd) };

    hwnd
}

/// `a_window_of_the_suite` before `show_a_window_of_the_suite`: hidden on return, for a test
/// that shows or places it itself (`src/ui/preview_window/tests/pin_menu.rs::a_standing_menu`,
/// `src/ui/preview_window/tests/probes.rs::stand_a_player_window`,
/// `src/ui/preview_window/tests/pin_zoom.rs`), so whenever it appears it is
/// already layered alpha 0 and non-activating.
pub(super) unsafe fn a_window_of_the_suite_kept_back(
    extra: WINDOW_EX_STYLE,
    class: PCWSTR,
    style: WINDOW_STYLE,
    box_: ScreenRegion,
) -> HWND {
    // SAFETY: the class is one this process registered, and the window is the caller's to put away
    // with `put_away_a_window_of_the_suite`.
    unsafe {
        a_window_of_the_suite_kept_back_in(
            GetModuleHandleW(None)
                .expect("the module's own handle")
                .into(),
            extra,
            class,
            style,
            box_,
        )
    }
}

/// The single road every window of the suite's own is made by: creates with `hinstance` and
/// `class`, hidden (`style | WS_POPUP`, never `WS_VISIBLE`), layered alpha 0
/// (`keep_a_window_of_the_suite_unseen`), recorded in `THE_WINDOWS_OF_THE_SUITE`, and returned
/// for the caller to show and put away.
///
/// `WS_POPUP` is forced: suite windows are top-level (a child cannot activate; children are made
/// by the test itself with `WS_CHILD`). The erase probe registers a custom class in the module
/// instance and calls this directly
/// (`src/ui/preview_window/tests/pin_film_host_window.rs::an_erase_is_clipped_out_of_a_childs_box_where_the_window_asks_it_to_be`).
///
/// CONTRACT: the caller holds the room on this thread and puts the window away with
/// `put_away_a_window_of_the_suite`; only that removes it from the ledger. A leftover window is
/// handed to the next desktop-enumerating test (see `THE_WINDOWS_OF_THE_SUITE`).
pub(super) unsafe fn a_window_of_the_suite_kept_back_in(
    hinstance: HINSTANCE,
    extra: WINDOW_EX_STYLE,
    class: PCWSTR,
    style: WINDOW_STYLE,
    box_: ScreenRegion,
) -> HWND {
    // Every suite window funnels through here and must already hold the room on this thread
    // (`THE_ROOM_IS_TAKEN` is process-wide and does not name the thread, so both flags are
    // checked). A suite window made outside the room can outlive its test and be picked as the
    // larger source by the next test's window enumeration.
    let this_test_holds_the_room =
        THE_ROOM_IS_TAKEN.load(Ordering::SeqCst) && THIS_THREAD_TOOK_THE_ROOM.with(Cell::get);
    assert!(
        this_test_holds_the_room,
        "{}",
        a_window_of_the_suite_outside_the_room()
    );
    // SAFETY: class is one this process registered, `hinstance` is its instance, and the box is a
    // caller-named screen rect with each axis clamped to >= 1 px.
    let hwnd = unsafe {
        CreateWindowExW(
            extra | WS_EX_LAYERED | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW,
            class,
            w!(""),
            style | WS_POPUP,
            box_.0,
            box_.1,
            (box_.2 - box_.0).max(1),
            (box_.3 - box_.1).max(1),
            None,
            None,
            hinstance,
            None,
        )
    }
    .expect("a window of the suite's own");
    // SAFETY: the window is this call's own, and the alpha is what makes it drawn as nothing.
    unsafe { keep_a_window_of_the_suite_unseen(hwnd) };
    // Into the ledger the tripwire reads: from here the making test owes this window to the next
    // test, and only `put_away_a_window_of_the_suite` takes it out. Written under the room this
    // call already asserted, so the ledger is one test's at a time.
    THE_WINDOWS_OF_THE_SUITE
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .push(SuiteWindow {
            hwnd: hwnd.0 as isize,
            made_by: the_test_this_thread_is_running(),
        });

    hwnd
}

/// Put a suite window away and remove it from `THE_WINDOWS_OF_THE_SUITE`; the road every test
/// with a suite window ends by.
///
/// WHY one road instead of `DestroyWindow`: dropping a handle leaves the window on the desktop,
/// and the window picker prefers the largest visible window of the process
/// (`src/ui/preview_window/ffplay_window.rs::enum_windows_callback`), so the next test's smaller
/// window loses to it. The ledger assert catches a put-away/make drift or a second put-away.
///
/// # Panics
///
/// If `hwnd` is not in the ledger — never made by `a_window_of_the_suite`,
/// `a_window_of_the_suite_of` or `a_window_of_the_suite_kept_back`, or already put away — or if
/// `DestroyWindow` fails.
pub(super) unsafe fn put_away_a_window_of_the_suite(hwnd: HWND) {
    let held = THE_WINDOWS_OF_THE_SUITE
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .iter()
        .position(|window| window.hwnd == hwnd.0 as isize);
    assert!(
        held.is_some(),
        "a window was put away down the road the suite's own windows are put away down, and the \
         ledger of the windows of the suite's own has no record of it: {:?} was either never made by \
         `a_window_of_the_suite`, `a_window_of_the_suite_of` or `a_window_of_the_suite_kept_back` — \
         in which case it is another window's to destroy — or it has already been put away, and this \
         is the second time. Either way the count the tripwire reads would be wrong from here on.",
        hwnd
    );
    // SAFETY: the window is one of the suite's own, still standing, and this is the call that takes it
    // off the desktop.
    unsafe { DestroyWindow(hwnd) }.expect("a window of the suite's own goes");
    // Taken out after a successful destroy, not before: a failed destroy leaves the window
    // standing, and the ledger is the only thing that tells the next test so.
    THE_WINDOWS_OF_THE_SUITE
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .retain(|window| window.hwnd != hwnd.0 as isize);
}

/// Snapshot of the ledger: suite windows the previous holder did not put away.
fn the_windows_of_the_suite_left_behind() -> Vec<SuiteWindow> {
    THE_WINDOWS_OF_THE_SUITE
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .iter()
        .map(|window| SuiteWindow {
            hwnd: window.hwnd,
            made_by: window.made_by.clone(),
        })
        .collect()
}

/// Name of the test that last took the room (`"no test before this one"` if none).
fn the_test_that_held_the_room_last() -> String {
    THE_TEST_THAT_HELD_THE_ROOM
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .clone()
        .unwrap_or_else(|| String::from("no test before this one"))
}

/// Make a window composited-as-nothing in place: `WS_EX_LAYERED | WS_EX_NOACTIVATE |
/// WS_EX_TOOLWINDOW` and `SetLayeredWindowAttributes` alpha 0 with `LWA_ALPHA`.
///
/// Additive for app-created windows with ex bits of their own to keep (the hover film host wears
/// four: `WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TOPMOST | WS_EX_TRANSPARENT`,
/// `src/ui/preview_window/hover_film_host.rs::create`); it makes a window invisible, not a window
/// of another kind.
/// GOTCHA: the ex-style write happens only when `WS_EX_LAYERED` is absent — an already-layered
/// window keeps its other ex bits and only gets the alpha below.
pub(super) unsafe fn keep_a_window_of_the_suite_unseen(hwnd: HWND) {
    let ex = unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) };
    let unseen =
        WS_EX_LAYERED.0 as isize | WS_EX_NOACTIVATE.0 as isize | WS_EX_TOOLWINDOW.0 as isize;
    if ex & WS_EX_LAYERED.0 as isize == 0 {
        let _ = unsafe { SetWindowLongPtrW(hwnd, GWL_EXSTYLE, ex | unseen) };
    }
    // SAFETY: the window is layered by the line above or already was, which is the whole of what
    // this call asks of it; an alpha of 0 with `LWA_ALPHA` is the window composited as nothing.
    unsafe { SetLayeredWindowAttributes(hwnd, COLORREF(0), 0, LWA_ALPHA) }
        .expect("a window of the suite's own, at no alpha");
}

/// Show a suite window unactivated (`SW_SHOWNOACTIVATE`), so it is on the desktop without taking
/// focus (see `a_window_of_the_suite`).
pub(super) unsafe fn show_a_window_of_the_suite(hwnd: HWND) {
    let _ = unsafe { ShowWindow(hwnd, SW_SHOWNOACTIVATE) };
}

/// The suite window road read back off a live window: `IsWindowVisible` true, layered at alpha 0
/// with `LWA_ALPHA`, `WS_EX_LAYERED | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW` set, not foreground.
/// Complements `tests/no_window_reaches_the_desktop.rs`, which scans source text for `WS_VISIBLE`
/// creation and activating shows but cannot inspect a live window.
#[test]
fn a_window_of_the_suite_is_on_the_desktop_and_drawn_as_nothing() {
    let _room = the_room_to_itself();
    let box_ = (40, 40, 360, 220);
    // SAFETY: a window of this test's own, put away below.
    let hwnd =
        unsafe { a_window_of_the_suite(WINDOW_EX_STYLE::default(), w!("STATIC"), WS_POPUP, box_) };

    assert!(
        unsafe { IsWindowVisible(hwnd) }.as_bool(),
        "a window the desktop is asked about is on the desktop: `IsWindowVisible` answers yes"
    );

    let ex = unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) };
    for bit in [WS_EX_LAYERED, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW] {
        assert_ne!(
            ex & bit.0 as isize,
            0,
            "the window wears {bit:?}, which is one of the three that keep it out of the user's \
             sight, their keyboard and their taskbar"
        );
    }

    let mut colour = COLORREF(0);
    let mut alpha = 255u8;
    let mut flags = LAYERED_WINDOW_ATTRIBUTES_FLAGS(0);
    // SAFETY: the window is this test's own and layered, which is what the call asks of it.
    unsafe {
        GetLayeredWindowAttributes(hwnd, Some(&mut colour), Some(&mut alpha), Some(&mut flags))
    }
    .expect("a layered window of the suite's own answers its own attributes");
    assert_eq!(
        alpha, 0,
        "and is drawn at no alpha, which is the whole of why it is unseen"
    );
    assert_ne!(
        flags.0 & LWA_ALPHA.0,
        0,
        "by a whole-window alpha rather than a colour key: a colour key leaves every pixel that is \
         not the key drawn"
    );

    assert_ne!(
        unsafe { GetForegroundWindow() },
        hwnd,
        "and showing it took nothing: the user's own window is still the one with the keyboard"
    );

    // SAFETY: the window is this test's own, and this is the road a window of the suite's own is put
    // away down: it is destroyed, and the count the tripwire reads is one lower for it.
    unsafe { put_away_a_window_of_the_suite(hwnd) };
}

mod audio_bands;
mod cache;
mod dropped_files;
mod engine_probes;
mod find_field;
mod gif_disposal;
mod hover;
mod hover_film_host_window;
mod layout;
mod media_scales;
mod pin_audio_facts;
mod pin_audio_pause;
mod pin_audio_seek;
mod pin_bubble_art;
mod pin_bubble_space;
mod pin_cards;
mod pin_edges;
mod pin_film_host_window;
mod pin_fps;
mod pin_frames;
mod pin_frames_play;
mod pin_gesture_no_restart;
mod pin_input;
mod pin_keys;
mod pin_menu;
mod pin_page_raised;
mod pin_player_failure;
mod pin_resize;
mod pin_subtitle_reload;
mod pin_swap_ffplay_jigsaw;
mod pin_swap_ffplay_native;
mod pin_taskbar_window;
mod pin_volume;
mod pin_window_kind;
mod pin_zoom;
mod placement;
pub(super) mod probes;
mod resident;
mod text_find_bar;
mod text_page_presses;
mod text_selection;
mod video_engine;
mod video_hold;
mod video_transport;
mod walk;
mod ws_g_seek_hold;
mod ws_h_supersede;
mod ws_k_chrome_nav;
mod ws_l_take_up;
mod ws_m_frame_truth;
