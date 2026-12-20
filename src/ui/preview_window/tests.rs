use super::*;
use crate::app::seam::{PIN_BUBBLE_HWND, PIN_MENU_HWND};
use crate::config::config::{PinNavFileTypes, DEFAULT_FONT_SCALE_PERCENT};
use std::cell::Cell;
// The key a pin answers with nothing, which is the one the mapping has to name explicitly
// and which nothing outside a test ever has to read.
use windows::Win32::UI::Input::KeyboardAndMouse::VK_SPACE;
// What the pointer probe speaks with: a real `SendInput`, because a drag is a sequence of
// events delivered to whatever window is under the pointer and nothing less is one.
use windows::Win32::UI::Input::KeyboardAndMouse::{
    SendInput, INPUT, INPUT_0, INPUT_TYPE, MOUSEEVENTF_ABSOLUTE, MOUSEEVENTF_LEFTDOWN,
    MOUSEEVENTF_LEFTUP, MOUSEEVENTF_MOVE, MOUSEINPUT, MOUSE_EVENT_FLAGS,
};
// What a window of the suite's own is made of and made unseen with: see `a_window_of_the_suite`.
use windows::Win32::Foundation::HINSTANCE;
use windows::Win32::UI::WindowsAndMessaging::{
    DestroyWindow, GetLayeredWindowAttributes, SetLayeredWindowAttributes,
    LAYERED_WINDOW_ATTRIBUTES_FLAGS, LWA_ALPHA, WINDOW_EX_STYLE, WINDOW_STYLE,
};

/// Stand a local pin showing `path` in for a test outside this module that asks what this
/// process's preview is showing (see `a_local_preview_shows`). `None` takes the pin down.
pub(crate) fn stand_the_local_pin_showing(path: Option<&Path>) {
    match path {
        Some(path) => stand_pin(Some(PinnedPreview {
            path: path.to_path_buf(),
            ..PinnedPreview::for_test()
        })),
        None => stand_pin(None),
    }
}

/// A display to place on: 1000 by 800 at its top-left corner.
fn bounds() -> ScreenBounds {
    ScreenBounds {
        left: 0,
        top: 0,
        right: 1000,
        bottom: 800,
    }
}

/// A window standing at a box, with the pointer somewhere on the desktop, for the tests
/// about what a press becomes.
///
/// The box is the screen's own and not the pin's, because that is what `begin_pin_drag` asks
/// for: a window the hand has carried since it was maximized is no longer standing where the
/// maximize left it, and a drag begun from the pin's remembered box begins from the screen's
/// own top border rather than from where the hand left the window.
fn a_window_at(box_: ScreenRegion) -> RecordedPinWindow {
    RecordedPinWindow::with(0x1000, Some((box_.0, box_.1)), Some(box_))
}

/// The window a restore is handed in a test, which records what is asked of it instead of asking
/// it: what a press on a stand-in owes the window it brings back — the front and the caret — is not
/// something a run of the suite may take from the user's desktop.
fn a_restored_window() -> RecordedPinWindow {
    RecordedPinWindow::new(PREVIEW_HWND.load(Ordering::SeqCst))
}

/// A lock the tests that publish the pointer's own state take, so that one of them
/// runs at a time: the item box and the hold regions are one set for the whole
/// process, so two of these tests at once is one test's box answering another test's
/// question.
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

/// The display the placement figures are worked out for: 100%, which is what
/// distances written in logical pixels are the same as the pixels of.
const TEST_DPI: u32 = 96;

/// The screen height a test's text is drawn against: the height the 100% font size
/// is anchored to, so the old 96-DPI pixel expectations hold (see
/// `TextMetrics::for_screen_height`).
const TEST_SCREEN_HEIGHT: u32 = crate::text::text_paint::TEXT_FONT_REFERENCE_HEIGHT;

/// A placement kept off `name`, at the size the media's own scale allows — the
/// arrangement the figures are easy to read in. It is the step a hover makes, so
/// the gap is the pointer's standoff at this display's scale, and `cursor` is where
/// the pointer is for a placement that is a mouse hover's — which the ways out are
/// held clear of, where it is given (see `avoiding_text`).
fn placed(
    placement: PreviewLayout,
    media: (u32, u32),
    name: (i32, i32, i32, i32),
    cursor: Option<(i32, i32)>,
    bounds: ScreenBounds,
) -> PreviewLayout {
    placed_off(placement, media, AvoidRegion::text(name), cursor, bounds)
}

/// The same placement kept off a region of a kind of its own — the text one item
/// draws, or a column the view draws every row's in — which is what decides the
/// ways out of it; see `placed` for the rest.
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

/// Every scale a hover is laid out by, at the shares the app starts at. A test that
/// is about one of them names that one and leaves the rest where the app has them.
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

/// A little PNG, with an `acTL` chunk ahead of its image data when `animated`: the
/// chunk is the whole of what the probe reads, and the pixel chunks after it are a
/// real still frame so that the file is a PNG either way.
fn write_test_png(path: &Path, animated: bool) {
    let mut bytes = Vec::new();
    bytes.extend_from_slice(&[0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A]);

    // The header: one pixel, eight bits, colour type six.
    push_png_chunk(
        &mut bytes,
        *b"IHDR",
        &[0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0],
    );

    if animated {
        push_png_chunk(&mut bytes, *b"acTL", &[0, 0, 0, 2, 0, 0, 0, 0]);
        push_png_chunk(
            &mut bytes,
            *b"fcTL",
            &[
                0, 0, 0, 0, // the first frame's sequence number
                0, 0, 0, 1, 0, 0, 0, 1, // its width and height
                0, 0, 0, 0, 0, 0, // where it sits
                0, 0, 0, 1, 0, 0, 0, 1, // the frame's own delay
                0, 0, // how it replaces what it is drawn over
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

/// One PNG chunk: its body's length, its type, its body, and the CRC of the type and
/// the body together, which is the whole of the container.
fn push_png_chunk(bytes: &mut Vec<u8>, kind: [u8; 4], body: &[u8]) {
    bytes.extend_from_slice(&(body.len() as u32).to_be_bytes());
    bytes.extend_from_slice(&kind);
    bytes.extend_from_slice(body);
    bytes.extend_from_slice(&crc32(&[&kind, body].concat()).to_be_bytes());
}

/// The CRC every PNG chunk is checked with: a table-less, bit-at-a-time take on the
/// standard polynomial, which is all a test fixture needs.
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

/// A pin standing a sound's card: the three facts its controls are gated on, read from the pin's
/// own fields rather than from the media's kind, which is why a test of them needs no media at
/// all (see `pin_shows_an_audio_card`).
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

/// The two `Pin Mode → Pause on Minimize` switches and a sound's own `Normalize`, stood where a test
/// asks and put back when the guard is dropped — the house pattern (see `CardFontSettings`).
///
/// The two switches stand *on*, which is the state a bubble is about: a test of what a press on a
/// collapsed pin's bubble does has to be able to say which of the two gates the media behind the
/// bubble answers to, and a machine's own settings are not that. `Normalize` is stood off beside
/// them because a measured gain would put the sound in FFmpeg's hands whatever the probe said, and
/// the player a test begins for one is begun off the machine's own programs when it is not.
struct PausePreviewSettings {
    video: bool,
    audio: bool,
    normalize: bool,
}

impl PausePreviewSettings {
    /// Stands the two park switches where a test wants them, holding what the machine's own
    /// settings were to put back.
    fn stood_at(video: bool, audio: bool) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = PausePreviewSettings {
            video: config.pin_pause_video,
            audio: config.pin_pause_audio,
            normalize: config.normalize_volume,
        };
        config.pin_pause_video = video;
        config.pin_pause_audio = audio;
        // The gain-scan arm is what puts a file of any probe into FFmpeg's hands, so it is stood
        // off rather than left to the machine (see `playing_player`).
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

/// Where a pin the minimize button puts away goes, stood where a test asks and put back when the
/// guard is dropped — the house pattern (see `PausePreviewSettings`). The two picks are one group,
/// so the guard states the whole of what a menu's disc is read from (see `PinMinimizeTo`).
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

/// The two switches a double-click on a pinned window answers to, stood where a test asks and put
/// back when the guard is dropped — the house pattern (see `PausePreviewSettings`).
///
/// The two are stood together because the second is only read where the first is on: a test of what
/// a pair does to a window's *size* is a test that has already said the pair is a centring request
/// at all.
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

/// `Document → Pin Mode → Full Mode`, stood where a test asks and put back when the guard is dropped —
/// the house pattern (see `PausePreviewSettings`).
///
/// The row decides whether a pinned document's band is Chromium's or this app's own page, which is the
/// one question the paint of a `MediaType::Pdf` turns on, so a test about either road has to say which
/// it is rather than take the machine's setting (see `the_document_holds_the_band`).
struct PdfFullMode(bool, bool);

impl PdfFullMode {
    fn stood_at(full: bool) -> Self {
        // Both layers are stood: the setting a take-up starts from, and the standing pin's
        // own mode, which is the one the paint now asks where a pin stands (see
        // `the_pinned_document_is_full`).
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

/// What a picture is drawn at, stood where a test asks and put back when the guard is dropped —
/// the way the two double-click switches are (`DoubleClickSettings`).
///
/// A share is the one thing the size a test asks for is read against rather than stated as: a test
/// that left its own share behind would be measuring every test after it.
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

/// A pin of the kind the chrome's own questions are about: a picture, whose window is its
/// media and whose chrome is drawn over it.
fn overlay_pin(content: ScreenRegion, chrome: PinChrome) -> PinnedPreview {
    PinnedPreview {
        bound: Some((content.2 - content.0).max(content.3 - content.1).max(1)),
        content,
        chrome,
        ..PinnedPreview::for_test()
    }
}

/// The same picture with the wheel's own view of it: one drawn `scale` times its window, centred and
/// not carried — which is what a pin the wheel has taken inside its window is, and the state the two
/// halves of a press's own test differ by (see `PinZoom`).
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

/// The room every resize test drags inside: a display of 1200 by 900, with a caption taken off
/// the top and a transport bar off the bottom, which is what the room of one really is.
fn drag_room() -> ScreenBounds {
    ScreenBounds {
        left: 0,
        top: 0,
        right: 1200,
        bottom: 900,
    }
}

/// The media box a drag of one edge or corner comes out with, from a media box of 400 by 300
/// standing in the middle of that room: what every test below states its expectations in.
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

/// The same drag for a pin whose chrome is drawn over its media: what the box that comes out of
/// it is a different question for, since the window and the media are the same box there (see
/// `PinSpace`).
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
            // A caption above the media of every kind but a sound, which is given none: this is
            // a kind that is framed or laid out, and a sound is neither (see
            // `pinned_caption_height`).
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

/// Whether a window test is inside the room (see `the_room_to_itself`): the guard's own record
/// that the one lock is held, swapped on acquire and cleared on drop.
static THE_ROOM_IS_TAKEN: AtomicBool = AtomicBool::new(false);

/// **Every window of the suite's own that has been made and not put away**, with the test that made
/// it: the count `the_room_to_itself` reads on its way in, and the whole of what stops this bug
/// coming back.
///
/// Mutual exclusion alone does not answer the question this holds, and the run that produced this
/// file is the measurement: three failures in forty-two runs with every test already holding the
/// room, and three in thirty-two with the room added. The cause is not two tests at once, it is a
/// window that outlives the test that made it — a real `1920` by `1080` window of the desktop's,
/// left standing where a test dropped its handle instead of destroying it, which the picker that
/// chooses a film's source prefers over the smaller window the test now running has just made. So
/// the question is not "is anyone else inside" but "what did the last one leave behind", and that
/// question is answered here rather than remembered by each test.
///
/// A window goes in at `a_window_of_the_suite_kept_back_in`, the one road every window of the
/// suite's own is made by, and comes out at `put_away_a_window_of_the_suite`, which is the road
/// every test that has one ends by. `the_room_to_itself` then asks, on acquisition, whether the
/// previous holder put everything away — so a test that forgets fails the *next* test, with a
/// message naming it, rather than flaking three runs later inside a stranger's assertion.
///
/// The handle is kept as a number because a `static` cannot hold one: `HWND` is a raw pointer and
/// the ledger is shared by every thread of the suite.
static THE_WINDOWS_OF_THE_SUITE: Mutex<Vec<SuiteWindow>> = Mutex::new(Vec::new());

/// The test that held the room before the one that holds it now, so that the tripwire below can name
/// the test it is accusing even when the ledger's own record is the thing that cannot be believed.
static THE_TEST_THAT_HELD_THE_ROOM: Mutex<Option<String>> = Mutex::new(None);

/// One window of the suite's own: the handle it was made with, and the name of the test that made it.
struct SuiteWindow {
    hwnd: isize,
    made_by: String,
}

/// The name the suite gave the test running on this thread: libtest names each test's thread after
/// the test, so while the suite runs in parallel this is the test's own path, which is what a failure
/// has to name. A run with one thread answers `main` for all of them — which is why the ledger
/// records the maker when the window is made rather than reading the holder when the room changes
/// hands, and why the tripwire names the test as the suite named it rather than claiming more than it
/// knows.
fn the_test_this_thread_is_running() -> String {
    std::thread::current().name().map_or_else(
        || String::from("a thread of the suite's own it did not name"),
        String::from,
    )
}

thread_local! {
    /// Whether it is *this* thread that took it. The room is one for the whole process and is not
    /// re-entrant, so a thread already inside that asks for it a second time is a road that holds
    /// the lock on itself for ever; `the_room_to_itself` says so instead of standing still
    /// (see there).
    static THIS_THREAD_TOOK_THE_ROOM: Cell<bool> = const { Cell::new(false) };
}

/// The room a window test takes to be alone in, held for the length of its body:
/// **one process, real windows, and one record of the thumbnail the Shell is drawing.**
///
/// The suite is one process on many threads, and the tests that stand a window up do not own what
/// they stand it in. The thumbnail record — the source the Shell is handed, the registration and
/// whether it is registered, the count of what was unregistered — is one set for the whole
/// process; so are the player's id, the media in the slot, and the watcher that loops over them
/// while `RUNNING` is true, which is the whole life of a test process. And the window picker
/// prefers the largest window it can see, so a window another test left standing is not merely
/// visible to this one, it *wins*: a 1920 by 1080 stand-in of somebody else's is a more attractive
/// source than the 320 by 240 one this test just made. Two of these at once is therefore two
/// tests asserting about each other's windows, and the assertion that fails is whichever one
/// loses, in whichever test happens to be running, which is what makes it a one-in-ten flake in
/// a different test every time.
///
/// So a test that stands a window up, paints one of the app's, enumerates the desktop's, or writes
/// any of those records takes this room on the first line of its body and keeps it to the end.
/// The rest of the suite — the arithmetic over values handed to it, which is most of it — takes
/// nothing and stays parallel.
///
/// **There is one lock behind this room, not one per module**: `pin_window`'s
/// `PIN_TESTS_ONE_AT_A_TIME`, declared there beside the slot it guards. A second mutex over the
/// same state is not a second line of defence but no defence at all — a test holding that one and
/// a test holding this one each believe they are alone with the pin, and are not. What this adds on
/// top of it is a name, the poison tolerance, and the tripwire below.
///
/// **The room is not re-entrant, and it must not be taken from a helper.** A helper is called
/// *inside* a body that already holds it, so a second take anywhere on that path used to be a
/// suite stood still for ever with no line naming the test that did it. It is a panic now, and one
/// that says which of the two things went wrong (see `two_window_tests_at_once`). A helper that
/// needs the room takes nothing and is handed the guard, or the test's own line takes it.
///
/// A poison is read through rather than refused, as it is at the mutex itself: this holds no
/// state, only the order of the tests around it, and refusing the lock would turn one failed
/// assertion into every later window test of the run, each turned away over a hold it never
/// needed.
///
/// # Panics
///
/// If this thread is already inside the room (see `two_window_tests_at_once`).
pub(crate) fn the_room_to_itself() -> RoomToItself {
    // Asked before the lock and not after it: a second take on one thread blocks for ever on
    // `std::sync::Mutex` rather than telling anyone what it did, so the question has to be put
    // where the answer still costs nothing.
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

    // **The tripwire: what the test before this one left standing.** Asked with the room in hand and
    // before this test names itself its holder, so that what is read is the state of the suite when
    // the last holder let go of it — and before the two records above it are touched, so that a
    // failure here leaves the room as it found it rather than marked taken by a thread that is on its
    // way out of the test.
    let left_behind = the_windows_of_the_suite_left_behind();
    if !left_behind.is_empty() {
        let message = a_window_of_the_suite_outlived_its_test(
            &left_behind,
            &the_test_that_held_the_room_last(),
        );
        // The accusation is this test's to report, and the windows it accuses are put away
        // before the panic so the run carries on: left standing, they would trip every window
        // test after this one with the same message about a test that has already ended.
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

/// What `the_room_to_itself` hands out, held for the length of the test's body and put down when
/// it goes out of scope — including when the body panics, which is what keeps one failure from
/// becoming every window test after it.
pub(crate) struct RoomToItself {
    /// Held for the length of the body and never read: the field is the exclusion, and its `Drop`
    /// is what lets the next test in. A `Drop` of the type's own runs before the field's does, so
    /// the record above it is cleared while the lock is still held, and no test can find the room
    /// marked taken after it has been let go.
    _room: MutexGuard<'static, ()>,
}

impl Drop for RoomToItself {
    fn drop(&mut self) {
        // A test that failed part-way never reaches the `put_away_a_window_of_the_suite` calls its
        // body still owed. Put those windows away while unwinding: the test's failure is its own
        // and already reported, and the ledger is emptied so the next test takes the room to
        // itself rather than failing on this one's leftovers. A test that returns normally and
        // leaves a window behind is still answered by the tripwire in `the_room_to_itself`.
        if std::thread::panicking() {
            let left_behind = the_windows_of_the_suite_left_behind();
            put_away_the_windows_left_behind(&left_behind);
        }
        THIS_THREAD_TOOK_THE_ROOM.with(|inside| inside.set(false));
        THE_ROOM_IS_TAKEN.store(false, Ordering::SeqCst);
    }
}

/// Put away every window the ledger is still holding, from the one road a test that is already
/// failing cannot take itself: a test whose body panics never reaches the put-away calls it still
/// owed, and the tripwire would then blame every test after it for the one window it made (see
/// `THE_WINDOWS_OF_THE_SUITE`).
///
/// Only called while a test is unwinding or by the tripwire that is about to fail on the
/// leftovers, never on the normal road: a test that returns and forgets a window is caught.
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

/// What the tripwire says: the one thing the room cannot be asked a second time for.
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

/// What the tripwire says: **a window of the suite's own outlived the test that made it**, which is the
/// one thing mutual exclusion cannot answer and the cause the room was built around.
///
/// It names the previous holder, the count, every window still standing with the test that made it,
/// and the one call that would have put it away — the whole of what a person needs to fix it without
/// having to read this file.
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
         and takes it out of the count this tripwire reads. Every window test after this one fails \
         the same way and with the same name in it, because the window is still standing: the other \
         failures of this run that read like this one are this one leak. If the window is meant to \
         outlive the test rather than to be put away, say so here rather than leaving it unsaid: no \
         window is allowed to outlive its test today.",
        left_behind.len()
    )
}

/// What the road into the suite's windows says when it is taken without the room.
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

/// A window of the suite's own: made, shown, and invisible.
///
/// A test that asks the desktop about a window — the order it stands in, the region it is erased
/// within, whether it is on the screen at all — needs a window that *is* on the desktop: one at
/// `NOWHERE` has no visible region to be asked about, and one that was never shown covers nothing.
/// What it must not be is a window the user sees, or one that takes their keyboard and with it the
/// caret out of whatever they are typing in.
///
/// So it is layered at no alpha: `WS_EX_LAYERED` with a whole-window alpha of 0 is a window the
/// compositor draws as nothing, and the rest of it is a window of the desktop's like any other —
/// `IsWindowVisible` answers yes, it stands where it was put in the z-order, and its visible region
/// is the real one it is erased and clipped within, which is what the tests about the host's fill ask
/// of it. `WS_EX_NOACTIVATE` is what keeps the caret where the user left it: nothing shown here is
/// ever activated. `WS_EX_TOOLWINDOW` is what keeps a run of the suite from leaving a taskbar button
/// and an Alt+Tab entry behind it.
///
/// **What it does not do is answer the hit test.** Measured: a layered window at alpha 0 is skipped
/// by `WindowFromPoint`, which answers with whatever stands behind it — so a window that has to be
/// the one under the pointer cannot be drawn at nothing, and the one test that asks the desktop that
/// question gives the app's own menu window a single step of alpha instead (see
/// `a_standing_menu` in `pin_menu`). Nothing else here is asked which window a press would reach.
///
/// **`WS_VISIBLE` at create time is the one thing that must not happen**, because a window created
/// visible is activated wherever it stands — that, and not the box it is put at, is what takes the
/// keyboard out of the user's terminal. The window is made hidden, made unseen, shown unactivated.
///
/// `extra` is the bits a caller's own window needs on top of those three (a stand-in born topmost, a
/// card's menu against), and they are added to them rather than replacing any. A class of a test's
/// own is registered with the module's instance; `a_window_of_the_suite_of` is the same window in an
/// instance a caller registered its class with.
///
/// **Layering a window of the desktop's is a plain road on any Windows this app runs on**, and the
/// manifest is what makes it one: declaring the Windows the app supports is what turns the pre-Win8
/// semantics off, and one of those is that a window may not be layered at all (see `build.rs`, and
/// `pin_film_host`, which relies on the same declaration for the layered child it makes).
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

/// The same window of the suite's own, in the instance a caller registered its class with: the erase
/// probe registers a class with `lpfnWndProc` of its own, and a window of it has to be made in the
/// instance that class was registered in.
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

/// The same window before it is shown: what a test keeps back for a road that shows it itself — the
/// placement that puts a player's window back in its band, the tick that finds a player drawing — so
/// that whenever it does appear it is already a window nothing of it is drawn of and nothing of the
/// user's is activated.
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

/// The same window of the suite's own, kept back and made in an instance of a caller's own — the erase
/// probe registers a class with `lpfnWndProc` of its own and makes its windows in the instance it
/// registered it with (see `a_window_of_the_suite_of`).
///
/// The three together: made hidden, made unseen, and left for the caller to show. `WS_POPUP` is added
/// to the style because every window of the suite's own is a window of the desktop's rather than a
/// child of another — a child cannot activate, and a child of a window here is a window a test makes
/// itself, with `WS_CHILD` named where it does.
///
/// **The caller puts it away**, and with `put_away_a_window_of_the_suite` rather than a
/// `DestroyWindow` of its own: the window goes into the ledger the room's tripwire reads as it is
/// made, and only that road takes it out again. A window of this road left standing is a window of
/// the desktop's handed to the next test to enumerate (see `THE_WINDOWS_OF_THE_SUITE`).
pub(super) unsafe fn a_window_of_the_suite_kept_back_in(
    hinstance: HINSTANCE,
    extra: WINDOW_EX_STYLE,
    class: PCWSTR,
    style: WINDOW_STYLE,
    box_: ScreenRegion,
) -> HWND {
    // **This is the road every window of the suite's own is made by, and it asks for the room.**
    // A window of the suite's own is a window of the desktop's that outlives the test that made it
    // if that test drops the handle instead of destroying it, and the picker that decides which
    // window is the source prefers the largest one it can see — so one of these made outside the
    // room is a source handed to whichever test is next to enumerate the desktop. A test that
    // forgets the line is therefore not a style question; it is the flake itself. Asked of the
    // thread and not of the process, because the flag says nothing about *which* test is inside it.
    let this_test_holds_the_room =
        THE_ROOM_IS_TAKEN.load(Ordering::SeqCst) && THIS_THREAD_TOOK_THE_ROOM.with(Cell::get);
    assert!(
        this_test_holds_the_room,
        "{}",
        a_window_of_the_suite_outside_the_room()
    );
    // SAFETY: the class is one this process registered, in the instance handed in, and the window is
    // made at a box inside the desktop the caller named.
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
    // Into the ledger the tripwire reads: from here this window is one the test that made it owes
    // the test after it, and nothing but `put_away_a_window_of_the_suite` takes it back out. Written
    // under the room, which this call has already asserted, so the ledger is one test's at a time.
    THE_WINDOWS_OF_THE_SUITE
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .push(SuiteWindow {
            hwnd: hwnd.0 as isize,
            made_by: the_test_this_thread_is_running(),
        });

    hwnd
}

/// **Put a window of the suite's own away**, and take it out of the ledger the tripwire reads.
///
/// This is the road every test that stands a window of the suite's own ends by, and the reason it is
/// one road rather than a `DestroyWindow` at each end is the bug it exists for: dropping the handle
/// leaves the window on the desktop, the picker that chooses a film's source prefers the largest
/// window it can see, and the test that fails is whichever one comes next with a smaller window of its
/// own. A helper that says what is owed is what a test can be held to; `DestroyWindow` says nothing
/// about a window that was never asked for.
///
/// It is deliberately not tolerant of a window the ledger does not know: that would be a window of
/// another kind being put away down this road, and the ledger would grow by one for a window that was
/// never counted — so the panic below is the other half of the tripwire, and it is what catches a
/// put-away that has drifted from its make.
///
/// # Panics
///
/// If the window is not one the suite is holding — put away twice, or never made by a road of the
/// suite's own.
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
    // Taken out after the destroy and not before: a destroy that fails has left the window standing,
    // and the ledger is the only thing that says so to the next test.
    THE_WINDOWS_OF_THE_SUITE
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .retain(|window| window.hwnd != hwnd.0 as isize);
}

/// Every window of the suite's own the ledger is still holding: what the test before this one did not
/// put away.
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

/// The test that held the room when it was last taken, for the tripwire's message.
fn the_test_that_held_the_room_last() -> String {
    THE_TEST_THAT_HELD_THE_ROOM
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .clone()
        .unwrap_or_else(|| String::from("no test before this one"))
}

/// Put the bits and the alpha on a window that is on the desktop and not of the user's: the layered
/// style, no activation, no taskbar button, and a whole-window alpha of 0 — see
/// `a_window_of_the_suite` for why it is this rather than a box off every display.
///
/// Additive, because the window may be one of the app's own with bits of its own to keep (a hover's
/// host wears four): what is asked of it here is that it be composited as nothing, not that it be
/// made a window of another kind.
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

/// Show a window of the suite's own: unactivated, which is the other half of a window nothing is
/// taken from (see `a_window_of_the_suite`).
pub(super) unsafe fn show_a_window_of_the_suite(hwnd: HWND) {
    let _ = unsafe { ShowWindow(hwnd, SW_SHOWNOACTIVATE) };
}

/// **The road the suite's windows are made by, read back off one of them**: on the desktop and
/// visible to the window manager, drawn as nothing, and wearing the two bits that keep it out of
/// the user's taskbar and out of their keyboard.
///
/// What the other tests here hold to is what the app does with a window; this holds the window the
/// suite hands them to what the user is owed, because the two shapes that break that — a create in
/// `WS_VISIBLE`, a show that activates — are what `tests/no_window_reaches_the_desktop.rs` reads the
/// source for, and a scan of the source cannot ask a window what it turned out to be.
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
