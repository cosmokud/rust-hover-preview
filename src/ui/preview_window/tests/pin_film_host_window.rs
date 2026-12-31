//! The top-level window a pinned film is drawn in (mpv, FFmpeg's player, or a model viewer): an
//! enabled window of the desktop's that owns the pin's own window, standing in the band the
//! picture is seen through, hidden for a park and shown again after it, and going down with the
//! pin it was made for.
//!
//! Beside it, the chrome the host would cover: the pin's own bitmap carries no chrome pixels, so
//! the caption and the transport are painted into TLS surfaces and carried by layered child strips
//! of the pin's own window that stand over the host (see `pin_chrome_strips`).
//!
//! Every test here stands a pin in a window of its own (see `pin_real_window`) and a standing film
//! (`StandingFilm`: mpv by default, `ffplay_standing_film` for FFmpeg's player). The host exists
//! only for a `MediaType::Video` pin on the mpv/FFmpeg route and for a model when f3d is available
//! (`pin_film_host::the_film_is_shown_in_a_host`); every other kind is this app's own frame.

use super::*;
use windows::Win32::Foundation::{LPARAM, LRESULT, WPARAM};
use windows::Win32::UI::Input::KeyboardAndMouse::{GetFocus, IsWindowEnabled};
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, GetClientRect, GetForegroundWindow, GetParent,
    GetWindow, GetWindowLongPtrW, IsIconic, IsWindowVisible, MoveWindow, SendMessageW, ShowWindow,
    GWL_EXSTYLE, GWL_STYLE, GW_HWNDPREV, HTCLIENT, HTTRANSPARENT, HWND_NOTOPMOST, HWND_TOP,
    HWND_TOPMOST, SC_MINIMIZE, SIZE_MINIMIZED, SIZE_RESTORED, SWP_NOACTIVATE, SWP_NOZORDER,
    SW_RESTORE, SW_SHOWNOACTIVATE, WA_ACTIVE, WA_CLICKACTIVE, WINDOW_EX_STYLE, WM_ACTIVATE,
    WM_ERASEBKGND, WM_MOUSEFIRST, WM_MOUSELAST, WM_NCHITTEST, WM_QUERYOPEN, WM_SIZE, WM_SYSCOMMAND,
    WS_CHILD, WS_CLIPCHILDREN, WS_DISABLED, WS_EX_APPWINDOW, WS_EX_LAYERED, WS_POPUP, WS_VISIBLE,
};

/// The place a window of a test's own is put when it must not be on the user's screen.
const NOWHERE: i32 = -32000;

/// Stand-in for the hover's preview window (`PREVIEW_HWND`): the window a `Hide` is posted for,
/// not the pin's window.
///
/// SAFETY: the returned window is the caller's to destroy.
unsafe fn a_hover_window_of_the_tests_own() -> HWND {
    let hwnd = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            NOWHERE,
            NOWHERE,
            320,
            240,
            None,
            None,
            None,
            None,
        )
    }
    .expect("a hover window of the test's own");
    let _ = unsafe { ShowWindow(hwnd, SW_SHOWNOACTIVATE) };
    hwnd
}

unsafe fn window_rect(hwnd: HWND) -> ScreenRegion {
    let mut rect = RECT::default();
    let _ = GetWindowRect(hwnd, &mut rect);
    (rect.left, rect.top, rect.right, rect.bottom)
}

/// A pin of a film standing in its own window at `box_`, with mpv as the engine that plays it and
/// this test process recorded as the player.
///
/// The pid is the test's own process: the host is asked for the player begun into it
/// (`pin_film_host::the_pinned_player_was_begun_in_the_host` pairs `VIDEO_PID` with
/// `hosted_player_pid`), and one process stands the player and its windows in
/// (`pin_film_thumbnail::the_source_is_up` checks only `IsWindow` under `cfg(test)`).
///
/// `Drop` destroys the pin window it made, takes host, strips and thumbnail state down, and puts
/// back every global swapped in `new`.
///
/// Shared with `src/ui/preview_window/tests/pin_taskbar_window.rs`: the host is the window a film's
/// taskbar button belongs to (`pin_film_host::the_button_follows_the_screen`).
pub(super) struct StandingFilm {
    pub(super) box_: ScreenRegion,
    pub(super) pin_hwnd: HWND,
    previous_pin: Option<PinnedPreview>,
    previous_own: bool,
    previous_window: Option<HWND>,
    previous_media: Option<MediaData>,
    previous_pid: u32,
    previous_hwnd: isize,
}

impl StandingFilm {
    /// The same stand drawing in the host: `drawn` is recorded as the host's player
    /// (`pin_film_host::note_hosted_player`) and named by `VIDEO_PID`; the host holds no top-level
    /// player window (`VIDEO_HWND` stays 0).
    pub(super) fn drawn_in_the_host(&self, drawn: u32) {
        pin_film_host::note_hosted_player(drawn, None);
        VIDEO_PID.store(drawn, Ordering::SeqCst);
    }

    /// The same stand taken up on a hover's player: the host records no player
    /// (`pin_film_host::note_hosted_player(0, None)`) and `hovered` is the hover player `VIDEO_PID`
    /// names — a window of the desktop's rather than the host's, so
    /// `pin_film_host::the_pinned_player_was_begun_in_the_host` is false for it.
    fn taken_up_from_a_hover(&self, hovered: u32) {
        pin_film_host::note_hosted_player(0, None);
        VIDEO_PID.store(hovered, Ordering::SeqCst);
    }

    pub(super) fn new() -> StandingFilm {
        let previous_pin = take_pin_for_a_test();
        let previous_own = pin_is_its_own_window();
        let previous_window = pin_real_window::real_pin_window();
        let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
        let previous_pid = VIDEO_PID.swap(unsafe { GetCurrentProcessId() }, Ordering::SeqCst);
        // A hosted player publishes no top-level handle: `VIDEO_HWND` is stood at 0
        // (`video_window_for` prefers the hosted source window,
        // `pin_film_thumbnail::the_source_window`, and only then reads `VIDEO_HWND`).
        let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
        // A host left by a test that took its pin's window down without the host is a dead handle;
        // the stand begins from no host. ORDER: the host is taken down before the player is noted,
        // because the take-down forgets the player beside it (`pin_film_host`).
        unsafe { pin_film_host::take_down_the_pin_film_host() };
        // And no hover's either: a host the stand does not own is the one a take-up would promote
        // (`hover_film_host::take_down_the_hover_film_host`).
        unsafe { hover_film_host::take_down_the_hover_film_host() };
        pin_film_thumbnail::forget_the_thumbnail();
        // And no strips: they belong to the pin's window rather than to the host, so taking the host
        // down leaves whatever strip handles an earlier test stood behind
        // (`pin_chrome_strips::take_the_strips_down`).
        unsafe { pin_chrome_strips::take_the_strips_down() };
        // The host holds this test's own process; a film is drawn in the host only when the player
        // begun into it is the one `pin_film_host::note_hosted_player` recorded
        // (`pin_film_host::the_pinned_player_was_begun_in_the_host`).
        pin_film_host::note_hosted_player(unsafe { GetCurrentProcessId() }, None);
        // The stand's film is mpv's, so its player answers a pipe: that is how a frame is proved
        // drawn rather than merely made (`pin_film_host::the_hosted_frame_is_up`). A test that
        // wants a frame answers it (`the_hosted_player_has_the_frame`).
        mpv_ipc::remember_pipe(
            unsafe { GetCurrentProcessId() },
            "a-standing-films-pipe",
            false,
        );

        stand_mpv_in(Some(true));
        stand_video_engine_in(Some((VideoEngine::Mpv, true)));

        let box_ = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240);
        let mut pin = overlay_pin(box_, PinChrome::always());
        pin.path = PathBuf::from("a-film.mkv");
        // The take-up's own classification question, asked the way the loop asks it: the host
        // exists only for a film whose pin stands in a window of its own
        // (`pin_should_stand_in_its_own_window`).
        let its_own = pin_should_stand_in_its_own_window(Some(MediaType::Video), &pin.path);
        stand_pin(Some(pin));
        pin_stands_in_its_own_window(its_own);

        pin_real_window::stand_real_pin_window_for_a_test(None);
        let pin_hwnd =
            unsafe { pin_real_window::real_pin_window_at(box_) }.expect("the pin's own window");

        let mut media = create_loading_media(320, 240);
        media.media_type = MediaType::Video;
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(media);
        }

        StandingFilm {
            box_,
            pin_hwnd,
            previous_pin,
            previous_own,
            previous_window,
            previous_media,
            previous_pid,
            previous_hwnd,
        }
    }
}

impl Drop for StandingFilm {
    fn drop(&mut self) {
        // A handover armed by a take-up that never settled (a test that failed before disarming)
        // must not hold the next test's chrome down (`pin_film_host::pin_handover_armed`).
        pin_film_host::disarm_pin_handover();
        // A restore a test stood in the Shell's place must not hold the next test's click back
        // (`pin_film_host::the_restore_is_settling`).
        pin_film_host::stand_the_restore_noted_at(None);
        // And neither click note a test stood in the Shell's or the app's own place
        // (`the_app_was_taken_away_while_the_pin_held_the_keyboard`,
        // `the_app_moved_the_caret_just_now`).
        pin_film_host::stand_the_app_taken_away_with_the_caret_at(None);
        pin_film_host::stand_the_caret_moved_at(None);
        // And not the taskbar's thread, which is a desktop's answer rather than a test's
        // (`pin_film_host::the_taskbars_thread`).
        pin_film_host::stand_the_taskbars_thread_at(None);
        unsafe {
            pin_film_host::take_down_the_pin_film_host();
            // The pin window is reused across tests (`pin_real_window::hide_real_pin_window`), so
            // the strips and popups are destroyed with their layered surfaces and their handle
            // slots cleared (`pin_chrome_strips::take_the_strips_down`).
            pin_chrome_strips::take_the_strips_down();
        }
        pin_real_window::stand_real_pin_window_for_a_test(self.previous_window);
        unsafe {
            let _ = DestroyWindow(self.pin_hwnd);
        }
        pin_stands_in_its_own_window(self.previous_own);
        stand_pin(self.previous_pin.take());
        mpv_ipc::forget_pipe(self.previous_pid);
        mpv_ipc::forget_pipe(unsafe { GetCurrentProcessId() });
        VIDEO_PID.store(self.previous_pid, Ordering::SeqCst);
        VIDEO_HWND.store(self.previous_hwnd, Ordering::SeqCst);
        stand_mpv_in(None);
        stand_video_engine_in(None);
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = self.previous_media.take();
        }
    }
}

/// The player's own window as the film's source: a suite window of this process
/// (`a_players_own_window`), recorded for `VIDEO_PID` with `pin_film_thumbnail::note_the_source`.
/// `_host` is unused (registration takes the host from `pin_film_host::film_host`); the caller
/// destroys the returned window.
pub(super) unsafe fn a_source_of_the_host(_host: HWND) -> HWND {
    let source = unsafe { a_players_own_window() };
    pin_film_thumbnail::note_the_source(source, VIDEO_PID.load(Ordering::SeqCst));
    source
}

/// Stand the hosted player's pipe and its frame answers: `time-pos` at `at` and `vo-configured`
/// `true`, which together satisfy `pin_film_host::the_hosted_frame_is_presented`.
fn the_hosted_player_has_the_frame(pid: u32, at: &str) {
    mpv_ipc::remember_pipe(pid, "the-hosted-players-pipe", false);
    mpv_ipc::answer_a_read(pid, "time-pos", Some(at));
    mpv_ipc::answer_a_read(pid, "vo-configured", Some("true"));
}

/// One erase as `record_the_erase_clip` saw it: the window, whether a point inside the child and
/// one outside it were in the device context's system region, and whether a point past the box
/// was.
type EraseClip = (isize, bool, bool, bool);

/// Every erase the probe windows of
/// `an_erase_is_clipped_out_of_a_childs_box_where_the_window_asks_it_to_be` were handed.
static ERASE_CLIPS: Lazy<Mutex<Vec<EraseClip>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// A window of a test's own (class `ERASE_PROBE_CLASS`) that records what an erase of it is
/// clipped to and answers the erase the way the hosts do, returning 1 ("handled").
unsafe extern "system" fn record_the_erase_clip(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    use windows::Win32::Graphics::Gdi::{
        CreateRectRgn, DeleteObject, GetRandomRgn, PtInRegion, HGDIOBJ, SYSRGN,
    };

    if msg == WM_ERASEBKGND {
        let dc = HDC(wparam.0 as *mut _);
        // SAFETY: the region is this call's own and the context is the one Windows handed the erase
        // with; the region is deleted before this returns.
        unsafe {
            let region = CreateRectRgn(0, 0, 0, 0);
            // The system region of a window's erase DC is in screen coordinates, so the three
            // probe points are taken from the client box onto the desktop.
            let mut childs_corner = POINT { x: 8, y: 8 };
            let mut outside = POINT { x: 240, y: 200 };
            // Beyond the box the window is made at, so that a strip a grow has exposed is a point
            // the erase of it can be asked about.
            let mut gained = POINT { x: 400, y: 300 };
            let _ = ClientToScreen(hwnd, &mut childs_corner);
            let _ = ClientToScreen(hwnd, &mut outside);
            let _ = ClientToScreen(hwnd, &mut gained);
            // `1` is a system region copied out; `-1` is an empty one, which is no region at all.
            let copied = GetRandomRgn(dc, region, SYSRGN as i32) > 0;
            let inside = copied && PtInRegion(region, childs_corner.x, childs_corner.y).as_bool();
            let outside = copied && PtInRegion(region, outside.x, outside.y).as_bool();
            let reached = copied && PtInRegion(region, gained.x, gained.y).as_bool();
            let _ = DeleteObject(HGDIOBJ(region.0));
            if let Ok(mut clips) = ERASE_CLIPS.lock() {
                clips.push((hwnd.0 as isize, inside, outside, reached));
            }
        }
        return LRESULT(1);
    }

    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

/// `WS_CLIPCHILDREN` keeps a `NULL_BRUSH` window's own erase off its children, measured here
/// rather than assumed: both host classes wear the bit (`pin_film_host::create_raw_host`,
/// `hover_film_host::create`) and erase their whole client black (`paint_the_host_behind_the_film`).
///
/// The probe window with `WS_POPUP | WS_CLIPCHILDREN` is handed an erase DC whose system region
/// excludes its child's box, while the rest of its client — and any strip a grow exposes — is
/// erased; the second window, wearing no such bit, is erased right across its child. The film
/// itself is the Shell's DWM thumbnail composed over the host's client (`pin_film_thumbnail`), not
/// a child, so the erase only has to leave any child alone.
///
/// It is a window of the test's own rather than a host because what is joined is Windows' own
/// behaviour: the erase message reaching a class with no brush at all, and the context it brings.
#[test]
fn an_erase_is_clipped_out_of_a_childs_box_where_the_window_asks_it_to_be() {
    use windows::Win32::Graphics::Gdi::{
        GetStockObject, InvalidateRect, UpdateWindow, HBRUSH, NULL_BRUSH,
    };
    use windows::Win32::UI::WindowsAndMessaging::{IsWindowVisible, RegisterClassExW, WS_VISIBLE};

    let _room = the_room_to_itself();
    const ERASE_PROBE_CLASS: windows::core::PCWSTR = w!("RustHoverPreviewTestEraseProbe");
    let hinstance = unsafe { GetModuleHandleW(None) }.expect("the module's own handle");
    let registered = unsafe {
        RegisterClassExW(&WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(record_the_erase_clip),
            hInstance: hinstance.into(),
            hbrBackground: HBRUSH(GetStockObject(NULL_BRUSH).0),
            lpszClassName: ERASE_PROBE_CLASS,
            ..Default::default()
        })
    };
    assert_ne!(registered, 0, "a class of the test's own to erase");
    ERASE_CLIPS.lock().expect("the clips recorded").clear();

    let mut stands = Vec::new();
    for (index, clipped) in [true, false].into_iter().enumerate() {
        let style = if clipped {
            WS_POPUP | WS_CLIPCHILDREN
        } else {
            WS_POPUP
        };
        // SAFETY: both windows are this test's own, and both are destroyed below.
        unsafe {
            let parent = a_window_of_the_suite_kept_back_in(
                hinstance.into(),
                WINDOW_EX_STYLE::default(),
                ERASE_PROBE_CLASS,
                style,
                // Side by side, so that neither stands over the other's band.
                (index as i32 * 320, 0, index as i32 * 320 + 320, 240),
            );
            // The child before the show, so that every erase this window is handed is one with a
            // child in it.
            let child = CreateWindowExW(
                WINDOW_EX_STYLE::default(),
                w!("STATIC"),
                w!(""),
                WS_CHILD | WS_VISIBLE,
                0,
                0,
                160,
                120,
                parent,
                None,
                None,
                None,
            )
            .expect("a child of the window's, in this process");
            // Shown, because the visible region an erase is clipped to is on the desktop and a
            // window off it has none to ask about. Shown by the suite's own road
            // (`show_a_window_of_the_suite`), not created visible: a visible creation activates
            // the window where it stands, and this one is layered at alpha 0 from creation, so a
            // real window's region is measured and nothing reaches the screen
            // (`a_window_of_the_suite`).
            show_a_window_of_the_suite(parent);
            assert!(
                IsWindowVisible(parent).as_bool(),
                "a window off the desktop has no visible region to be erased within"
            );
            let _ = InvalidateRect(parent, None, true);
            let _ = UpdateWindow(parent);
            stands.push((parent, child, clipped));
        }
    }

    let clips = ERASE_CLIPS.lock().unwrap_or_else(|held| held.into_inner());
    let erases_of = |parent: HWND| {
        clips
            .iter()
            .filter(|(window, ..)| *window == parent.0 as isize)
            .map(|(_, inside, outside, _)| (*inside, *outside))
            .collect::<Vec<_>>()
    };
    let clipped = erases_of(stands[0].0);
    let unclipped = erases_of(stands[1].0);
    // Every erase of it: a window is erased in pieces, so an erase covering its child in any piece
    // would be a fill over the child.
    assert!(
        !clipped.is_empty() && clipped.iter().all(|(inside, _)| !inside),
        "no erase of a window wearing the bit covers its child: {clipped:?}"
    );
    assert!(
        clipped.iter().any(|(_, outside)| *outside),
        "and the rest of its client box is erased: {clipped:?}"
    );
    assert!(
        unclipped.iter().any(|(inside, outside)| *inside && *outside),
        "while a window wearing no such bit is erased right across its child, which is the bit doing          it: {unclipped:?}"
    );

    // And a window that grows is erased of the strip it has gained: the band a drag grows is filled
    // by this message and nothing else. The box is put wider and taller, and the erase that follows
    // is asked which of the box it covered.
    let (grown, _, _) = stands[0];
    let counted = clips.len();
    drop(clips);
    // SAFETY: the window is this test's own, and the box is inside the desktop it stands on.
    unsafe {
        let _ = SetWindowPos(
            grown,
            HWND::default(),
            0,
            0,
            480,
            360,
            SWP_NOZORDER | SWP_NOACTIVATE,
        );
        let _ = UpdateWindow(grown);
    }
    let clips = ERASE_CLIPS.lock().unwrap_or_else(|held| held.into_inner());
    let after = clips[counted..]
        .iter()
        .filter(|(window, ..)| *window == grown.0 as isize)
        .map(|(_, inside, _, gained)| (*inside, *gained))
        .collect::<Vec<_>>();
    assert!(
        after.iter().any(|(_, gained)| *gained),
        "a grown window is handed an erase of the strip it gained, which is the message the fill          answers: {after:?}"
    );
    assert!(
        after.iter().all(|(inside, _)| !inside),
        "and none of it covers the child it grew around: {after:?}"
    );
    drop(clips);

    for (parent, child, _) in stands {
        // SAFETY: the two windows are this test's own, and the child goes with its parent.
        unsafe {
            let _ = DestroyWindow(child);
            put_away_a_window_of_the_suite(parent);
        }
    }
}

/// A surface of `width` by `height` pixels in one colour, for an erase to be handed: what is left in
/// it afterwards is the whole of what an erase did.
fn a_surface_of(width: u32, height: u32, colour: [u8; 4]) -> DibSurface {
    let surface = DibSurface::create(width, height).expect("a surface to erase into");
    // SAFETY: the surface was made by this call, of the size asked for, and nothing else holds a
    // pointer to what is behind it.
    unsafe {
        let bits =
            std::slice::from_raw_parts_mut(surface.bits(), width as usize * height as usize * 4);
        for pixel in bits.as_chunks_mut::<4>().0 {
            pixel.copy_from_slice(&colour);
        }
    }
    surface
}
/// A hover's own host erases black whatever a pin is holding: both host classes route
/// `WM_ERASEBKGND` to `pin_film_host::answer_a_host` -> `paint_the_host_behind_the_film`, which
/// fills the client black and returns 1; the film is the Shell's thumbnail composed over the host
/// (`pin_film_thumbnail`), never painted by this app. A pin that promotes the hover host keeps the
/// same window (`hover_film_host`).
#[test]
fn a_hovers_own_host_is_erased_black_with_a_pins_frame_in_hand() {
    let _room = the_room_to_itself();
    // No pin and no pin's host: this window is a hover's, and nothing else's.
    unsafe { pin_film_host::take_down_the_pin_film_host() };
    let host = unsafe { hover_film_host::take_up_the_hover_film_host((0, 0, 64, 48)) }
        .expect("the hover's host");
    // The take-up places the host at the given box on the desktop; made composited-as-nothing here
    // (`keep_a_window_of_the_suite_unseen`: layered at `LWA_ALPHA` 0) so a host an earlier test left
    // on screen is no black rectangle of the app's over the user's desk.
    unsafe { keep_a_window_of_the_suite_unseen(host) };

    let mut client = RECT::default();
    assert!(
        unsafe { GetClientRect(host, &mut client) }.is_ok(),
        "the hover's host has a client box to be erased"
    );
    let surface = a_surface_of(
        client.right.max(1) as u32,
        client.bottom.max(1) as u32,
        [0u8, 0, 255, 255],
    );

    assert_eq!(
        unsafe {
            SendMessageW(
                host,
                WM_ERASEBKGND,
                WPARAM(surface.dc.0 as usize),
                LPARAM(0),
            )
        },
        LRESULT(1),
        "the hover's host answers its own erase too"
    );
    assert!(
        surface
            .pixels()
            .as_chunks::<4>()
            .0
            .iter()
            .all(|pixel| pixel[..3] == [0, 0, 0]),
        "and the pin's frame is not painted into a hover's band, which stays black"
    );

    unsafe { hover_film_host::take_down_the_hover_film_host() };
}
/// A film drawn through the pin's host is the player's own top-level window, the source the Shell
/// draws into the host by thumbnail (`pin_film_thumbnail`): it holds no band, and the style it
/// wears is `pin_film_thumbnail::adopt_the_source`'s, not this app's top-level one.
///
/// Every road that places, styles, raises or tells a top-level player's window answers first for
/// it with `pin_film_host::the_pinned_player_was_begun_in_the_host` and leaves it unchanged — and
/// each still works for a film that is a top-level window of the desktop's.
#[test]
fn the_top_level_roads_leave_a_hosted_player_alone() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    let previous_image = video_process_image();
    note_player_process(pid, MPV_IMAGE_NAME);
    mpv_ipc::remember_pipe(pid, "a-hosted-ontop-pipe", false);
    mpv_ipc::clear_noted();

    let player = unsafe { a_window_of_the_desktops() };
    let box_ = (200, 160, 840, 560);
    unsafe {
        let _ = SetWindowPos(
            player,
            HWND_TOP,
            box_.0,
            box_.1,
            box_.2 - box_.0,
            box_.3 - box_.1,
            SWP_NOACTIVATE,
        );
    }

    // A hosted film is ordered with the pin as a pair (`pin_film_host::place_the_pin_in_the_band`);
    // no `ontop` property is asked of its player.
    settle_pinned_mpv_ontop();
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "a player drawn into the pin's own host is told nothing about a band of the desktop's"
    );

    // The style list is the top-level player's: a hosted film's source is styled by
    // `pin_film_thumbnail::adopt_the_source` (`source_ex_style`), and `player_ex_style_for` and
    // `apply_noactivate_to_hwnd` both answer unchanged for a hosted player.
    assert_eq!(
        player_ex_style_for(0),
        0,
        "a hosted player wears none of the bits a window of the desktop's is given"
    );

    assert!(
        !unsafe { apply_noactivate_to_hwnd(player) },
        "and the road that styles one answers that it styled nothing"
    );
    assert_eq!(
        unsafe { GetWindowLongPtrW(player, GWL_EXSTYLE) },
        0,
        "which leaves the window exactly as it was"
    );
    assert_eq!(
        VIDEO_HWND.load(Ordering::SeqCst),
        0,
        "and publishes no handle of a hosted film's as the player's to place"
    );

    unsafe {
        place_player_window(
            player,
            PlayerOrder::Raise,
            (10, 10, 410, 310),
            SWP_NOACTIVATE,
        );
    }
    assert_eq!(
        unsafe { window_rect(player) },
        box_,
        "and the road that places and raises a player's window does not move this one"
    );

    unsafe {
        let _ = DestroyWindow(player);
    };
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_noted();
    note_player_process(pid, previous_image);
}

/// A window of the desktop's, standing nowhere in particular: the stand-in for a top-level player
/// window of this app's that the top-level roads are asked about (a test begins no real player).
unsafe fn a_window_of_the_desktops() -> HWND {
    unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            0,
            0,
            16,
            16,
            None,
            None,
            None,
            None,
        )
    }
    .expect("a stand-in window for a player's")
}

/// The film's host goes down with the pin it drew it for (`end_pin` ->
/// `pin_lifecycle::end_pin_beside_the_state` -> `pin_film_host::take_down_the_pin_film_host`): a
/// host handle left standing after the pin is a band of nothing the next pin would take up as its
/// picture.
#[test]
fn a_pin_that_ends_takes_its_film_host_with_it() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");

    let _ = end_pin(Reason::Closed, &Win32PinWindow);

    assert!(
        !unsafe { IsWindow(host) }.as_bool(),
        "the window the film was drawn in goes down with the pin, whichever road ended it"
    );
    assert!(
        pin_film_host::film_host().is_none(),
        "with the handle forgotten as well as the window destroyed"
    );
}

/// The film's host is the band, and a resize changes the band: the host follows the pin's box
/// wherever the loop is told it, without the player's source window being asked for a box
/// (`pin_film_host::place_the_pin_film_host`).
#[test]
fn the_film_host_follows_the_pins_band() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");

    // A resize of the pin's window hands the media band another box and the loop lays the window
    // out around it (`place_pinned_siblings` -> `ensure_pinned_sibling_box` ->
    // `pin_film_host::place_the_pin_film_host`): the host stands in the band, the box the picture
    // is seen through.
    let wider = (
        film.box_.0,
        film.box_.1,
        film.box_.0 + 400,
        film.box_.1 + 300,
    );
    with_pin(|pin| pin.content = wider);
    place_pinned_siblings();

    assert_eq!(
        unsafe { window_rect(host) },
        wider,
        "the host stands in the band the pin now shows its film through"
    );

    // A host not on screen yet is still placed at the band it is given: `place_the_pin_film_host`
    // only moves the host (no show); the tick's road shows it once the film is drawing.
    let taller = (wider.0, wider.1, wider.0 + 400, wider.1 + 500);
    ensure_pinned_sibling_box(taller);
    assert_eq!(
        unsafe { window_rect(host) },
        taller,
        "the host stands where the band is, shown or not"
    );
}

/// A film host moved by Windows (Win+Shift+Arrow, Aero Snap): `answer_a_host` on
/// `WM_WINDOWPOSCHANGED` -> `pin_film_host::sync_pin_with_film_host_position` writes the pin's
/// content box and moves the pin and its chrome strips to match.
#[test]
fn the_pin_follows_the_film_hosts_motion() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");

    let moved_box = (
        film.box_.0 + 500,
        film.box_.1 + 300,
        film.box_.0 + 900,
        film.box_.1 + 600,
    );
    unsafe {
        let _ = SetWindowPos(
            host,
            HWND::default(),
            moved_box.0,
            moved_box.1,
            moved_box.2 - moved_box.0,
            moved_box.3 - moved_box.1,
            SWP_NOZORDER | SWP_NOACTIVATE,
        );
        let _ = pin_film_host::answer_a_host(host, WM_WINDOWPOSCHANGED, WPARAM(0), LPARAM(0));
    }

    let content = pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.content));
    assert_eq!(
        content,
        Some(moved_box),
        "the pin's content is synchronized when the film host is moved"
    );
}

/// A pin window moved (dragged, or a content box written and placed): `sync_film_host_from_pin`
/// re-places the host at `pinned_content()` (`pin_film_host::place_the_pin_film_host`).
#[test]
fn the_film_host_follows_the_pin_windows_motion() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");

    let moved_box = (
        film.box_.0 + 400,
        film.box_.1 + 250,
        film.box_.0 + 800,
        film.box_.1 + 550,
    );
    with_pin(|pin| pin.content = moved_box);
    unsafe { pin_film_host::sync_film_host_from_pin(film.pin_hwnd) };

    assert_eq!(
        unsafe { window_rect(host) },
        moved_box,
        "the film host is synchronized when the pin chrome window is moved"
    );
}
/// A hover's film drawn in the app-owned top-level host: the player's own window is the source the
/// Shell draws into it (`a_source_of_the_host`), the state a take-up promotes into the pin instead
/// of beginning again.
pub(super) struct HostedHover {
    pub(super) host: HWND,
    pub(super) source: HWND,
    pub(super) pid: u32,
}

impl HostedHover {
    pub(super) unsafe fn up(film: &StandingFilm, path: &Path, at: f64) -> HostedHover {
        let pid = unsafe { GetCurrentProcessId() };
        let host = unsafe { hover_film_host::take_up_the_hover_film_host(film.box_) }
            .expect("the hover's own host");
        hover_film_host::note_hover_film_host_player(pid, path);
        let source = unsafe { a_source_of_the_host(host) };
        // A host is shown only once the Shell has composed its registration in it, which the suite
        // has no compositor to answer for (`pin_film_thumbnail::stand_the_composed_road_in`).
        pin_film_thumbnail::stand_the_composed_road_in(Some(true));
        unsafe { hover_film_host::reveal_the_hover_film_host(pid, film.box_) };
        note_video_loop(pid, path, film.box_, at, None);
        VIDEO_PID.store(pid, Ordering::SeqCst);
        HostedHover { host, source, pid }
    }
}

impl Drop for HostedHover {
    fn drop(&mut self) {
        // A host the pin adopted belongs to the pin now; the stand's take-down owns that one.
        if hover_film_host::hover_film_host() == Some(self.host) {
            unsafe { hover_film_host::take_down_the_hover_film_host() };
        }
        forget_video_loop(self.pid);
        pin_film_thumbnail::stand_the_composed_road_in(None);
        // The source this hover stood is a suite window (`a_players_own_window`); put away here so a
        // test that keeps the guard to the end of its body owes nothing for it.
        unsafe { put_away_a_window_of_the_suite(self.source) };
    }
}
/// An FFmpeg hover already in the app's host is taken up the way mpv's is: same pid, same source,
/// same host handle, promoted into the pin with nothing begun again (`restart_count` stays 0), so
/// there is no relaunch and no black frame.
#[test]
fn an_ffplay_hover_taken_up_is_moved_into_the_pin_not_begun() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    let path = PathBuf::from("a-film.mkv");
    let hover = unsafe { HostedHover::up(&film, &path, 7.25) };
    clear_restart_count();

    assert_eq!(
        hover_film_host::the_hover_film_to_adopt(&path),
        Some(hover.host),
        "a hosted FFmpeg hover is a film the pin can take up without beginning another"
    );
    unsafe { show_pinned_window(film.pin_hwnd) };

    assert_eq!(
        restart_count(),
        0,
        "the hover's FFmpeg player is kept, not begun again"
    );
    assert_eq!(
        pin_film_host::film_host(),
        Some(hover.host),
        "the hover's own host is the pin's host now"
    );
    assert_eq!(pin_film_host::hosted_player_pid(), Some(hover.pid));
    assert_eq!(VIDEO_PID.load(Ordering::SeqCst), hover.pid);
    assert!(
        pin_film_host::the_pinned_player_was_begun_in_the_host(),
        "the player the hover began is the pin's own from here"
    );
    assert!(
        unsafe { IsWindow(hover.source) }.as_bool(),
        "the player's window is the same window, still drawing"
    );
    assert_eq!(
        pin_film_thumbnail::the_source_window(),
        Some(hover.source),
        "and it is the picture the Shell is drawing into the pin's host"
    );
    assert_eq!(
        unsafe { GetParent(hover.source) }.ok(),
        None,
        "the source is still a window of the desktop's: a promotion reparents nothing"
    );
    assert_eq!(
        unsafe { GetParent(hover.host) }.ok(),
        None,
        "and neither is the host, which is the pin's window now"
    );
    assert!(
        unsafe { IsWindowVisible(hover.host) }.as_bool(),
        "the taken-up host is shown in the pin's band"
    );
    assert_eq!(VIDEO_HWND.load(Ordering::SeqCst), 0);
    assert_eq!(
        hover_film_host::hover_film_host(),
        None,
        "the hover's handle is handed over rather than left to destroy the pin's host"
    );
}

/// Hover->pin promotion promotes the live host before the first pin paint: the host stays visible
/// (`IsWindowVisible`) and the band the pin paints over it is the alpha-1 hit-test claim
/// (`[1, 1, 1, 1]`) over the live video host, never opaque black or a frozen still.
///
/// GOTCHA: `pin_real_window::the_appwindow_shows` is never written (`write_the_pin_window_appwindow`
/// updates the ex style live), so its empty assertion proves nothing; the host's visibility is the
/// checked fact.
#[test]
fn a_promoted_take_up_paints_transparent_band_over_live_host_without_hiding() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let hover = unsafe { HostedHover::up(&film, &path, 3.0) };
    with_pin(|pin| pin.transport_bar = true);
    pin_stands_in_its_own_window(true);
    pin_real_window::forget_the_appwindow_shows();

    unsafe { show_pinned_window(film.pin_hwnd) };

    assert_eq!(
        pin_film_host::film_host(),
        Some(hover.host),
        "hover host promoted before first pin paint"
    );
    assert!(
        unsafe { IsWindowVisible(hover.host) }.as_bool(),
        "promoted video host stays visible throughout hover->pin"
    );
    assert!(
        pin_real_window::the_appwindow_shows().is_empty(),
        "no SW_HIDE/SW_SHOWNOACTIVATE paid during hover->pin"
    );
    let (band, top, rows) = the_band_one_paint_left(&film);
    assert!(rows > 0, "the pin has a band to assert");
    assert!(
        band.iter().all(|pixel| *pixel == [1, 1, 1, 1]),
        "rows {top}..{} are hit-testable transparent over the live host (no black or frozen still)",
        top + rows,
    );
    drop(hover);
}

/// A take-up on a hover's film promotes the hover's own host as the pin's host: same window, same
/// player, same source and registration, no second decode.
///
/// WHY: the host must stay a top-level desktop window for the Shell thumbnail (`pin_film_thumbnail`),
/// so promotion re-parents nothing (`pin_film_host::promote_the_hover_film_host`): it changes style,
/// owner, band and box only, and the pin's chrome becomes the host's owned window. A road that
/// instead froze the hover and began the pin's own player paid a pause and decoded the file twice.
#[test]
fn an_owned_pin_takes_a_hovered_film_up_by_promoting_its_host() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let hover = unsafe { HostedHover::up(&film, &path, 9.5) };
    clear_restart_count();
    clear_pending_pinned_relaunch();
    pin_film_host::disarm_pin_handover();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    let _ = take_last_spawned_command();

    unsafe { show_pinned_window(film.pin_hwnd) };

    assert_eq!(
        restart_count(),
        0,
        "the hover's player is the pin's player: nothing is begun again behind it"
    );
    assert!(
        take_last_spawned_command().is_none(),
        "and no player process is begun for the take-up at all"
    );
    assert_eq!(
        pin_film_host::film_host(),
        Some(hover.host),
        "the hover's own host is the pin's host now"
    );
    assert_eq!(
        pin_film_host::hosted_player_pid(),
        Some(hover.pid),
        "holding the player the hover began"
    );
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        hover.pid,
        "which is still the player on screen"
    );
    assert!(
        pin_film_host::the_pinned_player_was_begun_in_the_host(),
        "and it is the host's own from here"
    );
    assert!(
        unsafe { IsWindow(hover.source) }.as_bool(),
        "the player's window is the same window, still drawing"
    );
    assert_eq!(
        pin_film_thumbnail::the_source_window(),
        Some(hover.source),
        "and it is the one picture the promoted host draws"
    );

    // The host a hover had is the host a pin has: a top-level window of the desktop's (no
    // `WS_CHILD`, no `WS_EX_TRANSPARENT`/`WS_EX_TOOLWINDOW`, not layered), listed by the Shell
    // (`WS_EX_APPWINDOW`), owning the pin's window (`GetWindow(pin, GW_OWNER)`).
    assert_eq!(
        unsafe { GetWindowLongPtrW(hover.host, GWL_STYLE) } & WS_CHILD.0 as isize,
        0,
        "a window of the desktop's, not a child of the pin's window"
    );
    let ex = unsafe { GetWindowLongPtrW(hover.host, GWL_EXSTYLE) };
    assert_eq!(
        ex & WS_EX_APPWINDOW.0 as isize,
        WS_EX_APPWINDOW.0 as isize,
        "the window the Shell lists for the pin"
    );
    assert_eq!(
        ex & (WS_EX_TRANSPARENT.0 | WS_EX_TOOLWINDOW.0) as isize,
        0,
        "with the press-through it wore for a hover, and its place out of the Shell's lists, gone"
    );
    assert_eq!(
        ex & WS_EX_LAYERED.0 as isize,
        0,
        "and not layered, which is the whole of why the pin's host is a window of its own"
    );
    assert_eq!(
        unsafe { GetWindow(film.pin_hwnd, GW_OWNER) },
        Ok(hover.host),
        "the pin's chrome is the host's own window"
    );
    assert_eq!(
        unsafe { window_rect(hover.host) },
        unsafe { window_rect(film.pin_hwnd) },
        "and the host is the band the pin's window is at"
    );
    assert_eq!(
        unsafe { window_holds_the_topmost_band(hover.host) },
        unsafe { window_holds_the_topmost_band(film.pin_hwnd) },
        "the pair is in one band, whichever band the setting names"
    );
    assert!(
        unsafe { IsWindowVisible(hover.host) }.as_bool(),
        "the picture never left the screen"
    );

    // Nothing of the relaunch road ran: no player held frozen, no handover armed, no pause sent and
    // no frame read back.
    assert!(
        !pin_film_host::pin_handover_armed(),
        "no wait for a second player's first frame"
    );
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        None,
        "and no frozen hover behind the pin"
    );
    assert!(
        !mpv_ipc::noted_lines()
            .iter()
            .any(|line| line.contains("pause")),
        "the film is neither frozen nor released: it simply carries on"
    );
    // The one read a take-up owes is the crop's own question: the output area the player reports
    // drawing into (`osd-dimensions`), asked for the source's client
    // (`pin_film_thumbnail::the_pictures_area` -> `the_outputs_area`). No frame, position or output
    // state a second launch would ask for is read, and no player is begun for it.
    let reads = mpv_ipc::noted_reads();
    assert!(
        reads
            .iter()
            .all(|read| read == &format!("{}:osd-dimensions", hover.pid)),
        "no frame is read back off it for a second launch: {reads:?}"
    );
    assert_eq!(
        hover_film_host::hover_film_host(),
        None,
        "the hover's handle is handed over rather than left to destroy the pin's host"
    );

    // A show of the pin already standing over its film (a box change, the tick's restore) is not a
    // second launch either.
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert_eq!(
        restart_count(),
        0,
        "a pin already standing over its own player is not a film begun again behind it"
    );
    assert!(
        take_last_spawned_command().is_none(),
        "and nothing is spawned for it"
    );

    pin_film_host::disarm_pin_handover();
    clear_pending_pinned_relaunch();
    clear_restart_count();
    drop(hover);
    drop(film);
}

/// A hover whose FFmpeg player has no source up at take-up cannot be adopted, so the pin falls back
/// to its own hosted launch: exactly one player is begun, never two.
#[test]
fn a_hover_that_cannot_be_adopted_falls_back_to_one_pinned_launch() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    let path = PathBuf::from("a-film.mkv");
    with_pin(|pin| pin.path = path.clone());
    // A hover the pin cannot take up: the host holds its player, and that player has no source
    // (`the_hover_player_is_drawing` requires `pin_film_thumbnail::the_source_is_up`).
    let hovered = 0x7FFF_FFFB;
    let host = unsafe { hover_film_host::take_up_the_hover_film_host((0, 0, 320, 180)) }
        .expect("the hover's host");
    // The take-up places the host at the given box on the desktop; made composited-as-nothing here
    // for the reason `a_hovers_own_host_is_erased_black_with_a_pins_frame_in_hand` gives
    // (`keep_a_window_of_the_suite_unseen`).
    unsafe { keep_a_window_of_the_suite_unseen(host) };
    hover_film_host::note_hover_film_host_player(hovered, &path);
    VIDEO_PID.store(hovered, Ordering::SeqCst);
    assert!(
        hover_film_host::the_hover_film_to_adopt(&path).is_none(),
        "a player with no source to move has nothing to move"
    );
    clear_restart_count();

    unsafe { show_pinned_window(film.pin_hwnd) };

    assert_eq!(
        restart_count(),
        1,
        "the pin begins one player of its own, not a second beside the hover's"
    );
    assert_ne!(
        VIDEO_PID.load(Ordering::SeqCst),
        hovered,
        "and the hover's player is not the one the pin now holds"
    );
    unsafe { hover_film_host::take_down_the_hover_film_host() };
}

/// The pin's own level is put on the moved player, and the transport continues from the hover's
/// playhead rather than from zero.
#[test]
fn a_hosted_hover_move_keeps_its_clock_and_takes_the_pins_volume() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let hover = unsafe { HostedHover::up(&film, &path, 41.0) };
    with_pin(|pin| {
        pin.volume.audio = false;
        pin.volume.level = 37;
        pin.volume.playing_at = 0;
        let at = video_loop_playhead(hover.pid, &path).unwrap_or(41.0);
        pin.transport.started = Some((Instant::now(), at));
    });
    clear_restart_count();
    pin_film_host::disarm_pin_handover();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    mpv_ipc::remember_pipe(hover.pid, "the-hovers-moved-pipe", false);

    unsafe { show_pinned_window(film.pin_hwnd) };

    assert!(
        mpv_ipc::noted_lines()
            .iter()
            .any(|line| line.contains(r#""volume",37"#)),
        "the pin's level is applied to the moved player: {:?}",
        mpv_ipc::noted_lines()
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.volume.playing_at)),
        Some(37),
        "and the bar knows the level the player is at"
    );
    let playhead =
        pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin_playhead(&pin.transport)));
    assert!(
        playhead.is_some_and(|at| at >= 41.0),
        "the transport stands at the hover's playhead rather than at zero: {playhead:?}"
    );
    assert!(
        !mpv_ipc::noted_lines()
            .iter()
            .any(|line| line.contains("pause")),
        "and the film is not paused or released by the move"
    );
    mpv_ipc::forget_pipe(hover.pid);
}

/// The hover is frozen where it stands and the pin's player is begun on the very second its picture
/// is at: read back off the player (`time-pos`) rather than estimated from this app's clock,
/// because the frame the user sees is mpv's own last one and both pictures must be the same frame
/// for the swap to be invisible (`pin_playback::begin_the_pinned_film_at_the_hovers_frame`).
#[test]
fn the_hover_is_frozen_on_its_own_frame_and_the_pin_begins_there() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let hovered = 0x7FFF_FFFB;
    film.taken_up_from_a_hover(hovered);
    clear_restart_count();
    pin_film_host::disarm_pin_handover();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    mpv_ipc::remember_pipe(hovered, "the-hovers-pipe", false);
    mpv_ipc::answer_a_read(hovered, "time-pos", Some("412.500000"));
    // The pin holds the front, so the launched player is owed no band ask:
    // `start_mpv_video_playback` sends `mpv_ipc::set_ontop(pid, false)` only when `pinned()` and
    // `!pin_holds_the_front()`. What this test is about is the one line the frozen hover is told.
    let always_on_top = CONFIG.lock().ok().map(|config| config.pin_always_on_top);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }

    unsafe { show_pinned_window(film.pin_hwnd) };

    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}\n",
            r#"{"command":["set_property","pause",true],"async":true}"#
        )],
        "the hover is told to hold where it stands, and the frame it is showing is the freeze — \
         nothing is captured, painted over or hidden"
    );
    assert_eq!(
        mpv_ipc::noted_reads(),
        vec![format!("{hovered}:time-pos")],
        "and the second that frame is at is asked of the player that is showing it"
    );
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        Some((hovered, 412.5)),
        "the hover is what the wait holds, at the second the pin's player was begun on"
    );

    let pinned = VIDEO_PID.load(Ordering::SeqCst);
    let launched = video_loop_playhead(pinned, Path::new("a-film.mkv"))
        .expect("the clock the pin's player is measured by");
    assert!(
        (launched - 412.5).abs() < 0.5,
        "the pin begins at the second the hover froze on rather than at the clock's estimate of \
         it: {launched}"
    );
    let playhead =
        pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin_playhead(&pin.transport)));
    assert!(
        playhead.is_some_and(|at| (at - 412.5).abs() < 0.5),
        "and the bar the pin is drawn against stands there too: {playhead:?}"
    );

    pin_film_host::disarm_pin_handover();
    if let Ok(mut config) = CONFIG.lock() {
        if let Some(always_on_top) = always_on_top {
            config.pin_always_on_top = always_on_top;
        }
    }
    mpv_ipc::forget_pipe(hovered);
    mpv_ipc::forget_pipe(pinned);
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    clear_restart_count();
    drop(film);
}

/// A read that does not answer leaves the clock as the second to begin on, and the take-up goes
/// ahead: a frozen picture this app cannot read is still a frozen picture, and the pin is begun on
/// the caller's estimate, as it was before the read existed (`pin_playback::freeze_the_hover`).
#[test]
fn a_read_that_does_not_answer_leaves_the_clock_as_the_second() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let hovered = 0x7FFF_FFFB;
    film.taken_up_from_a_hover(hovered);
    clear_restart_count();
    pin_film_host::disarm_pin_handover();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    mpv_ipc::remember_pipe(hovered, "a-pipe-that-says-nothing", false);

    unsafe { show_pinned_window(film.pin_hwnd) };

    assert_eq!(
        mpv_ipc::noted_reads(),
        vec![format!("{hovered}:time-pos")],
        "the question is asked, and a player that does not answer is not waited for"
    );
    assert_eq!(restart_count(), 1, "the pin's player is begun all the same");
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        Some((hovered, 0.0)),
        "on this app's own clock, which is what the launch had before the read existed"
    );
    assert!(
        pin_film_host::pin_handover_armed(),
        "and the handover waits for that player's frame as it always does"
    );

    pin_film_host::disarm_pin_handover();
    mpv_ipc::forget_pipe(hovered);
    mpv_ipc::forget_pipe(VIDEO_PID.load(Ordering::SeqCst));
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    clear_restart_count();
    drop(film);
}

/// The hover is retired at the swap and not before it: it is the picture on screen for the whole
/// wait, and a player parked for the loop's retirement (`video_retire::retire_replaced_player`)
/// would be ended as soon as the replacement's source window is up — before its frame is proved —
/// leaving a blank band while the new player decodes (`pin_film_host::FrozenHover`).
#[test]
fn the_frozen_hover_is_retired_only_once_the_pin_has_the_frame() {
    let _room = the_room_to_itself();
    let previous_retirement = VIDEO_RETIREMENT
        .lock()
        .ok()
        .and_then(|mut held| held.take());
    let film = StandingFilm::new();
    let hovered = 0x7FFF_FFFB;
    film.taken_up_from_a_hover(hovered);
    let hover = unsafe { StandingHover::up() };
    clear_restart_count();
    pin_film_host::disarm_pin_handover();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    mpv_ipc::remember_pipe(hovered, "the-hovers-pipe", false);
    mpv_ipc::answer_a_read(hovered, "time-pos", Some("7.000000"));
    unsafe { show_pinned_window(film.pin_hwnd) };

    // The wait goes on with the hover as the picture: nothing has ended it and nothing has parked it
    // for the loop to end.
    let drawn = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(drawn);
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };
    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::Waiting
        ),
        "a window with no frame proved is still a wait"
    );
    assert!(
        hover.shown(),
        "and the hover is what the user is looking at"
    );
    assert!(
        VIDEO_RETIREMENT
            .lock()
            .ok()
            .and_then(|held| *held)
            .is_none(),
        "with the hover's player held for the handover rather than parked for the loop to end"
    );
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        Some((hovered, 7.0)),
        "still the picture on screen"
    );

    // The frame: the swap is made, and only now is the hover let go of.
    the_hosted_player_has_the_frame(drawn, "7.000000");
    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::HandedOver
        ),
        "the frame the hover froze is the frame the pin has"
    );
    assert!(!hover.shown(), "so the hover goes");
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        None,
        "and its player with it"
    );

    if let Ok(mut held) = VIDEO_RETIREMENT.lock() {
        *held = previous_retirement;
    }
    pin_film_host::disarm_pin_handover();
    mpv_ipc::forget_pipe(hovered);
    mpv_ipc::forget_pipe(VIDEO_PID.load(Ordering::SeqCst));
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    clear_restart_count();
    drop(film);
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// A film the user had held stays held after the handover: the launched player is begun paused only
/// to hold the hover's frame, and a hold that is the user's is not released there
/// (`pin_playback::pinned_is_held`, `PinTransport::paused_at`).
#[test]
fn a_film_the_user_held_stays_held_at_the_handover() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    film.taken_up_from_a_hover(101);
    let hover = unsafe { StandingHover::up() };
    with_pin(|pin| pin.transport.held(0.0));
    clear_restart_count();
    pin_film_host::disarm_pin_handover();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    unsafe { show_pinned_window(film.pin_hwnd) };

    let drawn = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(drawn);
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };
    the_hosted_player_has_the_frame(drawn, "0.000000");

    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::HandedOver
        ),
        "the swap is made on the frame, held or not"
    );
    assert!(
        !mpv_ipc::noted_lines().iter().any(|line| line
            == &format!(
                "{}\n",
                r#"{"command":["set_property","pause",false],"async":true}"#
            )),
        "and a film the user was holding is not set going by it: {:?}",
        mpv_ipc::noted_lines()
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.transport.paused_at)),
        Some(0.0),
        "the pin's own transport still says the film is held, which is what the bar is drawn from"
    );
    assert!(
        !hover.shown(),
        "with the hover down like any other handover"
    );

    pin_film_host::disarm_pin_handover();
    mpv_ipc::forget_pipe(VIDEO_PID.load(Ordering::SeqCst));
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    clear_restart_count();
    drop(film);
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// A pin that goes away down another road (closed, or collapsed) takes the frozen hover with it:
/// nothing is left for that player to be the picture of, and a frozen player nobody holds is a
/// process this app would never end (`pin_film_host::settle_pin_handover` disarms and retires it).
#[test]
fn a_pin_that_goes_away_takes_the_frozen_hover_with_it() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let hovered = 0x7FFF_FFFB;
    film.taken_up_from_a_hover(hovered);
    clear_restart_count();
    pin_film_host::disarm_pin_handover();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    mpv_ipc::remember_pipe(hovered, "the-hovers-pipe", false);
    mpv_ipc::answer_a_read(hovered, "time-pos", Some("3.000000"));
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        Some((hovered, 3.0)),
        "the take-up is holding the hover"
    );

    // The pin goes away: the close owns the teardown and there is no pin for the swap to be made on.
    stand_pin(None);

    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::Waiting
        ),
        "a wait with no pin behind it is not a handover"
    );
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        None,
        "and the hover it froze is ended with the pin it was being kept for"
    );

    pin_film_host::disarm_pin_handover();
    mpv_ipc::forget_pipe(hovered);
    mpv_ipc::forget_pipe(VIDEO_PID.load(Ordering::SeqCst));
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    clear_restart_count();
    drop(film);
}
/// A host nothing has drawn into yet is a black rectangle over the band (the hover's film blanked),
/// so it is created hidden and shown only once its player's source window is up
/// (`pin_film_host::the_hosted_player_is_drawing`); the tick's road
/// (`video_playback::ensure_video_window_topmost`) is what shows it then.
#[test]
fn a_host_with_no_film_in_it_is_not_on_screen() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");

    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool(),
        "the host is made where the band is and left off the screen until there is a picture in it"
    );

    let child = unsafe { a_source_of_the_host(host) };
    assert!(
        pin_film_host::the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)),
        "the player has put a child of its own under the host"
    );

    let _ = ensure_video_window_topmost(
        film.box_.0,
        film.box_.1,
        (film.box_.2 - film.box_.0).max(1),
        (film.box_.3 - film.box_.1).max(1),
    );
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool(),
        "and the tick's own road is what shows the band once the film is drawing in it"
    );

    unsafe {
        put_away_a_window_of_the_suite(child);
    };
}

/// A hosted film's resize asks the surface for no row of slack, and a pin with no host still does.
/// The slack's mechanism is the pin's window moving a pixel on every paint so the desktop redraws
/// the strip a shrink gives up; a film host is placed independently at the band and does not ride
/// that move, so the band's claim rows would shift over a film that stayed — jitter on every paint
/// (`paint::a_resize_asks_the_surface_for_a_row_of_slack`). A native pin's picture is this app's
/// own pixels and lands on the box either way, so it keeps the ghost-clearing row.
#[test]
fn a_resize_of_a_pin_with_a_film_host_asks_the_surface_for_no_row_of_slack() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();

    // A pin with no host standing is the native road: its picture is this app's own pixels and lands
    // on the box the hand asked for either way, so it keeps the row that clears its ghost.
    assert!(
        pin_film_host::film_host().is_none(),
        "a pin that has not been shown has no host yet"
    );
    assert!(paint::a_resize_asks_the_surface_for_a_row_of_slack(
        true,
        pin_film_host::film_host().is_some()
    ));

    unsafe { show_pinned_window(film.pin_hwnd) };
    assert!(
        pin_film_host::film_host().is_some(),
        "the pin's film is drawn in a host"
    );

    assert!(
        !paint::a_resize_asks_the_surface_for_a_row_of_slack(
            true,
            pin_film_host::film_host().is_some()
        ),
        "the row a resize paints with is the row a hosted film's window would bob by"
    );
    assert!(
        !paint::a_resize_asks_the_surface_for_a_row_of_slack(
            false,
            pin_film_host::film_host().is_some()
        ),
        "and a paint that is not a resize asks for nothing at all"
    );
}

/// The topmost road is for players placed from the outside; the host is already where the pin is
/// and the band is what says where the picture goes. So the box the road was handed is not the
/// host's, and a host still starting is shown by it — the band is owed its picture back
/// (`pin_film_host::set_the_pin_film_host_visible`).
#[test]
fn the_topmost_road_neither_moves_nor_raises_the_host() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    // The player's own window, adopted as the source (`a_source_of_the_host`), is the film drawing
    // in the band (`pin_film_host::the_hosted_player_is_drawing`); the host is the picture's
    // window, which the topmost road shows again.
    let child = unsafe { a_source_of_the_host(host) };

    hide_pinned_player_window();
    let elsewhere = (100, 100, 700, 500);
    let placed = ensure_video_window_topmost(
        elsewhere.0,
        elsewhere.1,
        elsewhere.2 - elsewhere.0,
        elsewhere.3 - elsewhere.1,
    );

    assert!(placed, "the band is owed its picture back");
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool(),
        "and the window the band is seen through is the host"
    );
    assert_eq!(
        unsafe { window_rect(host) },
        film.box_,
        "at the pin's band rather than at the box a top-level player would have been given"
    );

    unsafe {
        put_away_a_window_of_the_suite(child);
    };
}

/// Whether a hosted film is drawing is asked of the player's own window as the source:
/// `pin_film_host::the_hosted_player_is_drawing(pid)` requires the host's recorded player to equal
/// `pid` and `pin_film_thumbnail::the_source_is_up(pid)`. A host with no source recorded for the
/// player draws nothing, and the source window going ends it.
#[test]
fn the_film_is_drawing_when_the_players_own_window_is_the_source() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    pin_film_host::note_hosted_player(pid, None);

    assert!(
        !pin_film_host::the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)),
        "a host with no source recorded has nothing of the film to show yet"
    );

    let source = unsafe { a_source_of_the_host(host) };

    assert!(
        pin_film_host::the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)),
        "a window of the player's own process, adopted as the source, is the film on screen"
    );

    unsafe {
        put_away_a_window_of_the_suite(source);
    };

    assert!(
        !pin_film_host::the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)),
        "and the window going is the film not being drawn anywhere"
    );
}

/// A dead hosted player's host goes off the screen with it: `stop_pinned_player` ends by
/// `pin_film_host::take_the_film_off_the_band`, which unregisters the picture and hides the host —
/// a host left standing is a black rectangle over the band a file step has just covered.
#[test]
fn a_stopped_pinned_player_leaves_no_empty_host_over_the_band() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let drawn = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(drawn);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };
    unsafe {
        let _ = ShowWindow(host, SW_SHOWNOACTIVATE);
    }

    // The player the pin's media holds is `PlayerProcess::Noted(drawn)` (test stand-in: its kill is
    // a no-op), and `note_player_process` records the image name the kill path checks
    // (`ffplay_window::video_process_image_for`); `terminate_player_pid` never ends
    // `std::process::id()`, so the sweep leaves this test's own process alone while the bookkeeping
    // still runs.
    note_player_process(drawn, MPV_IMAGE_NAME);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.video_process = Some(PlayerProcess::Noted(drawn));
        }
    }

    stop_pinned_player();

    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool(),
        "the host is a black rectangle once its player is gone, so it goes with the player rather \
         than standing over the frame a file step put in its place"
    );

    unsafe {
        put_away_a_window_of_the_suite(child);
    };
}

/// A pin shown a picture after a hosted film takes the host off the band as it takes the film down:
/// the host is a black rectangle where the picture is about to be painted, and waiting for the next
/// show to destroy it leaves that rectangle over the band in the meantime
/// (`pin_swap::swap_pinned_media` -> `take_down_pinned_media` -> `take_the_film_off_the_band`).
#[test]
fn a_swap_from_a_hosted_film_to_a_picture_takes_the_host_off_the_band() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let drawn = 0x7FFF_FFFA;
    film.drawn_in_the_host(drawn);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };
    unsafe {
        let _ = ShowWindow(host, SW_SHOWNOACTIVATE);
    }
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool(),
        "the film's host is the picture the pin is showing"
    );

    let mut picture = create_loading_media(320, 240);
    picture.media_type = MediaType::StaticImage;
    let swap = swap_pinned_media(PinAnswer {
        path: PathBuf::from("a-picture.png"),
        update: PinUpdate {
            content: film.box_,
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            volume: 100,
        },
        media: Some(picture),
        walk: None,
        arc: PinArc::new(),
    });

    assert!(
        matches!(swap, PinSwap::Ready(_)),
        "a picture has no player to wait for"
    );
    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool(),
        "the host the film was drawn in goes off the band with the film, rather than standing as \
         a black rectangle over the picture that replaces it"
    );
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// A retired player is ended when its replacement has arrived, and a hosted replacement arrives
/// when its source window is up (`pin_film_host::the_players_window_is_up` ->
/// `ffplay_window::video_window_for`, which returns the adopted hosted source;
/// `pin_film_host::the_hosted_player_is_drawing` adds the host pairing) — not when a top-level
/// handle is published (`video_retire::settle_video_retirement`).
#[test]
fn a_hosted_replacement_ends_the_retirement_it_took_over_from() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.load(Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_retirement = VIDEO_RETIREMENT
        .lock()
        .ok()
        .and_then(|mut held| held.take());

    let film = StandingFilm::new();
    let drawn = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(drawn);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };

    // The replacement is this test's own process, recorded under the image it runs: alive as far as
    // the check is concerned, which makes its arrival the only thing that can end the wait
    // (`ffplay_window::is_player_pid_alive`, `note_player_process`).
    let image = std::env::current_exe()
        .ok()
        .and_then(|exe| {
            exe.file_name()
                .map(|name| name.to_string_lossy().into_owned())
        })
        .expect("this test's own executable");
    note_player_process(drawn, Box::leak(image.into_boxed_str()));
    if let Ok(mut held) = VIDEO_RETIREMENT.lock() {
        *held = Some(VideoRetirement {
            retiring: 0x7FFF_FFFC,
            replacement: drawn,
            started: Instant::now(),
        });
    }

    settle_video_retirement();

    assert!(
        VIDEO_RETIREMENT
            .lock()
            .ok()
            .and_then(|held| *held)
            .is_none(),
        "the hosted replacement's child is the film on screen, so the player it replaced is ended \
         now rather than at the ten-second bound"
    );

    if let Ok(mut held) = VIDEO_RETIREMENT.lock() {
        *held = previous_retirement;
    }
    note_player_process(previous_pid, previous_image);
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// A swap onto a hosted film is answered by the picture changing hands, not by the player's window
/// being up or its source merely adopted: the box is what the picture in it is cropped to, so
/// installing on those is the next film's box over the previous film's last frame
/// (`PinSwapHold::settle` -> `pin_film_thumbnail::the_source_is_standing_try`).
#[test]
fn a_hosted_swaps_wait_is_answered_by_the_picture_changing_hands() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    // The source this test stands is the test's own process's, so the player the host holds has to
    // be this process as well (`pin_film_host::the_hosted_player_is_drawing`).
    let drawn = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(drawn);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    // The outgoing film's source, recorded for the host (`pin_film_thumbnail::note_the_source`): the
    // picture the step's box is cropped to, and the one the incoming source must take over before
    // the box may change.
    let outgoing = unsafe { a_source_of_the_host(host) };

    let mut media = create_loading_media(320, 240);
    media.media_type = MediaType::Video;
    media.video_process = Some(PlayerProcess::Noted(drawn));
    let mut hold = PinSwapHold {
        file: PinInstallable {
            path: PathBuf::from("the-next-film.mkv"),
            update: PinUpdate {
                content: film.box_,
                dpi: 96,
                screen_height: TEST_SCREEN_HEIGHT,
                volume: 100,
            },
            media,
            audio: None,
            walk: None,
        },
        arc: PinArc::new(),
        started: Instant::now(),
    };

    // A source adopted for the incoming player with its frame not yet proved has drawn nothing: the
    // picture the pin is showing is still the outgoing film's, so the swap's wait is not answered
    // (`PinSwapHold::settle`).
    assert_eq!(
        hold.settle(),
        None,
        "the next film's window is up and its frame is not, so the box it would be laid out in is \
         still the previous film's"
    );

    // The picture changes hands: the source the swap's own player made is adopted, placed at the
    // film's own size, and — its video output configured for a frame — handed the host
    // (`pin_film_thumbnail::hand_the_picture_over`).
    mpv_ipc::answer_a_read(
        drawn,
        "video-params",
        Some(r#"{"w":320,"h":180,"dw":320,"dh":180}"#),
    );
    the_hosted_player_has_the_frame(drawn, "0.000000");
    let next_source = unsafe { a_players_own_window() };
    unsafe { pin_film_thumbnail::adopt_the_source(next_source, drawn, host) };
    pin_film_thumbnail::hand_the_picture_over(host);

    assert_eq!(
        hold.settle(),
        Some(PinSwapWait::Arrived),
        "the source standing in the host is the next film, so the box and the frame in it go in \
         together rather than the box going in on its own"
    );

    unsafe {
        put_away_a_window_of_the_suite(next_source);
    };
    unsafe { put_away_a_window_of_the_suite(outgoing) };
}
/// On the thumbnail road the pin's film is the player's own window of the desktop's and the host
/// only shows it: the launch names no window of this app's (`--wid`), and the command line carries
/// the box the player's window is made at rather than `--ontop` holding it over the pin.
#[test]
fn a_pin_drawn_through_a_thumbnail_is_begun_with_no_window_of_this_apps() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    pin_film_host::film_host().expect("the film's host");

    let path = Path::new("a-film.mkv");
    let args = video_launch::mpv_args(
        path, 0, 0, 320, 240, 0.0, false, 80, None, false, false, None, "rhp-test", false, false,
        false,
    );
    assert!(
        args.iter().any(|arg| arg == "--geometry=320x240+0+0"),
        "the box the player's own window is made at is still named: {args:?}"
    );
    assert!(
        !args.iter().any(|arg| arg == "--ontop"),
        "and the film is not held over the pin it is seen in: {args:?}"
    );
    assert!(
        !args.iter().any(|arg| arg.starts_with("--wid")),
        "and no window of this app's is named, because the player makes its own: {args:?}"
    );
}

/// The geometry the strips of chrome are carried in, read the way the paint and the placement read
/// it: the window's own size, and the two strips' heights as the pin settled them.
fn the_strips_geometry() -> (i32, i32, i32, i32) {
    pin_state()
        .and_then(|pinned| {
            pinned.pin().map(|pin| {
                let (width, height) = pin.window_size();
                (
                    width,
                    height,
                    pin.caption,
                    pinned_transport_height(pin.dpi, pin.transport_bar),
                )
            })
        })
        .expect("the pin the strips are carried for")
}

/// A film host composites over the pin's layered surface, so chrome painted into the pin's bitmap
/// would sit under the film; the chrome therefore lives in layered child strips of the pin's own
/// window that stand over the host, carrying the pixels the pin painted for them into
/// `CHROME_SURFACE`/`TRANSPORT_SURFACE` (`pin_chrome_strips`).
#[test]
fn the_chrome_of_a_hosted_film_stands_over_it() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");
    let transport = pin_chrome_strips::transport_strip().expect("the transport's strip of its own");
    let volume = pin_chrome_strips::volume_strip().expect("the volume popup's strip of its own");
    assert!(
        !unsafe { IsWindowVisible(caption) }.as_bool()
            && !unsafe { IsWindowVisible(transport) }.as_bool()
            && !unsafe { IsWindowVisible(volume) }.as_bool(),
        "a strip comes into the world off the screen, with nothing painted in it yet"
    );

    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");

    for strip in [caption, transport, volume] {
        assert_eq!(
            unsafe { GetParent(strip) }.ok(),
            Some(film.pin_hwnd),
            "the strips are children of the pin's own window, like the host they stand over"
        );
        assert!(
            !unsafe { IsWindowEnabled(strip) }.as_bool(),
            "a disabled strip is skipped by `WindowFromPoint`, which is what keeps a press on the \
             chrome a press on the pin"
        );
        assert_ne!(
            unsafe { GetWindowLongPtrW(strip, GWL_EXSTYLE) } & WS_EX_LAYERED.0 as isize,
            0,
            "per-pixel alpha is what a strip is composited by"
        );
        assert_ne!(
            unsafe { GetWindowLongPtrW(strip, GWL_STYLE) } & WS_DISABLED.0 as isize,
            0,
            "and it is disabled by style as well as by answer"
        );
    }

    // Above the host: the host is a window of the desktop's that owns the pin's window
    // (`GetWindow(pin, GW_OWNER)`), and the strips are that window's children — so the whole pin,
    // chrome included, stands over the picture rather than the other way round.
    assert_eq!(
        unsafe { GetWindow(film.pin_hwnd, GW_OWNER) },
        Ok(host),
        "the host owns the pin's window, which is what keeps the chrome over the film"
    );
}

/// The strips stand where the chrome is painted: the caption across the window's first rows and
/// the transport across its last, the rows `paint::render_pinned_preview_at` paints them into
/// (`paint::pinned_paint` reads `pin.caption` and `pinned_transport_height`).
#[test]
fn the_chrome_strips_of_a_hosted_film_stand_where_the_chrome_is_painted() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let box_ = film.box_;
    let (width, height, caption_height, transport_height) = the_strips_geometry();

    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");
    assert_eq!(
        unsafe { window_rect(caption) },
        (
            box_.0,
            box_.1,
            box_.0 + width,
            box_.1 + caption_height.max(1)
        ),
        "the caption's strip is the window's first rows, which is where the caption is painted"
    );

    let transport = pin_chrome_strips::transport_strip().expect("the transport's strip of its own");
    assert_eq!(
        unsafe { window_rect(transport) },
        (
            box_.0,
            box_.1 + height - transport_height.max(1),
            box_.0 + width,
            box_.1 + height
        ),
        "the transport's strip is the window's last rows, which is where the bar is painted"
    );
}

/// The strips belong to the band, and the band is what a resize changes: they follow the pin's box
/// wherever the loop is told it, at the same point the host is re-placed at
/// (`pin_lifecycle::place_pinned_siblings` -> `pin_film_host::place_the_pin_film_host` ->
/// `pin_chrome_strips::place_the_chrome_strips`).
#[test]
fn the_chrome_strips_of_a_hosted_film_follow_the_band() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    unsafe { show_pinned_window(film.pin_hwnd) };

    let wider = (
        film.box_.0,
        film.box_.1,
        film.box_.0 + 400,
        film.box_.1 + 300,
    );
    with_pin(|pin| pin.content = wider);
    place_pinned_siblings();
    let (_, _, caption_height, transport_height) = the_strips_geometry();

    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");
    assert_eq!(
        unsafe { window_rect(caption) },
        (wider.0, wider.1, wider.2, wider.1 + caption_height.max(1)),
        "the caption's strip is at the head of the band the pin now shows its film through"
    );

    let transport = pin_chrome_strips::transport_strip().expect("the transport's strip of its own");
    assert_eq!(
        unsafe { window_rect(transport) },
        (wider.0, wider.3 - transport_height.max(1), wider.2, wider.3),
        "and the transport's strip is at its foot"
    );
}

/// The strips are the pin's window's, not the host's: the host goes down and they stand
/// (`pin_film_host::take_down_the_pin_film_host` destroys only the host), and a hosted film's park
/// (`pin_drag::hide_pinned_player_window` ->
/// `pin_drag::set_pinned_player_window_visible(false)`) asks the host nothing — hiding it would
/// blank the standing registration — so the chrome stays up.
#[test]
fn the_chrome_strips_outlive_the_film_host() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let caption = pin_chrome_strips::caption_strip().expect("the strips are made with the window");
    let transport = pin_chrome_strips::transport_strip().expect("both of them");

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    assert!(pin_film_host::film_host().is_none(), "the host is gone");
    assert!(
        unsafe { IsWindow(caption) }.as_bool() && unsafe { IsWindow(transport) }.as_bool(),
        "and the strips stand: they are the pin window's, and the next take-up places them again"
    );
    assert!(
        pin_chrome_strips::caption_strip().is_some()
            && pin_chrome_strips::transport_strip().is_some(),
        "with the handles kept as well as the windows"
    );

    // And the on-screen half of the same question: `hide_pinned_player_window` leaves a hosted
    // film's host alone (`pin_drag::set_pinned_player_window_visible` hides only a top-level player
    // window), and the strips stay visible because the pin's chrome state still asks for them —
    // their visibility follows `pin_chrome_strips::sync_the_chrome_strips`, never the host's.
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let caption = pin_chrome_strips::caption_strip().expect("the strips are made with the window");
    let transport = pin_chrome_strips::transport_strip().expect("both of them");
    let child = unsafe { a_source_of_the_host(host) };
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert!(
        unsafe { IsWindowVisible(caption) }.as_bool()
            && unsafe { IsWindowVisible(transport) }.as_bool(),
        "a film that is not parked is a film the chrome stands over"
    );

    hide_pinned_player_window();
    assert!(
        unsafe { IsWindowVisible(caption) }.as_bool()
            && unsafe { IsWindowVisible(transport) }.as_bool(),
        "a park takes the picture off the screen, and the chrome stays over the cover"
    );

    assert!(
        unsafe { IsWindowVisible(caption) }.as_bool()
            && unsafe { IsWindowVisible(transport) }.as_bool(),
        "and the unpark is the picture back under the same chrome"
    );
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// The strips follow the chrome's own state, apart: the caption comes and goes with
/// `pin.chrome.caption` and the transport with `pin.chrome.bar`, on the clock the pin's strips are
/// already on — a strip the pin is not painting is a strip off the screen
/// (`pin_chrome_layout::PinChrome`, `pin_chrome_strips::sync_the_chrome_strips`).
#[test]
fn the_chrome_strips_of_a_hosted_film_carry_the_chrome_state() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");
    let transport = pin_chrome_strips::transport_strip().expect("the transport's strip of its own");
    let child = unsafe { a_source_of_the_host(host) };
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert!(
        unsafe { IsWindowVisible(caption) }.as_bool()
            && unsafe { IsWindowVisible(transport) }.as_bool(),
        "the chrome the pin shows the strips carry"
    );

    // The caption asked away, on the repaint the ask is answered by: the pin paints no caption,
    // and the strip that carried it goes off the screen with it.
    with_pin(|pin| pin.chrome.caption = false);
    unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };
    assert!(
        !unsafe { IsWindowVisible(caption) }.as_bool(),
        "a caption the pin is not painting is a caption off the screen"
    );
    assert!(
        unsafe { IsWindowVisible(transport) }.as_bool(),
        "and the transport, asked for still, stays"
    );

    // The transport the same way, and both back together.
    with_pin(|pin| {
        pin.chrome.caption = true;
        pin.chrome.bar = false;
    });
    unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };
    assert!(
        !unsafe { IsWindowVisible(transport) }.as_bool(),
        "a bar the pin is not painting is a bar off the screen"
    );

    with_pin(|pin| pin.chrome.bar = true);
    unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };
    assert!(
        unsafe { IsWindowVisible(caption) }.as_bool()
            && unsafe { IsWindowVisible(transport) }.as_bool(),
        "and what the chrome asks for again, the strips carry again"
    );
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// The volume popup is over a hosted film's picture the way the chrome is: the panel drawn into the
/// pin's own surface sits under the film host, so a strip of the popup's footprint stands over the
/// host while it is open — the panel visible, the press still the pin's (`pin_chrome_strips`,
/// `pin_chrome::volume_popup_bounds`).
#[test]
fn the_volume_popup_of_a_hosted_film_stands_over_it() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| {
        pin.transport_bar = true;
        pin.volume.open = true;
        pin.volume.level = 40;
    });
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let volume = pin_chrome_strips::volume_strip().expect("the volume popup's strip");
    unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };

    assert!(
        unsafe { IsWindowVisible(volume) }.as_bool(),
        "an open popup over a hosted film is a popup the strip carries"
    );
    assert_eq!(
        unsafe { GetWindow(film.pin_hwnd, GW_OWNER) },
        Ok(host),
        "and the strip is a child of the pin, which the host owns: the popup stands over the film"
    );

    let popup = pinned_volume_geometry().expect("the popup the pin has open");
    let (width, height) = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_size()))
        .expect("the pin the popup is placed in");
    let bounds = pin_chrome::volume_popup_bounds(&popup, width, height);
    assert_eq!(
        unsafe { window_rect(volume) },
        (
            film.box_.0 + bounds.left,
            film.box_.1 + bounds.top,
            film.box_.0 + bounds.right,
            film.box_.1 + bounds.bottom,
        ),
        "the strip is the popup's footprint, shadow and edge margin and all"
    );

    with_pin(|pin| pin.volume.open = false);
    unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };
    assert!(
        !unsafe { IsWindowVisible(volume) }.as_bool(),
        "and a popup put away is a strip off the screen again"
    );
}

/// The strips belong to the pin's own window rather than to its film's host: they are made with the
/// window (`pin_real_window::real_pin_window_at` -> `pin_chrome_strips::take_the_strips_up`),
/// before any host, and exist on every road — a hosted film, a park, a cover, a top-level player,
/// or a picture this app draws itself (`pin_chrome_strips`).
#[test]
fn the_strips_belong_to_the_pins_window_not_its_film_host() {
    let _room = the_room_to_itself();
    // No take-up: the host is made when the pin is shown, and the strips are already here.
    let film = StandingFilm::new();

    assert!(
        pin_film_host::film_host().is_none(),
        "no take-up, no host — and the strips are here anyway"
    );
    for strip in [
        pin_chrome_strips::caption_strip().expect("the caption's strip, made with the window"),
        pin_chrome_strips::transport_strip().expect("the transport's, made with it"),
    ] {
        assert_eq!(
            unsafe { GetParent(strip) }.ok(),
            Some(film.pin_hwnd),
            "a strip is a child of the pin's own window"
        );
        assert!(
            !unsafe { IsWindowEnabled(strip) }.as_bool(),
            "a disabled strip is skipped by `WindowFromPoint`, so a press on the chrome stays a \
             press on the pin"
        );
        assert_ne!(
            unsafe { GetWindowLongPtrW(strip, GWL_EXSTYLE) } & WS_EX_LAYERED.0 as isize,
            0,
            "per-pixel alpha is what a strip is composited by"
        );
        assert_ne!(
            unsafe { GetWindowLongPtrW(strip, GWL_STYLE) } & WS_DISABLED.0 as isize,
            0,
            "and it is disabled by style as well as by answer"
        );
        assert!(
            !unsafe { IsWindowVisible(strip) }.as_bool(),
            "a strip comes into the world off the screen, with nothing painted in it yet"
        );
    }
}

/// The pin's bitmap carries no chrome: the caption's and the transport's rows hold only the pin's
/// claim on the point, and the chrome lives in the strips (`pin_chrome_strips`).
///
/// With no film host standing, the film band is opaque black and not the alpha-1 claim: there is no
/// film behind it to see through, so the rows read `[0, 0, 0, 255]`
/// (`pin_film_host::the_band_has_no_host` -> `src/ui/preview_window/media_data.rs::fill_band_opaque`).
#[test]
fn the_pins_bitmap_carries_no_chrome_only_the_claim_on_its_rows() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);

    // The paint's own surface, read out of a window of the test's own rather than the pin's:
    // what is asserted is the pixels the paint composed, not the window they were blitted to.
    let hwnd = HWND(0x1000 as *mut _);
    unsafe { render_pinned_preview_at(hwnd, film.box_.0, film.box_.1) };

    let (width, height, caption, transport) = pin_state()
        .and_then(|pinned| {
            pinned.pin().map(|pin| {
                let (width, height) = pin.window_size();
                (
                    width,
                    height,
                    pin.caption,
                    pinned_transport_height(pin.dpi, pin.transport_bar),
                )
            })
        })
        .expect("the pin the paint read");
    assert!(
        caption > 0 && transport > 0,
        "the pin owes both strips, so both rows are asserted"
    );
    let bits = ensure_layered_surface(hwnd.0 as isize, width as u32, height as u32)
        .expect("the surface the paint drew into");
    let surface = unsafe { std::slice::from_raw_parts(bits, width as usize * height as usize * 4) };
    let pixel = |row: usize, column: usize| -> &[u8] {
        &surface[(row * width as usize + column) * 4..][..4]
    };
    for row in 0..caption as usize {
        for column in 0..width as usize {
            assert_eq!(
                pixel(row, column),
                &[0, 0, 0, 255],
                "row {row} column {column}: the caption's rows are the pin's claim, not its chrome"
            );
        }
    }
    for row in (height - transport) as usize..height as usize {
        for column in 0..width as usize {
            assert_eq!(
                pixel(row, column),
                &[0, 0, 0, 255],
                "row {row} column {column}: the transport's rows are the pin's claim, not its bar"
            );
        }
    }

    // And the chrome was still painted — into the strips' own surfaces, which is where the sync
    // carries it onto the screen from.
    CHROME_SURFACE.with(|cell| {
        assert_eq!(
            cell.borrow()
                .as_ref()
                .map(|surface| (surface.width, surface.height)),
            Some((width as u32, caption as u32)),
            "the caption is painted once, for the strips"
        );
    });
    TRANSPORT_SURFACE.with(|cell| {
        assert_eq!(
            cell.borrow()
                .as_ref()
                .map(|surface| (surface.width, surface.height)),
            Some((width as u32, transport as u32)),
            "and the bar with it"
        );
    });
}

/// A film with no host carries its chrome in the strips too: the pin paints no chrome pixels, and
/// the strips stand over its rows (`pin_chrome_strips`). A pin not in a window of its own is the
/// top-level player road (`pin_film_host::the_film_is_shown_in_a_host` false); the test stands
/// that state by taking the host down.
#[test]
fn a_film_without_a_host_carries_its_chrome_in_the_strips() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    // The top-level road: the player is a window of the desktop's, so the pin keeps no host.
    unsafe { pin_film_host::take_down_the_pin_film_host() };
    assert!(
        pin_film_host::film_host().is_none(),
        "no host stands in this pin's band"
    );

    unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip");
    let transport = pin_chrome_strips::transport_strip().expect("the transport's");
    assert!(
        unsafe { IsWindowVisible(caption) }.as_bool()
            && unsafe { IsWindowVisible(transport) }.as_bool(),
        "the chrome the pin shows the strips carry, host or no host"
    );
}

/// Only a really hovered pin shows its chrome: the geometric question comes first
/// (`pin_chrome_layout::pin_chrome_near`), then the window under the pointer
/// (`pin_chrome_layout::pin_chrome_occluded`). The strips are `WS_DISABLED`, so `WindowFromPoint`
/// skips them and the pin's own window comes back wherever the pointer is over the pin; a window
/// of the pin's film counts as the pin's own (`pin_chrome_layout::a_window_of_the_pins_own`).
#[test]
fn a_hover_over_the_pin_itself_asks_its_chrome_back() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    // The step's own state: `PinChrome::hidden()` with no test-only arrival (`PinChrome::on_arrival`)
    // armed, on a film's pin whose bar the pointer below is near.
    with_pin(|pin| {
        pin.chrome = PinChrome::hidden();
        pin.transport_bar = true;
    });
    let hwnd = pin_real_window::real_pin_window().expect("the pin's own window");
    stand_window_at_point_in(Some(hwnd.0 as isize));

    let window = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up");
    let changed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(
            pin,
            Instant::now(),
            Some((window.0 + 5, window.3 - 1)),
        ))
    });
    let bar = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.chrome.bar))
        .unwrap_or(false);

    stand_window_at_point_in(None);
    drop(film);
    assert_eq!(
        changed,
        Some(true),
        "a pointer over the pin's own window is a hover, which shows the bar again"
    );
    assert!(bar, "and the bar is what the hover asked back");
}

/// The other half: a pointer geometrically near the pin but over another window standing over it is
/// not a hover, so the chrome stays hidden (`pin_chrome_layout::refresh_pin_chrome` ->
/// `pin_chrome_occluded`).
#[test]
fn a_pointer_over_a_window_covering_the_pin_shows_no_chrome() {
    let _room = the_room_to_itself();
    let _film = StandingFilm::new();
    with_pin(|pin| {
        pin.chrome = PinChrome::hidden();
        pin.transport_bar = true;
    });
    // A foreign window handle as `WindowFromPoint`'s answer (`stand_window_at_point_in`): a
    // covering window standing over the pin.
    stand_window_at_point_in(Some(0x2000));

    let window = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up");
    let changed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(
            pin,
            Instant::now(),
            Some((window.0 + 5, window.3 - 1)),
        ))
    });
    let bar = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.chrome.bar))
        .unwrap_or(true);

    stand_window_at_point_in(None);
    assert_eq!(
        changed,
        Some(false),
        "an occluded pointer asks for nothing, so no repaint is owed"
    );
    assert!(!bar, "and the bar stays hidden under the covering window");
}

/// The margin around the pin is no place a window can stand over it: `pin_chrome_near` reaches
/// `PIN_CHROME_NEAR_PIXELS` past the pin's own edge, and `pin_chrome_occluded` answers false
/// outside `pin.window_box()`. So a hand one pixel above the caption asks for the caption, and the
/// window standing under it is never consulted (`pin_chrome_layout::pin_chrome_occluded`).
#[test]
fn a_pointer_in_the_margin_above_the_pin_asks_its_chrome_back() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| {
        pin.chrome = PinChrome::hidden();
        pin.transport_bar = true;
    });
    // Somebody else's window under the point: the desktop a hand that left the pin is over.
    stand_window_at_point_in(Some(0x2000));

    let window = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up");
    let changed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(
            pin,
            Instant::now(),
            Some((window.0 + 5, window.1 - 1)),
        ))
    });
    let chrome =
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar)));

    stand_window_at_point_in(None);
    drop(film);
    assert_eq!(
        changed,
        Some(true),
        "a hand one pixel above the caption asks for it, whatever window stands under it"
    );
    assert_eq!(
        chrome,
        Some((true, false)),
        "and the caption is what it asked for, with the bar left to its own end"
    );
}

/// A hand coming back down onto the band finds the strip it asked for: the chrome went down with the
/// pointer that left it, and the move that lands on the caption is a move the pin window was sent,
/// so `pin_input::pinned_mouse_move` asks the chrome back through
/// `pin_chrome_layout::refresh_pin_chrome`, repaints and calls
/// `pin_chrome_strips::sync_the_chrome_strips` in the same pass instead of leaving the tick to find
/// the state already true.
#[test]
fn a_hand_coming_back_down_onto_the_caption_shows_the_strip_it_asks_for() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| {
        pin.chrome = PinChrome::hidden();
        pin.transport_bar = true;
    });
    unsafe { show_pinned_window(film.pin_hwnd) };
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip");
    assert!(
        !unsafe { IsWindowVisible(caption) }.as_bool(),
        "a pin comes up with its strips down"
    );

    // The move that reaches the window is one the pin itself was sent, so the pin is what stands
    // under the hand (`stand_window_at_point_in`) — the answer a real hand on the band gets.
    stand_window_at_point_in(Some(film.pin_hwnd.0 as isize));
    unsafe { pinned_mouse_move(film.pin_hwnd, 5, 1) };
    let chrome =
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar)));
    let showing = unsafe { IsWindowVisible(caption) }.as_bool();

    stand_window_at_point_in(None);
    drop(film);
    assert_eq!(
        chrome,
        Some((true, false)),
        "the move onto the caption asks the caption back"
    );
    assert!(
        showing,
        "and the strip carrying it is on the screen with the state that asked for it"
    );
}

/// The whole chrome rule on a pin's own window: it starts hidden on every spawn, the pointer over the
/// pin asks the strip near it back, and the pointer leaving puts it away again — the strips follow
/// `pin.chrome` in the pass that paints it (`pin_chrome_layout::refresh_pin_chrome`,
/// `pin_chrome_strips::sync_the_chrome_strips`).
#[test]
fn the_chrome_stays_hidden_at_spawn_and_follows_the_pointer_over_the_pin() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| {
        pin.chrome = PinChrome::hidden();
        pin.transport_bar = true;
    });
    unsafe { show_pinned_window(film.pin_hwnd) };

    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip");
    let transport = pin_chrome_strips::transport_strip().expect("the transport's strip");
    assert!(
        !unsafe { IsWindowVisible(caption) }.as_bool()
            && !unsafe { IsWindowVisible(transport) }.as_bool(),
        "a pin comes up with neither strip on the screen"
    );

    // The pointer over the pin's own window: the window under it is the pin, so this is a hover.
    let hwnd = pin_real_window::real_pin_window().expect("the pin's own window");
    stand_window_at_point_in(Some(hwnd.0 as isize));
    let window = film.box_;
    pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(
            pin,
            Instant::now(),
            Some((window.0 + 5, window.1)),
        ))
    });
    unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };
    assert!(
        unsafe { IsWindowVisible(caption) }.as_bool(),
        "a hover asks the caption back"
    );
    assert!(
        !unsafe { IsWindowVisible(transport) }.as_bool(),
        "and only the strip the pointer is near: the bar at the foot is not it"
    );

    // And the pointer leaving the pin puts it away in the same pass.
    pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(
            pin,
            Instant::now(),
            Some((-1000, -1000)),
        ))
    });
    unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };
    assert!(
        !unsafe { IsWindowVisible(caption) }.as_bool(),
        "the caption goes with the pointer"
    );
    stand_window_at_point_in(None);
    drop(film);
}

/// A pin that went down with its chrome up leaves the strip's own `WS_VISIBLE` set, and the next
/// pin's first paint — still behind its hidden window — must put it away: `IsWindowVisible` answers
/// for the hidden parent rather than for the strip, so the stale strip would be revealed with the
/// window and flash the previous pin's chrome (`pin_chrome_strips::set_the_strip_at` reads the
/// strip's own `WS_VISIBLE` bit for this reason).
#[test]
fn a_strip_left_up_by_a_hidden_pin_is_not_revealed_when_the_next_one_appears() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.chrome = PinChrome::always());
    unsafe { show_pinned_window(film.pin_hwnd) };
    unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip");
    assert!(
        unsafe { GetWindowLongPtrW(caption, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0,
        "the pin came up with its chrome"
    );

    // The pin goes down the way every road takes it down: only the window is hidden, so the
    // strip's own bit is still set behind it.
    unsafe { pin_real_window::hide_real_pin_window() };
    with_pin(|pin| pin.chrome = PinChrome::hidden());
    unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };

    assert!(
        unsafe { GetWindowLongPtrW(caption, GWL_STYLE) } & WS_VISIBLE.0 as isize == 0,
        "a strip the hidden pin left up is put away by the paint that asks for no chrome"
    );
    unsafe {
        let _ = ShowWindow(film.pin_hwnd, SW_SHOWNOACTIVATE);
    };
    assert!(
        !unsafe { IsWindowVisible(caption) }.as_bool(),
        "a pin coming back up reveals no strip the pointer has not asked about"
    );
    drop(film);
}

/// A step's arrival is the film's frame, not its window: the hosted player's child is a band the
/// chrome would stand over black until the player's own `vo-configured` answers, and
/// `pin_chrome_layout::refresh_pin_chrome` keeps the strips down while
/// `pin_film_host::the_hosted_player_is_drawing(pid) && !pin_film_host::the_hosted_frame_is_up(pid)`.
/// CONTRACT: the first-frame latch (`HOST_ATOMICS.presented_pid`) is per player —
/// `pin_film_host::note_hosted_player` clears it, so a new player proves its own frame
/// (`pin_film_host::the_hosted_frame_is_up`).
#[test]
fn the_chrome_waits_for_the_hosted_films_frame_not_its_window() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    // The player's window is up and adopted (`a_source_of_the_host`); no `vo-configured` answer yet.
    let child = unsafe { a_source_of_the_host(host) };
    with_pin(|pin| {
        pin.chrome = PinChrome::hidden();
        pin.transport_bar = true;
    });
    stand_window_at_point_in(Some(film.pin_hwnd.0 as isize));
    let window = film.box_;
    let caption_cursor = Some((window.0 + 5, window.1));
    let refresh = |cursor| {
        pin_state().and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(pin, Instant::now(), cursor))
        })
    };

    assert!(
        pin_film_host::the_hosted_player_is_drawing(pid),
        "the player has a window under the host"
    );
    assert!(
        !pin_film_host::the_hosted_frame_is_up(pid),
        "which is not a frame it has drawn"
    );
    refresh(caption_cursor);
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar))),
        Some((false, false)),
        "a pointer on the caption asks for nothing over a window with no picture"
    );

    // The player's `time-pos`/`vo-configured` answers; the pointer asks the caption back.
    the_hosted_player_has_the_frame(pid, "0.000000");
    assert_eq!(
        refresh(caption_cursor),
        Some(true),
        "the tick the frame is up is the tick the chrome may come back"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar))),
        Some((true, false)),
        "with the caption showing and the bar left to its own end"
    );

    // The latch is per player: `pin_film_host::note_hosted_player` clears it, and the unanswered
    // `vo-configured` read proves the new player has no frame yet.
    mpv_ipc::answer_a_read(pid, "vo-configured", None);
    pin_film_host::note_hosted_player(pid, None);
    assert!(
        !pin_film_host::the_hosted_frame_is_up(pid),
        "a player just begun has not inherited the last one's frame"
    );

    stand_window_at_point_in(None);
    mpv_ipc::clear_reads();
    mpv_ipc::clear_noted();
    drop(film);
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// An arm that is over is not an arm: `pin_film_host::pin_handover_armed` is false once the pin's
/// own window is on screen or `VIDEO_START_WAIT_SECS` has elapsed, whatever the arm's bookkeeping
/// still holds; `pin_chrome_layout::refresh_pin_chrome` then answers the pointer normally.
///
/// WHY: the arm exists only while the pin's own window is not yet on screen
/// (`pin_film_host::pin_handover_armed`). A road that showed the pin without disarming it (a box
/// change, a restore, a show of its own) left the strips held down by an arm only a click could
/// discharge (hovering the caption revealed nothing until a click); every reader of the arm must
/// answer as if it were never armed.
#[test]
fn a_handover_that_is_over_does_not_hold_the_chrome_down() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| {
        pin.chrome = PinChrome::hidden();
        pin.transport_bar = true;
    });
    stand_window_at_point_in(Some(film.pin_hwnd.0 as isize));

    // An arm a take-up left behind with the pin's own window then shown: the arm is overtaken and
    // has to answer as if it were never armed.
    pin_film_host::arm_pin_handover();
    unsafe {
        let _ = ShowWindow(film.pin_hwnd, SW_SHOWNOACTIVATE);
    }
    assert!(
        !pin_film_host::pin_handover_armed(),
        "a pin that is on the screen is not a pin still waiting on its film's first frame"
    );
    assert!(
        !pin_chrome_is_held_down(),
        "and no wait holds the chrome down over a window that is already showing"
    );

    // Pointer on the caption of the pin that is up: the caption comes back with no press first.
    let (left, top, ..) = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up");
    let revealed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(
            pin,
            Instant::now(),
            Some((left + 5, top + 1)),
        ))
    });
    assert_eq!(
        revealed,
        Some(true),
        "a pointer on the caption asks a strip back without a press first"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar))),
        Some((true, false)),
        "and the strip it asked for is the caption, with the bar left to its own end"
    );

    // The other half: an arm older than `VIDEO_START_WAIT_SECS` is over whatever the window does;
    // `pin_film_host::pin_handover_armed` reads the bound, not only a road that remembers to disarm.
    unsafe {
        let _ = ShowWindow(film.pin_hwnd, SW_HIDE);
    }
    pin_film_host::stand_pin_handover_armed_at(Some(
        Instant::now() - Duration::from_secs(VIDEO_START_WAIT_SECS + 1),
    ));
    assert!(
        !pin_film_host::pin_handover_armed(),
        "an arm older than the wait ever takes is an arm nothing is going to end"
    );

    pin_film_host::disarm_pin_handover();
    stand_window_at_point_in(None);
    drop(film);
}

/// A pin taken up on a hover's film stays down until the hosted player draws its first frame:
/// `pin_lifecycle::show_pinned_window` calls `pin_playback::begin_the_adopted_film_in_the_host`
/// (relaunching the film into the host behind the hover), hides the chrome and arms the handover
/// (`pin_film_host::arm_pin_handover`); the hover stays up as the placeholder until
/// `pin_film_host::settle_pin_handover` hands over.
#[test]
fn a_pin_taken_up_on_a_hover_waits_for_the_first_frame() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    // Taken up from a hover (`StandingFilm::taken_up_from_a_hover`): VIDEO_PID names the hover's
    // player and `pin_film_host::hosted_player_pid()` is None. `show_pinned_window` ->
    // `pin_playback::begin_the_adopted_film_in_the_host` relaunches it into the host behind the hover.
    film.taken_up_from_a_hover(101);
    let hover = unsafe { StandingHover::up() };
    // Test-only arrival chrome (`PinChrome::on_arrival`): the take-up's `show_pinned_window` forces
    // `PinChrome::hidden()`, not the arrival strips.
    with_pin(|pin| pin.chrome = PinChrome::on_arrival(Instant::now()));
    clear_restart_count();
    clear_pending_pinned_relaunch();
    pin_film_host::disarm_pin_handover();

    unsafe { show_pinned_window(film.pin_hwnd) };

    // Nothing of the pin is shown yet: the hover is the placeholder until the handover.
    assert_eq!(
        restart_count(),
        1,
        "the adopted film is still relaunched into the host behind the hover"
    );
    assert!(
        !unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool(),
        "and the pin's own window stays down until the hosted player draws"
    );
    assert!(
        hover.shown(),
        "while the hover stays up and playing as the placeholder"
    );
    assert!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.chrome.caption)) == Some(false),
        "with the chrome hidden rather than arriving over nothing"
    );
    assert!(
        pin_film_host::pin_handover_armed(),
        "until the handover the tick performs once the first frame lands"
    );
    for strip in [
        pin_chrome_strips::caption_strip(),
        pin_chrome_strips::transport_strip(),
    ]
    .into_iter()
    .flatten()
    {
        assert!(
            !unsafe { IsWindowVisible(strip) }.as_bool(),
            "and no strip shows regardless of the chrome state"
        );
    }

    pin_film_host::disarm_pin_handover();
    clear_pending_pinned_relaunch();
    clear_restart_count();
    drop(film);
}

/// A window that is not the source is not a film drawing: `pin_film_host::the_hosted_player_is_drawing`
/// requires `pin_film_thumbnail::the_source_is_up(pid)` (a source adopted for `pid`), so a window of
/// the same process that nothing adopted (`pin_film_thumbnail::note_the_source`) leaves the host
/// off the screen even though a process of its own exists.
#[test]
fn a_window_that_is_not_the_source_is_not_a_film_drawing() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let drawn = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(drawn);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");

    // A window nothing adopted: `pin_film_thumbnail::adopt_the_source` is what records a source,
    // and the test build's monitor never runs (`ffplay_window::ensure_noactivate_monitor` returns
    // early under `cfg(test)`). A suite window at NOWHERE, shown unactivated and at alpha 0
    // (`a_window_of_the_suite`).
    let unmade = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 180),
        )
    };

    assert!(
        !pin_film_host::the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)),
        "a window nothing adopted is not a source: the film is the one the record names"
    );

    let _ = ensure_video_window_topmost(
        film.box_.0,
        film.box_.1,
        (film.box_.2 - film.box_.0).max(1),
        (film.box_.3 - film.box_.1).max(1),
    );
    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool(),
        "and the tick's road leaves the host off the screen until a source is adopted"
    );

    unsafe {
        put_away_a_window_of_the_suite(unmade);
    };
}

/// A hosted band with no film in it is opaque black, never a hole: with the host standing, no
/// cover and no hosted player drawing, `pin_film_host::the_band_is_a_standing_host` makes
/// `src/ui/preview_window/paint.rs::render_pinned_preview_at` select
/// `src/ui/preview_window/media_data.rs::fill_band_opaque` (alpha 255) over the alpha-1 claim.
#[test]
fn a_hosted_band_with_no_film_in_it_is_opaque_never_a_hole() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    // No child and no adopted source: no first frame.
    assert!(
        !pin_film_host::the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)),
        "no child is no frame"
    );

    let hwnd = film.pin_hwnd;
    unsafe { render_pinned_preview_at(hwnd, film.box_.0, film.box_.1) };
    let (width, height) = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_size()))
        .expect("a pin to have a size");
    let bits = ensure_layered_surface(hwnd.0 as isize, width as u32, height as u32)
        .expect("the surface the paint drew into");
    let painted = unsafe { std::slice::from_raw_parts(bits, width as usize * height as usize * 4) };
    let (band_top, band_height) = pinned_band_rows(
        height,
        pinned_caption_height(96, None),
        0,
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.overlay)) == Some(true),
        0,
    );
    let row = (band_top.max(0) as usize + band_height as usize / 2).min(height as usize - 1);
    let pixel = &painted[row * width as usize * 4..row * width as usize * 4 + 4];
    assert_eq!(
        pixel[3], 255,
        "a band with no film in it is opaque, never a hole in the desktop (row {row}: {pixel:?})"
    );
}

/// Stand-in for the hover's preview window (`PREVIEW_HWND`): a suite window shown at NOWHERE and
/// stored in `PREVIEW_HWND` for the guard's lifetime; `shown()` is `IsWindowVisible` &&
/// `!pin_lifecycle::is_deferred_preview_hide_pending()`. `Drop` cancels a pending deferred preview
/// hide, restores the previous `PREVIEW_HWND` and puts the window away
/// (`put_away_a_window_of_the_suite`).
struct StandingHover {
    hwnd: HWND,
    previous: isize,
}

impl StandingHover {
    unsafe fn up() -> StandingHover {
        let previous = PREVIEW_HWND.load(Ordering::SeqCst);
        // A suite window, shown unactivated at alpha 0 (`a_window_of_the_suite`): a hover the
        // take-up finds on screen, never a rectangle the user sees.
        let hwnd = unsafe {
            a_window_of_the_suite(
                WINDOW_EX_STYLE::default(),
                w!("STATIC"),
                WS_POPUP,
                (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
            )
        };
        PREVIEW_HWND.store(hwnd.0 as isize, Ordering::SeqCst);
        StandingHover { hwnd, previous }
    }

    fn shown(&self) -> bool {
        !pin_lifecycle::is_deferred_preview_hide_pending()
            && unsafe { IsWindowVisible(self.hwnd).as_bool() }
    }
}

impl Drop for StandingHover {
    fn drop(&mut self) {
        pin_lifecycle::cancel_deferred_preview_hide();
        PREVIEW_HWND.store(self.previous, Ordering::SeqCst);
        // `put_away_a_window_of_the_suite` destroys the window and removes it from
        // `THE_WINDOWS_OF_THE_SUITE`, the ledger the room tripwire reads.
        unsafe { put_away_a_window_of_the_suite(self.hwnd) };
    }
}

/// A live child process standing in `CURRENT_MEDIA.video_process` for the player a take-up's
/// relaunch would have begun: under test `video_playback::spawn_player` notes an id instead of
/// spawning one, and a launch with no mpv resolved (`video_hw::mpv_program` -> `None`) installs
/// nothing; `ffplay_window::is_video_process_running` then answers false and
/// `pin_film_host::settle_pin_handover` takes its `Failed` arm at once instead of `Waiting`.
/// The guard installs a `PlayerProcess::Started(child)` (`cmd /c ping -n 30`), killed and reaped on
/// `Drop`.
struct LiveStandInPlayer;

impl LiveStandInPlayer {
    // `Drop` kills and reaps the sleeper; `clippy::zombie_processes` cannot see that from the spawn.
    #[allow(clippy::zombie_processes)]
    fn stand() -> LiveStandInPlayer {
        use std::os::windows::process::CommandExt;
        let child = std::process::Command::new("cmd")
            .args(["/c", "ping", "-n", "30", "127.0.0.1"])
            .stdin(std::process::Stdio::null())
            .stdout(std::process::Stdio::null())
            .stderr(std::process::Stdio::null())
            .creation_flags(0x08000000)
            .spawn()
            .expect("a live stand-in for the player the take-up began");
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            if let Some(media) = current.as_mut() {
                media.video_process = Some(PlayerProcess::Started(child));
            }
        }
        LiveStandInPlayer
    }
}

impl Drop for LiveStandInPlayer {
    fn drop(&mut self) {
        // Killed and reaped, not dropped: `Child` has no `Drop` kill, and an unreaped killed
        // child stays a zombie; the 30 s `ping` sleeper would outlive the test.
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            if let Some(media) = current.as_mut() {
                if let Some(PlayerProcess::Started(mut child)) = media.video_process.take() {
                    let _ = child.kill();
                    let _ = child.wait();
                }
            }
        }
    }
}

/// The handover is the only visible swap: on the tick `pin_film_host::settle_pin_handover` proves
/// the hosted picture (`pin_film_host::the_hosted_player_is_drawing` &&
/// `pin_film_host::the_hosted_frame_is_presented` against the frozen second) it hides the chrome,
/// shows the pin, retires the frozen hover (`held_hover_for_a_test() == None`) and unpauses the
/// hosted player (`set_property pause false`).
#[test]
fn the_handover_shows_the_pin_over_the_drawn_film_and_takes_the_hover_down() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    film.taken_up_from_a_hover(101);
    let hover = unsafe { StandingHover::up() };
    with_pin(|pin| pin.chrome = PinChrome::on_arrival(Instant::now()));
    clear_restart_count();
    clear_pending_pinned_relaunch();
    pin_film_host::disarm_pin_handover();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert!(
        pin_film_host::pin_handover_armed(),
        "the take-up arms the handover"
    );

    // The player's window adopted as the host's source (`a_source_of_the_host` ->
    // `pin_film_thumbnail::note_the_source`) for the recorded hosted player.
    let drawn = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(drawn);
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };

    // The player's own answers (`the_hosted_player_has_the_frame`): `time-pos` at the frozen second
    // and `vo-configured` true; the swap waits for the source and the frame
    // (`pin_film_host::the_hosted_frame_is_presented`).
    the_hosted_player_has_the_frame(drawn, "0.000000");

    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::HandedOver
        ),
        "the tick the first frame lands hands the band over"
    );
    assert!(
        unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool(),
        "and the pin's window is the swap the user sees"
    );
    assert!(
        !hover.shown(),
        "with the hover coming down in the same pass, its film already replaced"
    );
    let chrome = pin_state().and_then(|pinned| {
        pinned.pin().map(|pin| {
            (
                pin.chrome.caption,
                pin.chrome.bar,
                pin.chrome.until.is_some(),
            )
        })
    });
    assert_eq!(
        chrome,
        Some((false, false, false)),
        "and the pin comes up hidden over the live film: only the pointer asks a strip back"
    );
    for strip in [
        pin_chrome_strips::caption_strip(),
        pin_chrome_strips::transport_strip(),
    ]
    .into_iter()
    .flatten()
    {
        assert!(
            !unsafe { IsWindowVisible(strip) }.as_bool(),
            "and no strip shows, whatever the film is drawing behind it"
        );
    }
    assert!(
        !pin_film_host::pin_handover_armed(),
        "a handover fires once: nothing is left armed behind the shown pin"
    );
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        None,
        "and the hover the take-up froze is let go of rather than left frozen behind the pin"
    );
    assert!(
        mpv_ipc::noted_lines().iter().any(|line| line
            == &format!(
                "{}\n",
                r#"{"command":["set_property","pause",false],"async":true}"#
            )),
        "the pin's film is playing from the frame it was frozen on, rather than standing on it \
         behind a pin that looks alive: {:?}",
        mpv_ipc::noted_lines()
    );

    pin_film_host::disarm_pin_handover();
    clear_pending_pinned_relaunch();
    clear_restart_count();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    drop(film);
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// A window under the host is not a picture: `pin_film_host::the_hosted_frame_is_presented`
/// requires both the player's `time-pos` within `PIN_HANDOVER_FRAME_SECS` of the frozen second
/// and `pin_film_host::the_hosted_frame_is_up` (`vo-configured == "true"`).
#[test]
fn a_window_alone_is_not_a_handover() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    film.taken_up_from_a_hover(101);
    let hover = unsafe { StandingHover::up() };
    clear_restart_count();
    clear_pending_pinned_relaunch();
    pin_film_host::disarm_pin_handover();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    unsafe { show_pinned_window(film.pin_hwnd) };

    let drawn = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(drawn);
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };

    // A pipe with no answers: the source window exists, no frame proved.
    mpv_ipc::remember_pipe(drawn, "the-hosted-players-pipe", false);
    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::Waiting
        ),
        "a window the player has made is not a frame it has drawn"
    );
    assert!(
        !unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool() && hover.shown(),
        "so the pin stays down and the hover's own frozen frame stays the picture"
    );

    // `time-pos` 900.0 is outside `PIN_HANDOVER_FRAME_SECS` of the frozen second (0.0);
    // `vo-configured` is still unanswered.
    mpv_ipc::answer_a_read(drawn, "time-pos", Some("900.000000"));
    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::Waiting
        ),
        "a player standing somewhere else in the film has not the frame the swap is made on"
    );

    // `time-pos` 0.0 matches the frozen second but `vo-configured` is unanswered: a position is not
    // a drawn frame.
    mpv_ipc::answer_a_read(drawn, "time-pos", Some("0.000000"));
    mpv_ipc::answer_a_read(drawn, "vo-configured", None);
    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::Waiting
        ),
        "a frame the video output has not configured is not a frame on screen"
    );
    assert!(hover.shown(), "and the hover is the picture for all of it");

    mpv_ipc::answer_a_read(drawn, "vo-configured", Some("true"));
    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::HandedOver
        ),
        "the tick both facts hold is the tick the swap is made"
    );

    pin_film_host::disarm_pin_handover();
    clear_pending_pinned_relaunch();
    clear_restart_count();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    drop(film);
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// No handover before the first frame: with a live player in `CURRENT_MEDIA.video_process`
/// (`LiveStandInPlayer`) `pin_film_host::settle_pin_handover` answers `Waiting`; the pin stays
/// down, the hover stays up and the arm stays set, and the pointer over the pin's box asks for no
/// strip because `pin_chrome_layout::pin_chrome_is_held_down` is true.
#[test]
fn no_handover_before_the_first_frame() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    film.taken_up_from_a_hover(101);
    let hover = unsafe { StandingHover::up() };
    with_pin(|pin| pin.chrome = PinChrome::on_arrival(Instant::now()));
    clear_restart_count();
    clear_pending_pinned_relaunch();
    pin_film_host::disarm_pin_handover();
    unsafe { show_pinned_window(film.pin_hwnd) };
    // A live child in CURRENT_MEDIA.video_process: a relaunch that installed no player leaves the
    // slot empty and `settle_pin_handover`'s Failed arm (`!is_video_process_running`) would answer
    // instead of Waiting.
    let _player = LiveStandInPlayer::stand();

    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::Waiting
        ),
        "a hosted player still opening is not a film yet"
    );
    assert!(
        !unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool(),
        "so the pin's window stays down"
    );
    assert!(hover.shown(), "and the hover stays up and playing");
    assert!(
        pin_film_host::pin_handover_armed(),
        "with the handover still armed behind them"
    );

    // Pointer over the pin's box while the pin is still down: the handover arm holds both strips
    // off (`pin_chrome_layout::pin_chrome_is_held_down`).
    pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        let now = Instant::now();
        Some(refresh_pin_chrome(
            pin,
            now,
            Some((NOWHERE + 10, NOWHERE + 10)),
        ))
    });
    assert!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar)))
            == Some((false, false)),
        "no strip is asked for or shown over a frame that is not there"
    );

    pin_film_host::disarm_pin_handover();
    clear_pending_pinned_relaunch();
    clear_restart_count();
    drop(film);
}

/// A handover with the chrome hidden (`PinChrome::hidden()`) leaves it hidden: on `HandedOver`
/// `pin_film_host::settle_pin_handover` forces `PinChrome::hidden()` again, so the new film starts
/// with both strips off until the pointer asks (`pin_chrome_layout::refresh_pin_chrome`).
#[test]
fn a_step_handover_starts_the_new_film_with_the_chrome_hidden() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    film.taken_up_from_a_hover(101);
    let hover = unsafe { StandingHover::up() };
    clear_restart_count();
    clear_pending_pinned_relaunch();
    pin_film_host::disarm_pin_handover();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    unsafe { show_pinned_window(film.pin_hwnd) };
    // The chrome hidden before the handover, as a step leaves it.
    with_pin(|pin| pin.chrome = PinChrome::hidden());

    let drawn = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(drawn);
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };
    the_hosted_player_has_the_frame(drawn, "0.000000");

    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::HandedOver
        ),
        "the tick the new film draws hands the band over"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar))),
        Some((false, false)),
        "and the bars stay hidden over the new film after that handover, not before it"
    );
    assert!(
        !hover.shown(),
        "with the hover coming down in the same pass where one is still up"
    );

    pin_film_host::disarm_pin_handover();
    clear_pending_pinned_relaunch();
    clear_restart_count();
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    drop(film);
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// A film that never draws ends the wait in `Failed`: `CURRENT_MEDIA.video_process` is emptied (no
/// player behind the wait), so `ffplay_window::is_video_process_running` is false;
/// `pin_film_host::settle_pin_handover` disarms, retires the frozen hover and answers `Failed`; the
/// pin is never shown and the hover stays up.
#[test]
fn a_film_that_never_draws_hands_the_pin_back() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    film.taken_up_from_a_hover(101);
    let hover = unsafe { StandingHover::up() };
    clear_restart_count();
    clear_pending_pinned_relaunch();
    pin_film_host::disarm_pin_handover();
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert!(
        pin_film_host::pin_handover_armed(),
        "the take-up arms the handover"
    );

    // No player behind the wait: the test build notes a player instead of spawning one
    // (`video_playback::spawn_player`) and a relaunch with no mpv resolved installs nothing; the
    // slot is cleared here to stand in for the relaunch that started no player.
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.video_process = None;
        }
    }

    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::Failed
        ),
        "a replacement that is gone is a wait with nothing left to wait for"
    );
    assert!(
        !pin_film_host::pin_handover_armed(),
        "and the handover disarms rather than sticking behind a hidden pin"
    );
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        None,
        "and the hover it froze is let go of rather than left frozen for a swap that is never \
         coming"
    );
    assert!(
        !unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool(),
        "the pin never appears"
    );
    assert!(
        hover.shown(),
        "and the hover is still up for the teardown to keep"
    );

    pin_film_host::disarm_pin_handover();
    clear_pending_pinned_relaunch();
    clear_restart_count();
    drop(film);
}

/// A film that keeps starting fails the wait at `VIDEO_START_WAIT_SECS`:
/// `pin_film_host::stand_pin_handover_armed_at` backdates the arm past the bound while
/// `LiveStandInPlayer` keeps `ffplay_window::is_video_process_running` true, so
/// `pin_film_host::settle_pin_handover` answers `Failed` on the timeout arm.
#[test]
fn a_film_that_keeps_starting_hands_the_pin_back_at_the_start_timeout() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    film.taken_up_from_a_hover(101);
    let hover = unsafe { StandingHover::up() };
    clear_restart_count();
    clear_pending_pinned_relaunch();
    pin_film_host::disarm_pin_handover();
    unsafe { show_pinned_window(film.pin_hwnd) };
    // Live player in the media slot with no frame yet; the arm is backdated past
    // `VIDEO_START_WAIT_SECS`.
    let _player = LiveStandInPlayer::stand();
    pin_film_host::stand_pin_handover_armed_at(Some(
        Instant::now() - Duration::from_secs(VIDEO_START_WAIT_SECS + 1),
    ));

    assert!(
        matches!(
            unsafe { pin_film_host::settle_pin_handover() },
            pin_film_host::PinHandover::Failed
        ),
        "a start past its timeout is a wait that is over"
    );
    assert!(
        !pin_film_host::pin_handover_armed(),
        "and the handover disarms rather than sticking behind a hidden pin"
    );
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        None,
        "and the hover it froze is ended rather than left frozen behind a pin that never came"
    );
    assert!(
        !unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool(),
        "the pin never appears"
    );
    assert!(
        hover.shown(),
        "and the hover is still up for the teardown to keep"
    );

    pin_film_host::disarm_pin_handover();
    clear_pending_pinned_relaunch();
    clear_restart_count();
    drop(film);
}
/// A `StandingFilm` FFmpeg's player draws instead of mpv's: no mpv pipe for the test process
/// (`mpv_ipc::forget_pipe`), engine stood at `VideoEngine::Ffmpeg`, so the player's own window is
/// adopted into the pin's host after SDL makes it.
fn ffplay_standing_film() -> StandingFilm {
    let film = StandingFilm::new();
    // FFmpeg's player answers nothing: it is begun with no pipe (`mpv_ipc::forget_pipe`), so its
    // adopted source window is its frame proof, not a property (`mpv_ipc::answers_properties`).
    mpv_ipc::forget_pipe(unsafe { GetCurrentProcessId() });
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    film
}

/// A player's own top-level window of this process as FFmpeg's player makes it before adoption
/// restyles it: a suite window (`WS_POPUP` `STATIC`) at NOWHERE, shown unactivated and composited
/// as nothing (`a_window_of_the_suite`).
unsafe fn a_players_own_window() -> HWND {
    unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 180),
        )
    }
}

/// A pinned FFmpeg film is kept for the pin's host and publishes no top-level window of its own:
/// `video_playback::start_video_playback_where` records the player in the host
/// (`pin_film_host::note_hosted_player`) and leaves `VIDEO_HWND` at 0; the monitor adopts the
/// player's own window as the source the host draws (`ffplay_window::try_apply_noactivate_style`
/// -> `pin_film_thumbnail::adopt_the_source`).
#[test]
fn a_pinned_ffplay_film_is_begun_into_the_pins_film_host() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let path = PathBuf::from("a-film.mkv");
    VIDEO_HWND.store(0x1234, Ordering::SeqCst);

    let process = start_video_playback(
        &path,
        film.box_.0,
        film.box_.1,
        320,
        240,
        0.0,
        false,
        80,
        None,
        None,
    )
    .expect("a noted FFmpeg player");

    assert_eq!(
        pin_film_host::hosted_player_pid(),
        Some(process.id()),
        "the host records the FFmpeg player it is to hold"
    );
    assert_eq!(
        pin_film_host::film_host(),
        Some(host),
        "and it is the pin's host, not a second one"
    );
    assert_eq!(
        VIDEO_HWND.load(Ordering::SeqCst),
        0,
        "a hosted FFmpeg player publishes no window of the desktop's"
    );
}

/// Every FFmpeg launch asks for the composed SDL renderer
/// (`video_playback::the_renderer_asked_for(None)` == "direct3d", Direct3D 9's blt-model present
/// the compositor copies) and never the flip-model Direct3D 11 one whose swapchain the display's
/// adaptive sync follows — the whole-panel flicker regression
/// (`video_playback::the_renderer_a_film_is_begun_with`). Both launches ask for no border because
/// the source is never externally resized and its client is the box the crop is cut from
/// (`pin_film_thumbnail`).
#[test]
fn every_ffplay_launch_asks_for_the_composed_renderer_and_a_borderless_window() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let path = PathBuf::from("a-film.mkv");

    let _ = start_video_playback(
        &path,
        film.box_.0,
        film.box_.1,
        320,
        240,
        0.0,
        false,
        80,
        None,
        None,
    )
    .expect("a noted FFmpeg player");
    let launched = take_last_spawned_command().expect("the pin's launch");
    assert!(launched.program.contains("ffplay"), "the pin's player");
    assert!(
        launched.args.iter().any(|arg| arg == "-noborder"),
        "a pinned launch is borderless, so the window's box is its client"
    );
    let composed = video_playback::the_renderer_asked_for(None);
    assert!(
        launched.env.iter().any(|(key, value)| {
            key.eq_ignore_ascii_case("SDL_RENDER_DRIVER")
                && value.as_deref() == Some(composed.as_str())
        }),
        "and asks for the composed renderer, the one no display's adaptive sync can follow"
    );
    assert!(
        launched.env.iter().any(|(key, value)| {
            key.eq_ignore_ascii_case("SDL_WINDOW_NO_ACTIVATION_WHEN_SHOWN")
                && value.as_deref() == Some("1")
        }),
        "and the same ask a hover's launch makes: a pin's player must not take the foreground \
         either, because the window it would take it from is the listing the click was made in and \
         the window it gives it to is one the pin makes invisible a moment later (see \
         `start_hover_video_playback` and `pin_lifecycle::a_hand_back_goes_to`)"
    );

    // No pin and Pin Mode off: an unhosted hover launch (`video_playback::start_hover_video_playback`),
    // same renderer and `-noborder`; the hosted hover launch is
    // `src/ui/preview_window/tests/hover_film_host_window.rs::every_hover_ffplay_launch_asks_for_the_composed_renderer_and_vsync_off`.
    take_pin_for_a_test();
    pin_stands_in_its_own_window(false);
    let pin_enabled_before = CONFIG
        .lock()
        .map(|config| config.pin_enabled)
        .unwrap_or(true);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_enabled = false;
    }
    let _ = start_hover_video_playback(
        &path,
        film.box_.0,
        film.box_.1,
        320,
        240,
        0.0,
        false,
        80,
        None,
        None,
    )
    .expect("a noted FFmpeg hover");
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_enabled = pin_enabled_before;
    }
    let hovered = take_last_spawned_command().expect("the hover launch");
    assert!(
        hovered.args.iter().any(|arg| arg == "-noborder"),
        "and so does the hover's: the source is never resized on either road"
    );
    assert!(
        hovered.env.iter().any(|(key, value)| {
            key.eq_ignore_ascii_case("SDL_RENDER_DRIVER")
                && value.as_deref() == Some(composed.as_str())
        }),
        "and is begun with the composed renderer too: its own window is a top-level one"
    );
}

/// `video_playback::the_renderer_asked_for`: the composed renderer ("direct3d") is asked for by
/// name rather than left to SDL's driver order; a machine's `RHP_FFPLAY_RENDERER`
/// (`video_playback::the_renderer_a_film_is_begun_with`) wins trimmed and verbatim (`software`,
/// `opengl`, `direct3d11` mean what SDL says), and a blank or missing name answers "direct3d".
#[test]
fn the_composed_renderer_is_asked_for_unless_a_machine_names_another() {
    assert_eq!(
        video_playback::the_renderer_asked_for(None),
        "direct3d",
        "the composed renderer, whose present the desktop compositor copies"
    );
    assert_eq!(
        video_playback::the_renderer_asked_for(Some("  ")),
        "direct3d",
        "a blank name is no name, and the composed road stands"
    );
    assert_eq!(
        video_playback::the_renderer_asked_for(Some(" software ")),
        "software",
        "a name given by hand is passed through, trimmed, to SDL"
    );
    assert_eq!(
        video_playback::the_renderer_asked_for(Some("direct3d11")),
        "direct3d11",
        "including the flip-model one, which is the trade the hatch exists to make deliberately"
    );
}

/// A file step begins the next FFmpeg film into the same host: `pin_film_host::film_host()` is the
/// same window, and `pin_film_host::hosted_player_pid()` names the player the step began (the new
/// pid is what the first-frame wait watches).
#[test]
fn a_step_begins_the_next_ffplay_film_into_the_same_host() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let path = PathBuf::from("a-film.mkv");
    let first = start_video_playback(
        &path,
        film.box_.0,
        film.box_.1,
        320,
        240,
        0.0,
        false,
        0,
        None,
        None,
    )
    .expect("a noted FFmpeg player");
    let next = start_video_playback(
        &path,
        film.box_.0,
        film.box_.1,
        320,
        240,
        12.0,
        false,
        0,
        None,
        None,
    )
    .expect("the next noted FFmpeg player");

    assert_eq!(
        pin_film_host::film_host(),
        Some(host),
        "the step does not make a second host"
    );
    assert_ne!(first.id(), next.id());
    assert_eq!(
        pin_film_host::hosted_player_pid(),
        Some(next.id()),
        "and the host holds the player the step began"
    );
}

/// A file step begins the next mpv film into the same host: `pin_film_host::hosted_player_pid`
/// names the player the step began (`pin_film_host::the_pinned_player_was_begun_in_the_host`), and
/// the show that follows takes it up (`restart_count() == 0`, no launch) rather than beginning a
/// second.
///
/// Regression: the mpv launch recorded its player only for a hover's host, so a pin's step
/// registered nothing — the new window stood as an ordinary top-level player, the replaced player
/// was not kept, and the show began a second mpv behind the one it could not see.
#[test]
fn a_step_begins_the_next_mpv_film_into_the_pins_host() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let path = PathBuf::from("a-film.mkv");
    let first = start_video_playback(
        &path,
        film.box_.0,
        film.box_.1,
        320,
        240,
        0.0,
        false,
        0,
        None,
        None,
    )
    .expect("a noted mpv player");
    let next = start_video_playback(
        &path,
        film.box_.0,
        film.box_.1,
        320,
        240,
        12.0,
        false,
        0,
        None,
        None,
    )
    .expect("the next noted mpv player");

    assert_ne!(first.id(), next.id());
    assert_eq!(
        pin_film_host::film_host(),
        Some(host),
        "the step does not make a second host"
    );
    assert_eq!(
        pin_film_host::hosted_player_pid(),
        Some(next.id()),
        "and the host holds the player the step began"
    );
    assert!(
        pin_film_host::the_pinned_player_was_begun_in_the_host(),
        "so the player the step began is the pin's hosted one"
    );

    clear_restart_count();
    let _ = take_last_spawned_command();

    unsafe { show_pinned_window(film.pin_hwnd) };

    assert_eq!(
        restart_count(),
        0,
        "the show takes that player up rather than beginning a second at zero"
    );
    assert!(
        take_last_spawned_command().is_none(),
        "and no second player is begun"
    );
    assert_eq!(
        pin_film_host::film_host(),
        Some(host),
        "the film stays in the host the step began it in"
    );
}

/// A pin standing on a film of this test's own process, registered in the pin's host: the picture
/// a step keeps while the next player opens its file (`pin_film_host::the_host_is_drawing`).
///
/// `video-params` is answered 320x180 for the test pid so `pin_film_thumbnail::adopt_the_source`
/// -> `pin_film_thumbnail::place_the_source` places the source at once (not the late placement);
/// the host is shown because a hidden host makes `pin_film_host::the_band_is_a_standing_host`
/// paint opaque black. CONTRACT: returns `(host, source)`; the caller puts `source` away with
/// `put_away_a_window_of_the_suite`.
unsafe fn a_pin_showing_a_registered_film(film: &StandingFilm) -> (HWND, HWND) {
    let pid = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(pid);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    mpv_ipc::answer_a_read(
        pid,
        "video-params",
        Some(r#"{"w":320,"h":180,"dw":320,"dh":180}"#),
    );
    let source = unsafe { a_players_own_window() };
    unsafe { pin_film_thumbnail::adopt_the_source(source, pid, host) };
    // Show the host: a hidden host makes the pin's band opaque black whatever registration stands
    // in it (`pin_film_host::the_band_is_a_standing_host`).
    let _ = unsafe { ShowWindow(host, SW_SHOWNOACTIVATE) };
    assert!(
        pin_film_host::the_host_is_drawing(),
        "the film is the host's picture before the step"
    );
    (host, source)
}

/// A step of the pin's own walk onto another film through `pin_install::swap_pinned_media` at the
/// film's box.
fn a_step_onto_the_next_film(film: &StandingFilm) -> PinSwap {
    a_step_onto_the_next_film_at(film.box_)
}

/// The same step at `content`: a walk's box, or the box a maximized pin fills.
fn a_step_onto_the_next_film_at(content: ScreenRegion) -> PinSwap {
    let mut media = create_loading_media(320, 240);
    media.media_type = MediaType::Video;
    swap_pinned_media(PinAnswer {
        path: PathBuf::from("the-next-film.mkv"),
        update: PinUpdate {
            content,
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            volume: 0,
        },
        media: Some(media),
        walk: None,
        arc: PinArc::new(),
    })
}

/// A step onto a film from a picture installs at once (`PinSwap::Ready`):
/// `pin_install::swap_pinned_media` holds only when `keeping_the_picture`
/// (`pin_film_host::the_picture_stands_to_keep`: a host drawing or a cover standing). A picture
/// pin has neither, and the hold exists for a standing frame the Shell thumbnail crops to the box
/// shape, so the new box is taken directly.
#[test]
fn a_step_onto_a_film_from_a_picture_goes_in_at_once() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let _parked = AStepParkedTheOldPlayer::take();

    // A static picture pin: VIDEO_PID 0 and CURRENT_MEDIA a StaticImage; no host drawing and no cover.
    VIDEO_PID.store(0, Ordering::SeqCst);
    let mut picture = create_loading_media(320, 240);
    picture.media_type = MediaType::StaticImage;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(picture);
    }

    assert!(
        matches!(a_step_onto_the_next_film(&film), PinSwap::Ready(_)),
        "a picture is this app's own painting and is fitted to whatever box it is given, so there is          nothing standing for the new film's box to be the wrong shape for"
    );
}

/// Takes `VIDEO_RETIREMENT` for the test and puts it back on `Drop`: a step parks its retirement
/// there (`video_retire::retire_replaced_player`), and the parked player is this test's own process
/// pid — a later `video_retire::settle_video_retirement` must not end it.
struct AStepParkedTheOldPlayer(Option<VideoRetirement>);

impl AStepParkedTheOldPlayer {
    fn take() -> Self {
        Self(
            VIDEO_RETIREMENT
                .lock()
                .ok()
                .and_then(|mut held| held.take()),
        )
    }
}

impl Drop for AStepParkedTheOldPlayer {
    fn drop(&mut self) {
        if let Ok(mut held) = VIDEO_RETIREMENT.lock() {
            *held = self.0.take();
        }
    }
}

/// A step leaves the pin's band a hole (alpha-1 `[1, 1, 1, 1]`) while the outgoing film is still
/// the picture, rather than opaque black over the host the old player draws in: the registration
/// the host wears is the frame on screen (`pin_film_host::the_host_is_drawing`), and the player the
/// step began has not adopted a source (`pin_film_host::the_hosted_player_is_drawing(VIDEO_PID)`
/// false).
#[test]
fn a_step_leaves_the_pins_band_to_the_outgoing_picture_until_the_next_is_adopted() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    let (host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
    let _parked = AStepParkedTheOldPlayer::take();

    let swap = a_step_onto_the_next_film(&film);
    assert!(
        matches!(swap, PinSwap::Holding(_)),
        "the step begins a player for the next film and holds the pin for its picture"
    );

    assert!(
        pin_film_host::the_host_is_drawing(),
        "the outgoing film is still drawing in the host"
    );
    assert!(
        !pin_film_host::the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)),
        "and the player the step began has not taken the picture yet"
    );

    let (band, top, rows) = the_band_one_paint_left(&film);
    assert!(rows > 0, "the pin has a band to assert");
    assert!(
        band.iter().all(|pixel| *pixel == [1, 1, 1, 1]),
        "rows {top}..{} of the pin's bitmap are a hole for the host's standing picture rather than \
         the opaque black an empty host owes the screen",
        top + rows
    );
    assert_eq!(
        pin_film_host::film_host(),
        Some(host),
        "and the band was read over the host the outgoing film is drawn in"
    );
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A click's swap keeps the picture on the band as a caption's does: both go through
/// `pin_install::swap_pinned_media`, and what is held is what the standing registration draws
/// (`pin_film_host::the_picture_stands_to_keep`), not the newest pid — during an earlier step's
/// wait the newest pid is a player that has drawn nothing.
///
/// Regression: a read of `hosted_player_pid() == VIDEO_PID` during a hover take-up answered "the
/// picture is the newest player's", took the media down with the band (registration forgotten,
/// host hidden) and painted opaque black where the picture had been
/// (`pin_film_host::take_the_film_off_the_band`, `src/ui/preview_window/paint.rs` host arm).
#[test]
fn a_click_road_swap_keeps_the_picture_standing_until_the_next_film_can_draw() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    let (host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
    let _parked = AStepParkedTheOldPlayer::take();

    // The state a hover's film is taken up in (`StandingFilm::taken_up_from_a_hover`): the
    // registration draws the hover's player while `pin_film_host::hosted_player_pid()` is None.
    let hovered = unsafe { GetCurrentProcessId() };
    film.taken_up_from_a_hover(hovered);
    assert!(
        pin_film_host::the_host_is_drawing(),
        "the picture on the band is the registration's"
    );
    assert!(
        !pin_film_host::the_pinned_player_was_begun_in_the_host(),
        "and the hosted record does not name it, which is the reading this test replaces"
    );

    let hides = pin_film_host::host_hides_asked();
    pin_film_thumbnail::clear_the_unregistrations();

    let swap = a_step_onto_the_next_film(&film);
    assert!(
        matches!(swap, PinSwap::Holding(_)),
        "the swap begins a player for the next film and is held for its picture"
    );
    assert!(
        pin_film_host::the_host_is_drawing(),
        "the outgoing film is still the host's picture, so the band is still a hole for it"
    );
    assert_eq!(
        pin_film_host::host_hides_asked(),
        hides,
        "and the host was never taken off the screen for the wait"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        0,
        "and the registration standing was never let go for it"
    );

    let (band, top, rows) = the_band_one_paint_left(&film);
    assert!(rows > 0, "the pin has a band to assert");
    assert!(
        band.iter().all(|pixel| *pixel == [1, 1, 1, 1]),
        "rows {top}..{} of the pin's bitmap are a hole for the picture standing rather than the \
         opaque black an empty host owes the screen",
        top + rows
    );
    assert_eq!(
        pin_film_host::film_host(),
        Some(host),
        "and the band was read over the host that picture is drawn in"
    );
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A second press on the file the pin is already on its way to is dropped, not asked again.
///
/// The pin's `path` is the file it is showing and does not move until the incoming file is
/// installed, so without the in-flight check a press on the file being loaded or held read as a
/// new pick: the load dropped, the hold abandoned and the player behind it killed.
/// `src/ui/preview_window/requests.rs::show_pinned_file` asks `pin_install::pin_file_in_flight` and
/// `app::seam::pin_is_on_its_way_to`, the single door every pick goes through.
#[test]
fn a_second_pick_for_the_file_in_flight_is_dropped() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    stand_pin(Some(PinnedPreview {
        path: PathBuf::from("the-file-on-the-window.mkv"),
        ..PinnedPreview::for_test()
    }));
    assert!(pinned(), "the pick this test is about is a standing pin's");
    assert!(pin_update_enabled(), "and a pin that follows picks");

    // A channel of the test's own in PREVIEW_SENDER: the door's send is what this test reads; the
    // previous sender is put back.
    let (sender, answers) = channel();
    let previous_sender = PREVIEW_SENDER
        .lock()
        .ok()
        .and_then(|mut held| held.replace(sender));
    pin_trace::clear_noted();

    let in_flight = PathBuf::from("the-file-being-loaded.mkv");
    note_the_pin_file_in_flight(Some(&in_flight));
    update_pinned_preview(&in_flight);

    let dropped = answers.try_recv();
    let noted = pin_trace::noted_lines();

    // Another file is sent (`PreviewMessage::PinUpdate`) regardless of the in-flight record.
    let another = PathBuf::from("another-file.mkv");
    update_pinned_preview(&another);
    let asked = answers.try_recv();

    note_the_pin_file_in_flight(None);
    if let Ok(mut held) = PREVIEW_SENDER.lock() {
        *held = previous_sender;
    }
    stand_pin(previous_pin);
    pin_trace::clear_noted();

    assert!(
        dropped.is_err(),
        "the press named the file the pin is already being shown, so there is nothing to send"
    );
    assert!(
        noted
            .iter()
            .any(|line| line.starts_with("pick dropped:") && line.contains("being-loaded")),
        "and the run says which file was dropped as in flight: {noted:?}"
    );
    assert!(
        matches!(asked, Ok(PreviewMessage::PinUpdate(ref path)) if *path == another),
        "a file the pin is not on its way to is a pick like any other"
    );
}

/// `src/ui/preview_window/requests.rs::update_pinned_preview` refuses only: no pin up anywhere
/// (`requests.rs::a_pin_is_up_anywhere` = `requests.rs::pinned()` || `app::seam::the_pin_is_up`),
/// `!pin_update_enabled()` (Follow Selection off), the file the pin is showing, or the file in
/// flight (`requests.rs::show_pinned_file`); every other file is an ask. The hook lives in the tray
/// and holds no pin window, so the door reads the run's published facts beside this process's own.
#[test]
fn the_update_door_refuses_only_what_is_a_refusal() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let (sender, answers) = channel();
    let previous_sender = PREVIEW_SENDER
        .lock()
        .ok()
        .and_then(|mut held| held.replace(sender));

    // No pin up anywhere: dropped.
    stand_pin(None);
    assert!(!pinned(), "no pin is up");
    update_pinned_preview(Path::new("a-file-nobody-pinned.png"));
    assert!(
        answers.try_recv().is_err(),
        "a file offered while no pin is up is dropped rather than sent"
    );

    // A pin up on a file of its own.
    stand_pin(Some(PinnedPreview {
        path: PathBuf::from("the-file-on-the-window.mkv"),
        ..PinnedPreview::for_test()
    }));
    assert!(pinned());

    update_pinned_preview(Path::new("the-file-on-the-window.mkv"));
    assert!(
        answers.try_recv().is_err(),
        "a pick of the file the pin is already showing asks for nothing"
    );

    update_pinned_preview(Path::new("another-file.mkv"));
    assert!(
        matches!(
            answers.try_recv(),
            Ok(PreviewMessage::PinUpdate(ref path)) if path == Path::new("another-file.mkv")
        ),
        "a file the pin is not on is a pick like any other"
    );

    if let Ok(mut held) = PREVIEW_SENDER.lock() {
        *held = previous_sender;
    }
    stand_pin(previous_pin);
}

/// A step on a non-Always-On-Top pin holds the topmost band (`pin_lifecycle::PIN_STEP_BAND_HELD`)
/// so the program the user stepped from cannot cover the outgoing film while the incoming player
/// opens its file; `pin_film_thumbnail::adopt_the_source` -> `pin_lifecycle::give_the_step_band_back`
/// returns the pair to `band_place()` once the new source has the picture.
#[test]
fn a_step_holds_the_pins_band_until_the_new_source_is_adopted() {
    let _room = the_room_to_itself();
    let always_on_top = CONFIG.lock().ok().map(|config| config.pin_always_on_top);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    let (host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
    let _parked = AStepParkedTheOldPlayer::take();
    assert!(
        !unsafe { window_holds_the_topmost_band(host) },
        "a pin that is not Always On Top begins outside the topmost band"
    );

    let swap = a_step_onto_the_next_film(&film);
    assert!(
        matches!(swap, PinSwap::Holding(_)),
        "the step begins a player for the next film and holds the pin for its picture"
    );
    assert!(
        pin_lifecycle::the_step_band_is_held(),
        "the step holds the band while the incoming player opens its file"
    );
    assert!(
        unsafe { window_holds_the_topmost_band(host) },
        "and the pair stands over the program the user stepped from"
    );

    // The new player's own window is adopted as the source: the step's picture changes hands and
    // `pin_lifecycle::give_the_step_band_back` restores the band
    // (`pin_film_thumbnail::adopt_the_source`).
    let replacement = VIDEO_PID.load(Ordering::SeqCst);
    mpv_ipc::answer_a_read(
        replacement,
        "video-params",
        Some(r#"{"w":320,"h":180,"dw":320,"dh":180}"#),
    );
    let next_source = unsafe { a_players_own_window() };
    unsafe { pin_film_thumbnail::adopt_the_source(next_source, replacement, host) };

    assert!(
        !pin_lifecycle::the_step_band_is_held(),
        "the hold ends with the adoption"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(host) },
        "and the pin is an ordinary window again"
    );

    unsafe {
        put_away_a_window_of_the_suite(next_source);
    };
    if let Ok(mut config) = CONFIG.lock() {
        if let Some(always_on_top) = always_on_top {
            config.pin_always_on_top = always_on_top;
        }
    }
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A pin taken down mid-step gives the band back before its host goes
/// (`pin_film_host::take_down_the_pin_film_host` -> `pin_lifecycle::give_the_step_band_back`), so a
/// hold cannot outlive the pair it was taken for.
#[test]
fn a_pin_taken_down_in_a_step_clears_the_band_it_held() {
    let _room = the_room_to_itself();
    let always_on_top = CONFIG.lock().ok().map(|config| config.pin_always_on_top);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    let (host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
    let _parked = AStepParkedTheOldPlayer::take();

    let swap = a_step_onto_the_next_film(&film);
    assert!(
        matches!(swap, PinSwap::Holding(_)),
        "the step begins a player for the next film and holds the pin for its picture"
    );
    assert!(pin_lifecycle::the_step_band_is_held());
    assert!(unsafe { window_holds_the_topmost_band(host) });

    unsafe { pin_film_host::take_down_the_pin_film_host() };

    assert!(
        !pin_lifecycle::the_step_band_is_held(),
        "the teardown clears the hold"
    );
    assert!(
        !unsafe { IsWindow(host) }.as_bool(),
        "with the host it was taken for"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(film.pin_hwnd) },
        "and the pin's own window is not left in the band"
    );

    if let Ok(mut config) = CONFIG.lock() {
        if let Some(always_on_top) = always_on_top {
            config.pin_always_on_top = always_on_top;
        }
    }
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A take-up whose listing is one of the pair's own windows is over it by its own answer:
/// `pin_lifecycle::the_pair_stands_over` answers true for `window == hwnd || window == band_holder`
/// (`pin_film_host::the_pin_window_that_holds_the_band`, the host owning the chrome).
/// Regression: `pin_lifecycle::the_listing_a_take_up_was_pressed_in` answers the pin itself when
/// the foreground is empty or this app's own (a middle click right after the hover appeared); the
/// chase then asked the pair to stand over the pin's own window and the host, which the walk up
/// from the chrome never reaches, so every tick of the press's grace re-raised the pair and flipped
/// the topmost band (`pin_lifecycle::keep_pin_at_the_front`).
#[test]
fn a_listing_of_the_pairs_own_windows_is_one_the_pair_stands_over() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let (host, source) = unsafe { a_pin_showing_a_registered_film(&film) };

    assert!(
        unsafe { the_pair_stands_over(film.pin_hwnd, film.pin_hwnd) },
        "the pin's own window is the pin's own front, not a window it stands behind"
    );
    assert!(
        unsafe { the_pair_stands_over(film.pin_hwnd, host) },
        "and the host that carries the picture is the pair's own window too, standing over the \
         chrome it owns"
    );

    // A window that is neither the pin nor the band holder is answered off the desktop's z-order:
    // the host is moved behind `in_front` (`SetWindowPos` insert-after) and the pair no longer
    // stands over it.
    let in_front = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        )
    };
    // SAFETY: both windows are this test's own; the call only writes their z-order. The host goes
    // behind `in_front` (hWndInsertAfter = `in_front`), and the chrome it owns with it.
    let _ = unsafe {
        SetWindowPos(
            host,
            in_front,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        )
    };
    let _ = unsafe { DwmFlush() };
    assert!(
        !unsafe { the_pair_stands_over(film.pin_hwnd, in_front) },
        "a window over the pair is a listing the pair does not stand over"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
    unsafe { put_away_a_window_of_the_suite(in_front) };
}

/// A step pauses the outgoing player it keeps: `pin_install::swap_pinned_media` calls
/// `mpv_ipc::set_paused(pin_film_host::the_player_on_the_band(), true)` when `keeping_the_picture`,
/// so the wait under the incoming file shows the frozen frame, not later frames
/// (`mpv_ipc::noted_lines` carries `set_property pause true`).
#[test]
fn a_step_pauses_the_outgoing_mpv_player_it_keeps() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let (_host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
    let _parked = AStepParkedTheOldPlayer::take();
    mpv_ipc::clear_noted();

    let swap = a_step_onto_the_next_film(&film);
    assert!(
        matches!(swap, PinSwap::Holding(_)),
        "the step begins a player for the next film and holds the pin for its picture"
    );

    let pause = format!(
        "{}\n",
        r#"{"command":["set_property","pause",true],"async":true}"#
    );
    assert!(
        mpv_ipc::noted_lines().iter().any(|line| line == &pause),
        "the player the pin keeps is held on the frame it is showing: {:?}",
        mpv_ipc::noted_lines()
    );

    mpv_ipc::forget_pipe(VIDEO_PID.load(Ordering::SeqCst));
    mpv_ipc::clear_noted();
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A pin that has been stepped and is closed leaves exactly what a pin that was never stepped
/// leaves: `pin_window::end_pin` -> `pin_lifecycle::end_pin_beside_the_state` calls
/// `video_retire::settle_the_retirement_for_a_pin_that_is_going`, which ends the parked outgoing
/// player at close, so no wait, no owed kill and no `engine_processes::holds_a_player` record
/// outlives the pin.
/// CONTRACT: the two closes are compared field by field as `(VIDEO_RETIREMENT.retiring,
/// orphaned_video_kills(), engine_processes::holds_a_player(player))`.
#[test]
fn a_pin_that_ends_after_a_step_leaves_what_a_pin_that_never_stepped_leaves() {
    let _room = the_room_to_itself();

    // What a close leaves with or without a step behind it: the parked retirement, the orphaned
    // kills, and whether `engine_processes::holds_a_player` still holds the step's player.
    fn what_a_close_leaves(step: bool) -> (Option<u32>, Vec<u32>, bool) {
        let film = StandingFilm::new();
        let (_host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
        let player = unsafe { GetCurrentProcessId() };

        if step {
            assert!(
                matches!(a_step_onto_the_next_film(&film), PinSwap::Holding(_)),
                "the step begins a player for the next film and holds the pin for its picture"
            );
            // Record the step's player as every launch does (`engine_processes::record_player`), so
            // the record under test is one a real run makes.
            engine_processes::record_player("mpv.exe", player);
            assert!(
                VIDEO_RETIREMENT
                    .lock()
                    .ok()
                    .and_then(|held| held.map(|parked| parked.retiring))
                    .is_some(),
                "the outgoing player is parked until the step's player takes the picture"
            );
        }

        let _ = end_pin(Reason::Closed, &Win32PinWindow);

        let left = (
            VIDEO_RETIREMENT
                .lock()
                .ok()
                .and_then(|held| held.map(|parked| parked.retiring)),
            orphaned_video_kills(),
            engine_processes::holds_a_player(player),
        );
        drop(film);
        unsafe { put_away_a_window_of_the_suite(source) };
        left
    }

    let without_a_step = what_a_close_leaves(false);
    let after_a_step = what_a_close_leaves(true);

    assert_eq!(
        after_a_step, without_a_step,
        "a stepped pin's close leaves the wait, the kills and the record a pin that never stepped does"
    );
}

/// A pin closed while a take-up's handover is still waiting leaves nothing of that wait behind:
/// `pin_window::end_pin` -> `pin_lifecycle::end_pin_beside_the_state` ->
/// `pin_film_host::settle_the_handover_for_a_pin_that_is_going` takes
/// the held `pin_film_host::FrozenHover`, disarms (`pin_film_host::disarm_pin_handover`) and
/// retires it — the handover settle never runs once the pin is gone.
/// CONTRACT: the close's `(pin_film_host::pin_handover_armed(), held_hover_for_a_test())` after a
/// wait equals a never-waited pin's `(false, None)`; the waited state is the pin's own window hidden
/// (`pin_film_host::pin_handover_armed` holds only while it is off screen) with the hover frozen
/// at a second (`pin_film_host::hold_the_hover_for_the_handover`).
#[test]
fn a_pin_that_ends_during_a_take_ups_handover_leaves_what_a_pin_that_never_waited_leaves() {
    let _room = the_room_to_itself();

    // What a close leaves after a waited take-up vs one that did not:
    // `(pin_film_host::pin_handover_armed(), held_hover_for_a_test())`.
    fn what_a_close_leaves(waited: bool) -> (bool, Option<(u32, f64)>) {
        let film = StandingFilm::new();
        let (_host, source) = unsafe { a_pin_showing_a_registered_film(&film) };

        if waited {
            // The take-up's waiting state: the pin's own window hidden (`pin_film_host::pin_handover_armed`
            // holds only while it is off screen), the hover frozen at a second
            // (`pin_film_host::hold_the_hover_for_the_handover`) and the arm set. The frozen pid is
            // not a real process, so the end is bookkeeping (`video_retire::retire_orphaned_player`
            // finds it gone), not a kill.
            unsafe {
                let _ = ShowWindow(film.pin_hwnd, SW_HIDE);
            }
            pin_film_host::hold_the_hover_for_the_handover(0x7FFF_FFFB, 12.0);
            pin_film_host::arm_pin_handover();
            assert!(
                pin_film_host::pin_handover_armed()
                    && pin_film_host::held_hover_for_a_test().is_some(),
                "the take-up waits for the pin's player's first frame"
            );
        }

        let _ = end_pin(Reason::Closed, &Win32PinWindow);

        let left = (
            pin_film_host::pin_handover_armed(),
            pin_film_host::held_hover_for_a_test(),
        );
        drop(film);
        unsafe { put_away_a_window_of_the_suite(source) };
        left
    }

    let without_a_wait = what_a_close_leaves(false);
    let after_a_wait = what_a_close_leaves(true);

    assert_eq!(
        after_a_wait, without_a_wait,
        "a pin closed mid-handover leaves the wait and the hover a pin that never waited does"
    );
    assert_eq!(
        after_a_wait,
        (false, None),
        "which is no wait armed and no hover held"
    );
}

/// A pin that ends takes its FFmpeg film host down with it:
/// `pin_film_host::take_down_the_pin_film_host` drops the thumbnail registration
/// (`pin_film_thumbnail::the_source_is_up(pid)` false) and clears `film_host()` and
/// `hosted_player_pid()`; the source window is the player's own and outlives the pin (the test
/// puts it away).
#[test]
fn a_pin_that_ends_takes_its_ffplay_film_host_with_it() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let pid = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(pid);
    let source = unsafe { a_source_of_the_host(host) };

    unsafe { pin_film_host::take_down_the_pin_film_host() };

    assert!(
        !unsafe { IsWindow(host) }.as_bool(),
        "the host goes down with the pin"
    );
    assert!(
        !pin_film_thumbnail::the_source_is_up(pid),
        "and the picture it was showing with it"
    );
    assert!(pin_film_host::film_host().is_none());
    assert!(pin_film_host::hosted_player_pid().is_none());

    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A hosted player's window is a source, not a top-level window to publish:
/// `ffplay_window::try_apply_noactivate_style` finds the host's source
/// (`ffplay_window::host_for_a_hosted_player`) and answers false without publishing `VIDEO_HWND`;
/// the style the monitor keeps is `pin_film_thumbnail::keep_the_source_invisible` (`WS_EX_LAYERED`,
/// alpha `INVISIBLE_ALPHA` = 1), and `ffplay_window::apply_noactivate_to_hwnd` refuses the source
/// (`pin_film_host::the_pinned_player_was_begun_in_the_host`).
#[test]
fn the_top_level_roads_leave_a_hosted_ffplay_player_alone() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let pid = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(pid);
    let source = unsafe { a_source_of_the_host(host) };

    assert!(
        !unsafe { try_apply_noactivate_style(pid) },
        "the monitor finds the host's source rather than a window of the desktop's to publish"
    );
    // The monitor's hosted branch only re-asserts `pin_film_thumbnail::keep_the_source_invisible`
    // (`WS_EX_LAYERED`, alpha `INVISIBLE_ALPHA` = 1), which no top-level window of the desktop's is
    // given; `apply_noactivate_to_hwnd` returns false for a hosted player's source.
    let ex = unsafe { GetWindowLongPtrW(source, GWL_EXSTYLE) };
    assert_eq!(
        ex & WS_EX_LAYERED.0 as isize,
        WS_EX_LAYERED.0 as isize,
        "the source is kept invisible rather than published"
    );
    assert!(
        !unsafe { apply_noactivate_to_hwnd(source) },
        "and a top-level styling of the source is refused"
    );
    assert_eq!(unsafe { GetWindowLongPtrW(source, GWL_EXSTYLE) }, ex);
    assert_eq!(VIDEO_HWND.load(Ordering::SeqCst), 0);

    unsafe { put_away_a_window_of_the_suite(source) };
}

/// FFmpeg's player has no IPC pipe (`mpv_ipc::answers_properties(pid)` false), so its adopted
/// source window is the frame proof in `pin_film_host::the_hosted_frame_is_up`;
/// `pin_chrome_layout::refresh_pin_chrome` therefore sees no `film_window_without_a_picture` hold
/// and the caption comes back over the child. Covers the fresh-pin, step and seek relaunch roads;
/// without it the chrome would stay hidden for the life of the pin.
#[test]
fn a_hosted_ffplay_films_frame_is_its_source_and_the_chrome_comes_back() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };
    with_pin(|pin| {
        pin.chrome = PinChrome::hidden();
        pin.transport_bar = true;
    });
    stand_window_at_point_in(Some(film.pin_hwnd.0 as isize));
    let window = film.box_;
    let caption_cursor = Some((window.0 + 5, window.1));

    assert!(
        pin_film_host::the_hosted_player_is_drawing(pid),
        "the FFmpeg player's own window is the source the host draws"
    );
    assert!(
        pin_film_host::the_hosted_frame_is_up(pid),
        "and that window is the whole of its picture, with no pipe to prove it"
    );

    let shown = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(pin, Instant::now(), caption_cursor))
    });
    assert_eq!(
        shown,
        Some(true),
        "the frame is up, so the chrome is not held down as a window without a picture"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar))),
        Some((true, false)),
        "the caption comes back over the live child"
    );

    stand_window_at_point_in(None);
    drop(film);
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// A `Hide` already in the channel when the pin key takes the window up (a hover's dismissal, or a
/// hover's abandoned load) is not the pin's end: `pin_lifecycle::take_the_hover_down` hides the
/// hover it names and, while `pin_lifecycle::a_pin_owns_the_window_a_hide_would_take_down` holds,
/// leaves the pin's own window, its film host, `CURRENT_MEDIA`, the film path and the box alone.
#[test]
fn a_late_hide_leaves_the_pins_window_host_and_media_alone() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let pid = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(pid);
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };
    unsafe { pin_film_host::set_the_pin_film_host_visible(true) };
    let hover = unsafe { a_hover_window_of_the_tests_own() };
    let mut path = Some(PathBuf::from("a-film.mkv"));
    let mut pos = (film.box_.0, film.box_.1, 320, 240);
    let media_before = CURRENT_MEDIA.lock().ok().map(|media| media.is_some());

    assert!(
        unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool(),
        "the pin's own window is on screen"
    );

    unsafe { pin_lifecycle::take_the_hover_down(hover, &mut path, &mut pos) };

    assert!(
        !unsafe { IsWindowVisible(hover) }.as_bool(),
        "the hover this Hide belongs to goes down"
    );
    assert!(
        unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool(),
        "so the pin's own window is still on screen"
    );
    assert_eq!(
        pin_film_host::film_host(),
        Some(host),
        "and its film host is still there"
    );
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool(),
        "still on the band"
    );
    assert_eq!(
        CURRENT_MEDIA.lock().ok().map(|media| media.is_some()),
        media_before,
        "the pin's media was not taken out from under it"
    );
    assert_eq!(
        path,
        Some(PathBuf::from("a-film.mkv")),
        "nor was the film path the tick follows cleared"
    );
    assert_eq!(pos, (film.box_.0, film.box_.1, 320, 240), "nor its box");

    unsafe {
        let _ = DestroyWindow(hover);
    }
    drop(film);
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// With the pin drawn in the preview window `pin_lifecycle::a_pin_owns_the_window_a_hide_would_take_down`
/// is false (`!pin_is_its_own_window()`), so `pin_lifecycle::take_the_hover_down` runs the whole
/// hover teardown: hover window hidden, standing pin window hidden, `CURRENT_MEDIA` stopped, film
/// path and box cleared, hover film host taken down.
#[test]
fn a_hide_with_the_pin_in_the_preview_window_takes_the_hover_down() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    // The pin is drawn in the preview window (`pin_is_its_own_window` false).
    pin_stands_in_its_own_window(false);
    unsafe {
        let _ = ShowWindow(film.pin_hwnd, SW_SHOWNOACTIVATE);
    };
    let hover = unsafe { a_hover_window_of_the_tests_own() };
    let _hover_host = unsafe {
        hover_film_host::take_up_the_hover_film_host((
            NOWHERE,
            NOWHERE,
            NOWHERE + 320,
            NOWHERE + 240,
        ))
    }
    .expect("the hover's own host");
    let mut path = Some(PathBuf::from("a-film.mkv"));
    let mut pos = (film.box_.0, film.box_.1, 320, 240);

    unsafe { pin_lifecycle::take_the_hover_down(hover, &mut path, &mut pos) };

    assert!(
        !unsafe { IsWindowVisible(hover) }.as_bool(),
        "the hover's window goes down"
    );
    assert!(
        !unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool(),
        "and the pin window standing in the preview's goes with it"
    );
    assert!(
        CURRENT_MEDIA
            .lock()
            .ok()
            .is_none_or(|media| media.is_none()),
        "the media is stopped"
    );
    assert_eq!(path, None, "the film path the tick follows is cleared");
    assert_eq!(pos, (0, 0, 0, 0), "and its box");
    assert!(
        hover_film_host::hover_film_host().is_none(),
        "the hover's film host is taken down"
    );

    unsafe {
        let _ = DestroyWindow(hover);
    }
    drop(film);
}

/// The reveal tick does not depend on the hover's film path:
/// `pin_film_host::the_video_window_is_owed_the_front(None)` is true for a pinned hosted film
/// (`pinned() && pin_is_its_own_window() && film_host().is_some()`), and the reveal road
/// (`video_playback::bring_the_video_window_to_the_front` ->
/// `video_playback::ensure_video_window_topmost`) shows the host once
/// `pin_film_host::the_host_is_drawing()`.
#[test]
fn a_pinned_hosted_film_is_revealed_without_a_hover_path() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let pid = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(pid);
    let host = pin_film_host::film_host().expect("the film's host");
    unsafe { pin_film_host::set_the_pin_film_host_visible(false) };
    let child = unsafe { a_source_of_the_host(host) };

    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool(),
        "the host is hidden before the tick runs"
    );
    if pin_film_host::the_video_window_is_owed_the_front(None) {
        video_playback::bring_the_video_window_to_the_front(film.box_);
    }
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool(),
        "the tick shows the host the pin's film is drawing in"
    );

    drop(film);
    unsafe { put_away_a_window_of_the_suite(child) };
}

/// The same reveal for an FFmpeg film with `path = None`: the pin stands in its own window, the
/// adopted child is under the host, and pin and host are both on screen once the reveal runs.
#[test]
fn a_pinned_ffplay_film_is_revealed_without_a_hover_path() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let pid = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(pid);
    let host = pin_film_host::film_host().expect("the film's host");
    unsafe { pin_film_host::set_the_pin_film_host_visible(false) };
    let child = unsafe { a_source_of_the_host(host) };
    let path: Option<PathBuf> = None;

    if pin_film_host::the_video_window_is_owed_the_front(path.as_deref()) {
        video_playback::bring_the_video_window_to_the_front(film.box_);
    }

    assert!(
        unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool(),
        "the pin's own window is up"
    );
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool(),
        "and the host FFmpeg's child is drawing in is up with it"
    );
    assert!(
        pin_film_host::the_hosted_player_is_drawing(pid),
        "with the film actually drawing in that host"
    );

    drop(film);
    unsafe { put_away_a_window_of_the_suite(child) };
}
/// A pin's mpv launch asks not to take the foreground as a hover's does: the same `--focus-on*`
/// switch where the build parses one (`video_launch::hover_focus_switch` on
/// `video_launch::the_focus_on_support()`, here seeded `Never` by
/// `video_launch::pretend_the_build_answers`), and
/// the eager before-show marker (`ffplay_window::note_a_player_about_to_show(pid, false)`, read by
/// `ffplay_window::the_player_awaiting_its_show`) so the monitor styles the window before the
/// player shows it (`video_playback::start_mpv_video_playback`).
/// Regression: the pin launch once had neither ask on the reasoning that the pin's own window takes
/// the foreground; a player's window is created activatable and shown by the player, so it took
/// the front off the listing the click was made in, and adoption then stamped it
/// `WS_EX_NOACTIVATE`, alpha 1/255 (`pin_film_thumbnail::INVISIBLE_ALPHA`), bottom of the z-order
/// (`pin_film_thumbnail::adopt_the_source`), leaving no visible window active
/// (`pin_lifecycle::give_the_foreground_back_from`).
#[test]
fn a_pin_mpv_launch_asks_for_the_same_no_focus_switch_and_eager_style_as_a_hover() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    let _ = take_last_spawned_command();
    ffplay_window::forget_the_player_awaiting_its_show();

    video_launch::pretend_the_build_answers(video_launch::FocusOnSupport::Never);

    let path = PathBuf::from("a-pinned-film.mkv");
    let launched = start_video_playback(
        &path,
        film.box_.0,
        film.box_.1,
        320,
        240,
        0.0,
        false,
        80,
        None,
        None,
    )
    .expect("a noted mpv player");

    {
        let launched_command = take_last_spawned_command().expect("the pin's launch");
        assert!(
            launched_command
                .program
                .to_ascii_lowercase()
                .contains("mpv"),
            "the pin is on the mpv road: {}",
            launched_command.program
        );
        assert_eq!(
            launched_command
                .args
                .iter()
                .filter(|arg| arg.as_str() == "--focus-on=never")
                .count(),
            1,
            "a pin's launch names the focus switch once, like a hover's: {:?}",
            launched_command.args
        );
    }
    assert_eq!(
        ffplay_window::the_player_awaiting_its_show(Instant::now()),
        Some((launched.id(), false)),
        "and its window is handed to the monitor to be styled before it is shown, as a pin's road"
    );

    ffplay_window::forget_the_player_awaiting_its_show();
    video_launch::pretend_the_build_answers(video_launch::FocusOnSupport::Neither);
}

/// A step onto an FFmpeg film begins one player, in the pin's host, and the show that follows
/// takes it up (`restart_count() == 0`, no launch) instead of beginning a second at zero.
///
/// Regression: the swap takes the standing media down before the incoming film is begun, and the
/// host question read the emptied slot — the swap's launch was unhosted and the take-up that
/// followed began a second player in the host at the start.
#[test]
fn a_step_into_an_ffplay_film_begins_it_in_the_pins_host_once() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let _host = pin_film_host::film_host().expect("the film's host");

    // No standing player (VIDEO_PID 0): the swap's launch is the one player, and the host's source
    // comes from it.
    VIDEO_PID.store(0, Ordering::SeqCst);
    clear_restart_count();
    let _ = take_last_spawned_command();

    let next = PathBuf::from("the-next-film.mkv");
    let mut media = create_loading_media(320, 240);
    media.media_type = MediaType::Video;
    let swap = swap_pinned_media(PinAnswer {
        path: next.clone(),
        update: PinUpdate {
            content: film.box_,
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            volume: 0,
        },
        media: Some(media),
        walk: None,
        arc: PinArc::new(),
    });
    let file = match swap {
        PinSwap::Ready(file) => file,
        PinSwap::Holding(hold) => hold.file,
        PinSwap::Refused { .. } => panic!("the next film is a film"),
    };

    // What `pin_install::install_pinned_media` writes when the swap answers: `pin.path` and
    // `CURRENT_MEDIA` become the new film before `show_pinned_window`'s take-up.
    with_pin(|pin| pin.path = next);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(file.media);
    }

    let launched = take_last_spawned_command().expect("the step begins one player");
    assert!(
        launched.args.iter().any(|arg| arg == "-noborder"),
        "the step's one launch is hosted and borderless, like every launch of a sourced film"
    );
    let composed = video_playback::the_renderer_asked_for(None);
    assert!(
        launched.env.iter().any(|(key, value)| {
            key.eq_ignore_ascii_case("SDL_RENDER_DRIVER")
                && value.as_deref() == Some(composed.as_str())
        }),
        "and it is begun with the composed renderer, like every other FFmpeg film"
    );

    unsafe { show_pinned_window(film.pin_hwnd) };

    assert!(
        pin_film_host::the_pinned_player_was_begun_in_the_host(),
        "the step's player is the pin's hosted one"
    );
    assert_eq!(
        restart_count(),
        0,
        "the show takes that player up rather than beginning a second at zero"
    );
    assert!(
        take_last_spawned_command().is_none(),
        "and no second player is begun"
    );
}

/// A pin put away into the taskbar leaves the film standing for the Shell's still of a minimized
/// window: `pin_bubble::collapse_pin_to(PinMinimizeTo::Taskbar)` ->
/// `pin_bubble::put_the_pins_window_in_the_taskbar` minimizes the film host (the window wearing the
/// pair's button), leaving it visible and iconic;
/// `pin_bubble::hide_pinned_siblings` skips enumerating a hosted player's source windows
/// (`pin_film_host::the_pinned_player_was_begun_in_the_host`). Regression: an FFmpeg hosted picture
/// was hidden before the minimize, so the last frame the Shell had to show was an empty band.
fn a_pin_put_away_in_the_taskbar_leaves_its_film_standing(ffplay: bool) {
    let film = if ffplay {
        ffplay_standing_film()
    } else {
        StandingFilm::new()
    };
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    film.drawn_in_the_host(unsafe { GetCurrentProcessId() });
    let child = unsafe { a_source_of_the_host(host) };
    unsafe {
        let _ = ShowWindow(host, SW_SHOWNOACTIVATE);
    }
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool(),
        "the film's host is the picture the pin is showing"
    );

    collapse_pin_to(PinMinimizeTo::Taskbar);

    // The Shell's window for the pair is the film host whichever engine draws it: it owns the
    // pin's chrome and wears the taskbar button (`pin_film_host::own_the_pin_window`).
    assert!(
        unsafe { IsIconic(host) }.as_bool(),
        "the window the Shell lists is the one it minimizes"
    );
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool(),
        "and the film is left standing for the still the Shell shows of it"
    );

    unsafe { put_away_a_window_of_the_suite(child) };
}

#[test]
fn a_ffplay_pin_put_away_in_the_taskbar_leaves_its_film_standing_for_the_shells_still() {
    let _room = the_room_to_itself();
    a_pin_put_away_in_the_taskbar_leaves_its_film_standing(true);
}

#[test]
fn an_mpv_pin_put_away_in_the_taskbar_leaves_its_film_standing_for_the_shells_still() {
    let _room = the_room_to_itself();
    a_pin_put_away_in_the_taskbar_leaves_its_film_standing(false);
}

/// The Shell's own restore of a film host's button is the pin coming back with its film: the
/// Shell's `SW_RESTORE` of the host (not this app's ask) delivers the size
/// `pin_film_host::the_shell_brought_the_host_back` reads -> `PinCommand::CameBack`; then
/// `pin_bubble::restore_pin(_, PinRestore::TheShell)` un-collapses the pin and
/// `pin_film_host::bring_the_film_back` shows the host and its source again.
///
/// Regression: the host answered nothing to the window coming back, so the pin stayed collapsed
/// with its window on screen (drag, resize, chrome strips, playback and menu refused), and the
/// restore left a black band because host and source stayed hidden.
#[test]
fn a_film_host_brought_back_is_the_pin_and_its_film_coming_back() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    film.drawn_in_the_host(unsafe { GetCurrentProcessId() });
    let source = unsafe { a_source_of_the_host(host) };
    unsafe {
        let _ = ShowWindow(host, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(source, SW_SHOWNOACTIVATE);
    }
    assert!(
        unsafe { IsWindowVisible(source) }.as_bool(),
        "the source is the picture the Shell draws in the host"
    );

    collapse_pin_to(PinMinimizeTo::Taskbar);
    assert!(
        pin_is_collapsed() && unsafe { IsIconic(host) }.as_bool(),
        "the pin is put away as a window — the host is the window the Shell's button belongs to"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and the ask this app made of its own host is no restore of the Shell's"
    );
    let_the_posted_shows_land();
    assert!(
        !unsafe { IsWindowVisible(source) }.as_bool(),
        "the source goes down with the host it is drawn in"
    );

    // The Shell's own restore of the host (not this app's ask): `WM_SIZE`/`SIZE_RESTORED` is the
    // message `pin_film_host::the_shell_brought_the_host_back` reads.
    unsafe {
        let _ = ShowWindow(host, SW_RESTORE);
    }
    assert!(
        !unsafe { IsIconic(host) }.as_bool(),
        "the Shell's own call puts the host back on the screen"
    );
    assert!(
        matches!(take_pin_command(), Some(PinCommand::CameBack)),
        "and the pin's state comes back with it: a pin left believing it is away holds everything a \
         collapse holds back, and answers no minimize with anything"
    );

    // The command's road: `pin_bubble::restore_pin` with `PinRestore::TheShell` (no app press).
    restore_pin(&a_restored_window(), PinRestore::TheShell);
    assert!(!pin_is_collapsed(), "the pin is up again");
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool() && !unsafe { IsIconic(host) }.as_bool(),
        "and the film's host is on the screen with it"
    );
    let_the_posted_shows_land();
    assert!(
        unsafe { IsWindowVisible(source) }.as_bool(),
        "and the source the Shell draws through the host is up again: a restore that showed the host \
         alone left the band black"
    );
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// The Shell's own minimize of a film host's button is the pin going away into the taskbar, by the
/// road `Minimize → To Taskbar` takes: `WM_SYSCOMMAND`/`SC_MINIMIZE` and `WM_SIZE`/`SIZE_MINIMIZED`
/// on the host are `pin_film_host::the_shell_put_the_host_down`; `pin_film_host::answer_a_host`
/// queues `PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)` and returns 0 so `DefWindowProcW` does
/// not touch the window — the queued command and the pin's state move together.
/// Regression: with `Pin Mode → Always On Top` off the pair's button is the film host's
/// (`pin_film_host::own_the_pin_window`); the Shell's minimize reached the default answer and left
/// `pin.collapsed == false` with the host minimized.
#[test]
fn the_shells_minimize_of_a_films_host_puts_the_pin_away_in_the_taskbar() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: the pin and its host are this test's own; `config.pin_always_on_top` is restored below.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let _ = take_pin_command();

    // What a second click on the pair's button (and Win+D) sends the window the Shell lists:
    // `WM_SYSCOMMAND`/`SC_MINIMIZE`.
    unsafe { SendMessageW(host, WM_SYSCOMMAND, WPARAM(SC_MINIMIZE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "the Shell's minimize of the host is the pin's own road into the taskbar"
    );
    assert!(
        !unsafe { IsIconic(host) }.as_bool(),
        "and the window is still up: it is the app's collapse that puts it down, with the state that \
         says the pin is away, rather than the default answer doing it behind the pin"
    );
    assert!(
        !pin_is_collapsed(),
        "so the pin's state has not moved yet either — the queued command is the whole of the ask"
    );

    // And the size a minimize reports (`WM_SIZE`/`SIZE_MINIMIZED`), whatever road minimized the
    // window.
    unsafe { SendMessageW(host, WM_SIZE, WPARAM(SIZE_MINIMIZED as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "the size a minimize reports is the same ask"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// The pin's host is an ordinary enabled window both when a take-up makes it and when a hover's
/// host is promoted into the pin (`pin_film_host::create`,
/// `pin_film_host::promote_the_hover_film_host`): a disabled window is skipped by `WindowFromPoint`
/// and the Shell can neither activate nor minimize it, and the host is the window the pair's
/// taskbar button belongs to. Regression: a click on that button delivered nothing to the disabled
/// host and the Shell re-activated the pin's chrome (the host's owner) instead.
#[test]
fn a_pins_host_is_enabled_after_a_take_up_and_after_a_promotion() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    // The host a take-up makes for the pin: enabled from creation.
    {
        let film = StandingFilm::new();
        pin_stands_in_its_own_window(true);
        // SAFETY: the pin and its host are this test's own; `StandingFilm`'s drop puts them back.
        unsafe { show_pinned_window(film.pin_hwnd) };
        let host = pin_film_host::film_host().expect("the film's host");
        assert!(
            unsafe { IsWindowEnabled(host).as_bool() },
            "the host a take-up makes is enabled: the Shell has to be able to activate it and put \
             it down, because the pair's taskbar button is its own"
        );
    }

    // A hover's host: disabled on the hover road (`hover_film_host::create`), enabled when promoted.
    {
        let film = StandingFilm::new();
        let path = PathBuf::from("a-film.mkv");
        let hover = unsafe { HostedHover::up(&film, &path, 4.0) };
        assert!(
            !unsafe { IsWindowEnabled(hover.host).as_bool() },
            "a hover's host is disabled on the hover's road, where a press on the picture is the \
             hover's press and no button of the pair's is worn there"
        );
        pin_stands_in_its_own_window(true);
        // SAFETY: the take-up runs on the hover this test stood; both stands' drops put them back.
        unsafe { show_pinned_window(film.pin_hwnd) };
        assert_eq!(
            pin_film_host::film_host(),
            Some(hover.host),
            "the hover's host is the pin's host now"
        );
        assert!(
            unsafe { IsWindowEnabled(hover.host).as_bool() },
            "and the promotion enables it, because it is the window the pair's button is worn by \
             from here"
        );
    }

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// A press on the picture is kept for the pin by the hit test, the job `WS_DISABLED` used to do:
/// `pin_film_host::answer_a_host` answers `WM_NCHITTEST` with `HTTRANSPARENT` for the pin's own
/// host (the documented answer for the window under this one in the same thread), and `None` for
/// a hover's host or any window that is not the pin's host (`film_host() == Some(hwnd)`).
///
/// The host is also the pin for `src/ui/preview_window/requests.rs::is_preview_window`: the window
/// under the pointer on the band is the host now, so a press on the pin's picture must not read as
/// a press on the desktop.
#[test]
fn a_press_on_the_band_is_kept_for_the_pin_by_the_hit_test() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: the pin and its host are this test's own; `StandingFilm`'s drop puts them back.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let hover = unsafe {
        hover_film_host::take_up_the_hover_film_host((NOWHERE, NOWHERE, NOWHERE + 64, NOWHERE + 48))
    }
    .expect("the hover's host");

    let hit_test = |hwnd: HWND| unsafe {
        pin_film_host::answer_a_host(hwnd, WM_NCHITTEST, WPARAM(0), LPARAM(0))
    };
    assert_eq!(
        hit_test(host),
        Some(LRESULT(HTTRANSPARENT as isize)),
        "the pin's host hands the press to the window under it — the pin's chrome — so the band is \
         still dragged by its film"
    );
    assert_eq!(
        hit_test(hover),
        None,
        "a hover's host is no pin's picture, so its presses are nobody's and its own road is the \
         disabled window's"
    );
    assert_eq!(
        hit_test(HWND(0x3000 as *mut _)),
        None,
        "and a window that is not the pin's host answers nothing of the pin's"
    );

    // Through the host's own window procedure (`SendMessageW` `WM_NCHITTEST`), not `answer_a_host`
    // directly.
    assert_eq!(
        unsafe { SendMessageW(host, WM_NCHITTEST, WPARAM(0), LPARAM(0)) },
        LRESULT(HTTRANSPARENT as isize),
        "the answer is the procedure's, not the helper's"
    );

    // `requests.rs::is_preview_window` answers true for the host (it draws the pin) and the pin's
    // own window, false for the hover's host.
    assert!(
        is_preview_window(host.0 as isize),
        "a press on the band's picture is a press on the pin, for the drag, the hook and the hover"
    );
    assert!(
        is_preview_window(film.pin_hwnd.0 as isize),
        "beside the pin's own window, which is what a pin with no host is"
    );
    assert!(
        !is_preview_window(hover.0 as isize),
        "and not the hover's host, which is nobody's pin and no window of a pin's"
    );

    unsafe { hover_film_host::take_down_the_hover_film_host() };
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// A model's band is the one band over a pin that is not the pin's:
/// `f3d_player::answer_a_models_band` answers `WM_NCHITTEST` with `HTCLIENT` (a film host hands the
/// press down with `HTTRANSPARENT`), because the press is the scene's. And the host over the source
/// follows the pin's content box: `pin_lifecycle::place_pinned_siblings` ->
/// `pin_film_host::place_the_pin_film_host` moves it.
#[test]
fn a_models_band_turns_the_scene_and_its_host_follows_the_pins_band() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    // SAFETY: the pin and its host are this test's own; `StandingFilm`'s drop puts them back.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the pin's host");
    let source = unsafe { a_source_of_the_host(host) };

    // `MediaType::Model` on `CURRENT_MEDIA`: `f3d_player::the_models_window` asks
    // `current_media_type_try()`, not a stored flag.
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.media_type = MediaType::Model;
        }
    }

    assert_eq!(
        unsafe { pin_film_host::answer_a_host(host, WM_NCHITTEST, WPARAM(0), LPARAM(0)) },
        Some(LRESULT(HTCLIENT as isize)),
        "a press on a model's band turns the scene rather than carrying the window it is shown in"
    );
    assert!(
        !source.is_invalid(),
        "and the scene is the source the pin's host is drawing"
    );

    // The host is the band: moving the pin's content moves the host with it
    // (`pin_lifecycle::place_pinned_siblings` -> `pin_film_host::place_the_pin_film_host`).
    let wider = (
        film.box_.0,
        film.box_.1,
        film.box_.0 + 400,
        film.box_.1 + 300,
    );
    with_pin(|pin| pin.content = wider);
    place_pinned_siblings();
    assert_eq!(
        unsafe { window_rect(host) },
        wider,
        "the host stands in the band the pin now shows the model through"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A model turn ends when its button comes up even though neither window of the pair is sent the
/// release: f3d takes capture on the posted down, so `f3d_player::settle_a_models_drag` (the loop
/// tick) and `f3d_player::answer_a_models_band`'s move arm end the turn by the button level.
/// `f3d_player::end_the_models_drag` posts the turn's release to the engine before clearing
/// `MODEL_DRAG`/`MODEL_BUTTON`.
#[test]
fn a_release_no_window_of_the_pairs_was_sent_ends_a_models_turn() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the pin's host");
    let source = unsafe { a_source_of_the_host(host) };
    let _source = AWindowOfThePlayersOwn(source);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.media_type = MediaType::Model;
        }
    }
    let at = |x: i32, y: i32| LPARAM((((y as u16 as u32) << 16) | x as u16 as u32) as i32 as isize);

    let down =
        unsafe { f3d_player::answer_a_models_band(host, WM_LBUTTONDOWN, WPARAM(0), at(4, 4)) };
    assert_eq!(down, Some(LRESULT(0)), "a press on the band is the scene's");
    assert_eq!(
        take_the_pointer_messages_posted_to(source),
        vec![WM_LBUTTONDOWN],
        "and it is the press the engine is sent"
    );

    // The press arm took capture on `host` (`f3d_player::answer_a_models_band`); release it here as
    // the engine's own capture does, so no capture delivers the release to a window of the pair
    // (`f3d_player::MODEL_DRAG`).
    let _ = unsafe { ReleaseCapture() };

    f3d_player::settle_a_models_drag();
    assert_eq!(
        take_the_pointer_messages_posted_to(source),
        vec![WM_LBUTTONUP],
        "the button up ends the turn the pair was never sent the end of"
    );
    f3d_player::settle_a_models_drag();
    assert!(
        take_the_pointer_messages_posted_to(source).is_empty(),
        "and a drag ended once posts nothing more"
    );

    // Same end through the move arm of `f3d_player::answer_a_models_band`: a move whose button level
    // is already up ends the drag (`None`) and posts the release.
    let again =
        unsafe { f3d_player::answer_a_models_band(host, WM_LBUTTONDOWN, WPARAM(0), at(4, 4)) };
    assert_eq!(again, Some(LRESULT(0)), "a second press is the scene's too");
    let _ = take_the_pointer_messages_posted_to(source);
    let moved =
        unsafe { f3d_player::answer_a_models_band(host, WM_MOUSEMOVE, WPARAM(0), at(8, 8)) };
    assert_eq!(
        moved, None,
        "a move with the button up is answered by no drag"
    );
    assert_eq!(
        take_the_pointer_messages_posted_to(source),
        vec![WM_LBUTTONUP],
        "it posts the release the engine was never sent, and lets the band go"
    );
}

/// All three model-band buttons are the scene's: `f3d_player::BAND_BUTTONS` gives left/middle/right
/// (f3d binds middle to pan, right to its own menu), so the band forwards each press, the drag's moves
/// and its own release; a release of any other button is not the end of the turn in hand
/// (`f3d_player::MODEL_BUTTON`).
#[test]
fn a_models_band_turns_on_each_of_its_three_buttons() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the pin's host");
    let source = unsafe { a_source_of_the_host(host) };
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.media_type = MediaType::Model;
        }
    }
    let at = |x: i32, y: i32| LPARAM((((y as u16 as u32) << 16) | x as u16 as u32) as i32 as isize);

    f3d_player::stand_a_button_for_a_test(Some(true));
    for (down, up) in [
        (WM_MBUTTONDOWN, WM_MBUTTONUP),
        (WM_RBUTTONDOWN, WM_RBUTTONUP),
    ] {
        assert_eq!(
            take_the_pointer_messages_posted_to(source),
            Vec::<u32>::new(),
            "nothing is left over from the turn before"
        );
        let pressed = unsafe { f3d_player::answer_a_models_band(host, down, WPARAM(0), at(4, 4)) };
        assert_eq!(pressed, Some(LRESULT(0)), "the press is the scene's");
        assert_eq!(
            take_the_pointer_messages_posted_to(source),
            vec![down],
            "and it is the press the engine is sent"
        );

        // A release of another button (`WM_LBUTTONUP` while `WM_MBUTTONDOWN` is in hand) ends nothing.
        let other =
            unsafe { f3d_player::answer_a_models_band(host, WM_LBUTTONUP, WPARAM(0), at(4, 4)) };
        assert_eq!(
            other, None,
            "a hand that let go of another button ends nothing"
        );
        assert!(
            take_the_pointer_messages_posted_to(source).is_empty(),
            "and nothing is posted for it"
        );

        let released = unsafe { f3d_player::answer_a_models_band(host, up, WPARAM(0), at(6, 6)) };
        assert_eq!(released, Some(LRESULT(0)), "its own release ends it");
        assert_eq!(
            take_the_pointer_messages_posted_to(source),
            vec![up],
            "and the engine is sent the release that ends it"
        );
    }

    f3d_player::stand_a_button_for_a_test(None);
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// Drain this thread's posted pointer messages for `window` (`WM_MOUSEFIRST..=WM_MOUSELAST`,
/// `PM_REMOVE`) and return their ids. The range excludes `WM_PAINT`, so a pending paint is not
/// consumed. XREF: `f3d_player::answer_a_models_band`.
fn take_the_pointer_messages_posted_to(window: HWND) -> Vec<u32> {
    take_the_pointer_messages_and_their_points(window)
        .into_iter()
        .map(|(message, _)| message)
        .collect()
}

/// Same drain as `take_the_pointer_messages_posted_to`, with each message's point unpacked from
/// `lParam` (`message_point`). XREF: `f3d_player::carry_a_models_turn`.
fn take_the_pointer_messages_and_their_points(window: HWND) -> Vec<(u32, (i32, i32))> {
    let mut message = MSG::default();
    let mut taken = Vec::new();
    while unsafe { PeekMessageW(&mut message, window, WM_MOUSEFIRST, WM_MOUSELAST, PM_REMOVE) }
        .as_bool()
    {
        taken.push((message.message, message_point(message.lParam)));
    }
    taken
}

/// A model turn posts one move at a time, and only the last point the hand reached:
/// `f3d_player::carry_a_models_turn` (from `f3d_player::settle_a_models_drag` on the loop tick) posts
/// the pending move only while the engine answers its `WM_NULL` pump probe
/// (`f3d_player::the_engine_is_at_its_pump`). WHY: f3d draws a whole frame per posted message and
/// coalesces nothing, so a move per pointer sample builds a queue that outlives the hand (the scene
/// glides and the band stops answering). The press and the release are never coalesced.
#[test]
fn a_models_turn_posts_the_last_move_the_hand_reached_and_one_at_a_time() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the pin's host");
    let source = unsafe { a_source_of_the_host(host) };
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.media_type = MediaType::Model;
        }
    }
    let at = |x: i32, y: i32| LPARAM((((y as u16 as u32) << 16) | x as u16 as u32) as i32 as isize);

    // Stand in for the physical button level: `f3d_player::the_drags_button_is_down` reads
    // `GetAsyncKeyState` outside this test override (`f3d_player::stand_a_button_for_a_test`).
    f3d_player::stand_a_button_for_a_test(Some(true));
    let _ = unsafe { f3d_player::answer_a_models_band(host, WM_LBUTTONDOWN, WPARAM(0), at(4, 4)) };
    assert_eq!(
        take_the_pointer_messages_posted_to(source),
        vec![WM_LBUTTONDOWN],
        "the press goes as it lands, because it is what begins the turn"
    );

    for (x, y) in [(8, 8), (16, 16), (24, 24)] {
        let _ =
            unsafe { f3d_player::answer_a_models_band(host, WM_MOUSEMOVE, WPARAM(0), at(x, y)) };
    }
    assert!(
        take_the_pointer_messages_posted_to(source).is_empty(),
        "and the hand's own moves wait for the tick, however many of them it makes"
    );

    f3d_player::settle_a_models_drag();
    assert_eq!(
        take_the_pointer_messages_and_their_points(source),
        vec![(WM_MOUSEMOVE, (24, 24))],
        "the tick posts one move, and it is the point the hand last reached"
    );

    f3d_player::settle_a_models_drag();
    assert!(
        take_the_pointer_messages_posted_to(source).is_empty(),
        "and a tick with no new point posts nothing at all: the engine is never handed a move it has"
    );

    f3d_player::stand_a_button_for_a_test(Some(false));
    f3d_player::settle_a_models_drag();
    assert_eq!(
        take_the_pointer_messages_posted_to(source),
        vec![WM_LBUTTONUP],
        "the button up ends the turn and posts the release"
    );
    assert!(
        take_the_pointer_messages_posted_to(source).is_empty(),
        "and nothing follows it"
    );

    f3d_player::stand_a_button_for_a_test(None);
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// The Shell's own minimize of the pin's chrome is the same put-away as one of its host. A film pin's
/// chrome is an owned, non-tool-window popup (`pin_real_window::real_pin_style`), so the Shell may list
/// it beside the host, and a real click has been seen deactivating and re-activating it. Whichever
/// window of the pair the Shell puts down, the pin's state and the collapse must be the same
/// (`pin_film_host::the_shell_put_the_chrome_down`, called from
/// `src/ui/preview_window/window_proc.rs::window_proc`'s `WM_SYSCOMMAND` and `WM_SIZE` arms).
///
/// A pin with no host keeps the default answer: `pin_film_host::the_chrome_wears_the_pins_button`
/// requires `film_host().is_some()`, so the command falls through to `DefWindowProcW` and minimizes
/// natively.
#[test]
fn a_pin_whose_chrome_is_the_pairs_button_is_put_away_by_the_shells_minimize() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down (CONFIG restored below).
    unsafe { show_pinned_window(film.pin_hwnd) };
    let _ = pin_film_host::film_host().expect("the film's host");
    let _ = take_pin_command();

    // The Shell's minimize of the chrome: `WM_SYSCOMMAND` / `SC_MINIMIZE` sent to the pin's own window.
    unsafe {
        SendMessageW(
            film.pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_MINIMIZE as usize),
            LPARAM(0),
        )
    };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "the Shell's minimize of the chrome is the pin's own road into the taskbar"
    );
    assert!(
        !unsafe { IsIconic(film.pin_hwnd) }.as_bool() && !pin_is_collapsed(),
        "and the window is left standing for the app's collapse, with the state that says the pin \
         is away, rather than the default answer putting it down behind the pin"
    );

    // And the size a minimize reports: `WM_SIZE` / `SIZE_MINIMIZED`.
    unsafe {
        SendMessageW(
            film.pin_hwnd,
            WM_SIZE,
            WPARAM(SIZE_MINIMIZED as usize),
            LPARAM(0),
        )
    };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "the size a minimize reports is the same ask"
    );

    // `Pin Mode -> Always On Top` does not take the pair's button away, and
    // `pin_film_host::the_chrome_wears_the_pins_button` reads no always-on-top bit: the chrome's
    // minimize is still the pin's put-away with the setting on.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    assert!(
        pin_film_host::the_chrome_wears_the_pins_button(),
        "a pair that is Always On Top still wears the button the chrome's minimize is answered by"
    );
    unsafe {
        SendMessageW(
            film.pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_MINIMIZE as usize),
            LPARAM(0),
        )
    };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "and the Shell's minimize of the chrome is the pin's road into the taskbar under that setting too"
    );

    // No film host -> no pair: `pin_film_host::the_chrome_wears_the_pins_button` is false, so the
    // command reaches `DefWindowProcW` and the pin's state is not asked for anything.
    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe {
        SendMessageW(
            film.pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_MINIMIZE as usize),
            LPARAM(0),
        )
    };
    assert_eq!(
        take_pin_command(),
        None,
        "with no host there is no button of the pair's, so nothing of the pin's is asked"
    );
    assert!(
        unsafe { IsIconic(film.pin_hwnd).as_bool() },
        "and the Shell's command reaches the default procedure, which is where a window minimizes"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// A second click on a film host's button is the pin's minimize; the first is still the keyboard
/// handover.
/// The Shell activates the window the pair's button belongs to on every click. The first arrives while
/// the user is in another program (`!pin_model::pin_is_focused()`): the caret handover
/// (`pin_film_host::answer_an_activation_of_the_host`). The second arrives with the pin already holding
/// the keyboard: a window whose own button is clicked while the user is in it is being minimized, the
/// toggle this pair was missing (`pin_film_host::answer_a_second_click_on_the_hosts_button`); the same
/// button brings the pin back through the Shell restore (`pin_lifecycle::the_pin_came_back`).
/// The keyboard tells the two clicks apart: the test reads `GetFocus()` and
/// `pin_window::pin_holds_a_keyboard()`, dropping the claim between the clicks with
/// `pin_model::pin_release_focus` so a handover would take it again and say so; the minimize touches
/// no keyboard.
#[test]
fn a_second_click_on_a_films_host_button_is_the_pins_minimize() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down, CONFIG restored below.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let _ = take_pin_command();
    assert!(
        !pin_is_focused(),
        "the pin begins with no keyboard, which is the state a take-up leaves it in"
    );

    // First click: the pin holds no keyboard, so the activation is the caret handover.
    unsafe {
        SendMessageW(
            host,
            WM_ACTIVATE,
            WPARAM(WA_CLICKACTIVE as usize),
            LPARAM(0),
        )
    };
    assert_eq!(
        unsafe { GetFocus() },
        film.pin_hwnd,
        "the first click leaves the caret in the pin, not on a disabled window"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and a click that only hands the keyboard over asks for nothing else"
    );

    // Drop the claim the handover took, so a second handover would show in what it takes again.
    pin_release_focus();
    assert!(
        !pin_holds_a_keyboard(),
        "the claim the handover takes is the one thing this test reads the second click by"
    );

    // Second click: the pin is focused, so the activation is the button's minimize.
    unsafe {
        SendMessageW(
            host,
            WM_ACTIVATE,
            WPARAM(WA_CLICKACTIVE as usize),
            LPARAM(0),
        )
    };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "the second click on the button is the button's own minimize"
    );
    assert!(
        !pin_holds_a_keyboard(),
        "and it is no handover: a click answered as one would have taken the keyboard again and \
         claimed it, which is the ask this one must not make"
    );
    assert_eq!(
        unsafe { GetFocus() },
        film.pin_hwnd,
        "the caret is where the first click put it, because this click asked for the window to go \
         away rather than for the keyboard"
    );
    assert!(
        !pin_is_collapsed(),
        "and the host is left for the pin's own collapse to put down, as the state's road does"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// The restore click is not the minimize click: a Shell restore of a minimized host delivers an
/// activation storm (`WM_QUERYOPEN`, the Shell activation, `SIZE_RESTORED`, caret-handover activations
/// between chrome and host), and its last activation lands with the pin up and focused - the state a
/// second click on the pair's button is read in
/// (`pin_film_host::answer_a_second_click_on_the_hosts_button`). `pin_film_host::the_restore_is_settling`
/// refuses those clicks inside `RESTORE_SETTLE`, so a restored pin is not put away again by its own
/// restore. A click with no restore noted is still the minimize.
/// The restore's note is stood in the Shell's place (`pin_film_host::stand_the_restore_noted_at`), once
/// fresh (inside the settle) and once older than it.
#[test]
fn the_click_that_restored_the_pin_is_not_the_click_that_puts_it_away() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down, CONFIG restored below.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let _ = take_pin_command();

    // The caret in the pin, which is where the click that brought it back leaves it.
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        unsafe { GetFocus() },
        film.pin_hwnd,
        "the pin is the window the user is in, which is the state a second click is read in"
    );
    let _ = take_pin_command();

    // A click with no restore behind it, which is what a hand's second click on the button is.
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "a click that comes with no restore in flight is the button's own minimize, as it always was"
    );

    // An activation of the restore's own storm, noted as the restore leaves it.
    pin_film_host::stand_the_restore_noted_at(Some(Instant::now()));
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        None,
        "and a click inside the restore that brought the pin back asks for nothing: read as the user's \
         second it would put the pin away again, which is what a restored pin used to do"
    );

    // Past the settle a restore's storm is read inside, so the same activation is a hand's click again.
    pin_film_host::stand_the_restore_noted_at(Some(Instant::now() - Duration::from_millis(300)));
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "a deliberate second click, hundreds of milliseconds after the restore, is still the toggle"
    );

    pin_film_host::stand_the_restore_noted_at(None);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// `WM_QUERYOPEN` is the Shell's restore of a minimized host, noted with no state read beside it
/// (`pin_film_host::the_shell_brought_the_host_back`); the activation the same restore delivers after
/// it is refused by `pin_film_host::the_restore_is_settling`, so it does not put the pin away.
#[test]
fn the_shells_question_to_open_the_host_is_the_restore_noted() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down, CONFIG restored below.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let _ = take_pin_command();

    // The caret in the pin, as the click that brought it back leaves it.
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        unsafe { GetFocus() },
        film.pin_hwnd,
        "the pin is the window the user is in, which is the state a second click is read in"
    );
    let _ = take_pin_command();

    // The question the Shell asks a minimized window before it opens it.
    unsafe { SendMessageW(host, WM_QUERYOPEN, WPARAM(0), LPARAM(0)) };

    // And the activation that comes with the same restore is that restore's own.
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        None,
        "the question is the restore noted, so the click that comes with it does not put the pin away"
    );
    assert!(
        !pin_is_collapsed(),
        "and the pin stands where the restore put it, rather than going back into the taskbar"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// `WM_SIZE` / `SIZE_RESTORED` is the Shell's restore too, read with
/// `pin_film_host::the_shell_brought_the_host_back`'s WM_SIZE conjuncts (`pin_model::pin_is_collapsed()` and
/// `!pin_bubble::the_pin_is_being_put_down()`, the same ones as `pin_lifecycle::the_pin_came_back`).
/// The pin is put away through the button's road (`pin_bubble::collapse_pin_to(PinMinimizeTo::Taskbar)`) so the size lands in the
/// state a restore arrives into; `pin_bubble::restore_pin(.., PinRestore::TheShell)` then brings it back and the
/// restore's activation storm is walked: the first activation gives the pin the caret, the next is
/// refused as the storm's own.
#[test]
fn the_size_a_restore_reports_is_the_restore_noted() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down, CONFIG restored below.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let _ = take_pin_command();

    // The pin away into the taskbar, which is the state a restore arrives into.
    collapse_pin_to(PinMinimizeTo::Taskbar);
    assert!(
        pin_is_collapsed(),
        "the pin is away, as a click on the button left it"
    );
    let _ = take_pin_command();

    // The size the Shell's restore of the host reports.
    unsafe { SendMessageW(host, WM_SIZE, WPARAM(SIZE_RESTORED as usize), LPARAM(0)) };
    assert!(
        matches!(take_pin_command(), Some(PinCommand::CameBack)),
        "the size is the pin coming back, as the host coming back always is"
    );

    // The pin up again by the road the command asks for, and the caret the same click hands it.
    restore_pin(&a_restored_window(), PinRestore::TheShell);
    assert!(!pin_is_collapsed(), "the pin is up again");
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        unsafe { GetFocus() },
        film.pin_hwnd,
        "the caret of the click that brought the pin back is the pin's, which is what leaves it the \
         window a second click is read in"
    );

    // And the activation the same click delivers after that is the restore's, not the user's.
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        None,
        "so the restore's own storm puts nothing away: the pin stays where the Shell brought it"
    );
    assert!(
        !pin_is_collapsed(),
        "and nothing of the collapse is left behind"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// First click on a film host's button is still the pin's keyboard handover and nothing else: the user
/// is in another program (`!pin_is_focused()`), and
/// `pin_film_host::answer_an_activation_of_the_host` takes the caret. Read as
/// `pin_film_host::answer_a_second_click_on_the_hosts_button` it would minimize the pin instead.
#[test]
fn a_first_click_on_a_films_host_button_still_hands_the_pin_its_keyboard() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down, CONFIG restored below.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let _ = take_pin_command();
    assert!(
        !pin_is_focused(),
        "the user is in another program, so the pin the click arrives at holds no keyboard"
    );

    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        unsafe { GetFocus() },
        film.pin_hwnd,
        "the click hands the pin its keyboard, as the first click on that button always has"
    );
    assert!(
        pin_holds_a_keyboard(),
        "and the pin holds the claim a press gives it, so its own keys are answered"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and nothing is minimized: the pin was not the window the user was in"
    );
    assert!(!pin_is_collapsed(), "so the pin stands where it was");

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// The film host's messages are traced with the state a reading depends on and the decision made for
/// the button: `pin_trace::note_a_message_of_a_window` names the window, the pin's state and the
/// answer, and describes windows instead of printing handles.
/// Two of the three messages a taskbar-button click is assumed to deliver are walked here - the
/// `WM_ACTIVATE` that hands the pin its keyboard and the Shell's `SC_MINIMIZE` of the host - read back
/// from the trace's test seam (`pin_trace::noted_lines`), not from a log file.
#[test]
fn a_message_the_host_is_handed_is_written_down_with_its_decision() {
    let _room = the_room_to_itself();
    // The trace buffer is process-wide: clear it so an earlier test's `film host created` line is not
    // the one read below.
    pin_trace::clear_noted();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down, CONFIG restored below.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");

    // The host's own `film host created ...` line says how it was made.
    let created = pin_trace::noted_lines()
        .into_iter()
        .find(|line| line.starts_with("film host created "))
        .expect("the host says what it was made as");
    assert!(
        created.contains(" appwindow=1 ") && created.contains(" always-on-top=0 owner="),
        "a host made with the setting off wears the Shell's own button, and says who owns whom: \
         {created}"
    );

    let _ = take_pin_command();
    pin_trace::clear_noted();

    unsafe {
        SendMessageW(
            host,
            WM_ACTIVATE,
            WPARAM(WA_CLICKACTIVE as usize),
            LPARAM(0),
        )
    };
    let lines = pin_trace::noted_lines();
    let message = lines
        .iter()
        .find(|line| line.starts_with("film host msg WM_ACTIVATE "))
        .unwrap_or_else(|| panic!("the activation the button delivers is written down: {lines:?}"));
    assert!(
        message.contains(" arg=WA_CLICKACTIVE wparam=2 lparam=0 own-host=1 window=host "),
        "the message, its words, and the window it is the pin's own host at: {message}"
    );
    assert!(
        message.contains(" pinned=1 collapsed=0 pin-window=1 always-on-top=0 visible="),
        "and the pin's state beside it, which is what the same message means twice: {message}"
    );
    // `foreground=` and `focus=` are descriptions, never handles: this app's windows by name, foreign
    // ones as `class:pid (image)` or `class:pid` (`pin_trace::a_window_description`).
    for field in ["foreground=", "focus="] {
        let value = message
            .split(field)
            .nth(1)
            .and_then(|rest| rest.split(' ').next())
            .unwrap_or_default();
        assert!(
            is_a_window_description(value),
            "a window is described by what this app knows of it or by its class, never by a handle: \
             {field}{value}"
        );
    }
    assert!(
        lines.iter().any(|line| line
            == "film host decision an activation of the host: the pin takes the caret, the foreground \
                is left on the host"),
        "and the decision the activation was answered with is the caret's, with the foreground left \
         on the window whose button was pressed: {lines:?}"
    );

    pin_trace::clear_noted();

    unsafe { SendMessageW(host, WM_SYSCOMMAND, WPARAM(SC_MINIMIZE as usize), LPARAM(0)) };
    let lines = pin_trace::noted_lines();
    let message = lines
        .iter()
        .find(|line| line.starts_with("film host msg WM_SYSCOMMAND "))
        .unwrap_or_else(|| panic!("the Shell's minimize of the host is written down: {lines:?}"));
    assert!(
        message.contains(" arg=SC_MINIMIZE ") && message.contains(" own-host=1 "),
        "the command is named as the Shell's minimize of the host: {message}"
    );
    assert!(
        lines.iter().any(|line| line
            == "film host decision the shell's minimize: the host wears the button, the taskbar \
                minimize is queued"),
        "and the decision says the host is the window the button is worn by: {lines:?}"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "which is the queued command the log stands beside, and not a different road"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// A hover's film host is never a pin's minimize: it is made from its own class
/// (`hover_film_host::create`, `HOVER_FILM_HOST_CLASS`) and its procedure routes to
/// `pin_film_host::answer_a_host`, but the minimize arm gates on
/// `pin_film_host::the_host_wears_the_pins_button(hwnd)` (`film_host() == Some(hwnd)`) and a hover is
/// nobody's button. The pin's own host stands beside it here, so what refuses is the window the
/// message arrives at, not a missing pin.
#[test]
fn a_hover_film_host_is_never_a_pins_minimize() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down, hover host below.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let hover = unsafe {
        hover_film_host::take_up_the_hover_film_host((NOWHERE, NOWHERE, NOWHERE + 64, NOWHERE + 48))
    }
    .expect("the hover's host");
    let _ = take_pin_command();

    // The shared procedure answers a hover's host with the default: neither the minimize message nor
    // the size message is the pin's.
    assert!(
        unsafe {
            pin_film_host::answer_a_host(
                hover,
                WM_SYSCOMMAND,
                WPARAM(SC_MINIMIZE as usize),
                LPARAM(0),
            )
        }
        .is_none(),
        "a hover's host is no pin's button, so neither of the minimize's messages is answered"
    );
    assert!(
        unsafe {
            pin_film_host::answer_a_host(hover, WM_SIZE, WPARAM(SIZE_MINIMIZED as usize), LPARAM(0))
        }
        .is_none(),
        "and the size a minimize reports is answered the same way"
    );

    // And through the window's own procedure, which is the road a real message takes.
    unsafe {
        SendMessageW(
            hover,
            WM_SYSCOMMAND,
            WPARAM(SC_MINIMIZE as usize),
            LPARAM(0),
        )
    };
    assert_eq!(
        take_pin_command(),
        None,
        "a hover's host is no pin's button, so its minimize asks nothing of a pin"
    );
    assert!(
        !unsafe { IsIconic(hover) }.as_bool(),
        "and nothing of a pin's touched the window: a disabled host is not put down by a system \
         command at all, and either way the hover is left as it was"
    );

    // The same message to the pin's own host, so that the test says what makes the difference: the
    // window, and not a road turned off for the whole run.
    unsafe { SendMessageW(host, WM_SYSCOMMAND, WPARAM(SC_MINIMIZE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "while the pin's own host is the one ask that is the pin going away"
    );

    unsafe { hover_film_host::take_down_the_hover_film_host() };
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// A window that is not the pin's host is never a pin's minimize: both Shell-message arms
/// (`WM_SYSCOMMAND`/`SC_MINIMIZE` and `WM_ACTIVATE`) are gated on `film_host() == Some(hwnd)`, so a
/// stray handle is answered with `None` and no pin command is queued.
#[test]
fn a_window_that_is_not_the_pins_host_is_never_a_pins_minimize() {
    let _room = the_room_to_itself();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = StandingFilm::new();
    // SAFETY: pin and host are this test's own; `StandingFilm`'s drop takes the host down, CONFIG restored below.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let _ = pin_film_host::film_host().expect("the film's host");
    let _ = take_pin_command();

    let elsewhere = HWND(0x3000 as *mut _);
    assert!(
        unsafe {
            pin_film_host::answer_a_host(
                elsewhere,
                WM_SYSCOMMAND,
                WPARAM(SC_MINIMIZE as usize),
                LPARAM(0),
            )
        }
        .is_none(),
        "the Shell's minimize of a window that is not the pin's host is nobody's ask"
    );
    assert!(
        unsafe {
            pin_film_host::answer_a_host(
                elsewhere,
                WM_ACTIVATE,
                WPARAM(WA_ACTIVE as usize),
                LPARAM(0),
            )
        }
        .is_none(),
        "and neither is an activation of one"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "so no minimize is queued for a window the pair's button is not worn by"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// Drain this thread's queue so the shows a restore asks for land:
/// `pin_film_thumbnail::set_the_source_visible` posts `ShowWindowAsync`, which delivers on the
/// window's owning thread - this one in a test.
pub(super) fn let_the_posted_shows_land() {
    let mut message = MSG::default();
    // SAFETY: this thread's own queue, drained of everything waiting on it; what is dispatched is a
    // message of this process's own.
    unsafe {
        while PeekMessageW(&mut message, None, 0, 0, PM_REMOVE).as_bool() {
            let _ = TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }
}

/// A pin's own FFmpeg player left as a window of the desktop's is adopted as the film host's player by
/// the next `show_pinned_window`, at the same pid, rather than begun again at zero
/// (`pin_playback::begin_the_adopted_film_in_the_host` ->
/// `pin_film_host::adopt_a_stranded_ffplay_into_the_pin_host`).
#[test]
fn a_show_adopts_the_pin_player_a_step_began_unhosted() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    VIDEO_PID.store(0, Ordering::SeqCst);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = None;
    }

    let path = PathBuf::from("a-stranded-film.mkv");
    let process = start_video_playback(&path, 0, 0, 320, 240, 0.0, false, 80, None, None)
        .expect("a noted FFmpeg player");
    let pid = process.id();
    let mut media = create_loading_media(320, 240);
    media.media_type = MediaType::Video;
    media.video_process = Some(process);
    with_pin(|pin| pin.path = path);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }
    clear_restart_count();
    let _ = take_last_spawned_command();

    unsafe { show_pinned_window(film.pin_hwnd) };

    assert_eq!(
        restart_count(),
        0,
        "the show adopts the pin's own player rather than beginning it again"
    );
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        pid,
        "the adopted player is the same process"
    );
    assert!(
        pin_film_host::the_pinned_player_was_begun_in_the_host(),
        "and it is the host's player from then on"
    );
    assert!(
        take_last_spawned_command().is_none(),
        "nothing is spawned for the take-up"
    );
}

/// The film host is a desktop window (`WS_POPUP`, not `WS_CHILD`, not layered, `WS_EX_APPWINDOW`),
/// and the pin's chrome becomes the host's owned window with no `WS_EX_APPWINDOW` of its own
/// (`pin_film_host::the_pins_chrome_is_owned`, `pin_film_host::own_the_pin_window`).
/// WHY: the OS keeps an owned window above its owner, so the chrome stays over the film without this
/// app ordering the two; a `WS_CHILD` is drawn above its parent's client area and a layered parent
/// cannot clip a hardware swapchain child. The test asserts styles and ownership, not the composed
/// picture (no test can see it).
/// On `pin_film_host::take_down_the_pin_film_host` the owner is cleared and the chrome gets
/// `WS_EX_APPWINDOW` back.
#[test]
fn an_owned_pin_gets_a_window_of_the_desktop_that_owns_its_chrome() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();

    unsafe { pin_film_host::take_up_the_pin_film_host(None) };
    let host = pin_film_host::film_host().expect("the film's host");

    let style = unsafe { GetWindowLongPtrW(host, GWL_STYLE) };
    assert_eq!(
        style & WS_CHILD.0 as isize,
        0,
        "the host is not a child, which is the whole of what was wrong with the one it replaces"
    );
    assert_eq!(
        style & WS_POPUP.0 as isize,
        WS_POPUP.0 as isize,
        "it is a popup: a window of the desktop's at the band the film stands in"
    );
    let ex = unsafe { GetWindowLongPtrW(host, GWL_EXSTYLE) };
    assert_eq!(
        ex & WS_EX_LAYERED.0 as isize,
        0,
        "and it is not layered: the film's swapchain needs a real window under it"
    );
    assert_eq!(
        ex & WS_EX_APPWINDOW.0 as isize,
        WS_EX_APPWINDOW.0 as isize,
        "it is the window the Shell lists and gives a button to, where the chrome it owns is not"
    );

    assert_eq!(
        unsafe { GetWindow(film.pin_hwnd, GW_OWNER) },
        Ok(host),
        "the pin's chrome is the host's own window"
    );
    assert!(
        unsafe { GetWindowLongPtrW(film.pin_hwnd, GWL_EXSTYLE) } & WS_EX_APPWINDOW.0 as isize == 0,
        "and the chrome asks for no taskbar button of its own, because a window it owns carries one"
    );
    assert_eq!(
        unsafe { window_rect(host) },
        film.box_,
        "the host stands at the pin's band, on the screen, rather than in its client coordinates"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    assert_eq!(
        unsafe { GetWindow(film.pin_hwnd, GW_OWNER) },
        Err(windows::core::Error::from_win32()),
        "and a host that goes gives the chrome back rather than taking it down with it"
    );
    assert!(
        unsafe { GetWindowLongPtrW(film.pin_hwnd, GWL_EXSTYLE) } & WS_EX_APPWINDOW.0 as isize != 0,
        "the pin is the Shell's window again"
    );
    assert!(
        unsafe { IsWindow(film.pin_hwnd) }.as_bool(),
        "and it is a window the hand can still carry, size and close"
    );

    drop(film);
}

/// The host is at the pin's band at every step of a grow and a shrink: a desktop window is not clipped
/// by the pin, so a host left at the box the step came from stands outside the chrome it belongs to
/// (`pin_geometry::apply_pin_drag` -> `pin_lifecycle::place_pinned_siblings` ->
/// `pin_film_host::place_the_pin_film_host`, `the_film_host_box`).
#[test]
fn an_owned_pins_host_is_the_band_at_every_step_of_a_grow_and_a_shrink() {
    let _room = the_room_to_itself();
    let _stand_in = POINTER_STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };
    // A step clamps the box to the screen (`src/ui/preview_window/layout.rs::clamp_pinned_box`); the pin is hidden so the
    // test owes no on-screen picture.
    unsafe {
        let _ = ShowWindow(film.pin_hwnd, SW_HIDE);
    }
    let host = pin_film_host::film_host().expect("the film's host");

    let window = a_window_at(film.box_);
    begin_pin_drag(
        film.pin_hwnd,
        &window,
        PinDragAction::Resize(edge(false, false, true, false)),
        true,
    );

    let mut width = film.box_.2 - film.box_.0;
    for (travel, growing) in [(120, true), (-160, false)] {
        super::probes::step_the_pin_drag_by(travel, 0);
        unsafe { apply_pin_drag(film.pin_hwnd) };

        let band = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.content))
            .expect("a pin up");
        let now = band.2 - band.0;
        assert_eq!(
            now > width,
            growing,
            "the step of {travel} took the window {} rather than the other way",
            if growing { "out" } else { "in" }
        );
        width = now;

        assert_eq!(
            unsafe { window_rect(film.pin_hwnd) },
            band,
            "the pin's own window is the box the step asked for"
        );
        assert_eq!(
            unsafe { window_rect(host) },
            band,
            "and the host is that band on the screen, and not the box the step came from"
        );
    }

    with_pin(|pin| pin.dragging = None);
    drop(film);
}
/// The pin and its film host stand in one band: topmost, not topmost, and the same side of a covering
/// window. The band is asked through `pin_film_host::place_the_pin_in_the_band` on the chrome handle,
/// which resolves `pin_film_host::the_pin_window_that_holds_the_band` to the host and moves the pair in
/// one HDWP transaction (`pin_film_host::place_pair_in_band_atomic`).
/// WHY: Windows does not carry ownership's band upwards; asking the band of the chrome alone splits
/// the pair (film behind another program's window, chrome over it taking every press at alpha 1).
/// Out of a test's reach: the press itself and `WindowFromPoint` over a desktop with foreign windows.
#[test]
fn an_owned_pin_and_its_film_stand_in_one_band() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let always_on_top = CONFIG
        .lock()
        .map(|config| config.pin_always_on_top)
        .unwrap_or(true);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }

    // The pin's band on screen with the film drawing in its host: the pin's band is alpha 1 over the
    // host's film, so a press in it is the pin's only while the pin is the window Windows names there
    // (`pin_film_host::the_pin_window_that_holds_the_band`).
    let at = (420, 320, 760, 600);
    with_pin(|pin| {
        pin.content = at;
        pin.overlay = true;
        pin.caption = 0;
    });
    let drawn = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(drawn);
    unsafe { pin_film_host::take_up_the_pin_film_host(None) };
    let host = pin_film_host::film_host().expect("the film's host");
    let child = unsafe { a_source_of_the_host(host) };
    unsafe { show_pinned_window(film.pin_hwnd) };

    let topmost = |window: HWND| unsafe { window_holds_the_topmost_band(window) };
    assert!(
        topmost(host) && topmost(film.pin_hwnd),
        "a pin that is Always On Top takes the band with the film it owns"
    );

    // Out of the band together: one `pin_film_host::place_the_pin_in_the_band(pin, HWND_NOTOPMOST)`
    // moves the host and its owned chrome, and the chrome is never left where the film is not.
    unsafe { pin_film_host::place_the_pin_in_the_band(film.pin_hwnd, HWND_NOTOPMOST) };
    assert!(
        !topmost(host) && !topmost(film.pin_hwnd),
        "and gives it back with it, rather than the chrome out of it alone"
    );

    // Another program's window over the pin: the pair is put behind it in one call (the cover HWND as
    // the insert-after argument; `pin_film_host::place_pair_in_band_atomic`), so both windows of the pair stand behind
    // the cover (`pin_lifecycle::pin_stands_over` is false for each). The cover is a suite window
    // composited as nothing (`a_window_of_the_suite`).
    let cover = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (at.0 + 40, at.1 + 40, at.0 + 240, at.1 + 160),
        )
    };
    unsafe { pin_film_host::place_the_pin_in_the_band(film.pin_hwnd, cover) };
    assert!(
        !unsafe { pin_stands_over(film.pin_hwnd, cover) }
            && !unsafe { pin_stands_over(host, cover) },
        "a pin put behind another window is behind it as one window: a press in the band is that          window's press, not a press on a pin that is not there"
    );

    // Raised into its band (`HWND_TOPMOST`), the pair goes over the cover again: both windows stand
    // over it.
    unsafe { pin_film_host::place_the_pin_in_the_band(film.pin_hwnd, HWND_TOPMOST) };
    assert!(
        unsafe { pin_stands_over(film.pin_hwnd, cover) } && unsafe { pin_stands_over(host, cover) },
        "and a pin raised into its band raises the film it owns with it"
    );

    unsafe {
        put_away_a_window_of_the_suite(cover);
        put_away_a_window_of_the_suite(child);
    };
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
    }
    drop(film);
}
/// Stand-in for the player's own window a thumbnail samples, on this test's process: a suite window
/// (`a_window_of_the_suite`) off every display, 1920x1080 so the one placement has a box to land on.
unsafe fn a_window_of_the_players_own() -> HWND {
    unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 1920, NOWHERE + 1080),
        )
    }
}

/// Record the probe's measurement of `path` (`ProbedGeometry::Measured`) where
/// `pin_film_thumbnail::the_films_own_size` reads it: the film's own size for a player that answers
/// nothing. XREF: `src/ui/preview_window/tests/video_hold.rs::probed_as`.
fn probed_at(path: &Path, width: u32, height: u32) {
    video_geometry_cache().insert(
        VideoGeometryKey {
            path: path.to_path_buf(),
            version: file_version(path),
        },
        ProbedGeometry::Measured(VideoGeometry {
            width,
            height,
            frame_width: width,
            frame_height: height,
            crop: None,
            duration: None,
            subtitles: SubtitleStreams::default(),
            sidecar: None,
            derived: None,
            subtitle_codecs: Vec::new(),
            attachment_codecs: Vec::new(),
            subtitle_extraction_failed: false,
        }),
    );
}

/// A hover on the film road: its own host, its own source adopted into it, and the player's one
/// placement made. Returns `(host, source, pid)`; the caller destroys `source`.
/// `route`: mpv answers its own `video-params`; FFmpeg's player answers nothing at all, so the film's
/// own size comes from the probe instead (`pin_film_thumbnail::the_films_native_size` ->
/// `the_films_own_size`, `probed_at`).
unsafe fn a_hover_drawn_through_a_thumbnail(
    film: &StandingFilm,
    path: &Path,
    route: VideoRoute,
) -> (HWND, HWND, u32) {
    let pid = unsafe { GetCurrentProcessId() };
    // GOTCHA: no player-watch thread runs in a test build (`ffplay_window::ensure_noactivate_monitor`
    // returns early under `cfg!(test)`), so no pass adopts a window of this process behind this
    // helper's back; the adoption below is this test's own. `VIDEO_PID` is cleared across the
    // forget-and-adopt and written back once `pin_film_thumbnail::adopt_the_source` has made the
    // picture.
    VIDEO_PID.store(0, Ordering::SeqCst);
    let source = unsafe { a_window_of_the_players_own() };
    // The stand begins from no picture: `pin_film_thumbnail::forget_the_thumbnail` drops any
    // registration left by another test (a source HWND is reused by the system).
    pin_film_thumbnail::forget_the_thumbnail();
    let host = unsafe { hover_film_host::take_up_the_hover_film_host(film.box_) }
        .expect("the hover's own host");
    // ORDER: name the hover's player before `adopt_the_source`: the source's own size is resolved
    // through `pin_film_thumbnail::the_film_the_player_plays` -> `hover_film_host::the_hover_players_file`.
    hover_film_host::note_hover_film_host_player(pid, path);
    match route {
        VideoRoute::Mpv => {
            mpv_ipc::remember_pipe(pid, "the-hover-sources-pipe", false);
            mpv_ipc::answer_a_read(
                pid,
                "video-params",
                Some(r#"{"w":1920,"h":1080,"dw":1920,"dh":1080}"#),
            );
        }
        _ => {
            mpv_ipc::forget_pipe(pid);
            probed_at(path, 1920, 1080);
        }
    }
    pin_film_thumbnail::clear_the_source_placements();
    pin_film_thumbnail::clear_the_registrations();
    unsafe { pin_film_thumbnail::adopt_the_source(source, pid, host) };
    VIDEO_PID.store(pid, Ordering::SeqCst);
    (host, source, pid)
}

/// Destroys the player's-own window through `put_away_a_window_of_the_suite` on drop, a panicking test
/// body included. The suite's windows are owed by the test that made them (`the_room_to_itself`); one
/// left standing (a 1920x1080 window) beats the next test's window in the source picker and turns one
/// failed assertion into a run of failures. Going through `put_away_a_window_of_the_suite` keeps the
/// ledger the room's tripwire reads honest.
struct AWindowOfThePlayersOwn(HWND);

impl Drop for AWindowOfThePlayersOwn {
    fn drop(&mut self) {
        // SAFETY: a suite window this guard owns; this is the call that takes it off the desktop.
        unsafe { put_away_a_window_of_the_suite(self.0) };
    }
}

/// A film pinned from a hover on the thumbnail road is the same player and the same source: the
/// take-up (`pin_film_host::promote_the_hover_film_host`) begins no player, asks the player for no
/// box, and leaves the one registration in the window that was the hover's host and is the pin's
/// (`pin_film_thumbnail::the_registration_host`). `pin_film_host::take_down_the_pin_film_host` drops
/// the source record and the registration.
#[test]
fn a_hover_drawn_through_a_thumbnail_is_taken_up_without_a_player_or_a_placement() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (hover, source, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Mpv) };

    assert_eq!(
        pin_film_thumbnail::the_source_placements(),
        1,
        "a source is placed once, at its own size"
    );
    assert_eq!(
        pin_film_thumbnail::the_registration_host(),
        Some(hover.0 as isize),
        "and the hover's host is where the Shell draws it"
    );
    assert!(
        pin_film_thumbnail::the_source_is_up(pid),
        "the hover's own source is the film's picture"
    );

    clear_restart_count();
    unsafe { show_pinned_window(film.pin_hwnd) };

    assert_eq!(
        restart_count(),
        0,
        "the take-up keeps the player the hover began rather than beginning one of its own"
    );
    assert_eq!(
        pin_film_host::film_host(),
        Some(hover),
        "the hover's host is the pin's host"
    );
    assert_eq!(
        pin_film_host::hosted_player_pid(),
        Some(pid),
        "and the pin holds the player it took up"
    );
    assert_eq!(
        pin_film_thumbnail::the_source_placements(),
        1,
        "nothing asks the source for another box across the promotion"
    );
    assert_eq!(
        pin_film_thumbnail::the_registration_host(),
        Some(hover.0 as isize),
        "exactly one registration, in the pin's host"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    assert!(
        !pin_film_thumbnail::the_source_is_up(pid),
        "a pin's end leaves no source behind it"
    );
    assert_eq!(
        pin_film_thumbnail::the_registration_host(),
        None,
        "and no registration either"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
}

/// A hover that is never pinned leaves nothing behind: `hover_film_host::take_down_the_hover_film_host`
/// unregisters the thumbnail (`pin_film_thumbnail::forget_the_thumbnail_of`) and drops the adopted
/// source record, with no pin in existence.
#[test]
fn a_hover_drawn_through_a_thumbnail_that_is_never_pinned_leaves_no_source() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (_, source, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Mpv) };

    assert!(pin_film_thumbnail::the_source_is_up(pid));
    unsafe { hover_film_host::take_down_the_hover_film_host() };

    assert!(
        !pin_film_thumbnail::the_source_is_up(pid),
        "the hover ending takes the source it adopted with it"
    );
    assert_eq!(
        pin_film_thumbnail::the_registration_host(),
        None,
        "and the registration its host was drawn with"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
}

/// One source per film: placed once, never resized, never placed again. A whole gesture - hover moves,
/// the take-up into the pin, resize-drag steps both ways, a release/settle box, and the teardown -
/// leaves the source at the film's own 1920x1080, one placement and no second ask
/// (`a_whole_gesture_places_a_source_once`, `pin_film_thumbnail`).
#[test]
fn a_film_is_placed_once_and_never_resized_across_a_whole_gesture() {
    let _room = the_room_to_itself();
    a_whole_gesture_places_a_source_once(StandingFilm::new(), VideoRoute::Mpv);
}

/// The same gesture on FFmpeg's player, the engine the road was reported for: dragging, resizing,
/// moving and clicking the picture all paused an FFmpeg film when its window was fitted to the host on
/// every step. Only `pin_film_thumbnail::size_the_source` (called from `pin_film_thumbnail::place_the_source` alone) can
/// size the source; `move_the_source` carries `SWP_NOSIZE`, and both post with `SWP_ASYNCWINDOWPOS` so
/// neither blocks a drag on the player's thread. What the test holds: one placement, no second ask,
/// the same box from hover to teardown (`a_whole_gesture_places_a_source_once`).
#[test]
fn an_ffmpeg_film_is_placed_once_and_never_resized_across_a_whole_gesture() {
    let _room = the_room_to_itself();
    a_whole_gesture_places_a_source_once(ffplay_standing_film(), VideoRoute::Ffplay);
}

/// The gesture both tests above run: hover moves, take-up, resize-drag steps, the release, the settle
/// and the teardown, reading the source's box and placement count at each
/// (`a_film_is_placed_once_and_never_resized_across_a_whole_gesture`).
fn a_whole_gesture_places_a_source_once(film: StandingFilm, route: VideoRoute) {
    let path = PathBuf::from("a-film.mkv");
    let (host, source, pid) = unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, route) };
    assert_eq!(
        pin_film_thumbnail::the_registrations(),
        1,
        "one source, one registration, whichever engine made it"
    );
    let placed = unsafe { window_rect(source) };
    let size = (placed.2 - placed.0, placed.3 - placed.1);
    assert_eq!(
        pin_film_thumbnail::the_source_placements(),
        1,
        "one placement, at adoption"
    );
    assert_eq!(size, (1920, 1080), "at the film's own size");
    let still = |what: &str| {
        let box_ = unsafe { window_rect(source) };
        assert_eq!(
            (box_.2 - box_.0, box_.3 - box_.1),
            size,
            "the source is not resized by {what}"
        );
        assert_eq!(
            pin_film_thumbnail::the_source_placements(),
            1,
            "nor placed again by {what}"
        );
        assert_eq!(
            pin_film_thumbnail::the_source_replacements(),
            0,
            "nor asked for a second placement by {what}"
        );
    };

    // The hover moves and is re-cropped; a box at an edge may slide the source, never size it.
    for box_ in [
        (100, 100, 740, 460),
        (900, 700, 1700, 1150),
        (0, 0, 640, 360),
    ] {
        unsafe { hover_film_host::place_the_hover_film_host(box_) };
        still("a hover moving");
    }

    // The press is a take-up: the host is promoted, nothing is begun and nothing is placed.
    clear_restart_count();
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert_eq!(restart_count(), 0, "a take-up begins no player");
    assert_eq!(
        pin_film_host::film_host(),
        Some(host),
        "the hover's host is the pin's"
    );
    still("the take-up");

    // The drag, both ways: every step is a box for the host and nothing of the source.
    for box_ in [
        (0, 0, 1200, 675),
        (900, 500, 1900, 1060),
        (-100, 0, 900, 560),
        (200, 100, 700, 400),
    ] {
        unsafe { pin_film_host::place_the_pin_film_host(box_) };
        still("a step of a resize drag");
    }

    // The release and the settle: the settled box again, then the same box once more.
    for box_ in [(200, 100, 1000, 550), (200, 100, 1000, 550)] {
        unsafe { pin_film_host::place_the_pin_film_host(box_) };
        still("the release and the settle");
    }

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    assert_eq!(
        pin_film_thumbnail::the_source_placements(),
        1,
        "a teardown places nothing"
    );
    assert!(
        !pin_film_thumbnail::the_source_is_up(pid),
        "and leaves no source behind it"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
}

/// A window that replaced itself is a new source: adopted once, placed once, and handed the picture
/// only when it can draw. A player can recreate its window under the same pid
/// (`ffplay_window::try_apply_noactivate_style`, hosted branch); the watch pass finds the pid with no
/// source up (`pin_film_thumbnail::the_source_is_up`), adopts the new window, and
/// `pin_film_thumbnail::hand_the_picture_over` keeps the standing registration drawing the old window
/// until the new client is the placed client and `pin_film_host::the_players_output_is_configured`
/// answers; then one swap, the new registration made before the old is let go. A pass that finds the
/// source standing asks for nothing.
#[test]
fn a_source_that_replaced_itself_is_adopted_once_and_takes_the_picture_when_it_is_ready() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (host, first, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Mpv) };
    assert_eq!(
        (
            pin_film_thumbnail::the_source_placements(),
            pin_film_thumbnail::the_registrations()
        ),
        (1, 1),
        "the film's first window is placed once and registered once"
    );

    // The player's window goes and another takes its place under the same pid. `the_monitors_pass`
    // stands in for the hosted branch of `ffplay_window::try_apply_noactivate_style`: adopt what the
    // pid has when no source stands, else place + hand over.
    unsafe { put_away_a_window_of_the_suite(first) };
    let second = unsafe { a_window_of_the_players_own() };
    pin_film_thumbnail::clear_the_source_placements();
    pin_film_thumbnail::clear_the_registrations();
    pin_film_thumbnail::clear_the_unregistrations();
    let the_monitors_pass = || {
        if !pin_film_thumbnail::the_source_is_up(pid) {
            unsafe { pin_film_thumbnail::adopt_the_source(second, pid, host) };
        } else {
            pin_film_thumbnail::place_the_source_when_the_player_answers(host);
            pin_film_thumbnail::hand_the_picture_over(host);
        }
    };
    pin_trace::clear_noted();
    // First pass adopts the window the player made; second pass asks whether it can draw yet
    // (`pin_film_thumbnail::hand_the_picture_over`).
    the_monitors_pass();
    the_monitors_pass();

    assert_eq!(
        pin_film_thumbnail::the_source_window(),
        Some(second),
        "the record follows the window the player made last"
    );
    assert_eq!(
        pin_film_thumbnail::the_source_placements(),
        1,
        "the new window takes its own one placement"
    );
    assert_eq!(
        pin_film_thumbnail::the_source_replacements(),
        0,
        "and is never asked for a second one"
    );
    // The picture standing is still the old window: no registration made or released for a source that
    // cannot draw yet, and the swap is what waits (`a_source_is_waiting_to_take_the_picture`).
    assert_eq!(
        pin_film_thumbnail::the_registrations(),
        0,
        "nothing is registered for a source that cannot draw yet"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        0,
        "and the registration standing is not taken down for it either"
    );
    assert!(
        !pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "the picture is the window before this one"
    );
    assert!(
        pin_film_thumbnail::a_source_is_waiting_to_take_the_picture(),
        "and the swap is what is waiting"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("thumbnail source not ready")),
        "and the run says so: a source that is not ready is a traced wait, not a blank pin"
    );
    assert!(
        !pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("thumbnail swapped")),
        "and nothing has changed hands"
    );

    // Output configured (`vo-configured`): the same pass now hands the picture over, once.
    mpv_ipc::answer_a_read(pid, "vo-configured", Some("true"));
    pin_trace::clear_noted();
    the_monitors_pass();

    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "the new source is the picture once it can draw"
    );
    assert!(
        !pin_film_thumbnail::a_source_is_waiting_to_take_the_picture(),
        "and nothing is waiting to take it any more"
    );
    assert_eq!(
        pin_film_thumbnail::the_registrations(),
        1,
        "exactly one registration: the swap"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        1,
        "and exactly one old registration let go of, after the new one was handed over"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("thumbnail swapped old")),
        "and the swap is one line: old window, new window, how long the wait was"
    );

    // Next pass: source already the picture - no adoption, placement or registration.
    pin_film_thumbnail::clear_the_source_placements();
    pin_film_thumbnail::clear_the_registrations();
    pin_film_thumbnail::clear_the_unregistrations();
    the_monitors_pass();
    assert_eq!(
        (
            pin_film_thumbnail::the_source_placements(),
            pin_film_thumbnail::the_registrations(),
            pin_film_thumbnail::the_unregistrations(),
        ),
        (0, 0, 0),
        "a source that is already the picture is not adopted, placed or registered again"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    assert!(
        !pin_film_thumbnail::the_source_is_up(pid),
        "and the pin's end leaves no source behind it"
    );

    unsafe { put_away_a_window_of_the_suite(second) };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
    pin_trace::clear_noted();
}

/// A subtitle copy landing under a pin swaps nothing: FFmpeg's player has no command channel, so the
/// copy is preloaded for the next relaunch (`pin_playback::preload_the_subtitles_for_the_next_relaunch`,
/// via `pin_playback::reload_pinned_subtitles`). No player begun, no registration made or taken down,
/// no host hide, and the picture is the one it was; `pin_playback::restart_pinned_player` then carries
/// the copy into its relaunch.
#[test]
fn a_late_subtitle_swaps_nothing_and_rides_the_relaunch_the_user_asks_for() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (host, first, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Ffplay) };
    let _first = AWindowOfThePlayersOwn(first);

    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    clear_restart_count();
    pin_film_thumbnail::clear_the_registrations();
    pin_film_thumbnail::clear_the_unregistrations();
    pin_trace::clear_noted();
    let hides = pin_film_host::host_hides_asked();

    // Run the handover pass before the copy lands: the hover's source is what is waiting to take the
    // picture, and `pin_film_thumbnail::hand_the_picture_over` makes it current now rather than letting
    // the adoption's wait show up under an assertion about the copy.
    pin_film_thumbnail::hand_the_picture_over(host);
    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "the source on screen is the picture"
    );
    assert!(
        !pin_film_thumbnail::a_source_is_waiting_to_take_the_picture(),
        "and it has drawn, so nothing of its own is waiting to be handed over"
    );

    assert!(
        reload_pinned_subtitles(&path),
        "a copy that lands while the pin is up is answered"
    );
    assert_eq!(
        restart_count(),
        0,
        "and no player is begun for it: a copy is not a reason to change the picture's hands"
    );
    assert_eq!(
        last_restart_reason(),
        None,
        "so no relaunch happened at all"
    );
    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "the picture on screen is the source it was"
    );
    assert!(
        !pin_film_thumbnail::a_source_is_waiting_to_take_the_picture(),
        "and nothing is waiting to take it"
    );
    assert_eq!(
        (
            pin_film_thumbnail::the_registrations(),
            pin_film_thumbnail::the_unregistrations(),
        ),
        (0, 0),
        "nothing was registered and nothing was let go of"
    );
    assert_eq!(
        pin_film_host::host_hides_asked(),
        hides,
        "the host the picture is drawn in is never hidden for a subtitle"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("subtitle preloaded for the next relaunch")),
        "and the run says the copy is waiting for a relaunch: {:?}",
        pin_trace::noted_lines()
    );

    // The next relaunch consumes the preload (`pin_playback::take_the_pending_subtitles`) and traces it as carried.
    restart_pinned_player(&path, film.box_, 90.0, false, RestartReason::Seek);
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("subtitle carried into a relaunch")),
        "the copy rides the next relaunch: {:?}",
        pin_trace::noted_lines()
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    clear_restart_count();
    clear_pending_subtitles();
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
    clear_pending_pinned_relaunch();
    pin_trace::clear_noted();
}

/// A seek changes nothing of the picture's hands: one `seek picture` trace read of what the engine
/// reports drawing at the frame it landed on (`pin_film_thumbnail::note_the_seek_picture`).
/// mpv: seeked over the pipe while playing - no relaunch, no unregister, no handover; the crop stays
/// the placed client (1920x1080) and the trace line's `cli`/`pic`/`asked` agree (a smaller frame would
/// show as `pic!=asked` there).
/// FFmpeg: one relaunch (`RestartReason::Seek`) and no unregister; the standing registration keeps
/// drawing the old source until the replacement can.
#[test]
fn a_seek_moves_the_second_and_not_the_picture_on_either_engine() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (host, source, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Mpv) };
    let content = film.box_;
    let _ = host;

    // mpv: a line down the pipe, the bar rebased onto the second, and one read of what the engine
    // reports drawing at the frame it landed on.
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    clear_restart_count();
    pin_film_thumbnail::clear_the_unregistrations();
    mpv_ipc::clear_noted();
    pin_trace::clear_noted();
    let hides = pin_film_host::host_hides_asked();

    seek_pinned_playback(&path, content, 90.0);

    assert_eq!(
        restart_count(),
        0,
        "mpv is taken to the second while it runs"
    );
    assert_eq!(
        pin_film_host::host_hides_asked(),
        hides,
        "and nothing of the picture is hidden for a seek on that engine"
    );
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}
",
            r#"{"command":["seek",90.000,"absolute"],"async":true}"#
        )],
        "and the only command is the seek"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        0,
        "no registration is taken down for a seek: the source does not change"
    );
    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "the picture is the source it was"
    );
    assert_eq!(
        pin_film_thumbnail::the_cropped_client(),
        Some((1920, 1080)),
        "and the crop after the seek is still the client the one placement asked for"
    );
    let seek_lines: Vec<String> = pin_trace::noted_lines()
        .into_iter()
        .filter(|line| line.starts_with("seek picture"))
        .collect();
    assert_eq!(
        seek_lines.len(),
        1,
        "one read per seek, and never one per frame: {seek_lines:?}"
    );
    assert!(
        seek_lines[0].contains("cli 1920x1080")
            && seek_lines[0].contains("pic 1920x1080")
            && seek_lines[0].contains("asked 1920x1080")
            && !seek_lines[0].contains("!=asked"),
        "and the picture the engine reports is the box the source was placed at: {}",
        seek_lines[0]
    );

    // FFmpeg's player: one relaunch, and the registration the host wears is still the old source's
    // until the window that replaces it can draw (see `pin_film_thumbnail::hand_the_picture_over`).
    clear_restart_count();
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    VIDEO_PID.store(pid, Ordering::SeqCst);
    pin_film_thumbnail::clear_the_unregistrations();
    pin_trace::clear_noted();

    seek_pinned_playback(&path, content, 90.0);

    assert_eq!(
        restart_count(),
        1,
        "a seek is one player begun again on this engine"
    );
    assert_eq!(
        last_restart_reason(),
        Some(RestartReason::Seek),
        "and it says the seek is what asked for it"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        0,
        "and the picture standing is not taken down for the player that is still starting"
    );
    assert_eq!(
        pin_film_host::host_hides_asked(),
        hides,
        "and the host the picture is drawn in is never hidden for a seek on this engine"
    );
    assert!(
        !pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("film host hidden while a pin lives")),
        "with the run saying nothing was taken off the screen: {:?}",
        pin_trace::noted_lines()
    );
    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "the old source goes on drawing until the new one can"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    clear_restart_count();
    pin_trace::clear_noted();
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A source that never reaches the client it was placed at is not swapped in and never blanks the pin:
/// its client is not the placed client (a player that did not take the box it was given), so
/// `pin_film_thumbnail::hand_the_picture_over` leaves the previous picture drawing, traces
/// `thumbnail source not ready cli WxH asked WxH`, and registers/unregisters nothing.
/// The wait ends at `VIDEO_START_WAIT_SECS`, where the picture changes hands anyway rather than being
/// left to a player that is ending.
#[test]
fn a_source_that_never_reaches_its_asked_client_does_not_blank_the_pin() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let (host, source, pid) = unsafe {
        a_hover_drawn_through_a_thumbnail(&film, &PathBuf::from("a-film.mkv"), VideoRoute::Mpv)
    };

    // A new window is adopted in place of the one that was drawing (placed at 1920x1080), then the
    // test moves it to 960x540 - the client the placement did not ask for, as a player that refuses
    // the box it was given looks. `vo-configured` is true so only the client check fails.
    unsafe { put_away_a_window_of_the_suite(source) };
    let short = unsafe { a_window_of_the_players_own() };
    mpv_ipc::answer_a_read(pid, "vo-configured", Some("true"));
    pin_film_thumbnail::clear_the_registrations();
    pin_film_thumbnail::clear_the_unregistrations();
    pin_trace::clear_noted();
    unsafe { pin_film_thumbnail::adopt_the_source(short, pid, host) };
    unsafe { MoveWindow(short, NOWHERE, NOWHERE, 960, 540, false) }.expect("a short window");
    pin_film_thumbnail::hand_the_picture_over(host);

    assert!(
        !pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "a source at another client is not the picture"
    );
    assert_eq!(
        (
            pin_film_thumbnail::the_registrations(),
            pin_film_thumbnail::the_unregistrations(),
        ),
        (0, 0),
        "and nothing is registered or unregistered for it: the pin draws what it drew"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line == "thumbnail source not ready cli 960x540 asked 1920x1080"),
        "the wait is traced with both numbers, so a stuck window is a line and not a guess: {:?}",
        pin_trace::noted_lines()
    );

    // Asking the late-placement pass again does not fit the source: the placement is the film's one
    // (`pin_film_thumbnail::the_source_replacements` is 0) and the short window stays out of the picture.
    pin_film_thumbnail::place_the_source_when_the_player_answers(host);
    pin_film_thumbnail::hand_the_picture_over(host);
    assert_eq!(
        pin_film_thumbnail::the_source_replacements(),
        0,
        "nothing is re-placed to make it fit"
    );
    assert!(
        !pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "and it is still not the picture"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { put_away_a_window_of_the_suite(short) };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
    pin_trace::clear_noted();
}

/// The player on screen outlives its replacement, for every `RestartReason`: a relaunch begins another
/// player behind the one drawing, adopts and places its source once, and parks the old player
/// (`video_retire::retire_replaced_player`); the loop's `video_retire::settle_video_retirement` ends it
/// only once the swap made the new source the picture (`pin_film_thumbnail::hand_the_picture_over`).
/// The order is read from trace lines, not a clock: `player restarted for <reason> from N to M`
/// (`pin_playback::relaunch_pinned_player`), `thumbnail swapped old ... pid N new ... pid M`
/// (`pin_film_thumbnail::hand_the_picture_over`), `player retired after the swap pid N` (`video_retire::note_the_retirement`).
/// No `player ended while standing` line may appear (`video_retire::note_an_end_while_standing`).
#[test]
fn every_relaunch_ends_its_old_player_only_after_the_new_picture_stands() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (host, first, old_pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Ffplay) };
    // Relaunch route: FFmpeg's player (answers nothing). `stand_mpv_in(Some(false))`,
    // `stand_ffplay_in(Some(true))` and `stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)))` make
    // the relaunches below begin noted test players rather than spawn anything.
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    // GOTCHA: `pin_playback::FreezeRoad::Off` freezes nothing - the registration the host already wears
    // goes on drawing the outgoing player, which is what gives the retirement an order to read here.
    // `FreezeRoad::Dc` paints a cover and ends the outgoing player at once, so it has no retirement to
    // order. `pin_playback::stand_the_freeze_road_in(Some(FreezeRoad::Off))` stands the road in because
    // `RHP_FREEZE` is one value for the whole process.
    stand_the_freeze_road_in(Some(FreezeRoad::Off));

    let reasons = [
        RestartReason::Seek,
        RestartReason::Volume,
        RestartReason::Subtitle,
        RestartReason::End,
        RestartReason::Engine,
    ];
    let mut standing = old_pid;
    // The film's own source and every replacement the relaunches stand up: all of them are windows of
    // the suite's own, and all of them are put away before the room is let go of.
    let mut sources = vec![first];
    for reason in reasons {
        let hides = pin_film_host::host_hides_asked();
        pin_trace::clear_noted();
        clear_restart_count();
        mpv_ipc::clear_noted();
        ffplay_window::clear_pause_posts();
        pin_film_thumbnail::clear_the_unregistrations();
        restart_pinned_player(&path, film.box_, 10.0, false, reason);

        let replacement = VIDEO_PID.load(Ordering::SeqCst);
        assert_ne!(replacement, 0, "a replacement player was begun");
        assert_ne!(replacement, standing, "and it is another player");
        assert_eq!(last_restart_reason(), Some(reason));

        // `FreezeRoad::Off`: no freeze, no placeholder paint, no pause key posted, no mpv pause
        // command, no unregister, no host hide - the registration goes on drawing the outgoing player.
        let lines = pin_trace::noted_lines();
        assert!(
            !lines
                .iter()
                .any(|line| line.starts_with("outgoing picture frozen")),
            "the off road freezes nothing, for {reason:?}: {lines:?}"
        );
        assert!(
            !lines.iter().any(|line| line.starts_with("placeholder")),
            "and paints nothing over it, for {reason:?}: {lines:?}"
        );
        assert_eq!(
            ffplay_window::pause_posts(),
            0,
            "no key is posted to the player it replaces, for {reason:?}"
        );
        assert!(
            !mpv_ipc::noted_lines()
                .iter()
                .any(|line| line.contains(r#"["pause",false]"#)),
            "and nothing sets it going again, for {reason:?}: {:?}",
            mpv_ipc::noted_lines()
        );
        assert_eq!(
            pin_film_thumbnail::the_unregistrations(),
            0,
            "the registration the host wears is never taken down for a relaunch's wait, for \
             {reason:?}"
        );
        assert_eq!(
            pin_film_host::host_hides_asked(),
            hides,
            "and nothing hides the host for it, for {reason:?}"
        );

        assert!(
            pin_trace::noted_lines().iter().any(|line| line
                == &format!(
                    "player restarted for {} from {standing} to {replacement}",
                    reason.as_str()
                )),
            "the player on screen is still the one the relaunch replaces, so nothing ended it: {:?}",
            pin_trace::noted_lines()
        );
        assert!(
            pin_film_thumbnail::the_source_is_up(standing),
            "and its source is still the picture after the relaunch for {reason:?}"
        );
        assert!(
            !pin_trace::noted_lines()
                .iter()
                .any(|line| line.starts_with("player ended while standing")),
            "a relaunch for {reason:?} ends nothing before its replacement exists: {:?}",
            pin_trace::noted_lines()
        );

        // The replacement's own window arrives and draws: the swap is one step, and it does not end the
        // player whose picture it is replacing.
        let second = unsafe { a_window_of_the_players_own() };
        unsafe { pin_film_thumbnail::adopt_the_source(second, replacement, host) };
        pin_film_thumbnail::hand_the_picture_over(host);
        assert!(
            pin_film_thumbnail::the_standing_source_is_the_current_one(),
            "the new source is the picture once it can draw, for {reason:?}"
        );
        let swap_line = pin_trace::noted_lines()
            .into_iter()
            .find(|line| line.starts_with("thumbnail swapped old"))
            .unwrap_or_else(|| panic!("a swap is one line: {:?}", pin_trace::noted_lines()));
        assert!(
            swap_line.contains(&format!("pid {standing}"))
                && swap_line.contains(&format!("pid {replacement}")),
            "the swap names both players, so a handover onto a dead window cannot pass: {swap_line}"
        );

        assert!(
            !pin_trace::noted_lines()
                .iter()
                .any(|line| line == &format!("player retired after the swap pid {standing}")),
            "the swap itself ends nothing: the old player is still the picture's for {reason:?}"
        );

        // The loop's retirement is what ends the player whose picture has been replaced.
        settle_video_retirement();
        let lines = pin_trace::noted_lines();
        let at_swap = lines
            .iter()
            .position(|line| line.starts_with("thumbnail swapped old"))
            .expect("a swap line");
        let at_retire = lines
            .iter()
            .position(|line| line == &format!("player retired after the swap pid {standing}"))
            .unwrap_or_else(|| panic!("the retirement is one line: {lines:?}"));
        assert!(
            at_swap < at_retire,
            "the picture changed hands before the player went, for {reason:?}: {lines:?}"
        );
        assert!(
            !lines
                .iter()
                .any(|line| line.starts_with("player ended while standing")),
            "no path ends the source the host is drawing, for {reason:?}: {lines:?}"
        );

        sources.push(second);
        standing = replacement;
        mpv_ipc::clear_noted();
    }

    for source in sources {
        unsafe { put_away_a_window_of_the_suite(source) };
    }
    stand_the_freeze_road_in(None);
    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    clear_restart_count();
    clear_pending_pinned_relaunch();
    pin_trace::clear_noted();
}

/// A relaunch record naming the standing picture is forgotten, not killed:
/// `pin_playback::reap_superseded_relaunch` sees `pin_film_thumbnail::the_source_is_standing(pid)`,
/// clears `PIN_PENDING_RELAUNCH` and returns `None` (the replacement retires it). Killing the picture
/// would black the band for a decode.
#[test]
fn a_relaunch_record_that_names_the_picture_is_forgotten_rather_than_killed() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (_host, source, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Ffplay) };
    pin_trace::clear_noted();

    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "the source is the picture before anything is reaped"
    );
    note_pinned_relaunch(pid);
    assert_eq!(
        reap_superseded_relaunch(),
        None,
        "a record naming the picture reaps nothing"
    );
    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "and the picture it named is still on screen"
    );
    assert_eq!(
        pending_pinned_relaunch(),
        None,
        "the stale record is forgotten rather than carried into the next relaunch"
    );
    assert!(
        !pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("player ended while standing")),
        "nothing was ended: {:?}",
        pin_trace::noted_lines()
    );

    unsafe { put_away_a_window_of_the_suite(source) };
    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    clear_pending_pinned_relaunch();
    pin_trace::clear_noted();
}

/// A window at the placed client is not a picture on an engine that cannot say otherwise: with the
/// drawn probe stood at false (`pin_film_thumbnail::stand_the_drawn_probe_in`),
/// `pin_film_thumbnail::the_source_drew` is false, so `pin_film_thumbnail::hand_the_picture_over` traces
/// `thumbnail source not ready cli 1920x1080 asked 1920x1080` and keeps the old registration.
/// On the pass the probe answers true, the swap happens and `thumbnail source drew after` is traced.
#[test]
fn a_source_at_the_asked_client_takes_the_picture_only_once_it_has_drawn() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (host, first, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Ffplay) };

    // The player's window goes and another takes its place, placed once at the same film's size (the
    // placement's own client is right), with nothing drawn in it yet.
    unsafe { put_away_a_window_of_the_suite(first) };
    let second = unsafe { a_window_of_the_players_own() };
    pin_film_thumbnail::clear_the_registrations();
    pin_film_thumbnail::clear_the_unregistrations();
    pin_trace::clear_noted();
    pin_film_thumbnail::stand_the_drawn_probe_in(Some(false));
    unsafe { pin_film_thumbnail::adopt_the_source(second, pid, host) };
    pin_film_thumbnail::hand_the_picture_over(host);

    assert!(
        !pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "a window at the asked client with nothing drawn in it is not the picture"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        0,
        "and the registration standing is not taken down for it"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line == "thumbnail source not ready cli 1920x1080 asked 1920x1080"),
        "the wait is traced with both numbers, so a dark window is a line: {:?}",
        pin_trace::noted_lines()
    );

    // The pass on which it draws is the pass the picture changes hands on, and the wait is one line.
    pin_film_thumbnail::stand_the_drawn_probe_in(Some(true));
    pin_trace::clear_noted();
    pin_film_thumbnail::hand_the_picture_over(host);
    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "the new source is the picture once it has drawn"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        1,
        "and exactly one old registration is let go of, after the new one was handed over"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("thumbnail source drew after")),
        "and the run says how long the picture before it stood: {:?}",
        pin_trace::noted_lines()
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { put_away_a_window_of_the_suite(second) };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    pin_film_thumbnail::stand_the_drawn_probe_in(Some(true));
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
    pin_trace::clear_noted();
}

/// A source that never draws is swapped at the start bound anyway, and says so: with the drawn probe
/// false and the pending source's clock moved past `VIDEO_START_WAIT_SECS`
/// (`pin_film_thumbnail::stand_the_pending_source_since`), `pin_film_thumbnail::hand_the_picture_over`
/// makes it the picture and traces `thumbnail source never drew after Nms, swapping anyway`.
#[test]
fn a_source_that_never_draws_is_swapped_at_the_bound_and_says_so() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (host, first, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Ffplay) };

    unsafe { put_away_a_window_of_the_suite(first) };
    let second = unsafe { a_window_of_the_players_own() };
    pin_film_thumbnail::clear_the_registrations();
    pin_film_thumbnail::clear_the_unregistrations();
    pin_trace::clear_noted();
    pin_film_thumbnail::stand_the_drawn_probe_in(Some(false));
    unsafe { pin_film_thumbnail::adopt_the_source(second, pid, host) };
    pin_film_thumbnail::stand_the_pending_source_since(Some(
        Instant::now() - Duration::from_secs(VIDEO_START_WAIT_SECS + 1),
    ));
    pin_trace::clear_noted();
    pin_film_thumbnail::hand_the_picture_over(host);

    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "at the bound the picture changes hands rather than being left on a player that is ending"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("thumbnail source never drew after")
                && line.ends_with(", swapping anyway")),
        "and the line says the source never drew: {:?}",
        pin_trace::noted_lines()
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { put_away_a_window_of_the_suite(second) };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    pin_film_thumbnail::stand_the_drawn_probe_in(Some(true));
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
    pin_trace::clear_noted();
}

/// `pin_film_thumbnail::the_source_has_lit_pixels` samples a few points through the source's own DC and
/// treats one lit point as drawn: a black client is not a picture, a white one is.
#[test]
fn the_drawn_sample_reads_a_lit_client_and_a_dark_one() {
    let _room = the_room_to_itself();
    let window = unsafe { a_window_of_the_players_own() };
    // GOTCHA: a window off the desktop has no visible region to be painted into, so this one is moved
    // on-desktop at 320x240 and shown (`SW_SHOWNOACTIVATE`) for the length of the test
    // (`an_erase_is_clipped_out_of_a_childs_box_where_the_window_asks_it_to_be`).
    unsafe {
        let _ = MoveWindow(window, 100, 100, 320, 240, true);
        let _ = ShowWindow(window, SW_SHOWNOACTIVATE);
    }

    unsafe { fill_the_client(window, COLORREF(0)) };
    assert!(
        !unsafe { pin_film_thumbnail::the_source_has_lit_pixels(window, (320, 240)) },
        "a black client is not a picture"
    );

    unsafe { fill_the_client(window, COLORREF(0x00FF_FFFF)) };
    assert!(
        unsafe { pin_film_thumbnail::the_source_has_lit_pixels(window, (320, 240)) },
        "a lit client is one sample away from being drawn"
    );

    unsafe { put_away_a_window_of_the_suite(window) };
}

/// Paint `window`'s whole client one colour through its own DC (`FillRect` + `GdiFlush`), so the drawn
/// sample has a constant to read (`pin_film_thumbnail::the_source_has_lit_pixels`).
unsafe fn fill_the_client(window: HWND, colour: COLORREF) {
    use windows::Win32::Graphics::Gdi::{
        CreateSolidBrush, DeleteObject, FillRect, GdiFlush, GetDC, ReleaseDC,
    };

    unsafe {
        let dc = GetDC(window);
        let brush = CreateSolidBrush(colour);
        let mut rect = RECT::default();
        let _ = GetClientRect(window, &mut rect);
        FillRect(dc, &rect, brush);
        let _ = DeleteObject(brush);
        // The surface is handed over before it is read back through another context: GDI batches, and
        // what reads it next is a different DC.
        let _ = GdiFlush();
        ReleaseDC(window, dc);
    }
}

/// A seek on FFmpeg's player leaves the picture standing until the replacement can draw: the former
/// regression showed a seek's band blanking because the registration drew the window of the player the
/// seek had just killed. Here: one relaunch (`RestartReason::Seek`), no unregister, the standing source
/// still the picture with its window still up, the crop still the placed client (1920x1080), and no
/// `player ended while standing` line (`pin_film_thumbnail::hand_the_picture_over`,
/// `pin_film_thumbnail::note_the_seek_picture`).
#[test]
fn a_seek_on_ffplay_ends_no_standing_source_and_crops_by_the_placed_client() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (_host, source, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Ffplay) };
    let content = film.box_;

    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    VIDEO_PID.store(pid, Ordering::SeqCst);
    clear_restart_count();
    pin_film_thumbnail::clear_the_unregistrations();
    pin_trace::clear_noted();

    seek_pinned_playback(&path, content, 90.0);

    assert_eq!(restart_count(), 1, "a seek on this engine is one relaunch");
    assert_eq!(last_restart_reason(), Some(RestartReason::Seek));
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        0,
        "the registration the host wears is not taken down for the player that is still starting"
    );
    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "the source the seek left behind is still the picture"
    );
    assert!(
        pin_film_thumbnail::the_source_is_up(pid),
        "its window is still there to be drawn from: no picture gap can come from a dead registration"
    );
    assert_eq!(
        pin_film_thumbnail::the_cropped_client(),
        Some((1920, 1080)),
        "and the crop after the seek is the client the one placement asked for"
    );
    assert!(
        !pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("player ended while standing")),
        "nothing was ended under the picture: {:?}",
        pin_trace::noted_lines()
    );

    unsafe { put_away_a_window_of_the_suite(source) };
    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    clear_restart_count();
    clear_pending_pinned_relaunch();
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
    pin_trace::clear_noted();
}
/// A swap ends its relaunch: `hand_the_picture_over` settles the in-flight record, so a later
/// relaunch's reap cannot kill the player that is now the picture as a superseded one.
/// XREF: `pin_playback::settle_the_published_relaunch`.
#[test]
fn the_swap_forgets_the_relaunch_that_put_the_picture_up() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (host, first, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Ffplay) };

    unsafe { put_away_a_window_of_the_suite(first) };
    let second = unsafe { a_window_of_the_players_own() };
    pin_film_thumbnail::clear_the_registrations();
    pin_film_thumbnail::clear_the_unregistrations();
    pin_trace::clear_noted();
    unsafe { pin_film_thumbnail::adopt_the_source(second, pid, host) };
    assert!(
        pin_film_thumbnail::a_source_is_waiting_to_take_the_picture(),
        "the replacement is adopted and waiting"
    );
    note_pinned_relaunch(pid);
    assert_eq!(
        pending_pinned_relaunch().map(|pending| pending.pid),
        Some(pid),
        "and the relaunch that began it is in flight"
    );

    pin_film_thumbnail::hand_the_picture_over(host);

    assert!(
        pin_film_thumbnail::the_standing_source_is_the_current_one(),
        "the picture changed hands"
    );
    assert_eq!(
        pending_pinned_relaunch(),
        None,
        "and the relaunch is over with the swap: nothing is left for a later reap to kill"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { put_away_a_window_of_the_suite(second) };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
    pin_trace::clear_noted();
}

/// Run's freeze road, read once from `RHP_FREEZE` (`pin_playback::FREEZE_ROAD`);
/// `pin_playback::freeze_road_from` trims the value: only `off` -> `Off`; unset, `dc`, unknown and
/// other case -> `Dc`.
/// WHY: a value this build cannot read must not silently turn the cover off.
#[test]
fn the_freeze_road_is_the_runs_own_setting() {
    assert_eq!(freeze_road_from(None), FreezeRoad::Dc);
    assert_eq!(freeze_road_from(Some("dc")), FreezeRoad::Dc);
    assert_eq!(freeze_road_from(Some(" dc ")), FreezeRoad::Dc);
    assert_eq!(freeze_road_from(Some("off")), FreezeRoad::Off);
    assert_eq!(freeze_road_from(Some("anything else")), FreezeRoad::Dc);
}

/// FFmpeg's player has no command channel: a hold suspends its threads in place, and
/// `pin_playback::freeze_the_outgoing_picture` traces `suspended threads N sample ok|black|none`.
/// UNIT/sample (`pin_film_thumbnail::the_sources_picture_is_lit`): `ok` = window still holds the
/// frame the registration draws; `black` = blank window; `none` = no source.
#[test]
fn a_player_with_no_command_channel_is_suspended_and_its_frame_sampled() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (_host, source, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Ffplay) };
    ffplay_window::clear_suspended_players();
    ffplay_window::clear_pause_posts();
    mpv_ipc::clear_noted();
    pin_trace::clear_noted();
    pin_film_thumbnail::stand_the_drawn_probe_in(Some(true));

    assert!(
        freeze_the_outgoing_picture(pid),
        "a player FFmpeg draws into a window of its own is held by its own threads"
    );
    assert_eq!(
        pin_trace::noted_lines(),
        vec![format!(
            "outgoing picture frozen pid {pid} suspended threads 1 sample ok"
        )],
        "one line says that it was frozen, how, and whether the frame it left is still lit"
    );
    assert_eq!(
        ffplay_window::suspended_players(),
        vec![pid],
        "and the player the pin is drawing is the one that was suspended"
    );
    assert_eq!(
        ffplay_window::pause_posts(),
        0,
        "no key is posted: the hold is a suspension and not a toggle"
    );
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "and nothing of the freeze is a command"
    );
    assert!(
        pin_film_thumbnail::the_source_is_up(pid),
        "the registration goes on drawing the frame that is standing"
    );

    // GOTCHA: a black sample is reported, not treated as a failed freeze - the suspension happened,
    // the window simply holds nothing for DWM to draw.
    pin_film_thumbnail::stand_the_drawn_probe_in(Some(false));
    pin_trace::clear_noted();
    assert!(freeze_the_outgoing_picture(pid));
    assert_eq!(
        pin_trace::noted_lines(),
        vec![format!(
            "outgoing picture frozen pid {pid} suspended threads 1 sample black"
        )]
    );

    // The end road forgets the suspension too, so no frozen player outlives its end.
    // XREF: `ffplay_window::terminate_player_pid` -> `forget_suspended_player`.
    retire_orphaned_player(pid);
    assert!(
        ffplay_window::suspended_players().is_empty(),
        "no suspended player survives the road that ends it"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
    pin_film_thumbnail::stand_the_drawn_probe_in(Some(true));
    pin_trace::clear_noted();
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// Retained host cover: a mid-gap resize re-crops the frame to the new client, and a host erase fills
/// nothing while the cover stands - a single paint would leave the pin black on either.
/// XREF: `pin_film_host::answer_the_paint_of_a_cover`, `pin_film_host::paint_the_cover`.
/// Pixels are read from a surface the paint was asked for, not from bookkeeping.
#[test]
fn the_retained_cover_survives_a_resize_and_is_never_black() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let mut client = RECT::default();
    let _ = unsafe { GetClientRect(host, &mut client) };
    let box_ = (client.right as u32, client.bottom as u32);
    // Frame a `dc` capture puts in the host, as the following paint finds it.
    assert!(pin_film_host::put_the_cover_in(
        host,
        vec![0x80u8; box_.0 as usize * box_.1 as usize * 4],
        box_.0,
        box_.1
    ));
    assert!(
        pin_film_host::the_cover_stands(),
        "the host holds the frame"
    );

    // Resize mid-gap: the cover must be re-cropped to the new client, not stretched or dropped.
    let erases = pin_film_host::host_erases();
    let wider = (((film.box_.2 - film.box_.0) as f64 * 1.5) as i32).max(1);
    unsafe {
        let _ = MoveWindow(host, NOWHERE, NOWHERE, wider, client.bottom, true);
    }
    let mut resized = RECT::default();
    let _ = unsafe { GetClientRect(host, &mut resized) };
    let (width, height) = (resized.right, resized.bottom);
    assert_ne!(
        (width as u32, height as u32),
        box_,
        "the client the cover is painted into is a different shape now"
    );

    // INVARIANT: host erase is a no-op while the cover stands (else black over the cover).
    let surface = a_surface_of(width as u32, height as u32, [0, 0, 0, 255]);
    unsafe { pin_film_host::paint_the_host_behind_the_film(host, surface.dc) };
    assert_eq!(
        pin_film_host::host_erases(),
        erases,
        "the host's erase does not run over a cover it owes the screen"
    );

    assert!(
        unsafe { pin_film_host::paint_the_cover(host, surface.dc) }.is_some(),
        "the cover paints into the resized client"
    );
    let lit = unsafe {
        (0..width as usize * height as usize)
            .filter(|at| {
                let at = at * 4;
                let pixels = std::slice::from_raw_parts(surface.bits() as *const u8, at + 4);
                pixels[at] | pixels[at + 1] | pixels[at + 2] != 0
            })
            .count()
    };
    assert!(
        lit > (width as usize * height as usize) / 2,
        "the cover fills the resized box with the frame rather than the host's black: {lit} lit"
    );
    let crop = pin_film_host::the_covers_crop().expect("the crop the cover was drawn with");
    assert_eq!(
        (crop.2, crop.3),
        (
            box_.0 as i32,
            (box_.0 as f64 * height as f64 / width as f64).round() as i32
        ),
        "and it is cut to the client's own shape out of the frame it was captured at, which is the          cover crop the thumbnail uses"
    );

    pin_film_host::put_the_cover_away();
    drop(film);
}

/// `RHP_FREEZE=dc` (`pin_playback::FreezeRoad::Dc`, default): BitBlt the frame off the source's own
/// client DC, paint it as the host's cover, end the outgoing player at once.
/// ORDER (`pin_film_thumbnail::stand_the_outgoing_picture_from_its_dc`): capture -> cover in host ->
/// repaint without erase -> `DwmFlush` -> registration let go -> player ended.
/// WHY the client DC: the source is layered at alpha 1/255, so the screen reads black; the readiness
/// sample already reads the same client.
#[test]
fn the_dc_road_paints_the_sources_own_frame_and_ends_the_player_before_the_replacement() {
    let _room = the_room_to_itself();
    let previous_retirement = VIDEO_RETIREMENT
        .lock()
        .ok()
        .and_then(|mut held| held.take());
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let path = PathBuf::from("a-film.mkv");
    let outgoing = unsafe { GetCurrentProcessId() };
    probed_at(&path, 1920, 1080);
    pin_film_thumbnail::forget_the_thumbnail();
    film.drawn_in_the_host(outgoing);
    let source = unsafe { a_window_of_the_players_own() };
    // GOTCHA: a window off the desktop has no visible region to read back through `GetDC`, so the
    // source is moved on-screen, shown, and filled the way a player fills its own client.
    unsafe {
        let _ = MoveWindow(source, 100, 100, 320, 240, true);
        let _ = ShowWindow(source, SW_SHOWNOACTIVATE);
        fill_the_client(source, COLORREF(0x0080_8080));
    }
    unsafe { pin_film_thumbnail::adopt_the_source(source, outgoing, host) };
    VIDEO_PID.store(outgoing, Ordering::SeqCst);

    ffplay_window::clear_suspended_players();
    ffplay_window::clear_pause_posts();
    mpv_ipc::clear_noted();
    pin_trace::clear_noted();
    clear_restart_count();
    pin_film_thumbnail::clear_the_unregistrations();
    let erases = pin_film_host::host_erases();

    restart_pinned_player(&path, film.box_, 10.0, false, RestartReason::Seek);

    let replacement = VIDEO_PID.load(Ordering::SeqCst);
    let lines = pin_trace::noted_lines();
    let at = |line: &str| lines.iter().position(|noted| noted == line);
    let captured = lines
        .iter()
        .position(|line| {
            line.starts_with(&format!(
                "still captured from the source dc pid {outgoing} 320x240 lit=100% in"
            ))
        })
        .unwrap_or_else(|| panic!("the frame is taken out of the source's own DC: {lines:?}"));
    let painted = at(&format!(
        "placeholder painted from a still pid {outgoing} at 10.000"
    ));
    let still = at(&format!("still painted pid {outgoing} 320x240"));
    let flushed = at("dwm flushed");
    let let_go = at(&format!("thumbnail let go for a still pid {outgoing}"));
    let ended = at(&format!("outgoing player ended at once pid {outgoing}"));
    let restarted = at(&format!(
        "player restarted for seek from {outgoing} to {replacement}"
    ));
    assert!(
        painted.is_some()
            && still.is_some()
            && flushed.is_some()
            && let_go.is_some()
            && ended.is_some()
            && restarted.is_some()
            && captured < painted.unwrap()
            && painted < still
            && still < flushed
            && flushed < let_go
            && let_go < ended
            && ended < restarted,
        "captured, painted, flushed, the registration let go, and only then the player ended and its \
         replacement begun: {lines:?}"
    );
    assert!(
        !lines
            .iter()
            .any(|line| line.starts_with("placeholder unavailable")),
        "a lit frame is not the fallback: {lines:?}"
    );
    assert!(
        pin_film_thumbnail::a_still_stands(),
        "the cover is what the host shows for the whole of the wait"
    );
    assert!(
        pin_film_host::the_cover_stands(),
        "and the host holds it as a cover rather than a paint an erase would take away"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        1,
        "the outgoing registration is let go of, once, and only after the still is painted"
    );
    assert_eq!(
        pin_film_host::host_erases(),
        erases,
        "nothing erases the host while the cover stands"
    );
    assert_eq!(
        VIDEO_RETIREMENT
            .lock()
            .ok()
            .and_then(|held| *held)
            .map(|parked| parked.retiring),
        None,
        "the player ended at once is not left parked for the loop"
    );
    assert!(
        ffplay_window::suspended_players().is_empty(),
        "the dc road suspends nothing"
    );
    assert_eq!(ffplay_window::pause_posts(), 0, "and posts no key");
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "nor is there a hold down a pipe"
    );

    // Replacement registration composes above the cover; the swap clears the cover with it, no erase.
    let second = unsafe { a_window_of_the_players_own() };
    unsafe { pin_film_thumbnail::adopt_the_source(second, replacement, host) };
    pin_film_thumbnail::hand_the_picture_over(host);
    assert!(
        pin_film_thumbnail::the_source_is_up(replacement),
        "the replacement is the picture once it can draw"
    );
    assert!(
        !pin_film_thumbnail::a_still_stands() && !pin_film_host::the_cover_stands(),
        "and the cover goes with the registration that covers it"
    );
    assert_eq!(
        pin_film_host::host_erases(),
        erases,
        "nothing erases the host for the swap either"
    );

    unsafe { put_away_a_window_of_the_suite(second) };
    unsafe { put_away_a_window_of_the_suite(source) };
    if let Ok(mut held) = VIDEO_RETIREMENT.lock() {
        *held = previous_retirement;
    }
    pin_film_thumbnail::forget_the_thumbnail();
    drop(film);
    clear_restart_count();
    mpv_ipc::clear_noted();
    pin_trace::clear_noted();
}

/// Dark-frame reject: `pin_film_thumbnail::capture_the_sources_dc` returns `None` below
/// `THE_DC_STILL_MIN_LIT_SHARE`, so `stand_the_outgoing_picture_from_its_dc` returns false and the
/// relaunch behaves as `Off` - nothing painted, unregistered or ended; the outgoing player keeps
/// drawing until its replacement does, parked in `VIDEO_RETIREMENT` for the loop.
#[test]
fn a_source_with_no_lit_frame_paints_no_cover_and_leaves_the_old_picture_playing() {
    let _room = the_room_to_itself();
    let previous_retirement = VIDEO_RETIREMENT
        .lock()
        .ok()
        .and_then(|mut held| held.take());
    let film = ffplay_standing_film();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let path = PathBuf::from("a-film.mkv");
    let outgoing = unsafe { GetCurrentProcessId() };
    probed_at(&path, 1920, 1080);
    pin_film_thumbnail::forget_the_thumbnail();
    film.drawn_in_the_host(outgoing);
    let source = unsafe { a_window_of_the_players_own() };
    unsafe {
        let _ = MoveWindow(source, 100, 100, 320, 240, true);
        let _ = ShowWindow(source, SW_SHOWNOACTIVATE);
        fill_the_client(source, COLORREF(0));
    }
    unsafe { pin_film_thumbnail::adopt_the_source(source, outgoing, host) };
    VIDEO_PID.store(outgoing, Ordering::SeqCst);

    pin_trace::clear_noted();
    clear_restart_count();
    pin_film_thumbnail::clear_the_unregistrations();
    let erases = pin_film_host::host_erases();

    restart_pinned_player(&path, film.box_, 10.0, false, RestartReason::Seek);

    let replacement = VIDEO_PID.load(Ordering::SeqCst);
    let lines = pin_trace::noted_lines();
    assert!(
        lines.iter().any(|line| line.contains("rejected: lit=0%")),
        "a frame with nothing lit in it is rejected rather than painted: {lines:?}"
    );
    assert!(
        lines.iter().any(|line| *line
            == format!("placeholder unavailable pid {outgoing}: the old picture plays on")),
        "and the relaunch is the off road, said out loud: {lines:?}"
    );
    assert!(
        !lines
            .iter()
            .any(|line| line.starts_with("placeholder painted")
                || line.starts_with("outgoing player ended at once")),
        "nothing is painted and nothing is ended: {lines:?}"
    );
    assert!(
        !pin_film_thumbnail::a_still_stands() && !pin_film_host::the_cover_stands(),
        "and nothing stands where a cover would be"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        0,
        "the registration goes on drawing the picture that is on screen"
    );
    assert!(
        pin_film_thumbnail::the_source_is_up(outgoing),
        "which is the outgoing player's own frame"
    );
    assert_eq!(
        VIDEO_RETIREMENT
            .lock()
            .ok()
            .and_then(|held| *held)
            .map(|parked| (parked.retiring, parked.replacement)),
        Some((outgoing, replacement)),
        "and the player is kept for the loop to end once the replacement draws"
    );
    assert_eq!(
        pin_film_host::host_erases(),
        erases + 1,
        "the fallback paints nothing of its own: the one erase is the host's first show, which \
         writes the black under the picture before the window is on the screen (see \
         `pin_film_host::erase_the_host_before_the_show`)"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
    if let Ok(mut held) = VIDEO_RETIREMENT.lock() {
        *held = previous_retirement;
    }
    pin_film_thumbnail::forget_the_thumbnail();
    drop(film);
    clear_restart_count();
    pin_trace::clear_noted();
}

#[test]
fn a_failed_handover_ends_the_player_it_suspended() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (_host, source, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Ffplay) };
    ffplay_window::clear_suspended_players();
    pin_trace::clear_noted();
    assert!(freeze_the_outgoing_picture(pid));
    assert_eq!(ffplay_window::suspended_players(), vec![pid]);

    // A handover whose hosted player never arrives fails in `pin_film_host::settle_pin_handover`; the
    // frozen hover it recorded is retired, ending the suspended player with it.
    pin_film_host::hold_the_hover_for_the_handover(pid, 10.0);
    pin_film_host::arm_pin_handover();
    assert_eq!(
        unsafe { pin_film_host::settle_pin_handover() },
        pin_film_host::PinHandover::Failed,
        "no player behind the wait is a handover that failed"
    );
    assert!(
        ffplay_window::suspended_players().is_empty(),
        "so the player the suspension froze is ended and not left standing frozen"
    );
    assert_eq!(
        pin_film_host::held_hover_for_a_test(),
        None,
        "and nothing is still held for it"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
    pin_trace::clear_noted();
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// `pin_playback::FreezeRoad::Off` covers nothing, even for a command-capable player
/// (`VideoRoute::Mpv`): no pause, no freeze line, no cover, registration never taken down for the
/// wait.
/// WHY the test override: `RHP_FREEZE` is process-wide; `pin_playback::stand_the_freeze_road_in`
/// stands the road in per test.
#[test]
fn a_relaunch_on_the_off_road_freezes_nothing() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (_host, source, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Mpv) };
    stand_the_freeze_road_in(Some(FreezeRoad::Off));
    ffplay_window::clear_suspended_players();
    ffplay_window::clear_pause_posts();
    mpv_ipc::clear_noted();
    pin_trace::clear_noted();
    clear_restart_count();
    pin_film_thumbnail::clear_the_unregistrations();

    restart_pinned_player(&path, film.box_, 10.0, false, RestartReason::Seek);

    assert!(
        !mpv_ipc::noted_lines()
            .iter()
            .any(|line| line.contains("pause")),
        "the off road tells the player nothing of a hold: {:?}",
        mpv_ipc::noted_lines()
    );
    let lines = pin_trace::noted_lines();
    assert!(
        !lines
            .iter()
            .any(|line| line.starts_with("outgoing picture frozen")
                || line.starts_with("placeholder")
                || line.starts_with("still captured")),
        "and no line claims a freeze or a cover that was not made: {lines:?}"
    );
    assert!(ffplay_window::suspended_players().is_empty());
    assert_eq!(ffplay_window::pause_posts(), 0);
    assert!(
        pin_film_thumbnail::the_source_is_up(pid),
        "the registration goes on drawing the frame that is on screen"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        0,
        "which is never taken down for the wait"
    );
    assert_eq!(
        freeze_road(),
        FreezeRoad::Off,
        "the relaunch reads the road the test stood in"
    );

    stand_the_freeze_road_in(None);
    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_noted();
    mpv_ipc::clear_reads();
    pin_trace::clear_noted();
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// GOTCHA: `WS_EX_TRANSPARENT` / `WS_EX_NOACTIVATE` do not block queued input - the pause key
/// `ffplay_window::video_key_pause_for` posts to the player's own window still lands in its queue, in
/// order. The window wears the source style `ffplay_window::player_ex_style_for` gives
/// (`WS_EX_TRANSPARENT | WS_EX_NOACTIVATE`).
/// Out of a test's reach: the player's own reading of the key.
#[test]
fn a_posted_pause_key_reaches_a_window_wearing_the_sources_own_style() {
    // Window of this process's own (passes that enumerate this process's windows see it); destroyed
    // below. The test holds the pin-test room (`the_room_to_itself` -> `pin_window::PIN_TESTS_ONE_AT_A_TIME`).
    let _room = the_room_to_itself();
    let window = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            0,
            0,
            64,
            32,
            None,
            None,
            None,
            None,
        )
    }
    .expect("a window to post to");
    unsafe {
        let ex = GetWindowLongPtrW(window, GWL_EXSTYLE);
        SetWindowLongPtrW(
            window,
            GWL_EXSTYLE,
            ex | WS_EX_TRANSPARENT.0 as isize | WS_EX_NOACTIVATE.0 as isize,
        );
    }

    let (vk, scan) = ffplay_window::VIDEO_PAUSE_KEY;
    let lparam = ffplay_window::ffplay_key_lparam(scan);
    unsafe {
        let _ = PostMessageW(window, WM_KEYDOWN, WPARAM(vk as usize), lparam);
        let _ = PostMessageW(window, WM_KEYUP, WPARAM(vk as usize), lparam);
    }

    let mut seen = Vec::new();
    let mut message = MSG::default();
    // SAFETY: the queue belongs to this thread; the `WM_KEYDOWN..=WM_KEYUP` filter admits only the two
    // posted messages, so the loop ends.
    unsafe {
        while PeekMessageW(&mut message, window, WM_KEYDOWN, WM_KEYUP, PM_REMOVE).as_bool() {
            seen.push((message.message, message.lParam.0));
        }
    }
    assert_eq!(
        seen,
        vec![(WM_KEYDOWN, lparam.0), (WM_KEYUP, lparam.0)],
        "the press and the release both arrive, in order, at the window the source style was put on"
    );
    let _ = unsafe { DestroyWindow(window) };
}

/// During a relaunch wait the standing source stays the picture: `pin_film_host::the_host_is_drawing`
/// answers true for the outgoing player while the replacement has no window yet, so fit and topmost
/// re-assert keep working and the pin is not declared empty at the seek.
/// XREF: `pin_film_thumbnail::the_standing_source_process`.
/// The `off` road keeps the outgoing player on screen; `dc` ends it at once and stands on a cover
/// (`pin_playback::FreezeRoad`).
#[test]
fn the_standing_source_is_what_the_tracker_and_the_topmost_road_follow() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let pid = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(pid);

    // Pin's own player adopted and registered: the host's picture.
    let first = unsafe { a_source_of_the_host(host) };
    pin_film_thumbnail::the_band_was_placed(host);
    pin_trace::clear_noted();
    assert!(
        pin_film_host::the_host_is_drawing(),
        "a host with a registration standing has a picture in it"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line == &format!("hosted drawing pid {pid} host {host:?} drawing 1")),
        "and the tracker names the player whose source it is: {:?}",
        pin_trace::noted_lines()
    );

    // Seek relaunch: replacement recorded and begun, no window yet.
    pin_trace::clear_noted();
    pin_film_thumbnail::clear_the_unregistrations();
    let hides = pin_film_host::host_hides_asked();
    // Stood in `Off` so the outgoing player stays on screen; `dc` would end it and stand on a cover.
    stand_the_freeze_road_in(Some(FreezeRoad::Off));
    restart_pinned_player(&path, film.box_, 90.0, false, RestartReason::Seek);
    stand_the_freeze_road_in(None);
    let replacement = VIDEO_PID.load(Ordering::SeqCst);
    assert_ne!(replacement, pid, "a replacement player was begun");

    assert!(
        pin_film_host::the_host_is_drawing(),
        "the picture the seek left standing is what the host is drawing"
    );
    assert!(
        !pin_film_host::the_hosted_player_is_drawing(replacement),
        "and the replacement is not the picture: it has made no window"
    );
    let _ = ensure_video_window_topmost(film.box_.0, film.box_.1, 320, 240);
    assert!(
        !pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("topmost skipped: pin host not drawing yet")),
        "so the z-order re-assert is not skipped for a seek: {:?}",
        pin_trace::noted_lines()
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line == "topmost shown: pin host drawing"),
        "and the host the standing frame is drawn in is shown: {:?}",
        pin_trace::noted_lines()
    );
    assert_eq!(
        pin_film_host::host_hides_asked(),
        hides,
        "with nothing hidden behind the wait"
    );
    assert_eq!(
        pin_film_thumbnail::the_unregistrations(),
        0,
        "and the registration standing never taken down for the wait"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { put_away_a_window_of_the_suite(first) };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    clear_restart_count();
    clear_pending_subtitles();
    clear_pending_pinned_relaunch();
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::forget_pipe(replacement);
    mpv_ipc::clear_reads();
    pin_trace::clear_noted();
}

/// A registration outlives the window it draws: an ended player leaves the record naming a dead
/// window, the Shell composes nothing for it, and `pin_film_host::the_host_is_drawing` must answer
/// false (`pin_film_thumbnail::the_standing_source_process` requires `IsWindow(registered)`).
/// Otherwise the band is painted as the alpha-1 claim with nothing behind it and the desktop shows
/// through the card; `pin_film_host::the_band_is_a_standing_host` then makes
/// `src/ui/preview_window/paint.rs::render_pinned_preview_at` fill it with `fill_band_opaque`.
/// INVARIANT: same answer for either engine - mpv's film and FFmpeg's player are both adopted as the
/// host's source and named by the registration; both stands are run because the rare mpv flash is
/// the same hole.
#[test]
fn a_registration_whose_source_has_gone_is_not_a_host_drawing() {
    let _room = the_room_to_itself();

    // One engine's stand at a time: each re-stands the pin's host and globals.
    let on_one_engine = |film: StandingFilm, engine: &str| {
        let (_host, _source) = unsafe { a_pin_showing_a_registered_film(&film) };
        let source =
            pin_film_thumbnail::the_source_window().expect("the picture the host was given");
        assert!(
            pin_film_host::the_host_is_drawing(),
            "the host has a picture while its source is a window ({engine})"
        );

        // End the player under the standing registration (as a step's outgoing film is ended once a
        // newer replacement is recorded): the record keeps naming the dead window.
        unsafe { put_away_a_window_of_the_suite(source) };

        assert!(
            !pin_film_host::the_host_is_drawing(),
            "a registration naming a window that has gone is no picture: the band it stood in is \
             owed the pin's own fill rather than a hole to the desk ({engine})"
        );

        unsafe { pin_film_host::take_down_the_pin_film_host() };
    };

    on_one_engine(StandingFilm::new(), "mpv");
    on_one_engine(ffplay_standing_film(), "FFmpeg's player");
}

/// `pin_film_thumbnail::note_the_seek_picture` contract: `pic none` (player answers nothing, e.g.
/// FFmpeg's player) is not a mismatch; `pic!=asked` is written only when a picture was actually read.
/// One `seek picture` line per seek.
#[test]
fn a_seeks_picture_line_calls_nothing_a_mismatch_that_was_never_read() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let (host, first, pid) =
        unsafe { a_hover_drawn_through_a_thumbnail(&film, &path, VideoRoute::Ffplay) };
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    clear_restart_count();
    pin_film_thumbnail::clear_the_registrations();
    pin_film_thumbnail::clear_the_unregistrations();
    pin_trace::clear_noted();

    // Seek relaunch + swap onto the drawn window: FFmpeg's player answers nothing -> `pic none`, no
    // mismatch.
    restart_pinned_player(&path, film.box_, 90.0, false, RestartReason::Seek);
    let replacement = VIDEO_PID.load(Ordering::SeqCst);
    let second = unsafe { a_window_of_the_players_own() };
    unsafe { pin_film_thumbnail::adopt_the_source(second, replacement, host) };
    pin_film_thumbnail::hand_the_picture_over(host);

    let seek_lines: Vec<String> = pin_trace::noted_lines()
        .into_iter()
        .filter(|line| line.starts_with("seek picture"))
        .collect();
    assert_eq!(
        seek_lines.len(),
        1,
        "one read per seek, and never one per frame: {seek_lines:?}"
    );
    assert!(
        seek_lines[0].contains("cli 1920x1080")
            && seek_lines[0].contains("pic none")
            && seek_lines[0].contains("asked 1920x1080"),
        "the box is the placement's and the picture is nothing read: {}",
        seek_lines[0]
    );
    assert!(
        !seek_lines[0].contains("!=asked"),
        "a player that reports no picture is not a film fitted inside its own window: {}",
        seek_lines[0]
    );

    // A player that answers with another size writes `pic!=asked`; `note_the_seek_picture` reads the
    // standing source, which after the swap is the replacement.
    pin_trace::clear_noted();
    mpv_ipc::remember_pipe(replacement, "the-standing-pipe", false);
    mpv_ipc::answer_a_read(
        replacement,
        "video-params",
        Some(r#"{"w":1280,"h":720,"dw":1280,"dh":720}"#),
    );
    pin_film_thumbnail::note_the_seek_picture(replacement, 90.0);
    let loud = pin_trace::noted_lines()
        .into_iter()
        .find(|line| line.starts_with("seek picture"))
        .unwrap_or_else(|| panic!("a line for the read"));
    assert!(
        loud.contains("pic 1280x720") && loud.contains("pic!=asked"),
        "a picture that really disagrees with the box stays loud: {loud}"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    unsafe { put_away_a_window_of_the_suite(second) };
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    clear_restart_count();
    clear_pending_subtitles();
    clear_pending_pinned_relaunch();
    mpv_ipc::forget_pipe(pid);
    mpv_ipc::clear_reads();
    pin_trace::clear_noted();
    unsafe { put_away_a_window_of_the_suite(first) };
}

/// Pin's band as one paint left it: `(pixels, top_row, rows)` from `pin_model::pinned_media_band_rows`
/// (rows between the caption and transport strips where the film shows through; `top`/`rows` in
/// window client px).
/// The loading arc is cleared first (`pin_arc_set(None)`): it paints over the band and these tests
/// read the band's own fill, not a spinner.
fn the_band_one_paint_left(film: &StandingFilm) -> (Vec<[u8; 4]>, usize, usize) {
    pin_arc_set(None);
    // Bare handle `HWND(0x1000)` keys the paint's layered surface (`ensure_layered_surface`); assertions
    // read the composed pixels, not the pin window they would be blitted to.
    let hwnd = HWND(0x1000 as *mut _);
    unsafe { render_pinned_preview_at(hwnd, film.box_.0, film.box_.1) };

    let (width, height, top, rows) = pin_state()
        .and_then(|pinned| {
            pinned.pin().map(|pin| {
                let (width, height) = pin.window_size();
                let (top, rows) = pinned_media_band_rows(pin);
                (
                    width as usize,
                    height as usize,
                    top.max(0) as usize,
                    rows.max(0) as usize,
                )
            })
        })
        .expect("the pin the paint read");
    let bits = ensure_layered_surface(hwnd.0 as isize, width as u32, height as u32)
        .expect("the surface the paint drew into");
    let surface = unsafe { std::slice::from_raw_parts(bits, width * height * 4) };
    let band = (top..top + rows)
        .flat_map(|row| {
            surface[row * width * 4..(row + 1) * width * 4]
                .as_chunks::<4>()
                .0
                .iter()
                .copied()
        })
        .collect();

    (band, top, rows)
}

/// INVARIANT: with a film host standing and no cover and no hosted player drawing, the pin's band is
/// opaque black `[0, 0, 0, 255]` (`src/ui/preview_window/media_data.rs::fill_band_opaque`), not a hole
/// to the desktop; the paint picks it over the alpha-1 claim via
/// `pin_film_host::the_band_is_a_standing_host`.
#[test]
fn a_host_with_no_picture_owes_the_pins_band_black() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    unsafe { show_pinned_window(film.pin_hwnd) };

    assert!(
        pin_film_host::film_host().is_some(),
        "the film's host stands in the pin's band"
    );
    assert!(
        !pin_film_host::the_cover_stands(),
        "and the host owes no cover of this app's"
    );
    assert!(
        !pin_film_host::the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)),
        "and the player begun into it has no window in it yet: the band is the empty host's"
    );

    let (band, top, rows) = the_band_one_paint_left(&film);
    assert!(rows > 0, "the pin has a band to assert");
    assert!(
        band.iter().all(|pixel| *pixel == [0, 0, 0, 255]),
        "rows {top}..{} of the pin's bitmap are the opaque black an empty host owes the screen \
         rather than a hole through to the desktop",
        top + rows
    );
}

/// A standing cover (`pin_film_host::the_cover_stands`) is the host's picture, so the pin's band is
/// the alpha-1 claim `[1, 1, 1, 1]` and the host's cover shows through it.
/// WHY: measured bug - the pin's next repaint ~70 ms after the seek filled the band black over the
/// host's frame for the rest of the gap.
#[test]
fn a_cover_standing_leaves_the_pins_band_to_the_host() {
    let _room = the_room_to_itself();
    // FFmpeg's player is the road a relaunch's cover is painted on
    // (`pin_film_thumbnail::stand_the_outgoing_picture_from_its_dc`).
    let film = ffplay_standing_film();
    with_pin(|pin| pin.transport_bar = true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");

    assert!(
        !pin_film_host::the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)),
        "the replacement is begun and has no window in the host yet: the cover is the picture"
    );
    assert!(
        pin_film_host::put_the_cover_in(host, vec![60u8; 8 * 8 * 4], 8, 8),
        "the host takes the still it was decoded for"
    );
    // GOTCHA: a hidden host composes nothing - show it so the cover is on screen, else the band falls
    // back to opaque black (`pin_film_host::the_band_is_a_standing_host`).
    let _ = unsafe { ShowWindow(host, SW_SHOWNOACTIVATE) };

    let (band, top, rows) = the_band_one_paint_left(&film);
    assert!(rows > 0, "the pin has a band to assert");
    assert!(
        band.iter().all(|pixel| *pixel == [1, 1, 1, 1]),
        "rows {top}..{} of the pin's bitmap are the pin's least claim on the point, so the host's \
         cover is what shows through them",
        top + rows
    );
    assert!(
        pin_film_host::the_cover_stands(),
        "and the cover is still the host's picture after the pin painted over its band"
    );

    pin_film_host::put_the_cover_away();
}

/// Repaint under a cover: the pin's band repaint writes only the alpha-1 hole and never takes the cover
/// down; the host's erase is a no-op while the cover stands
/// (`pin_film_host::paint_the_host_behind_the_film`).
#[test]
fn a_pin_repainting_under_a_cover_leaves_the_host_alone() {
    let _room = the_room_to_itself();
    let film = ffplay_standing_film();
    with_pin(|pin| pin.transport_bar = true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    assert!(
        pin_film_host::put_the_cover_in(host, vec![60u8; 8 * 8 * 4], 8, 8),
        "the host takes the still it was decoded for"
    );
    let erases = pin_film_host::host_erases();

    // Three repaints through the one painter the tick, settle and resize all reach.
    for _ in 0..3 {
        unsafe { render_pinned_preview_at(film.pin_hwnd, film.box_.0, film.box_.1) };
    }

    assert!(
        pin_film_host::the_cover_stands(),
        "the cover stands for the whole of the wait, repaint or no repaint"
    );
    assert_eq!(
        pin_film_host::host_erases(),
        erases,
        "and nothing erases the host it is standing in"
    );

    // Host paint draws the cover re-cropped to the client, not its black
    // (`pin_film_host::answer_the_paint_of_a_cover`).
    let mut client = RECT::default();
    let _ = unsafe { GetClientRect(host, &mut client) };
    let (width, height) = (client.right as u32, client.bottom as u32);
    let surface = a_surface_of(width, height, [0, 0, 0, 255]);
    assert!(
        unsafe { pin_film_host::paint_the_cover(host, surface.dc) }.is_some(),
        "the cover paints into the host's client"
    );
    // SAFETY: the surface is this call's own, of exactly the pixels read.
    let lit = unsafe {
        let pixels = std::slice::from_raw_parts(
            surface.bits() as *const u8,
            width as usize * height as usize * 4,
        );
        pixels
            .as_chunks::<4>()
            .0
            .iter()
            .filter(|pixel| pixel[0] | pixel[1] | pixel[2] != 0)
            .count()
    };
    assert!(
        lit > (width as usize * height as usize) / 2,
        "and it is the frame rather than the host's black: {lit} lit"
    );

    pin_film_host::put_the_cover_away();
}

/// Band road is engine-independent: `pin_film_host::the_band_is_a_standing_host` and
/// `the_cover_stands` are about the host, not mpv. mpv's road stays opaque black with no cover,
/// alpha-1 hole with one.
#[test]
fn an_mpv_film_takes_the_bands_answers_as_they_were() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    assert!(
        !pin_film_host::the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)),
        "mpv's player has no window in the host yet either"
    );

    let (band, ..) = the_band_one_paint_left(&film);
    assert!(
        band.iter().all(|pixel| *pixel == [0, 0, 0, 255]),
        "no cover, no picture: the band is the black it always was, on mpv's road too"
    );

    assert!(
        pin_film_host::put_the_cover_in(host, vec![60u8; 8 * 8 * 4], 8, 8),
        "the host takes a cover of this app's"
    );
    // Cover is on screen only with its host shown (`pin_film_host::the_band_is_a_standing_host`).
    let _ = unsafe { ShowWindow(host, SW_SHOWNOACTIVATE) };
    let (band, ..) = the_band_one_paint_left(&film);
    assert!(
        band.iter().all(|pixel| *pixel == [1, 1, 1, 1]),
        "and with one standing the band is the hole it is on every other engine's road"
    );

    pin_film_host::put_the_cover_away();
}

/// Whether `above` is over `below` in the live z-order: walks `GetWindow(GW_HWNDPREV)` from `below`
/// toward the top - asks Windows, not the app's intended placement.
///
/// # Safety
/// Both handles are windows of this test's or of this app's own; the walk only reads z-order.
unsafe fn stands_over(above: HWND, below: HWND) -> bool {
    let mut walk = unsafe { GetWindow(below, GW_HWNDPREV) };
    while let Ok(window) = walk {
        if window == above {
            return true;
        }
        if window.is_invalid() {
            break;
        }
        walk = unsafe { GetWindow(window, GW_HWNDPREV) };
    }
    false
}

/// INVARIANT: the pin's window (and its child chrome strips, `pin_chrome_strips`) stands over the
/// film's host at every moment of a step; the host never stands over the pin.
/// WHY: strips are visible only where the pin window is above the host; Windows keeps an owned window
/// over its owner, and the host owns the pin window (`pin_film_host::own_the_pin_window`). The
/// showing, re-placing and re-banding a step does (`pin_film_host::place_the_pin_in_the_band`,
/// `pin_lifecycle::show_pinned_window`) must leave that order alone.
/// Both step shapes asked: walk (box of its own) and maximized (box unchanged).
#[test]
fn a_step_leaves_the_pin_standing_over_the_films_host() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    let (host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
    let _parked = AStepParkedTheOldPlayer::take();
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");
    let transport = pin_chrome_strips::transport_strip().expect("the transport's strip of its own");

    let the_pair = |when: &str| unsafe {
        assert_eq!(
            GetParent(caption),
            Ok(film.pin_hwnd),
            "{when}: the caption is a child of the pin's own window"
        );
        assert_eq!(
            GetParent(transport),
            Ok(film.pin_hwnd),
            "{when}: and so is the transport"
        );
        assert!(
            stands_over(film.pin_hwnd, host),
            "{when}: the pin's window stands over the film's host, which is the order the chrome is seen in"
        );
        assert!(
            !stands_over(host, film.pin_hwnd),
            "{when}: and the host is not standing over the pin"
        );
    };

    the_pair("the pin standing over its film");

    // Walk step and its wait: `a_step_onto_the_next_film` returns `PinSwap::Holding`; the outgoing
    // player stays the picture until the incoming source takes over.
    assert!(
        matches!(a_step_onto_the_next_film(&film), PinSwap::Holding(_)),
        "the step begins a player for the next film and holds the pin for its picture"
    );
    the_pair("the step's wait, with its band held");
    let replacement = VIDEO_PID.load(Ordering::SeqCst);
    mpv_ipc::answer_a_read(
        replacement,
        "video-params",
        Some(r#"{"w":320,"h":180,"dw":320,"dh":180}"#),
    );
    let next_source = unsafe { a_players_own_window() };
    unsafe { pin_film_thumbnail::adopt_the_source(next_source, replacement, host) };
    the_pair("the incoming source taking the picture");
    unsafe { show_pinned_window(film.pin_hwnd) };
    the_pair("the step's own show");

    // Maximized-pin step: box unchanged (`standing`), so the next film is laid out in the box it
    // already stands in.
    let standing = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.content))
        .expect("a pin up");
    assert!(
        matches!(a_step_onto_the_next_film_at(standing), PinSwap::Holding(_)),
        "a step of the same box begins its player too"
    );
    stand_pin(Some(take_up_pinned_window(
        Path::new("the-film-after-that.mkv"),
        standing,
    )));
    unsafe { show_pinned_window(film.pin_hwnd) };
    the_pair("a step whose box did not change");

    unsafe {
        put_away_a_window_of_the_suite(next_source);
    }
    mpv_ipc::clear_reads();
    unsafe { put_away_a_window_of_the_suite(source) };
}
/// Step wait contract: while the incoming player's window is the host's source and its first frame is
/// not proved yet, `pin_chrome_layout::refresh_pin_chrome` keeps the caption the hand rests on up.
/// WHY: chrome hides only on an arrival (a pin over a film not drawing yet); a step is not an arrival -
/// the hand stayed on the caption and a picture stands behind it.
#[test]
fn a_steps_wait_for_its_first_frame_leaves_the_hands_chrome_up() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    let (host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
    let _parked = AStepParkedTheOldPlayer::take();
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");
    let shows = |strip| unsafe { GetWindowLongPtrW(strip, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0;
    // Stood-in window under the pointer (`stand_window_at_point_in`): a test pin stands off the
    // desktop and no hand is over it (`pin_chrome_layout::pin_chrome_occluded`).
    stand_window_at_point_in(Some(film.pin_hwnd.0 as isize));
    let hand_on_the_caption = || {
        let (left, top, ..) = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
            .expect("a pin up");
        pin_state().and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(
                pin,
                Instant::now(),
                Some((left + 5, top + 1)),
            ))
        })
    };

    // Shown film has proved its frame; hand on the caption -> its strip is up.
    the_hosted_player_has_the_frame(VIDEO_PID.load(Ordering::SeqCst), "0.000000");
    assert_eq!(
        hand_on_the_caption(),
        Some(true),
        "the caption the hand is on comes up over a film whose frame is up"
    );
    unsafe { pin_chrome_strips::sync_the_chrome_strips() };
    assert!(shows(caption), "and the strip carrying it is on the screen");

    // Step: incoming player's window adopted as the host's source; its frame is still unproved
    // (`the_hosted_player_is_drawing` true, `the_hosted_frame_is_up` false).
    assert!(
        matches!(a_step_onto_the_next_film(&film), PinSwap::Holding(_)),
        "the step begins a player for the next film and holds the pin for its picture"
    );
    let replacement = VIDEO_PID.load(Ordering::SeqCst);
    mpv_ipc::answer_a_read(
        replacement,
        "video-params",
        Some(r#"{"w":320,"h":180,"dw":320,"dh":180}"#),
    );
    let next_source = unsafe { a_players_own_window() };
    unsafe { pin_film_thumbnail::adopt_the_source(next_source, replacement, host) };
    assert!(
        pin_film_host::the_hosted_player_is_drawing(replacement),
        "the player the step began is the picture the host is drawing"
    );
    assert!(
        !pin_film_host::the_hosted_frame_is_up(replacement),
        "and its frame is the wait this is about"
    );

    // Tick under the stationary hand: strip stays up over the still-arriving picture.
    hand_on_the_caption();
    unsafe { pin_chrome_strips::sync_the_chrome_strips() };
    assert!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar)))
            == Some((true, false)),
        "the caption the hand is resting on is not taken down by the step's wait"
    );
    assert!(
        shows(caption),
        "and the strip carrying it stays on the screen through it"
    );

    stand_window_at_point_in(None);
    unsafe {
        put_away_a_window_of_the_suite(next_source);
    }
    mpv_ipc::clear_reads();
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A step's own player window under the hand counts as the pin's own, so the strip stays up:
/// `pin_chrome_layout::a_window_of_the_pins_own` accepts any window of this app's process, a recorded
/// player (`engine_processes::holds_a_player`) or the host's player (`pin_film_host::hosted_player_pid`).
/// GOTCHA: a launched source is parked off-screen (`pin_film_thumbnail::the_source_launch_origin` ->
/// `OFF_THE_SCREEN`) and placed once by `adopt_the_source`; the test stands a player window of its own
/// process under the hand to represent the gap before the host has it.
/// The other half is the rule: another process's window under the hand still hides the strip
/// (`a_pointer_over_a_window_covering_the_pin_shows_no_chrome`, `pin_chrome_layout::pin_chrome_occluded`).
#[test]
fn a_steps_own_player_window_under_the_hand_is_not_a_window_over_the_pin() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    let (_host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
    let _parked = AStepParkedTheOldPlayer::take();
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");
    let shows = |strip| unsafe { GetWindowLongPtrW(strip, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0;
    // Hand rests at the head of the caption; window under it stood in: a test pin stands off the
    // desktop and no hand is over it (`pin_chrome_layout::pin_chrome_occluded`).
    let the_hand_asks = || {
        let (left, top, ..) = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
            .expect("a pin up");
        pin_state().and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(
                pin,
                Instant::now(),
                Some((left + 5, top + 1)),
            ))
        });
        unsafe { pin_chrome_strips::sync_the_chrome_strips() };
    };

    // Shown film has its frame; hand's caption is up.
    the_hosted_player_has_the_frame(VIDEO_PID.load(Ordering::SeqCst), "0.000000");
    stand_window_at_point_in(Some(film.pin_hwnd.0 as isize));
    the_hand_asks();
    assert!(
        shows(caption),
        "the caption the hand is resting on is the chrome the pin is showing"
    );

    // Step and the gap: the begun player is recorded (`pin_film_host::note_hosted_player`) and has a
    // window of its own, but is not the host's source yet. The test's window is this process's, the
    // pid every stand in this file records (`StandingFilm`).
    assert!(
        matches!(a_step_onto_the_next_film(&film), PinSwap::Holding(_)),
        "the step begins a player for the next film and holds the pin for its picture"
    );
    pin_film_thumbnail::forget_the_thumbnail();
    let player = unsafe { GetCurrentProcessId() };
    pin_film_host::note_hosted_player(player, None);
    VIDEO_PID.store(player, Ordering::SeqCst);
    assert!(
        !pin_film_host::the_hosted_player_is_drawing(player),
        "the incoming player's window is not the picture the host is drawing yet"
    );
    let the_players_window = unsafe { a_players_own_window() };
    // Desktop answers the player's own window under the hand: not the pin's window, not another
    // process.
    stand_window_at_point_in(Some(the_players_window.0 as isize));

    the_hand_asks();
    assert!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar)))
            == Some((true, false)),
        "a window of the film's own player is the film, not a window standing over the pin"
    );
    assert!(
        shows(caption),
        "and the strip the hand is resting on stays on the screen over it"
    );
    assert!(
        pin_chrome_up(),
        "which is what holds the player's raise off through the gap (see `player_order`)"
    );

    // Another process's window under the same hand is still over the pin.
    stand_window_at_point_in(Some(0x2000));
    the_hand_asks();
    assert!(
        !shows(caption),
        "a window of another program's over the pin still hides the strip the hand is on"
    );

    stand_window_at_point_in(None);
    unsafe {
        put_away_a_window_of_the_suite(the_players_window);
    }
    mpv_ipc::clear_reads();
    mpv_ipc::clear_noted();
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A player window this app began counts as the pin's own at every tick of a step's handover,
/// whichever player `pin_film_host::note_hosted_player` names: outgoing player, incoming player, or
/// nobody (0). Keeps the hand's strip up through the gap (`pin_chrome_layout::pin_chrome_occluded` ->
/// `a_window_of_the_pins_own` -> `engine_processes::holds_a_player`).
/// WHY: the host's one pid is not the window under the hand while two players overlap or the
/// replacement has no window yet; keying on that one pid flickered the strip.
#[test]
fn the_window_a_step_puts_under_the_hand_is_the_films_own_at_every_tick_of_its_handover() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    let (_host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
    let _parked = AStepParkedTheOldPlayer::take();
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");
    let shows = |strip| unsafe { GetWindowLongPtrW(strip, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0;
    // Hand rests at the head of the caption; window under it stood in: a test pin stands off the
    // desktop and no hand is over it (`pin_chrome_layout::pin_chrome_occluded`).
    let the_hand_asks = || {
        let (left, top, ..) = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
            .expect("a pin up");
        pin_state().and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(
                pin,
                Instant::now(),
                Some((left + 5, top + 1)),
            ))
        });
        unsafe { pin_chrome_strips::sync_the_chrome_strips() };
    };

    // Shown film has its frame; hand's caption is up.
    the_hosted_player_has_the_frame(VIDEO_PID.load(Ordering::SeqCst), "0.000000");
    stand_window_at_point_in(Some(film.pin_hwnd.0 as isize));
    the_hand_asks();
    assert!(
        shows(caption),
        "the caption the hand is resting on is the chrome the pin is showing"
    );

    // Step: the begun player is recorded the way every launch records one
    // (`engine_processes::record_player`); the window under the hand is this process's.
    assert!(
        matches!(a_step_onto_the_next_film(&film), PinSwap::Holding(_)),
        "the step begins a player for the next film and holds the pin for its picture"
    );
    pin_film_thumbnail::forget_the_thumbnail();
    let player = unsafe { GetCurrentProcessId() };
    engine_processes::record_player("mpv.exe", player);
    VIDEO_PID.store(player, Ordering::SeqCst);
    let the_players_window = unsafe { a_players_own_window() };
    stand_window_at_point_in(Some(the_players_window.0 as isize));

    // Three ticks the host can name: outgoing player, incoming player, nobody (0).
    for (host_names, timing) in [
        (
            11111,
            "the outgoing player, still alive behind the incoming one",
        ),
        (
            22222,
            "the incoming player, which has no window under the hand yet",
        ),
        (0, "nobody, in the gap a relaunch records its player across"),
    ] {
        pin_film_host::note_hosted_player(host_names, None);
        the_hand_asks();
        assert_eq!(
            pin_state()
                .and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar))),
            Some((true, false)),
            "a window of a player the app began for a film is the film, with the host naming {timing}"
        );
        assert!(
            shows(caption),
            "and the strip the hand is resting on stays on the screen with the host naming {timing}"
        );
        assert!(
            pin_chrome_up(),
            "which is what holds the player's raise off (see `player_order`)"
        );
    }

    // Another process's window under the same hand is still over the pin.
    stand_window_at_point_in(Some(0x2000));
    the_hand_asks();
    assert!(
        !shows(caption),
        "a window of another program's over the pin still hides the strip the hand is on"
    );

    stand_window_at_point_in(None);
    engine_processes::forget(player);
    unsafe {
        put_away_a_window_of_the_suite(the_players_window);
    }
    mpv_ipc::clear_reads();
    mpv_ipc::clear_noted();
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A window of this app's own process counts as the pin, not as somebody else's: with `Pin Mode ->
/// Always On Top` off the pin wears the taskbar stand-in over its caption, a window of this process
/// (`pin_chrome_layout::pin_chrome_occluded` -> `pin_lifecycle::pid_is_the_previews`).
/// CONTRACT: engine-independent - both mpv's and FFmpeg's film stands are run; the window over the
/// hand here is this process's (`a_hover_window_of_the_tests_own`), not a player's.
#[test]
fn a_window_of_this_apps_own_under_the_hand_is_not_a_window_over_the_pin() {
    let _room = the_room_to_itself();
    // Window of this app's process standing in for the taskbar stand-in worn with Always On Top off
    // (`pin_taskbar`).
    let ours = unsafe { a_hover_window_of_the_tests_own() };
    // Forget this process in the player record first: otherwise the window would pass as a player's
    // window instead of testing the app-window rule.
    engine_processes::forget(unsafe { GetCurrentProcessId() });
    let shows = |strip| unsafe { GetWindowLongPtrW(strip, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0;
    // Hand rests at the head of the caption; window under it stood in: a test pin stands off the
    // desktop and no hand is over it (`pin_chrome_layout::pin_chrome_occluded`).
    let the_hand_asks = || {
        let (left, top, ..) = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
            .expect("a pin up");
        pin_state().and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(
                pin,
                Instant::now(),
                Some((left + 5, top + 1)),
            ))
        });
        unsafe { pin_chrome_strips::sync_the_chrome_strips() };
    };

    // One engine's stand at a time: each re-stands the pin's host and globals.
    let on_one_engine = |film: StandingFilm, engine: &str| {
        with_pin(|pin| pin.transport_bar = true);
        unsafe { show_pinned_window(film.pin_hwnd) };
        // Film is drawn by a player pid that is not this process (as a real pin's player is).
        film.drawn_in_the_host(0x7FFF_FFF9);
        let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");

        // App-owned window under the hand: the strip the hand rests on stays up.
        stand_window_at_point_in(Some(ours.0 as isize));
        the_hand_asks();
        assert_eq!(
            pin_state()
                .and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar))),
            Some((true, false)),
            "a window of this app's own process under the hand is the pin, not a cover ({engine})"
        );
        assert!(
            shows(caption),
            "and the strip the hand is resting on stays on the screen over it ({engine})"
        );
        assert!(
            pin_chrome_up(),
            "which is what holds the player's raise off (see `player_order`) ({engine})"
        );

        // Another process's window under the same hand still hides the strip.
        stand_window_at_point_in(Some(0x2000));
        the_hand_asks();
        assert!(
            !shows(caption),
            "a window of another program's over the pin still hides the strip the hand is on \
             ({engine})"
        );
    };

    on_one_engine(StandingFilm::new(), "mpv");
    on_one_engine(ffplay_standing_film(), "FFmpeg's player");

    stand_window_at_point_in(None);
    unsafe {
        let _ = DestroyWindow(ours);
    }
    mpv_ipc::clear_reads();
    mpv_ipc::clear_noted();
}

/// `pin_install::take_up_pinned_window_with_facts` carries the current chrome across a take-up when the
/// new kind has the same chrome mode (`overlay` and `hides_chrome` unchanged); only a chrome-mode
/// change or a fresh arrival resets it. A step is not an arrival: the hand stays on the caption or bar
/// and the replaced film stands under it.
#[test]
fn a_step_leaves_the_hand_chrome_up_from_its_take_up_to_its_first_frame() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    let (host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
    let _parked = AStepParkedTheOldPlayer::take();
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");
    let transport = pin_chrome_strips::transport_strip().expect("the transport's strip of its own");
    let shows = |strip| unsafe { GetWindowLongPtrW(strip, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0;
    // Window under the pointer stood in: a test pin stands off the desktop and no hand is over it
    // (`pin_chrome_layout::pin_chrome_occluded`).
    stand_window_at_point_in(Some(film.pin_hwnd.0 as isize));
    // Hand rests at the head of the strip the pin stands at, read from the pin's window box (a take-up
    // keeps the window on the display), not from the box the film was asked for.
    let the_hand_asks = || {
        let (left, top, ..) = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
            .expect("a pin up");
        pin_state().and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(
                pin,
                Instant::now(),
                Some((left + 5, top + 1)),
            ))
        });
        unsafe { pin_chrome_strips::sync_the_chrome_strips() };
    };
    // Source windows are kept alive until test end: the standing registration draws one of them, and
    // destroying a source under a standing registration leaves the pin with no picture for the next
    // step (`pin_film_host::the_picture_stands_to_keep` -> `the_host_is_drawing`).
    let mut sources: Vec<HWND> = Vec::new();
    // Walk step: begin the step, take up the next file in the laid-out box, show paints it.
    let the_step = |content: ScreenRegion, sources: &mut Vec<HWND>| {
        assert!(
            matches!(a_step_onto_the_next_film_at(content), PinSwap::Holding(_)),
            "the step begins a player for the next film and holds the pin for its picture"
        );
        let mut next = create_loading_media(320, 240);
        next.media_type = MediaType::Video;
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(next);
        }
        stand_pin(Some(take_up_pinned_window(
            Path::new("the-next-film.mkv"),
            content,
        )));
        unsafe { show_pinned_window(film.pin_hwnd) };
        assert!(
            shows(caption) && !shows(transport),
            "the take-up that installs the next film leaves the caption the hand is on standing"
        );

        // Incoming player's window adopted as the host's source; its first frame is still pending.
        let replacement = VIDEO_PID.load(Ordering::SeqCst);
        mpv_ipc::answer_a_read(
            replacement,
            "video-params",
            Some(r#"{"w":320,"h":180,"dw":320,"dh":180}"#),
        );
        let source = unsafe { a_players_own_window() };
        unsafe { pin_film_thumbnail::adopt_the_source(source, replacement, host) };
        sources.push(source);
        the_hand_asks();
        assert!(
            shows(caption) && !shows(transport),
            "and the wait for its first frame does not take it down either"
        );
        the_hosted_player_has_the_frame(replacement, "12.0");
        the_hand_asks();
        assert!(
            shows(caption) && !shows(transport),
            "and the frame it lands on leaves the hand's strip what it was"
        );
    };

    // Shown film has proved its frame; hand finds the caption.
    the_hosted_player_has_the_frame(VIDEO_PID.load(Ordering::SeqCst), "0.000000");
    the_hand_asks();
    assert!(
        shows(caption) && !shows(transport),
        "the caption the hand is resting on is the chrome the pin is showing"
    );

    // Walk step: incoming film laid out in a box of its own.
    the_step(film.box_, &mut sources);
    // Maximized step: every file fitted to the room the window already fills (box unchanged).
    let standing = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.content))
        .expect("a pin up");
    the_step(standing, &mut sources);

    for source in sources {
        unsafe {
            put_away_a_window_of_the_suite(source);
        }
    }
    stand_window_at_point_in(None);
    mpv_ipc::clear_reads();
    mpv_ipc::clear_noted();
    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A step leaves the chrome the pointer is resting on up: `pin_install::take_up_pinned_window_with_facts`
/// carries chrome when the chrome mode (`overlay`/`hides_chrome`) is unchanged, so the strip does not
/// blink out from under the hand that stepped.
/// Both step shapes asked: walk (new box) and maximized (box unchanged).
#[test]
fn a_step_leaves_the_chrome_that_the_pointer_is_resting_on_up() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);
    let caption = pin_chrome_strips::caption_strip().expect("the caption's strip of its own");
    let transport = pin_chrome_strips::transport_strip().expect("the transport's strip of its own");
    let shows = |strip| unsafe { GetWindowLongPtrW(strip, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0;
    // Window under the pointer stood in: a test pin stands off the desktop and no hand is over it
    // (`pin_chrome_layout::pin_chrome_occluded`).
    stand_window_at_point_in(Some(film.pin_hwnd.0 as isize));
    // Hand at the head or foot of the strip the pin stands at, read from the pin's window box (a
    // take-up keeps the window on the display), not from the box the film was asked for.
    let rest_the_hand_at = |at_the_top: bool| {
        let (head, _, _, foot) = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
            .expect("a pin up");
        let y = if at_the_top { head + 1 } else { foot - 1 };
        pin_state().and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(pin, Instant::now(), Some((head + 5, y))))
        });
        unsafe { show_pinned_window(film.pin_hwnd) };
    };

    // Hand on the caption + walk step: take-up installs the file in the swap's box, show paints it.
    rest_the_hand_at(true);
    assert!(
        shows(caption) && !shows(transport),
        "the strip the pointer asked for is the strip the strips carry"
    );
    stand_pin(Some(take_up_pinned_window(
        Path::new("the-next-film.mkv"),
        (
            film.box_.0,
            film.box_.1,
            film.box_.0 + 480,
            film.box_.1 + 270,
        ),
    )));
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert!(
        shows(caption) && !shows(transport),
        "a walk's step changes the film and the box, and takes no strip off the hand resting on it"
    );

    // Hand on the foot bar + maximized step (box unchanged): the bar answers as the caption did for
    // the walk.
    rest_the_hand_at(false);
    assert!(
        !shows(caption) && shows(transport),
        "the hand at the foot asks the bar and leaves the caption to its own end"
    );
    with_pin(|pin| pin.restore = Some((0, 0, 1280, 720)));
    let standing = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.content))
        .expect("a pin up");
    stand_pin(Some(take_up_pinned_window(
        Path::new("the-film-after-that.mkv"),
        standing,
    )));
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert!(
        !shows(caption) && shows(transport),
        "and a step whose box does not change answers the chrome the same way, because nothing          about a step is the chrome's business"
    );

    stand_window_at_point_in(None);
}

/// `pin_lifecycle::a_hand_back_goes_to`: a window of ours (this app's process or a recorded player)
/// hands the front to the standing pin; a foreign window (e.g. Explorer) gets itself back. A
/// collapsed pin is no window to raise: `a_pin_that_stands` is `None`, so the recorded window wins.
/// WHY: measured bug - preferring a standing pin for a foreign `taken_from` asked
/// `SetForegroundWindow` from a non-foreground process (usually refused) and left the front on the
/// player's just-invisible layered window, so Explorer painted no caption and a browser stopped
/// painting until clicked.
/// XREF: `pin_lifecycle::give_the_foreground_back_from` -> `a_hand_back_goes_to`.
/// The foreground cannot be rearranged on a test desktop, so the choice itself is asked; globals are
/// restored before assertions so a failure cannot leak a pin or window into later tests.
#[test]
fn a_steps_hand_back_goes_by_the_window_the_foreground_was_taken_from() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();

    // Pin window, foreign listing, and a window of this app's own (the recorded `taken_from` of a step
    // made in the pin).
    let pin = HWND(0x2A00 as *mut _);
    let listing = HWND(0x2B00 as *mut _);
    let ours = unsafe { a_players_own_window() };
    pin_real_window::stand_real_pin_window_for_a_test(Some(pin));
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    let a_pin_stands = pinned();

    let from_ours = pin_lifecycle::a_hand_back_goes_to(ours, pin_lifecycle::a_pin_that_stands());
    let from_a_listing =
        pin_lifecycle::a_hand_back_goes_to(listing, pin_lifecycle::a_pin_that_stands());

    // Same pin collapsed: no pin window stands, so the recorded window is all there is.
    with_pin(|pin| pin.collapsed = true);
    let from_ours_to_a_bubble =
        pin_lifecycle::a_hand_back_goes_to(ours, pin_lifecycle::a_pin_that_stands());

    // Pin taken down: nothing of the pin's to prefer either.
    stand_pin(None);
    pin_real_window::stand_real_pin_window_for_a_test(None);
    let no_pin_at_all =
        pin_lifecycle::a_hand_back_goes_to(listing, pin_lifecycle::a_pin_that_stands());

    stand_pin(previous_pin);
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe { put_away_a_window_of_the_suite(ours) };

    assert!(
        a_pin_stands,
        "the steps this test is about are a standing pin's"
    );
    assert_eq!(
        from_ours, pin,
        "a front taken from a window of ours goes back to the pin: a step made in the pin is the case, \
         and an arrow walking the pin's folder depends on it"
    );
    assert_eq!(
        from_a_listing, listing,
        "a front taken from the listing goes back to the listing, rather than to a pin the user was \
         not working in"
    );
    assert_eq!(
        from_ours_to_a_bubble, ours,
        "and a collapsed pin is no window to be raised at all, so the recorded window answers"
    );
    assert_eq!(
        no_pin_at_all, listing,
        "and with no pin up the recorded window is the answer it always was"
    );
}

/// INVARIANT: `Always On Top` is the band of both windows of the pair (film host and pin's own
/// window) on every placement road - `pin_film_host::place_the_pin_in_the_band` writes and traces
/// both (`pin_film_host::the_pin_window_that_holds_the_band` names the host when chrome is owned).
/// WHY: previously only the host was banded; an owned window follows its owner into a band it was
/// said not to be in, so the pin appeared behind Explorer with the setting on.
/// Covers both engine stands and the setting-row road
/// (`pin_lifecycle::place_the_pin_where_the_setting_names`) over a hover host promoted to the pin's.
#[test]
fn always_on_top_is_the_pins_own_band_and_not_only_the_hosts() {
    let _room = the_room_to_itself();

    // Both engines share one host road (`pin_film_host`); both stands are asked.
    for ffplay in [false, true] {
        let film = if ffplay {
            ffplay_standing_film()
        } else {
            StandingFilm::new()
        };
        let (_host, source) = unsafe { a_pin_showing_a_registered_film(&film) };
        let host = pin_film_host::film_host().expect("the film's host");
        let pin = pin_real_window::real_pin_window().expect("the pin's own window");
        assert_eq!(
            pin_film_host::the_pin_window_that_holds_the_band(pin),
            host,
            "a film's host is the window that holds the pair's band"
        );

        // Promotion state: host topmost, pin window put out of the band (as `own_the_pin_window`
        // leaves the chrome). An owned window follows its owner into a band it was said not to be in -
        // the reported pin-behind-Explorer bug.
        unsafe { pin_film_host::place_the_pin_in_the_band(pin, HWND_TOPMOST) };
        unsafe {
            SetWindowPos(
                pin,
                HWND_NOTOPMOST,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
            )
        }
        .expect("the band a promotion wrote on the chrome");
        assert!(
            !unsafe { window_holds_the_topmost_band(pin) },
            "a chrome put out of its owner's band is not in it, however the host stands"
        );

        // Setting on: topmost asked of both windows.
        unsafe { pin_film_host::place_the_pin_in_the_band(pin, HWND_TOPMOST) };
        assert!(
            unsafe { window_holds_the_topmost_band(host) },
            "the host that holds the pair's band is in it"
        );
        assert!(
            unsafe { window_holds_the_topmost_band(pin) },
            "and the pin's own window with it, which is the one the user sees and clicks              (engine {})",
            if ffplay { "ffplay" } else { "mpv" }
        );

        // Setting off: ordinary band on both windows.
        unsafe { pin_film_host::place_the_pin_in_the_band(pin, HWND_NOTOPMOST) };
        assert!(
            !unsafe { window_holds_the_topmost_band(host) }
                && !unsafe { window_holds_the_topmost_band(pin) },
            "a pin that is not Always On Top is an ordinary window, host and chrome alike"
        );

        unsafe { put_away_a_window_of_the_suite(source) };
    }

    // Setting-row road (`pin_lifecycle::place_the_pin_where_the_setting_names`) over a hover host
    // promoted to the pin's: setting off first, then on. Before the fix it banded the preview window
    // (down while a pin stands in its own window), leaving the pair ordinary.
    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let hover = unsafe { HostedHover::up(&film, &path, 3.0) };
    let pin = pin_real_window::real_pin_window().expect("the pin's own window");
    let standing = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    pin_stands_in_its_own_window(true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert_eq!(
        pin_film_host::film_host(),
        Some(hover.host),
        "the hover's host is the pin's host"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(pin) },
        "a pin taken up with the setting off is an ordinary window"
    );

    // Setting turned on with the pin standing.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    unsafe { place_the_pin_where_the_setting_names() };
    assert!(
        unsafe { window_holds_the_topmost_band(hover.host) }
            && unsafe { window_holds_the_topmost_band(pin) },
        "the row puts the pin that is on the screen in the band it names, both windows of it"
    );

    // And off again: both leave the band, not one half.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    unsafe { place_the_pin_where_the_setting_names() };
    assert!(
        !unsafe { window_holds_the_topmost_band(hover.host) }
            && !unsafe { window_holds_the_topmost_band(pin) },
        "and a setting turned off takes both out of the topmost band"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = standing;
    }
    drop(hover);
}

/// `pin_lifecycle::place_the_pin_where_the_setting_names` with `Always On Top` off takes the front by a
/// round trip: `take_the_band_and_give_it_back` asks `HWND_TOPMOST` then `HWND_NOTOPMOST` on both
/// windows of the pair, leaving the pin over ordinary windows without holding the band.
/// WHY: a single `HWND_NOTOPMOST` demotes the pin to just under the window in front (the listing),
/// putting it behind Explorer.
#[test]
fn the_row_that_turns_always_on_top_off_takes_the_front_instead_of_dropping_behind() {
    let _room = the_room_to_itself();

    let film = StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let hover = unsafe { HostedHover::up(&film, &path, 3.0) };
    let pin = pin_real_window::real_pin_window().expect("the pin's own window");
    let standing = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    pin_stands_in_its_own_window(true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert_eq!(pin_film_host::film_host(), Some(hover.host));
    assert_ne!(
        unsafe { GetForegroundWindow() },
        pin,
        "the pin never takes the keyboard, so the window in front is somebody else's"
    );

    // Setting on: topmost is itself the front; one ask per window.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    pin_trace::clear_noted();
    unsafe { place_the_pin_where_the_setting_names() };
    let lines = pin_trace::noted_lines();
    for window in [hover.host, pin] {
        the_line(&lines, a_band_write(window, HWND_TOPMOST));
        assert!(
            !lines.contains(&a_band_write(window, HWND_NOTOPMOST)),
            "a setting turned on asks for the topmost band alone: {lines:?}"
        );
    }

    // Setting off: topmost then not-topmost per window (took < gave), not one NOTOPMOST ask; nothing
    // topmost is left held.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    pin_trace::clear_noted();
    unsafe { place_the_pin_where_the_setting_names() };
    let lines = pin_trace::noted_lines();
    for window in [hover.host, pin] {
        let took = the_line(&lines, a_band_write(window, HWND_TOPMOST));
        let gave = the_line(&lines, a_band_write(window, HWND_NOTOPMOST));
        assert!(
            took < gave,
            "the front of the ordinary band is reached through the topmost one, not by a single \
             demotion: {lines:?}"
        );
        assert!(
            !unsafe { window_holds_the_topmost_band(window) },
            "and nothing of the band is left held afterwards: {lines:?}"
        );
    }

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = standing;
    }
    drop(hover);
}

/// One trace line of `pin_film_host::place_the_pin_in_the_band`: `band <after> asked of <window>`
/// (used by `the_band_is_asked_of_the_pair_after_its_host_appears`).
fn a_band_write(window: HWND, band: HWND) -> String {
    format!("band {band:?} asked of {window:?}")
}

/// Index of the line equal to `line`; panics naming the whole recorded run if absent.
fn the_line(lines: &[String], line: String) -> usize {
    lines
        .iter()
        .position(|noted| *noted == line)
        .unwrap_or_else(|| panic!("`{line}` is not one of the lines this run wrote: {lines:?}"))
}

/// Index of the line starting with `named` (its tail is a desktop answer, not the requested road);
/// panics naming the run if absent.
fn the_line_that_names(lines: &[String], named: &str) -> usize {
    lines
        .iter()
        .position(|noted| noted.starts_with(named))
        .unwrap_or_else(|| panic!("no line this run wrote begins `{named}`: {lines:?}"))
}

/// Whether `value` is a `pin_trace::a_window_description` word, not a printed handle: one of
/// `pin|host|preview|bubble|stand-in|none|invalid`, or `class:pid` with an optional ` (image)` tail.
fn is_a_window_description(value: &str) -> bool {
    if matches!(
        value,
        "pin" | "host" | "preview" | "bubble" | "stand-in" | "none" | "invalid"
    ) {
        return true;
    }

    // Requires a `class:pid` prefix (the pid parses as u32); a bare handle number has no colon and is
    // refused.
    let Some((class, rest)) = value.rsplit_once(':') else {
        return false;
    };
    !class.is_empty()
        && rest
            .split(' ')
            .next()
            .is_some_and(|pid| pid.parse::<u32>().is_ok())
}

/// ORDER: the pair's band (`HWND_NOTOPMOST` here) is asked after the host show, and only on an
/// appearance - `host visible 1` before `band ... asked of` for both host and pin.
/// WHY: measured - a band asked of a hidden window (fresh host until its player draws; host hidden for
/// a step's wait) or of an already-ordinary window is no raise, so the pin came up behind Explorer.
/// A show of an already-visible host is not an appearance and writes no band line
/// (`pin_film_host::set_the_pin_film_host_visible`).
#[test]
fn the_band_is_asked_of_the_pair_after_its_host_appears() {
    let _room = the_room_to_itself();

    let standing = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    // Both engines share the one host road (`pin_film_host`); both are asked.
    for ffplay in [false, true] {
        let engine = if ffplay { "ffplay" } else { "mpv" };
        let film = if ffplay {
            ffplay_standing_film()
        } else {
            StandingFilm::new()
        };
        unsafe { show_pinned_window(film.pin_hwnd) };
        let host = pin_film_host::film_host().expect("the film's host");
        let pin = pin_real_window::real_pin_window().expect("the pin's own window");
        assert!(
            !unsafe { IsWindowVisible(host) }.as_bool(),
            "a host with no picture in it is not on the screen yet ({engine})"
        );
        assert!(
            unsafe { IsWindowVisible(pin) }.as_bool(),
            "and the pin's own window is, which is the arrival whose band was asked while the host \
             was still hidden ({engine})"
        );

        // Player draws; the tick's `video_playback::bring_the_video_window_to_the_front` shows the host.
        let pid = unsafe { GetCurrentProcessId() };
        film.drawn_in_the_host(pid);
        let picture = unsafe { a_source_of_the_host(host) };
        pin_trace::clear_noted();
        assert!(
            pin_film_host::the_video_window_is_owed_the_front(None),
            "the pin's own hosted film is the tick's to show ({engine})"
        );
        video_playback::bring_the_video_window_to_the_front(film.box_);
        assert!(
            unsafe { IsWindowVisible(host) }.as_bool(),
            "the host comes up with the picture in it ({engine})"
        );

        let lines = pin_trace::noted_lines();
        // Show line carries desktop answers about that moment, so match by prefix
        // (`pin_film_host::trace_the_host_show`).
        let shown = the_line_that_names(&lines, &format!("host visible 1 {host:?} "));
        let asked_of_the_host = the_line(&lines, a_band_write(host, HWND_NOTOPMOST));
        let asked_of_the_pin = the_line(&lines, a_band_write(pin, HWND_NOTOPMOST));
        assert!(
            shown < asked_of_the_host && shown < asked_of_the_pin,
            "the pair is put in its band after the show and not before it, which is the whole of \
             the fault: {lines:?} ({engine})"
        );
        assert!(
            !unsafe { window_holds_the_topmost_band(host) }
                && !unsafe { window_holds_the_topmost_band(pin) },
            "and the band that is left is the setting's, both windows of the pair out of the \
             topmost one ({engine})"
        );

        // Show of an already-visible host: no appearance, no band line.
        pin_trace::clear_noted();
        unsafe { pin_film_host::set_the_pin_film_host_visible(true) };
        assert!(
            !pin_trace::noted_lines()
                .iter()
                .any(|line| line.starts_with("band ")),
            "a host already up is not placed again, so the tick's every-pass show asks the band \
             nothing: {:?} ({engine})",
            pin_trace::noted_lines()
        );

        drop(film);
        unsafe { put_away_a_window_of_the_suite(picture) };
    }
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = standing;
    }
}

/// With `Always On Top` off the pin is an ordinary window; when its film host appears (only once the
/// player draws, or after a step's wait) the pair must be put at the front of the ordinary band, over
/// the window opened since (here a test window standing in for Explorer).
/// WHY: user report - the pin came up behind Explorer until the next pick re-ran the placement.
#[test]
fn a_pin_whose_host_appears_over_an_ordinary_window_is_put_in_front_of_it() {
    let _room = the_room_to_itself();

    let standing = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    for ffplay in [false, true] {
        let engine = if ffplay { "ffplay" } else { "mpv" };
        let film = if ffplay {
            ffplay_standing_film()
        } else {
            StandingFilm::new()
        };
        unsafe { show_pinned_window(film.pin_hwnd) };
        let host = pin_film_host::film_host().expect("the film's host");
        let pin = pin_real_window::real_pin_window().expect("the pin's own window");

        // Window opened after the pin (stands in for the listing picked in; `a_window_of_the_suite`).
        let listing = unsafe {
            a_window_of_the_suite(
                WINDOW_EX_STYLE::default(),
                w!("STATIC"),
                WS_POPUP,
                (NOWHERE, NOWHERE, NOWHERE + 200, NOWHERE + 120),
            )
        };
        assert!(
            unsafe { stands_over(listing, host) },
            "the window opened after the pin's is the one in front of the film it is hiding ({engine})"
        );

        // Picture arrives; the tick shows the host.
        let pid = unsafe { GetCurrentProcessId() };
        film.drawn_in_the_host(pid);
        let picture = unsafe { a_source_of_the_host(host) };
        video_playback::bring_the_video_window_to_the_front(film.box_);

        assert!(
            unsafe { stands_over(host, listing) },
            "the film's host comes up over the window that was in front of it, with `Always On Top` \
             off and no second pick: {:?} ({engine})",
            pin_trace::noted_lines()
        );
        assert!(
            unsafe { stands_over(pin, listing) },
            "and the pin's own window with it, because the pair is banded as one ({engine})"
        );

        unsafe {
            put_away_a_window_of_the_suite(listing);
            put_away_a_window_of_the_suite(picture);
        }
        drop(film);
    }
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = standing;
    }
}

/// A model's band is a host picture (f3d's own window shown through the pin host), never the stand-in
/// frame `load_dispatch::load_model_preview` puts in media while the viewer starts (uniform BGRA 40).
/// The pin window is owned by the host and composites over the scene: painting the stand-in dims the
/// scene by a sixth when transparent (+6 per channel at 40/255 alpha 40) and covers it when opaque.
/// XREF: `src/ui/preview_window/paint.rs::a_models_band_is_a_hosts_picture`.
#[test]
fn a_models_band_is_the_hosts_scene_and_not_the_stand_in_frame() {
    let _room = the_room_to_itself();
    let film = StandingFilm::new();
    with_pin(|pin| pin.transport_bar = true);

    // Stand-in frame `load_model_preview` loads: box only, nothing of the scene.
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(static_image_media(
            Arc::new(ImageFrame::new(vec![40u8; 64 * 48 * 4], 64, 48, 0)),
            MediaType::Model,
        ));
    }

    let (band, top, rows) = the_band_one_paint_left(&film);
    assert!(rows > 0, "the pin has a band to assert");
    assert!(
        band.iter().all(|pixel| *pixel == [1, 1, 1, 1]),
        "rows {top}..{} of the pin's bitmap are the pin's least claim on the point, so f3d's own \
         window — which the host draws and this window stands over — is what the band shows, not \
         the stand-in frame composited over it",
        top + rows
    );
}

#[test]
fn deferred_preview_hide_lifecycle_on_hover_to_pin() {
    let _room = the_room_to_itself();
    let standing = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    let preview = unsafe {
        a_window_of_the_suite(
            WS_EX_LAYERED | WS_EX_TOOLWINDOW | WS_EX_TOPMOST | WS_EX_NOACTIVATE,
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 200, NOWHERE + 120),
        )
    };
    let prev_preview = PREVIEW_HWND.swap(preview.0 as isize, Ordering::SeqCst);
    pin_lifecycle::cancel_deferred_preview_hide();
    // Hover's layered surface is returned when the deferred hide fires (`forget_layered_surface`); stood
    // up here so its release is measured.
    assert!(ensure_layered_surface(preview.0 as isize, 64, 48).is_some());

    let film = StandingFilm::new();
    unsafe { show_pinned_window(film.pin_hwnd) };

    assert!(
        pin_lifecycle::is_deferred_preview_hide_pending(),
        "hover->pin schedules a 1-frame deferred hide instead of hiding synchronously"
    );
    assert!(
        unsafe { IsWindowVisible(preview) }.as_bool(),
        "PREVIEW_HWND remains visible for 1 frame so DWM commits REAL_PIN_HWND first"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(preview) },
        "PREVIEW_HWND drops topmost when pin is non-topmost during the 1-frame handoff"
    );
    assert!(
        unsafe { stands_over(film.pin_hwnd, preview) },
        "pin stands above PREVIEW_HWND during the 1-frame handoff"
    );

    let now = Instant::now();
    let rem = pin_lifecycle::deferred_preview_hide_remaining_ms(now)
        .expect("remaining ms reported for idle wake cap");
    assert!(
        (1..=FRAME_WAIT_MS).contains(&rem),
        "remaining wait {rem}ms should be within 1..={FRAME_WAIT_MS}ms"
    );
    assert!(
        !pin_lifecycle::poll_deferred_preview_hide(now),
        "poll before deadline must not hide early"
    );
    assert!(
        unsafe { IsWindowVisible(preview) }.as_bool(),
        "PREVIEW_HWND stays visible before deadline"
    );

    let after = now + pin_lifecycle::DEFERRED_PREVIEW_HIDE_DELAY + Duration::from_millis(1);
    assert!(
        pin_lifecycle::poll_deferred_preview_hide(after),
        "poll at/after deadline fires the deferred hide"
    );
    assert!(
        !pin_lifecycle::is_deferred_preview_hide_pending(),
        "pending flag clears once deferred hide fires"
    );
    assert!(
        !unsafe { IsWindowVisible(preview) }.as_bool(),
        "PREVIEW_HWND is hidden after 1-frame deadline elapses"
    );
    assert!(
        layered_surface_dc(preview.0 as isize).is_none(),
        "and the hover's layered surface is given back once the pin stands in its own window"
    );

    drop(film);
    PREVIEW_HWND.store(prev_preview, Ordering::SeqCst);
    unsafe { put_away_a_window_of_the_suite(preview) };
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = standing;
    }
}

#[test]
fn deferred_preview_hide_cancelled_on_reuse_and_flushed_on_teardown() {
    let _room = the_room_to_itself();
    let preview = unsafe {
        a_window_of_the_suite(
            WS_EX_TOOLWINDOW | WS_EX_TOPMOST | WS_EX_NOACTIVATE,
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 160, NOWHERE + 100),
        )
    };
    let pin = unsafe {
        a_window_of_the_suite(
            WS_EX_NOACTIVATE,
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 160, NOWHERE + 100),
        )
    };

    let t0 = Instant::now();
    unsafe { pin_lifecycle::schedule_deferred_preview_hide_at(preview, pin, t0) };
    assert!(pin_lifecycle::is_deferred_preview_hide_pending());

    // Reuse of PREVIEW_HWND cancels the stale timer (`pin_lifecycle::cancel_deferred_preview_hide`).
    pin_lifecycle::cancel_deferred_preview_hide();
    assert!(!pin_lifecycle::is_deferred_preview_hide_pending());
    assert!(
        !pin_lifecycle::poll_deferred_preview_hide(
            t0 + pin_lifecycle::DEFERRED_PREVIEW_HIDE_DELAY + Duration::from_millis(5)
        ),
        "cancelled deferred hide must never fire later"
    );
    assert!(
        unsafe { IsWindowVisible(preview) }.as_bool(),
        "reused PREVIEW_HWND stays visible after cancellation"
    );

    // Teardown/hide flushes a pending hide immediately (`pin_lifecycle::flush_deferred_preview_hide`).
    unsafe { pin_lifecycle::schedule_deferred_preview_hide_at(preview, pin, t0) };
    assert!(pin_lifecycle::is_deferred_preview_hide_pending());
    pin_lifecycle::flush_deferred_preview_hide();
    assert!(!pin_lifecycle::is_deferred_preview_hide_pending());
    assert!(
        !unsafe { IsWindowVisible(preview) }.as_bool(),
        "flush hides PREVIEW_HWND immediately"
    );

    unsafe {
        put_away_a_window_of_the_suite(preview);
        put_away_a_window_of_the_suite(pin);
    }
}

#[test]
fn atomic_host_and_pin_promotion_and_band_placement() {
    let _room = the_room_to_itself();
    let standing = pin_always_on_top();

    for always_on_top in [true, false] {
        if let Ok(mut config) = CONFIG.lock() {
            config.pin_always_on_top = always_on_top;
        }
        let film = StandingFilm::new();
        unsafe { show_pinned_window(film.pin_hwnd) };
        let host = pin_film_host::film_host().expect("film host");
        let pin = film.pin_hwnd;
        unsafe { pin_film_host::set_the_pin_film_host_visible(true) };

        let target = if always_on_top {
            HWND_TOPMOST
        } else {
            HWND_NOTOPMOST
        };
        unsafe { pin_film_host::place_the_pin_in_the_band(pin, target) };

        assert_eq!(
            unsafe { window_holds_the_topmost_band(host) },
            always_on_top,
            "host topmost state matches Always On Top = {always_on_top}"
        );
        assert_eq!(
            unsafe { window_holds_the_topmost_band(pin) },
            always_on_top,
            "pin topmost state matches Always On Top = {always_on_top}"
        );
        assert!(
            unsafe { stands_over(pin, host) },
            "pin stays immediately above host after atomic band placement (aot={always_on_top})"
        );

        if !always_on_top {
            let cover = unsafe {
                a_window_of_the_suite(
                    WINDOW_EX_STYLE::default(),
                    w!("STATIC"),
                    WS_POPUP,
                    (NOWHERE, NOWHERE, NOWHERE + 200, NOWHERE + 120),
                )
            };
            unsafe { pin_film_host::place_the_pin_in_the_band(pin, cover) };
            assert!(
                unsafe { stands_over(cover, pin) } && unsafe { stands_over(pin, host) },
                "atomic placement behind cover keeps cover > pin > host"
            );
            unsafe { put_away_a_window_of_the_suite(cover) };
        }

        drop(film);
    }

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = standing;
    }
}
