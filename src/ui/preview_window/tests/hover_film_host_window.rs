//! The top-level host a hovered film or model is drawn in before a pin takes it over: taken up only
//! where Pin Mode is on and the hover is hostable (`the_hover_film_is_kept_in_a_host`), placed at
//! the hover's own box, revealed only once the Shell has composed the adopted source in it
//! (`the_hover_picture_is_ready`), and destroyed on every hover end (`take_down_the_hover_film_host`).
//!
//! No real player is begun here (`video_playback::spawn_player` notes the command in tests); every
//! window is a suite window off every display (`src/ui/preview_window/tests.rs::a_window_of_the_suite`).

use super::*;
use windows::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled;
use windows::Win32::UI::WindowsAndMessaging::{
    IsWindowVisible, GWL_EXSTYLE, GWL_STYLE, WINDOW_EX_STYLE, WS_CHILD, WS_CLIPCHILDREN,
    WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_EX_TOPMOST, WS_EX_TRANSPARENT, WS_MINIMIZEBOX, WS_POPUP,
    WS_SYSMENU,
};

const NOWHERE: i32 = -32000;

/// Hover globals stood for one test and restored in `Drop`: `CONFIG.pin_enabled` (the switch
/// `the_hover_film_is_kept_in_a_host` reads), the mpv/ffplay/video-engine stands, `VIDEO_PID`,
/// `VIDEO_HWND` and `CURRENT_MEDIA`; `new` also takes down any hover film host left standing.
struct HoverHostStand {
    pin_enabled: bool,
    previous_pid: u32,
    previous_hwnd: isize,
    previous_media: Option<MediaData>,
}

impl HoverHostStand {
    fn new(pin_enabled: bool) -> HoverHostStand {
        let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
        let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
        let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
        let pin_enabled_before = CONFIG
            .lock()
            .map(|config| config.pin_enabled)
            .unwrap_or(true);
        if let Ok(mut config) = CONFIG.lock() {
            config.pin_enabled = pin_enabled;
        }
        // A host left by a test that failed before its guard ran is a dead handle by now.
        unsafe { hover_film_host::take_down_the_hover_film_host() };
        stand_mpv_in(Some(true));
        stand_ffplay_in(Some(false));
        stand_video_engine_in(Some((VideoEngine::Mpv, true)));
        HoverHostStand {
            pin_enabled: pin_enabled_before,
            previous_pid,
            previous_hwnd,
            previous_media,
        }
    }
}

impl Drop for HoverHostStand {
    fn drop(&mut self) {
        unsafe { hover_film_host::take_down_the_hover_film_host() };
        if let Ok(mut config) = CONFIG.lock() {
            config.pin_enabled = self.pin_enabled;
        }
        stand_mpv_in(None);
        stand_ffplay_in(None);
        stand_video_engine_in(None);
        VIDEO_PID.store(self.previous_pid, Ordering::SeqCst);
        VIDEO_HWND.store(self.previous_hwnd, Ordering::SeqCst);
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = self.previous_media.take();
        }
    }
}

fn a_film() -> PathBuf {
    PathBuf::from("a-hovered-film.mkv")
}

fn video_media() -> MediaData {
    let mut media = create_loading_media(16, 16);
    media.media_type = MediaType::Video;
    media
}

fn window_rect(hwnd: HWND) -> (i32, i32, i32, i32) {
    let mut rect = RECT::default();
    unsafe { GetWindowRect(hwnd, &mut rect) }.expect("a window's rectangle");
    (rect.left, rect.top, rect.right, rect.bottom)
}

/// A player's own window (a suite window, parked off every display and composited as nothing)
/// adopted as the hover host's source (`pin_film_thumbnail::adopt_the_source`) and handed over
/// (`hand_the_picture_over`) so `the_hover_player_is_drawing` answers true; the caller destroys it.
/// Adoption (not just `note_the_source`) is what makes the source a picture: a recorded source is a
/// registration the Shell has composed nothing in, and the host must not be shown on it
/// (`src/ui/preview_window/pin_film_thumbnail.rs::the_picture_is_composed_in`).
unsafe fn a_source_of_the_host(pid: u32) -> HWND {
    let source = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 180),
        )
    };
    let host = hover_film_host::hover_film_host().expect("the hover's host to adopt into");
    unsafe { pin_film_thumbnail::adopt_the_source(source, pid, host) };
    // The adoption makes the registration; `hand_the_picture_over` is the monitor pass that answers
    // "has drawn" (`the_source_drew`), which the host's show waits on apart from the registration
    // itself (`pin_film_thumbnail::the_picture_is_composed_in`).
    pin_film_thumbnail::hand_the_picture_over(host);
    source
}

/// With Pin Mode on, an mpv `.mkv` hover is kept in the app's top-level host
/// (`the_hover_film_is_kept_in_a_host`): mpv still launches its own `--geometry` window (no `--wid`;
/// the host is only a DWM-thumbnail destination), the host sits at the hover's box, and ending the
/// player takes it down. With Pin Mode off no host is made and the player is not begun in one.
#[test]
fn an_mpv_hover_is_begun_in_a_host_with_pin_mode_on_and_top_level_with_it_off() {
    let _room = the_room_to_itself();

    {
        let _stand = HoverHostStand::new(true);
        let path = a_film();
        assert!(
            hover_film_host::the_hover_film_is_kept_in_a_host(&path),
            "a film mpv plays, with Pin Mode on, is the route the host is for"
        );

        let process =
            start_hover_video_playback(&path, 100, 120, 320, 180, 0.0, false, 0, None, None)
                .expect("a noted player");
        let pid = process.id();
        assert!(
            hover_film_host::the_hover_player_was_begun_in_the_host(pid),
            "the player is begun into the hover's host"
        );
        let host = hover_film_host::hover_film_host().expect("the hover's own host");
        let style = unsafe { GetWindowLongPtrW(host, GWL_STYLE) };
        let ex = unsafe { GetWindowLongPtrW(host, GWL_EXSTYLE) };
        assert_ne!(
            style & WS_POPUP.0 as isize,
            0,
            "the host is a top-level popup"
        );
        assert_ne!(
            style & WS_CLIPCHILDREN.0 as isize,
            0,
            "and is clipped around its children, so its own black brush can never erase over the film"
        );
        assert_eq!(
            style & WS_CHILD.0 as isize,
            0,
            "and not a child of anything"
        );
        assert_eq!(
            style & (WS_SYSMENU | WS_MINIMIZEBOX).0 as isize,
            0,
            "and no system menu: a window without one is given a taskbar button with no icon on \
             it, and a hover's host wears no button of anyone's — it is a pin's host that gets the \
             two words, and only once it is one (see `pin_taskbar::stand_in_style`)"
        );
        for bit in [
            WS_EX_TOOLWINDOW,
            WS_EX_NOACTIVATE,
            WS_EX_TOPMOST,
            WS_EX_TRANSPARENT,
        ] {
            assert_ne!(
                ex & bit.0 as isize,
                0,
                "the host wears the hover's own bits: {bit:?}"
            );
        }
        assert!(
            !unsafe { IsWindowEnabled(host) }.as_bool(),
            "a disabled host takes no press"
        );
        assert!(
            !unsafe { IsWindowVisible(host) }.as_bool(),
            "and is off the screen until the player draws into it"
        );
        assert_eq!(
            window_rect(host),
            (100, 120, 420, 300),
            "the host is placed at the hover's own box rather than mpv's geometry"
        );
        assert!(
            !hover_film_host::the_hover_player_is_drawing(pid),
            "a player just begun has no source adopted for the host yet"
        );
        assert_eq!(
            video_window_for(pid),
            None,
            "and so has no window of the desktop's for the top-level roads"
        );

        let mut media = video_media();
        media.video_process = Some(process);
        stop_video_playback(&mut media);
        assert!(
            hover_film_host::hover_film_host().is_none(),
            "the hover ending takes its host with it"
        );
    }

    {
        let _stand = HoverHostStand::new(false);
        let path = a_film();
        assert!(
            !hover_film_host::the_hover_film_is_kept_in_a_host(&path),
            "with Pin Mode off the hover is begun the way it always was"
        );
        let process =
            start_hover_video_playback(&path, 100, 120, 320, 180, 0.0, false, 0, None, None)
                .expect("a noted player");
        assert!(
            hover_film_host::hover_film_host().is_none(),
            "and no host stands for it"
        );
        assert!(
            !hover_film_host::the_hover_player_was_begun_in_the_host(process.id()),
            "the player is a window of the desktop's"
        );
    }
}

/// The host follows the hover's box (`place_the_hover_film_host`), stays hidden until the composed
/// picture is in it (`reveal_the_hover_film_host`), and answers `the_players_window_is_up` /
/// `video_window_for` from the adopted source; a source put away stops both.
#[test]
fn the_hover_host_follows_the_box_and_answers_for_the_players_window() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let pid = unsafe { GetCurrentProcessId() };

    let host = unsafe {
        hover_film_host::take_up_the_hover_film_host((
            NOWHERE,
            NOWHERE,
            NOWHERE + 320,
            NOWHERE + 180,
        ))
    }
    .expect("the hover's host");
    assert_eq!(
        window_rect(host),
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 180),
        "the host is made at the hover's box"
    );

    unsafe {
        hover_film_host::place_the_hover_film_host((
            NOWHERE,
            NOWHERE + 40,
            NOWHERE + 640,
            NOWHERE + 400,
        ))
    };
    assert_eq!(
        window_rect(host),
        (NOWHERE, NOWHERE + 40, NOWHERE + 640, NOWHERE + 400),
        "and follows it on a move or a relayout"
    );

    hover_film_host::note_hover_film_host_player(pid, &a_film());
    assert!(
        !hover_film_host::the_hover_player_is_drawing(pid),
        "recording the player is not a picture"
    );
    assert!(
        !pin_film_host::the_players_window_is_up(pid),
        "so the start wait goes on"
    );

    let source = unsafe { a_source_of_the_host(pid) };
    assert!(
        hover_film_host::the_hover_player_is_drawing(pid),
        "the source the Shell draws into the host is the player drawing"
    );
    assert_eq!(
        video_window_for(pid),
        Some(source),
        "and it is the player's window for the roads that ask by pid"
    );
    assert!(pin_film_host::the_players_window_is_up(pid));

    unsafe {
        hover_film_host::reveal_the_hover_film_host(
            pid,
            (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 180),
        )
    };
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool(),
        "the first frame reveals the host"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
    assert!(
        !pin_film_host::the_players_window_is_up(pid),
        "and a player whose window is gone is a window that is not up"
    );
}

/// UNIT: the loop's hover video box is `(x, y, width, height)`; window placements take a
/// `ScreenRegion` `(left, top, right, bottom)`. `the_hover_box_as_a_region` is the one conversion:
/// a `(x, y, 320, 180)` box reveals the host at `(x, y, x + w, y + h)`, never the raw box read as a
/// region (a wrong-size frame).
#[test]
fn the_loops_hover_box_reveals_the_host_at_the_hovers_own_size() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let pid = unsafe { GetCurrentProcessId() };
    let path = a_film();

    let box_ = (NOWHERE, NOWHERE + 40, 320, 180);
    let host = unsafe { hover_film_host::take_up_the_hover_film_host((0, 0, 1, 1)) }
        .expect("the hover's host");
    hover_film_host::note_hover_film_host_player(pid, &path);
    let source = unsafe { a_source_of_the_host(pid) };

    unsafe {
        hover_film_host::reveal_the_hover_film_host(
            pid,
            hover_film_host::the_hover_box_as_a_region(box_),
        )
    };

    assert_eq!(
        window_rect(host),
        (box_.0, box_.1, box_.0 + box_.2, box_.1 + box_.3),
        "the first reveal is the hover's own size and aspect"
    );
    assert_ne!(
        window_rect(host),
        (box_.0, box_.1, box_.2, box_.3),
        "and not the box's numbers read as a region, which is the wrong size"
    );
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool(),
        "the host is up once the player is drawing"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A hosted hover's visible preview surface is the hover host: `requests::preview_screen_rect`
/// checks `hover_film_host::hover_film_host()` ahead of `PREVIEW_HWND`/`VIDEO_HWND`, and a pin key
/// over it (`pin_lifecycle::pin_what_is_on_screen`) takes that host's rect up with `arriving: true`.
#[test]
fn a_visible_hover_host_is_the_rect_a_pin_takes_up() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let pid = unsafe { GetCurrentProcessId() };
    let path = a_film();

    let box_ = (NOWHERE, NOWHERE + 80, 320, 180);
    let host = unsafe {
        hover_film_host::take_up_the_hover_film_host(hover_film_host::the_hover_box_as_a_region(
            box_,
        ))
    }
    .expect("the hover's host");
    hover_film_host::note_hover_film_host_player(pid, &path);
    let source = unsafe { a_source_of_the_host(pid) };
    VIDEO_PID.store(pid, Ordering::SeqCst);
    VIDEO_HWND.store(0, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video_media());
    }

    unsafe {
        hover_film_host::reveal_the_hover_film_host(
            pid,
            hover_film_host::the_hover_box_as_a_region(box_),
        )
    };
    let host_rect = window_rect(host);

    assert_eq!(
        preview_screen_rect(),
        Some(host_rect),
        "the hover's host is the preview surface on screen"
    );

    let show = PreviewMessage::Show(path.clone(), 0, 0, None);
    match pin_what_is_on_screen(&Some(show), None, false) {
        Some(PreviewMessage::Pin {
            path: pinned,
            rect,
            arriving,
        }) => {
            assert_eq!(pinned, path, "the pin takes up the file that is on screen");
            assert_eq!(rect, host_rect, "and the box the hover's host is in");
            assert!(
                arriving,
                "and it is the pin arriving rather than a file stepping onto one: no pin is up \
                 yet, which is what the loop reads the request in (see \
                 `the_pin_takes_the_file_up`)"
            );
        }
        _ => panic!("the pin key takes the hover's box up rather than finding nothing"),
    }

    unsafe { put_away_a_window_of_the_suite(source) };
}

/// Owner-aware teardown (`take_down_the_hover_film_host_if_it_held`): `kill_player_process` of any
/// pid but the host's recorded player leaves the host standing; a new hover player reuses the same
/// host and becomes its owner (`note_hover_film_host_player`); killing that owner destroys the host.
#[test]
fn the_hover_host_goes_down_only_with_the_player_it_holds() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let path = a_film();

    let first = start_hover_video_playback(&path, 0, 0, 320, 180, 0.0, false, 0, None, None)
        .expect("a noted player");
    let first_pid = first.id();
    let host = hover_film_host::hover_film_host().expect("the hover's host");

    // Another pid ending: no reason to take this host down.
    let mut other = video_media();
    other.video_process = Some(PlayerProcess::Noted(first_pid.wrapping_sub(4)));
    kill_player_process(&mut other);
    assert_eq!(
        hover_film_host::hover_film_host(),
        Some(host),
        "a player the host does not hold leaves it standing"
    );

    // The next hover player is begun into the same host and becomes its owner.
    let second = start_hover_video_playback(&path, 0, 0, 320, 180, 0.0, false, 0, None, None)
        .expect("a noted player");
    assert_eq!(
        hover_film_host::hover_film_host(),
        Some(host),
        "a hover that replaces another reuses its host rather than making a second"
    );
    assert!(hover_film_host::the_hover_player_was_begun_in_the_host(
        second.id()
    ));

    // The older player is no longer the host's, so ending it changes nothing.
    let mut old = video_media();
    old.video_process = Some(first);
    kill_player_process(&mut old);
    assert_eq!(hover_film_host::hover_film_host(), Some(host));

    let mut current = video_media();
    current.video_process = Some(second);
    kill_player_process(&mut current);
    assert!(
        hover_film_host::hover_film_host().is_none(),
        "the player the host holds takes it down with it"
    );
}

/// An FFmpeg video hover is kept in the app's top-level host while Pin Mode is on, exactly as mpv's
/// is: ffplay makes its own window and the host shows it through the Shell's thumbnail, so a pin can
/// promote the running host/player without a second launch. A sound, the media-engine video and a
/// picture keep their own routes (`the_hover_film_is_kept_in_a_host`).
#[test]
fn an_ffplay_video_hover_is_kept_in_a_host_and_an_audio_hover_is_not() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let path = a_film();

    {
        stand_ffplay_in(Some(true));
        stand_mpv_in(Some(false));
        assert!(
            hover_film_host::the_hover_film_is_kept_in_a_host(&path),
            "an FFmpeg film with Pin Mode on is kept where a pin can take it up"
        );
        let process = start_hover_video_playback(&path, 0, 0, 320, 180, 0.0, false, 0, None, None)
            .expect("a noted ffplay");
        assert!(
            hover_film_host::the_hover_player_was_begun_in_the_host(process.id()),
            "and the player is recorded against the host, before it has a window to adopt"
        );
        assert!(
            hover_film_host::hover_film_host().is_some(),
            "the host stands for it"
        );
    }

    {
        let _stand = HoverHostStand::new(false);
        stand_ffplay_in(Some(true));
        stand_mpv_in(Some(false));
        assert!(
            !hover_film_host::the_hover_film_is_kept_in_a_host(&path),
            "with Pin Mode off an FFmpeg hover keeps its own window of the desktop's"
        );
        let process = start_hover_video_playback(&path, 0, 0, 320, 180, 0.0, false, 0, None, None)
            .expect("a noted ffplay");
        assert!(
            hover_film_host::hover_film_host().is_none(),
            "and no host is made for it"
        );
        assert!(!hover_film_host::the_hover_player_was_begun_in_the_host(
            process.id()
        ));
    }

    // A sound plays through FFmpeg too, but take-up gates on the media on screen
    // (`the_hover_film_to_adopt`), so an audio hover is never adopted into a film's pin.
    let _stand = HoverHostStand::new(true);
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    let pid = unsafe { GetCurrentProcessId() };
    let host = unsafe { hover_film_host::take_up_the_hover_film_host((0, 0, 320, 180)) }
        .expect("a host standing for an FFmpeg player");
    // GOTCHA: the take-up places the host at (0, 0, 320, 180) on the desktop; alpha-0 it
    // (`keep_a_window_of_the_suite_unseen`) so a shown host cannot paint a black rectangle over the
    // desktop.
    unsafe { keep_a_window_of_the_suite_unseen(host) };
    hover_film_host::note_hover_film_host_player(pid, &path);
    let source = unsafe { a_source_of_the_host(pid) };
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        let mut sound = video_media();
        sound.media_type = MediaType::Audio;
        *media = Some(sound);
    }
    assert!(
        hover_film_host::the_hover_film_to_adopt(&path).is_none(),
        "an audio hover is never taken up into a film's pin"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
}

/// Every FFmpeg launch, hosted or top-level, asks for the composed D3D9 renderer
/// (`SDL_RENDER_DRIVER = video_playback::the_renderer_asked_for(None)` = `direct3d`: a blt-model
/// present the desktop compositor copies, with no flippable swapchain for adaptive sync to follow),
/// vsync off (`SDL_RENDER_VSYNC=0`), and `-noborder` (window box == client rect, the rectangle the
/// thumbnail crop is cut from).
#[test]
fn every_hover_ffplay_launch_asks_for_the_composed_renderer_and_vsync_off() {
    let _room = the_room_to_itself();
    let path = a_film();

    {
        let _stand = HoverHostStand::new(true);
        stand_ffplay_in(Some(true));
        stand_mpv_in(Some(false));
        let _ = start_hover_video_playback(&path, 0, 0, 320, 180, 0.0, false, 0, None, None)
            .expect("a noted ffplay");
        let launched = take_last_spawned_command().expect("the hosted hover launch");
        assert!(
            launched.args.iter().any(|arg| arg == "-noborder"),
            "a hosted hover is borderless: the source is never sized under the Shell"
        );
        let composed = video_playback::the_renderer_asked_for(None);
        assert!(
            launched.env.iter().any(|(key, value)| {
                key.eq_ignore_ascii_case("SDL_RENDER_DRIVER")
                    && value.as_deref() == Some(composed.as_str())
            }),
            "and asks for the composed renderer, the one the panel's rate is not driven by"
        );
        assert!(
            launched.env.iter().any(|(key, value)| {
                key.eq_ignore_ascii_case("SDL_RENDER_VSYNC") && value.as_deref() == Some("0")
            }),
            "with vsync off, so its own frames pace it rather than the panel's blank"
        );
    }

    {
        let _stand = HoverHostStand::new(false);
        stand_ffplay_in(Some(true));
        stand_mpv_in(Some(false));
        let _ = start_hover_video_playback(&path, 0, 0, 320, 180, 0.0, false, 0, None, None)
            .expect("a noted ffplay");
        let hovered = take_last_spawned_command().expect("the top-level hover launch");
        assert!(
            hovered.args.iter().any(|arg| arg == "-noborder"),
            "an unhosted hover keeps the borderless window it always had"
        );
        let composed = video_playback::the_renderer_asked_for(None);
        assert!(
            hovered.env.iter().any(|(key, value)| {
                key.eq_ignore_ascii_case("SDL_RENDER_DRIVER")
                    && value.as_deref() == Some(composed.as_str())
            }),
            "and the composed renderer, exactly as the hosted launch is given"
        );
        assert!(
            hovered.env.iter().any(|(key, value)| {
                key.eq_ignore_ascii_case("SDL_RENDER_VSYNC") && value.as_deref() == Some("0")
            }),
            "with vsync off as well, which is the plain hover's measured present"
        );
    }
}

/// A hover's mpv launch gets the one `--focus-on*` switch the installed build parses
/// (`video_launch::hover_focus_switch`: `--focus-on=never`, else `--focus-on-open=no`); a build
/// parsing neither gets no switch — an unknown option fails mpv's start. Support is stood in
/// (`video_launch::pretend_the_build_answers`), so this inspects the recorded argv only. The switch
/// is not hover-only: every `must_not_activate` launch and `mpv_resident` append it.
/// XREF: `src/ui/preview_window/video_launch.rs::hover_focus_switch`.
#[test]
fn a_hover_mpv_launch_asks_for_the_focus_switch_the_build_parses() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let path = a_film();

    video_launch::pretend_the_build_answers(video_launch::FocusOnSupport::Never);
    let process = start_hover_video_playback(&path, 0, 0, 320, 180, 0.0, false, 0, None, None)
        .expect("a noted mpv");
    let launched = take_last_spawned_command().expect("the hover's launch");
    assert!(
        launched.program.to_ascii_lowercase().contains("mpv"),
        "the hover is on the mpv road: {}",
        launched.program
    );
    assert_eq!(
        launched
            .args
            .iter()
            .filter(|arg| arg.as_str() == "--focus-on=never")
            .count(),
        1,
        "a hover's mpv is told not to focus, once: {:?}",
        launched.args
    );
    assert_eq!(
        ffplay_window::the_player_awaiting_its_show(Instant::now()).map(|(pid, _)| pid),
        Some(process.id()),
        "and its window is handed to the monitor to be styled before it is shown"
    );

    video_launch::pretend_the_build_answers(video_launch::FocusOnSupport::Neither);
    ffplay_window::forget_the_player_awaiting_its_show();
    let _ = start_hover_video_playback(&path, 0, 0, 320, 180, 0.0, false, 0, None, None)
        .expect("a noted mpv");
    let launched = take_last_spawned_command().expect("the hover's launch");
    assert!(
        !launched
            .args
            .iter()
            .any(|arg| arg.starts_with("--focus-on")),
        "a build that parses neither spelling gets the command line this app always had: {:?}",
        launched.args
    );
    ffplay_window::forget_the_player_awaiting_its_show();
}

/// A hover that ends without a pin ends its FFmpeg player (`kill_player_process`): the host it owned
/// is destroyed (`take_down_the_hover_film_host_if_it_held`), not left as a black rectangle, and
/// only the player the host holds can do it.
#[test]
fn hover_end_takes_the_ffplay_host_down() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    let path = a_film();

    let process = start_hover_video_playback(&path, 0, 0, 320, 180, 0.0, false, 0, None, None)
        .expect("a noted ffplay");
    let host = hover_film_host::hover_film_host().expect("the hover's host");

    let mut media = video_media();
    media.video_process = Some(process);
    kill_player_process(&mut media);

    assert!(
        hover_film_host::hover_film_host().is_none(),
        "the host goes down with the player it held"
    );
    assert!(
        !unsafe { IsWindow(host) }.as_bool(),
        "and its window is destroyed rather than left as a black rectangle"
    );
}

/// A hover's FFmpeg player is shown without activation (`SDL_WINDOW_NO_ACTIVATION_WHEN_SHOWN=1` in
/// the child's environment), keeping the foreground on the listing the hover came from.
/// WHY not the show style: ffplay's SDL window ignores `STARTUPINFO.wShowWindow` —
/// `SW_SHOWNOACTIVATE` still comes up activated (measured, `GetWindowPlacement().showCmd` 1) — and
/// honours this hint instead. XREF: `src/ui/preview_window/video_playback.rs::start_video_playback_where`.
#[test]
fn a_hover_ffplay_launch_is_shown_without_activation() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));

    let _ = start_hover_video_playback(&a_film(), 0, 0, 320, 180, 0.0, false, 0, None, None)
        .expect("a noted ffplay");
    let launched = take_last_spawned_command().expect("the hover's launch");
    assert!(
        launched.env.iter().any(|(key, value)| {
            key.eq_ignore_ascii_case("SDL_WINDOW_NO_ACTIVATION_WHEN_SHOWN")
                && value.as_deref() == Some("1")
        }),
        "a hover's window is shown unactivated, so nothing of Explorer's is taken from it"
    );
}

/// A hosted hover gets exactly one top-level relaunch:
/// `video_playback::the_hover_host_fallback_is_owed` is `hosted && !fell_back && alive`, and
/// `restart_hover_video_without_a_host` launches with `allow_the_hover_host = false`, so the
/// relaunched player is not in a host and a second failure has nothing left to try.
#[test]
fn a_hosted_hover_that_never_draws_falls_back_once_without_a_host() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);

    assert!(the_hover_host_fallback_is_owed(true, false, true));
    assert!(
        !the_hover_host_fallback_is_owed(true, true, true),
        "the fallback is spent once"
    );
    assert!(
        !the_hover_host_fallback_is_owed(false, false, true),
        "a top-level player has no host to fall back from"
    );
    assert!(
        !the_hover_host_fallback_is_owed(true, false, false),
        "and a dead player is abandoned rather than relaunched"
    );

    let path = a_film();
    let host = unsafe { hover_film_host::take_up_the_hover_film_host((0, 0, 320, 180)) }
        .expect("the host the first player was begun in");
    // GOTCHA: the take-up places the host at (0, 0, 320, 180) on the desktop; alpha-0 it
    // (`keep_a_window_of_the_suite_unseen`) so a shown host cannot paint a black rectangle.
    unsafe { keep_a_window_of_the_suite_unseen(host) };
    let process = restart_hover_video_without_a_host(&path, 0, 0, 320, 180, 0.0, false, 0, None)
        .expect("a noted player");
    assert!(
        !hover_film_host::the_hover_player_was_begun_in_the_host(process.id()),
        "the fallback launch is an ordinary top-level one"
    );
}

/// The hover host is shown on the composed picture, not on the window: a source only recorded
/// (`pin_film_thumbnail::note_the_source`) makes `the_hover_player_is_drawing` true but
/// `the_hover_picture_is_ready` false, so `reveal_the_hover_film_host` refuses (an empty host is its
/// own black erase). Adoption + `hand_the_picture_over` open the gate (`pin_film_thumbnail`).
#[test]
fn the_host_is_shown_on_a_composed_picture_and_never_on_a_window_that_exists() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let pid = unsafe { GetCurrentProcessId() };
    let path = a_film();
    let box_ = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 180);

    let host = unsafe { hover_film_host::take_up_the_hover_film_host(box_) }.expect("the host");
    hover_film_host::note_hover_film_host_player(pid, &path);
    let source = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 180),
        )
    };
    pin_film_thumbnail::note_the_source(source, pid);

    assert!(
        hover_film_host::the_hover_player_is_drawing(pid),
        "the player's own window is up, which is all a window can say"
    );
    assert!(
        !hover_film_host::the_hover_picture_is_ready(pid),
        "and nothing of it is composed in the host"
    );
    assert!(
        !unsafe { hover_film_host::reveal_the_hover_film_host(pid, box_) },
        "so the reveal is refused rather than the host being shown empty"
    );
    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool(),
        "and the spinner is what stays on the screen"
    );

    // Adoption makes the source the registration the Shell draws; `hand_the_picture_over` is the
    // monitor pass that records it has drawn (`the_source_drew`), opening the composed gate.
    unsafe { pin_film_thumbnail::adopt_the_source(source, pid, host) };
    pin_film_thumbnail::hand_the_picture_over(host);
    assert!(
        unsafe { hover_film_host::reveal_the_hover_film_host(pid, box_) },
        "once the source has drawn into the registration the host is the picture"
    );
    assert!(unsafe { IsWindowVisible(host) }.as_bool());

    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A model hovered once keeps its f3d viewer warm: `keep_a_model_warm` (from `kill_player_process`)
/// hides the host and keeps the process and registration, so the next hover of the same file
/// re-shows the same host (`the_warm_model_is_back`) with no launch; `take_the_hover_down` clears the
/// hover's film path/box while the model stays warm, and letting the engine go takes the host down.
/// XREF: `src/ui/preview_window/hover_film_host.rs::keep_a_model_warm`.
#[test]
fn a_model_is_kept_warm_and_a_repeat_hover_puts_the_same_host_back() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let pid = unsafe { GetCurrentProcessId() };
    let path = PathBuf::from("a-hovered-model.glb");
    let box_ = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 180);
    let moved = (NOWHERE, NOWHERE + 40, NOWHERE + 400, NOWHERE + 260);

    let host = unsafe { hover_film_host::take_up_the_hover_film_host(box_) }.expect("the host");
    hover_film_host::note_hover_film_host_player(pid, &path);
    let source = unsafe { a_source_of_the_host(pid) };
    assert!(unsafe { hover_film_host::reveal_the_hover_film_host(pid, box_) });
    VIDEO_PID.store(pid, Ordering::SeqCst);

    let mut media = video_media();
    media.media_type = MediaType::Model;
    media.video_process = Some(PlayerProcess::Noted(pid));
    kill_player_process(&mut media);

    assert!(
        hover_film_host::a_model_is_kept_warm(),
        "a model's viewer is kept rather than ended"
    );
    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool(),
        "off the screen the moment the hover goes"
    );
    assert!(
        unsafe { IsWindow(host) }.as_bool(),
        "and still a window, with the registration the Shell draws through"
    );

    // The road the run measured, replayed: the hover's own record of the player is gone
    // (`current_video_path` is nothing here, as it is after the hover's take-down), so the warm file
    // is the only fact left; `should_start_a_hover_player` asks it and answers no launch.
    assert!(
        hover_film_host::the_warm_model_holds(&path),
        "the record is found by the file, which is the one thing the hide left standing"
    );
    assert!(
        !hover_film_host::should_start_a_hover_player(&path, None, false),
        "the same file shown again begins no second f3d, whatever the hover's own record says"
    );
    assert!(
        hover_film_host::should_start_a_hover_player(
            &PathBuf::from("another-model.glb"),
            None,
            false
        ),
        "and a file no viewer is kept for is begun as it always was"
    );

    // `take_the_hover_down` clears the hover's film path and box even when the model stays warm: a
    // stale `current_video_path` would keep the empty-screen gate and idle release waiting for a
    // frame that is not coming (`pin_lifecycle::take_the_hover_down`).
    let hover = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 180),
        )
    };
    let mut hover_path = Some(path.clone());
    let mut hover_pos = (NOWHERE, NOWHERE, 320, 180);
    unsafe { pin_lifecycle::take_the_hover_down(hover, &mut hover_path, &mut hover_pos) };
    assert_eq!(
        hover_path, None,
        "the hover's film path is cleared even though the model is kept warm"
    );
    assert_eq!(hover_pos, (0, 0, 0, 0), "and so is the box it stood at");
    assert!(
        hover_film_host::a_model_is_kept_warm(),
        "the kept model stays warm through the hover's take-down"
    );
    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool(),
        "and the kept host comes off the screen with the hover that showed it"
    );
    unsafe { put_away_a_window_of_the_suite(hover) };

    assert!(
        unsafe { hover_film_host::the_warm_model_is_back(&path, moved) },
        "the repeat hover is that same host, shown again"
    );
    assert!(unsafe { IsWindowVisible(host) }.as_bool());
    assert_eq!(
        window_rect(host),
        moved,
        "placed at the box the hover is at now"
    );

    unsafe { hover_film_host::take_down_the_hover_film_host() };
    assert!(
        !hover_film_host::a_model_is_kept_warm(),
        "the engine is let go with its host"
    );
    assert!(hover_film_host::hover_film_host().is_none());

    unsafe { put_away_a_window_of_the_suite(source) };
}

/// `Engine → F3D TTL` (`EngineIdle`) follows the shared rule `afk::engine_is_idle`: `Seconds(n)`
/// expires at `idle_for >= n` (`Seconds(0)` = `Never (0 seconds)`, lets go at once), `Indefinite`
/// never, and `Away` on either the run's away clock or `idle_for >= afk_timer_seconds`.
/// XREF: `src/config/config/setting_types.rs::EngineIdle`,
/// `src/app/afk.rs::engine_is_idle`.
#[test]
fn the_f3d_ttl_lets_a_kept_model_go_on_the_terms_every_other_engine_is_kept_by() {
    use crate::config::config::EngineIdle;

    let _room = the_room_to_itself();
    assert!(
        hover_film_host::the_warm_model_may_be_let_go(EngineIdle::Seconds(0), Duration::ZERO),
        "`Never (0 seconds)` is no kept engine at all"
    );
    assert!(
        !hover_film_host::the_warm_model_may_be_let_go(
            EngineIdle::Indefinite,
            Duration::from_secs(86_400)
        ),
        "`Indefinitely` keeps it for the rest of the run"
    );
    assert!(
        !hover_film_host::the_warm_model_may_be_let_go(
            EngineIdle::Seconds(30),
            Duration::from_secs(29)
        ),
        "a time keeps it that long"
    );
    assert!(
        hover_film_host::the_warm_model_may_be_let_go(
            EngineIdle::Seconds(30),
            Duration::from_secs(30)
        ),
        "and no longer"
    );

    let timer = CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap_or(crate::config::config::DEFAULT_AFK_TIMER_SECS);
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }
    crate::app::afk::note_activity();
    assert!(
        !hover_film_host::the_warm_model_may_be_let_go(
            EngineIdle::Away,
            Duration::from_secs(59)
        ),
        "while the user is present and the model has been off screen less than the timer, `Away` keeps it"
    );
    assert!(
        hover_film_host::the_warm_model_may_be_let_go(EngineIdle::Away, Duration::from_secs(60)),
        "and the model's own off-screen time reaching the away timer ends it"
    );
    crate::app::afk::note_activity_at_tick_ms(
        crate::app::seam::tick_millis().saturating_sub(60_000),
    );
    assert!(
        hover_film_host::the_warm_model_may_be_let_go(EngineIdle::Away, Duration::ZERO),
        "and the run going away ends it at once"
    );
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = timer;
    }
    crate::app::afk::reset_activity_for_test();
}

/// A kept model whose TTL has run out is let go on the tick that notices
/// (`hover_film_host::tick_the_warm_model` -> `let_go_of_the_warm_model`): the process and the host
/// window its registration is drawn through go together, so nothing is left standing.
#[test]
fn a_kept_model_is_let_go_on_the_tick_its_ttl_runs_out() {
    use crate::config::config::EngineIdle;

    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let pid = unsafe { GetCurrentProcessId() };
    let path = PathBuf::from("a-hovered-model.glb");

    let host = unsafe { hover_film_host::take_up_the_hover_film_host((0, 0, 320, 180)) }
        .expect("the host");
    hover_film_host::note_hover_film_host_player(pid, &path);
    let source = unsafe { a_source_of_the_host(pid) };
    VIDEO_PID.store(pid, Ordering::SeqCst);
    let mut media = video_media();
    media.media_type = MediaType::Model;
    media.video_process = Some(PlayerProcess::Noted(pid));
    kill_player_process(&mut media);
    assert!(hover_film_host::a_model_is_kept_warm());

    let before = CONFIG
        .lock()
        .map(|config| config.f3d_idle)
        .unwrap_or(EngineIdle::Away);
    if let Ok(mut config) = CONFIG.lock() {
        config.f3d_idle = EngineIdle::Seconds(0);
    }
    hover_film_host::tick_the_warm_model();
    if let Ok(mut config) = CONFIG.lock() {
        config.f3d_idle = before;
    }

    assert!(
        !hover_film_host::a_model_is_kept_warm(),
        "the viewer is ended on the tick its TTL has run out"
    );
    assert!(
        !unsafe { IsWindow(host) }.as_bool(),
        "and the host goes with it, registration and all"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
}

/// A warm model that is the hover's picture on screen is not let go by its TTL, however low the
/// setting is: `idle_since` is `None` while shown (`the_warm_model_is_back` clears it) and is
/// stamped again only when `hide_the_hover_film_host` takes it off screen, so the clock counts
/// off-screen time.
/// XREF: `src/ui/preview_window/hover_film_host.rs::tick_the_warm_model`.
#[test]
fn a_warm_model_on_screen_is_not_let_go_by_its_ttl_until_it_is_hidden_again() {
    use crate::config::config::EngineIdle;

    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let pid = unsafe { GetCurrentProcessId() };
    let path = PathBuf::from("a-hovered-model.glb");

    let host = unsafe { hover_film_host::take_up_the_hover_film_host((0, 0, 320, 180)) }
        .expect("the host");
    hover_film_host::note_hover_film_host_player(pid, &path);
    let source = unsafe { a_source_of_the_host(pid) };
    VIDEO_PID.store(pid, Ordering::SeqCst);
    let mut media = video_media();
    media.media_type = MediaType::Model;
    media.video_process = Some(PlayerProcess::Noted(pid));
    kill_player_process(&mut media);
    assert!(hover_film_host::a_model_is_kept_warm());

    assert!(
        unsafe { hover_film_host::the_warm_model_is_back(&path, (0, 0, 320, 180)) },
        "the repeat hover puts the warm model back"
    );

    let before = CONFIG
        .lock()
        .map(|config| config.f3d_idle)
        .unwrap_or(EngineIdle::Away);
    if let Ok(mut config) = CONFIG.lock() {
        config.f3d_idle = EngineIdle::Seconds(0);
    }
    hover_film_host::tick_the_warm_model();
    if let Ok(mut config) = CONFIG.lock() {
        config.f3d_idle = before;
    }
    assert!(
        hover_film_host::a_model_is_kept_warm(),
        "a model that is the hover's picture on screen has no idle time to expire"
    );
    assert!(unsafe { IsWindow(host) }.as_bool(), "and its host stays up");

    hover_film_host::hide_the_hover_film_host();
    if let Ok(mut config) = CONFIG.lock() {
        config.f3d_idle = EngineIdle::Seconds(0);
    }
    hover_film_host::tick_the_warm_model();
    if let Ok(mut config) = CONFIG.lock() {
        config.f3d_idle = before;
    }
    assert!(
        !hover_film_host::a_model_is_kept_warm(),
        "hidden again, the TTL counts from there and lets it go"
    );
    assert!(
        !unsafe { IsWindow(host) }.as_bool(),
        "and its host goes with it"
    );

    unsafe { put_away_a_window_of_the_suite(source) };
}
