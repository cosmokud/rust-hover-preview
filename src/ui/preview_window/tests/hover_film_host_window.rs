//! The top-level host a hovered film is drawn in, before a pin ever takes it: made for the hover
//! only where Pin Mode is on and the file is a film, placed at the hover's own box, revealed only
//! when the player's source is adopted, and destroyed on every road the hover ends.
//!
//! No real player is begun here — the suite's `spawn_player` notes one instead — and every window
//! is stood off the user's desktop.

use super::*;
use windows::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled;
use windows::Win32::UI::WindowsAndMessaging::{
    IsWindowVisible, GWL_EXSTYLE, GWL_STYLE, WINDOW_EX_STYLE, WS_CHILD, WS_CLIPCHILDREN,
    WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_EX_TOPMOST, WS_EX_TRANSPARENT, WS_MINIMIZEBOX, WS_POPUP,
    WS_SYSMENU,
};

const NOWHERE: i32 = -32000;

/// A hover's machine stood where a test needs it, with every global put back on the way out: the
/// Pin Mode switch the route is read from, mpv as the film's player, and the two handles a player
/// is found by.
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
        // A host left by a test that failed before its guard ran is a handle to nothing by now.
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

/// The film drawing in the hover's host, on the road both engines are on: a window of the player's
/// own, adopted as the source the Shell draws into it (see `pin_film_thumbnail`). It is this
/// process's window, which is the player every stand in this file records, and the caller destroys
/// it — a window of the suite's own, off every display and composited as nothing, since a player's
/// window is no part of what the user is meant to see here (see `a_window_of_the_suite`).
///
/// **It is adopted rather than only recorded**, because that is what a host is shown for: the
/// registration made here is the picture, and the host a hover reveals is one the Shell has
/// composed that registration in (see `pin_film_thumbnail::the_picture_is_composed_in`).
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
    // **And the pass that watches the player answers whether it has drawn**, which is what a host's
    // show waits on: the adoption is the registration, and the drawn answer is the road's own (see
    // `pin_film_thumbnail::hand_the_picture_over` and `the_picture_is_composed_in`).
    pin_film_thumbnail::hand_the_picture_over(host);
    source
}

/// An mpv hover is begun with `--wid` into a top-level host of the app's own only with Pin Mode
/// on: with it off the hover keeps today's `--ontop --geometry` launch, and no host is made.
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

/// The host follows the hover's box, stays off the screen until a shown child is in it, and is
/// what every "is the player's window up" road answers with while it is.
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

/// The loop keeps a hover's video place as `(x, y, width, height)` and the host it reveals is placed
/// at a region: revealed from the loop's own box, the host ends at `(x, y, x + w, y + h)` rather than
/// at the box's own numbers, which is the wrong size the reveal used to put up for a frame.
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

/// A hosted hover's visible surface is the hover's own host, and a pin key over it takes that box up:
/// the preview's window is hidden behind the host and a hosted player has no window of the desktop's,
/// so neither of the two the rect used to know about is on screen.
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

/// Teardown is owner-aware: ending another player leaves the hover's host standing, and only the
/// player it holds takes it down. A new player replaces the old one in the same host rather than
/// making a second.
#[test]
fn the_hover_host_goes_down_only_with_the_player_it_holds() {
    let _room = the_room_to_itself();
    let _stand = HoverHostStand::new(true);
    let path = a_film();

    let first = start_hover_video_playback(&path, 0, 0, 320, 180, 0.0, false, 0, None, None)
        .expect("a noted player");
    let first_pid = first.id();
    let host = hover_film_host::hover_film_host().expect("the hover's host");

    // Another player's end is no reason to take this host down.
    let mut other = video_media();
    other.video_process = Some(PlayerProcess::Noted(first_pid.wrapping_sub(4)));
    kill_player_process(&mut other);
    assert_eq!(
        hover_film_host::hover_film_host(),
        Some(host),
        "a player the host does not hold leaves it standing"
    );

    // The next hover player is begun into the same host, which now belongs to it.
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

/// An FFmpeg video hover is kept in the app's top-level host while Pin Mode is on, exactly as
/// mpv's is: the player makes its own window and the host shows it through the Shell's thumbnail,
/// so a pin can take the running picture up without a second launch. A sound, the media engine and
/// a picture keep the route they have.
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

    // A sound's route is FFmpeg's too, and a sound is not a film to take out of a host: the media
    // on screen is what the take-up asks before it moves anything.
    let _stand = HoverHostStand::new(true);
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    let pid = unsafe { GetCurrentProcessId() };
    let host = unsafe { hover_film_host::take_up_the_hover_film_host((0, 0, 320, 180)) }
        .expect("a host standing for an FFmpeg player");
    // **The box the take-up places the host at is on the desktop**, and a host an earlier test left
    // on screen is a black rectangle of the app's over it: the host is composited as nothing for the
    // whole of this test, whether this take-up is what put it up or a test before this one did (see
    // `keep_a_window_of_the_suite_unseen`).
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

/// A hosted hover's FFmpeg launch is the same one a hosted pin gets: the composed renderer, whose
/// blt-model present the desktop compositor copies and whose swapchain no display's adaptive sync can
/// follow, with vsync off, and borderless so that the window's box is the client the crop is cut
/// from. A plain top-level hover is begun the same way.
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

/// **A hover's mpv is asked not to take the foreground with the one switch the installed build
/// parses, and a build that parses neither is asked for nothing** — the two asks this app could not
/// make before are now made where they can be, and nowhere else (see
/// `video_launch::hover_focus_switch`). The answer is stood here rather than measured, so this holds
/// the launch's own command line and never runs a player.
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

/// A hover that ends without a pin takes the FFmpeg host and its player down with it, and only the
/// player the host holds may do so.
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

/// **A hover's FFmpeg player is shown without being activated**, which is the whole of what keeps a
/// hovered film from taking the foreground off the listing it was begun from. It is asked through
/// the child's own environment because that is the one ask this player honours: a launch at
/// `SW_SHOWNOACTIVATE` still comes up activated (measured, `GetWindowPlacement().showCmd` 1), while
/// this hint leaves the foreground where it was (see `start_hover_video_playback`).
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

/// A hosted hover has exactly one ordinary relaunch behind it: alive, not yet fallen back, and
/// begun in the host. The relaunch itself makes no host, so a second failure has nothing left to
/// try (see `restart_hover_video_without_a_host`).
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
    // The host is placed on the desktop by the take-up, so it is made composited-as-nothing here for
    // the reason the other take-up on this box gives (see `keep_a_window_of_the_suite_unseen`).
    unsafe { keep_a_window_of_the_suite_unseen(host) };
    let process = restart_hover_video_without_a_host(&path, 0, 0, 320, 180, 0.0, false, 0, None)
        .expect("a noted player");
    assert!(
        !hover_film_host::the_hover_player_was_begun_in_the_host(process.id()),
        "the fallback launch is an ordinary top-level one"
    );
}

/// **The host is shown on the picture, not on the window.** A source merely recorded is a
/// registration that is not there and a compositor that has drawn nothing, and a host shown with
/// nothing composed in it is its own black erase — the rectangle a cold model's hover put up before
/// its scene (see `pin_film_thumbnail::the_picture_is_composed_in`).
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

    // The adoption is what makes the source a picture, the registration is what the Shell draws, and
    // the pass that watches the player is the answer that it has drawn in it.
    unsafe { pin_film_thumbnail::adopt_the_source(source, pid, host) };
    pin_film_thumbnail::hand_the_picture_over(host);
    assert!(
        unsafe { hover_film_host::reveal_the_hover_film_host(pid, box_) },
        "once the source has drawn into the registration the host is the picture"
    );
    assert!(unsafe { IsWindowVisible(host) }.as_bool());

    unsafe { put_away_a_window_of_the_suite(source) };
}

/// **A model hovered once is a viewer kept warm**, which is the whole of what makes the second
/// hover of the same file one instant transition: the f3d and its host go off the screen together
/// and stay, registration intact, until the hover comes back — or until whatever let the engine go
/// takes the host down with it (see `hover_film_host::keep_a_model_warm`).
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

    // **The road the run measured, replayed**: the hide cleared the hover's own record of the player
    // (`current_video_path` is nothing here, as it is after `hide_preview`), and the same file is shown
    // again. A kept model makes that no launch on its own — the pid the hover road used to ask by is
    // exactly what the hide took away.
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

    // **The hover's own film path and box go with the hover while the model stays warm.** A go
    // that keeps the viewer warm leaves the hover's bookkeeping clear for the empty-screen gate
    // and the idle release, which would otherwise wait forever on a path no frame is coming from
    // (see `take_the_hover_down`).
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

/// **The `Engine → F3D TTL` setting is read on the terms every other kept engine is**: `Away` is
/// the away timer's run clock or the model's own off-screen time reaching that timer, `Never
/// (0 seconds)` lets it go the moment the hover ends, `Indefinitely` never does, and a number of
/// seconds keeps it that long (see `EngineIdle`).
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

/// **A kept model whose TTL has run out is let go with its host on the tick that notices** — the
/// process and the window a registration is drawn through, together, so nothing is left standing
/// behind a hover that has gone (see `hover_film_host::tick_the_warm_model`).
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

/// **A warm model that is the hover's picture on screen is not let go by its TTL**, however low the
/// setting is: the clock counts the time it is off the screen, starting again when it is hidden
/// (see `hover_film_host::the_warm_model_is_back` and `hide_the_hover_film_host`).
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
