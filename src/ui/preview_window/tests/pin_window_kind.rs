//! Which window a taken-up pin stands in (`pin_lifecycle.rs::pin_should_stand_in_its_own_window`):
//! every concrete kind is the pin's own window except `MediaType::Video`, which reads the live
//! `video_hw.rs::video_route` (`Mpv`/`Ffplay` -> own window; a `MediaEngine` film is
//! `NativeVideo`); placeholder kinds (`Loading`, `Unplayable`, `None`) ask the file's route
//! (`a_pin_of_this_file_stands_in_its_own_window`: `DrawnBy::MediaEngine` -> true only for
//! `MediaEngine | Mpv | Ffplay`, `NoPreview` -> false; every other `DrawnBy` -> true).
//!
//! CONTRACT: a hosted film draws in a `WS_POPUP` window of this app's under the pin's own window
//! (`pin_film_host.rs`, shown through a DWM thumbnail of the player's own window); an engine page
//! (`EngineSvg`, `EngineFont`) is a top-level WebView2 window of this app's placed in the pin's
//! band (`place_pinned_siblings`). Both keep the pin's own window as the listable frame.

use super::*;

/// Every concrete non-`Video` kind is the pin's own window, `EngineSvg` (SVG and engine-drawn
/// HTML) and `EngineFont` included: their page is a WebView2 top-level window of this app's
/// placed in the pin's band, while the pin's own window is the frame around it
/// (`place_pinned_siblings`, `pin_lifecycle.rs::pin_should_stand_in_its_own_window`).
///
/// WHY own window: it is the window Windows may activate, lists in Alt+Tab and gives a taskbar
/// button to (`pin_lifecycle.rs::pin_is_its_own_window`); the preview window is a tool window
/// that takes no focus. A film is the one kind whose answer depends on the live route
/// (`a_film_stands_in_the_pins_own_window_whichever_player_draws_it`).
#[test]
fn every_kind_the_pin_draws_whole_stands_in_the_pins_own_window() {
    for kind in [
        MediaType::StaticImage,
        MediaType::Dds,
        MediaType::AnimatedGif,
        MediaType::AnimatedApng,
        MediaType::AnimatedWebP,
        MediaType::AnimatedHeif,
        MediaType::AnimatedJxl,
        MediaType::NativeVideo,
        MediaType::Audio,
        MediaType::Pdf,
        MediaType::Text,
        MediaType::Archive,
        MediaType::Peazip,
        MediaType::Office,
        MediaType::Design,
        MediaType::Vector,
        MediaType::Libre,
        MediaType::Magick,
        MediaType::Calibre,
        MediaType::Comic,
    ] {
        assert!(
            pin_should_stand_in_its_own_window(Some(kind), Path::new("a-file")),
            "{kind:?} is drawn the whole way by this app, so its pin is the pin's own window"
        );
    }

    for kind in [MediaType::EngineSvg, MediaType::EngineFont] {
        assert!(
            pin_should_stand_in_its_own_window(Some(kind), Path::new("a-file")),
            "{kind:?}'s page is a window of somebody else's placed in the pin's band, and the \
             pin's own window is the frame around it"
        );
    }
}

/// The browser-drawn kinds are the pin's own window, and an engine-drawn HTML page is carried
/// under the same kind: `engine_svg_media().media_type == MediaType::EngineSvg`, what
/// `media_data.rs::pinned_engine_media` hands a `PreviewType::Text` (or `Vector`) engine file, so
/// placement/thumbnail arms matching `EngineSvg` need no separate HTML arm (`place_pinned_siblings`).
#[test]
fn every_page_the_browser_draws_stands_in_the_pins_own_window() {
    assert_eq!(
        engine_svg_media().media_type,
        MediaType::EngineSvg,
        "an engine-drawn page of HTML is carried as the engine's document kind, which is what the \
         pin's own arms match (see `pinned_engine_media`)"
    );

    for kind in [
        Some(MediaType::EngineSvg),
        Some(MediaType::EngineFont),
        None,
        Some(MediaType::Loading),
        Some(MediaType::Unplayable),
    ] {
        for path in ["a drawing.svg", "a specimen.ttf", "a page.html"] {
            assert!(
                pin_should_stand_in_its_own_window(kind, Path::new(path)),
                "{path} drawn by the browser is the pin's own window with {kind:?} in the slot"
            );
        }
    }

    // Route check: `.html` is `DrawnBy::WebView(WebPage::Html)` whatever the `Render HTML` switch
    // says; `HoverFacts::html_drawn_by_the_engine` decides whether the engine actually draws it
    // (off -> the app's text preview), but the route-based placeholder answer is true either way.
    let page = Path::new("a page.html");
    assert!(
        matches!(
            HoverFacts::read(page).route.drawn_by,
            crate::formats::routing::DrawnBy::WebView(crate::formats::routing::WebPage::Html)
        ),
        "the fixture is a page of HTML by its route"
    );
}

/// A pinned film is drawn in the pin's film host — a top-level `WS_POPUP` window of this app's
/// that owns the pin's chrome (`own_the_pin_window`) and shows the film behind it
/// (`pin_film_host.rs`). Neither player embeds:
/// mpv launches with no `--wid` and ffplay has no embed switch, so each makes its own top-level
/// window and the host shows it through a DWM thumbnail (`pin_film_thumbnail.rs`). Both live
/// routes (`VideoRoute::Mpv`, `VideoRoute::Ffplay`) answer true for `Some(MediaType::Video)`;
/// placeholder kinds (`Loading`, `Unplayable`, `None`) take the file's route and answer the same
/// way.
#[test]
fn a_film_stands_in_the_pins_own_window_whichever_player_draws_it() {
    let _room = the_room_to_itself();

    for (mpv, ffplay_event, engine) in [
        (true, true, VideoEngine::Mpv),
        (false, true, VideoEngine::Ffmpeg),
    ] {
        stand_mpv_in(Some(mpv));
        stand_ffplay_in(Some(ffplay_event));
        stand_video_engine_in(Some((engine, true)));

        for kind in [
            Some(MediaType::Video),
            Some(MediaType::Loading),
            Some(MediaType::Unplayable),
            None,
        ] {
            assert!(
                pin_should_stand_in_its_own_window(kind, Path::new("a.mp4")),
                "{kind:?} of a film {engine:?} draws is drawn in a host of the pin's own, so the                  pin is the pin's own window"
            );
        }
    }

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
}

/// `MediaType::draws_in_a_window_of_its_own` answers whether the band's picture is another
/// window's (`pin_taskbar_mirror.rs::mirror_source` chooses the mirror source from it): with
/// `pin_is_its_own_window()` true and route `Mpv`/`Ffplay`, a hosted film answers false for both
/// players; `NativeVideo` (media engine) draws a frame in this window and is false too.
#[test]
fn a_hosted_film_leaves_nothing_for_a_drag_to_park() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_own = pin_is_its_own_window();
    let path = Path::new("a-film.mkv");

    stand_pin(Some(overlay_pin((100, 80, 420, 320), PinChrome::always())));
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(true));

    pin_stands_in_its_own_window(true);
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    assert!(
        !MediaType::Video.draws_in_a_window_of_its_own(path),
        "a hosted film's picture is drawn in a WS_POPUP top-level host of this app's owned by the \
         pin's own window, so there is no window of the pin's own for a drag to park"
    );

    stand_mpv_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    assert!(
        !MediaType::Video.draws_in_a_window_of_its_own(path),
        "and a film FFmpeg's player draws is adopted into the same host, so it is no window to park"
    );
    assert!(
        !MediaType::NativeVideo.draws_in_a_window_of_its_own(path),
        "the media engine's film is a frame this window draws, as it always was"
    );

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

/// `draws_in_a_window_of_its_own` reads `video_route` live: swapping the engine row from Mpv to
/// FFmpeg under an already standing pin (`pin_is_its_own_window()` was written at take-up and is
/// not re-asked) keeps the film off the desktop-window road — both routes answer false and
/// `pin_should_stand_in_its_own_window` still answers true.
#[test]
fn a_pins_film_is_drawn_in_its_host_whichever_route_it_is_drawn_by_now() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_own = pin_is_its_own_window();

    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(true));

    let path = Path::new("a-film.mkv");
    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.path = path.to_path_buf();
    stand_pin(Some(pin));

    pin_stands_in_its_own_window(true);
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    assert_eq!(video_route(path), VideoRoute::Mpv);
    assert!(!MediaType::Video.draws_in_a_window_of_its_own(path));
    assert!(pin_should_stand_in_its_own_window(
        Some(MediaType::Video),
        path
    ));

    // Engine row changes to FFmpeg's player under the same pin: route is now `Ffplay`, the
    // stored own-window answer is untouched, and the film still answers as hosted (false).
    stand_mpv_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    assert_eq!(video_route(path), VideoRoute::Ffplay);
    assert!(
        pin_is_its_own_window(),
        "which the take-up decision has not heard about"
    );
    assert!(
        !MediaType::Video.draws_in_a_window_of_its_own(path),
        "the film FFmpeg's player draws stands in the pin's host too"
    );
    assert!(
        pin_should_stand_in_its_own_window(Some(MediaType::Video), path),
        "so a pin taken up again on it is the pin's own window"
    );

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

/// `pin_should_stand_in_its_own_window` trusts a concrete `kind` and does not re-read the path:
/// `Some(StaticImage)` on `a.svg` is true; `Some(Video)` on `a.png` reads the live route
/// (`Ffplay`) and is true — the file name is consulted only for placeholder kinds.
#[test]
fn a_known_kind_is_not_re_read_from_the_path() {
    let _room = the_room_to_itself();

    assert!(
        pin_should_stand_in_its_own_window(Some(MediaType::StaticImage), Path::new("a.svg")),
        "the picture in hand is a picture, whatever the name beside it says"
    );

    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    assert!(
        pin_should_stand_in_its_own_window(Some(MediaType::Video), Path::new("a.png")),
        "and a film is still hosted under a picture's name"
    );
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
}

/// Placeholder pins (`None`, `Loading`, `Unplayable`) delegate to the file's route
/// (`a_pin_of_this_file_stands_in_its_own_window`): every `DrawnBy` answers true except a
/// `MediaEngine` route whose `video_route` is `NoPreview`. The first list is app-drawn / card /
/// native paths; the second (`svg`, `ttf`, `html`) is `DrawnBy::WebView`, whose page window is
/// placed in the pin's band (`place_pinned_siblings`), so the pin's own window is the frame.
#[test]
fn a_placeholder_pin_stands_where_its_files_route_says() {
    for path in [
        "a.pdf", "a.docx", "a.cr2", "a.txt", "a.mp3", "a.cbz", "a.zip", "a.psd", "a.emf", "a.epub",
    ] {
        for kind in [None, Some(MediaType::Loading), Some(MediaType::Unplayable)] {
            assert!(
                pin_should_stand_in_its_own_window(kind, Path::new(path)),
                "{path} is drawn by this app, so a pin of it is the pin's own window even while \
                 its media is a placeholder"
            );
        }
    }

    // HTML: the route is `DrawnBy::WebView(WebPage::Html)` whether or not the `Render HTML`
    // switch lets the engine draw it (`HoverFacts::html_drawn_by_the_engine`; off -> app text
    // preview). Either way the placeholder answers true: a WebView page is a window placed in the
    // pin's band (`place_pinned_siblings`), with the pin's own window as the frame.
    for path in ["a.svg", "a.ttf", "a page.html"] {
        for kind in [None, Some(MediaType::Loading), Some(MediaType::Unplayable)] {
            assert!(
                pin_should_stand_in_its_own_window(kind, Path::new(path)),
                "{path} is drawn into a band the pin's own window frames, so a placeholder pin of \
                 it is the pin's own window too"
            );
        }
    }
}

/// `Some(Unplayable)` over `a.mp4` is a placeholder: the file's route (`DrawnBy::MediaEngine`)
/// asks `video_route`, which the stood-in FFmpeg engine answers `Ffplay` -> true.
#[test]
fn a_failed_film_a_player_draws_stands_in_the_pins_own_window() {
    let _room = the_room_to_itself();

    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    stand_mpv_in(Some(false));

    assert!(
        pin_should_stand_in_its_own_window(Some(MediaType::Unplayable), Path::new("a.mp4")),
        "the cross over a film a player draws is still a pin of a hosted film"
    );

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
}

/// An FFmpeg-route film is the pin's own window and `pin_film_host::the_film_is_shown_in_a_host`
/// opens for it once `pin_is_its_own_window()` is set. An audio pin keeps the pin's own window:
/// `MediaType::Audio::draws_in_a_window_of_its_own` is false, `the_film_is_shown_in_a_host`
/// refuses it, and `take_up_the_pin_film_host` leaves no host (`film_host() == None`). Space on an
/// audio pin routes to `PinToggle::Audio` -> `toggle_pinned_audio`, not the video transport.
#[test]
fn a_pinned_ffplay_film_stands_in_the_pins_own_window() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_own = pin_is_its_own_window();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));

    let video = Path::new("a-film.mkv");
    assert!(
        pin_should_stand_in_its_own_window(Some(MediaType::Video), video),
        "a pinned FFmpeg film is hosted in the pin's own window"
    );

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.path = video.to_path_buf();
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);
    let mut media = create_loading_media(320, 240);
    media.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }
    assert!(
        pin_film_host::the_film_is_shown_in_a_host(video, None),
        "and the film-host road is open for it"
    );

    // Audio is a card this app paints, never a host: the film-host road refuses it even though
    // `.mp3` can route to the same FFmpeg player (`pin_film_host.rs::the_film_is_shown_in_a_host`
    // matches only `Video`/`Model`).
    let sound = Path::new("a-sound.mp3");
    assert!(
        pin_should_stand_in_its_own_window(Some(MediaType::Audio), sound),
        "an audio pin keeps the pin's own window, as it always did"
    );
    assert!(
        !MediaType::Audio.draws_in_a_window_of_its_own(sound),
        "the card is this app's own frame rather than a window of somebody else's"
    );
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.media_type = MediaType::Audio;
        }
    }
    assert!(
        !pin_film_host::the_film_is_shown_in_a_host(sound, None),
        "an audio pin is never given a film host"
    );
    unsafe { pin_film_host::take_up_the_pin_film_host(None) };
    assert_eq!(
        pin_film_host::film_host(),
        None,
        "and taking an audio pin up leaves no host standing"
    );

    unsafe { pin_film_host::take_down_the_pin_film_host() };
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// INVARIANT (`pin_lifecycle.rs::show_pinned_window`): the take-up + show arrival road never asks
/// Windows for the foreground (`SetForegroundWindow`); the band placement is what puts a pin in
/// front. `Always On Top` on -> `band_place()` is `HWND_TOPMOST`; off -> the appearing own-window
/// pin flips to the topmost band and straight back (`showing_takes_the_band_to_appear`,
/// `take_the_band_and_give_it_back`), so the next click puts it behind like any ordinary window.
///
/// Read from `pin_trace::noted_lines()`, not the desktop: the `show hwnd` line proves the
/// take-up/show road ran; no trace line may contain `front`.
#[test]
fn a_pin_that_arrives_is_never_asked_for_the_foreground() {
    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    // No pin standing behind this one; the test-only `take_up_pinned_window` delegates to
    // `take_up_pinned_window_with_facts(path, rect, None)`, which builds the whole state from the
    // file's `HoverFacts`.
    stand_pin(None);
    pin_trace::clear_noted();

    install(take_up_pinned_window(
        Path::new("a-pin-that-arrives.mkv"),
        film.box_,
    ));
    // Safety: `film` is `StandingFilm`'s own pin window (`pin_film_host_window.rs`), whose `Drop`
    // restores the pin state, `pin_is_its_own_window`, image/pipes, media and stand-in slots.
    unsafe { show_pinned_window(film.pin_hwnd) };

    assert!(
        unsafe { IsWindowVisible(film.pin_hwnd) }.as_bool(),
        "the pin is shown: a take-up that asks nothing of the front is still a pin on the screen"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(film.pin_hwnd) },
        "and the band it appears in is given straight back, because `Always On Top` is off"
    );

    let trace = pin_trace::noted_lines();
    assert!(
        trace.iter().any(|line| line.starts_with("show hwnd")),
        "this is the take-up/show road that was read: {trace:?}"
    );
    assert!(
        !trace.iter().any(|line| line.contains("front")),
        "and no part of it asks for the foreground: a pin arrives without its window ever being put \
         in front by a request, which is the band's work (see `band_place`): {trace:?}"
    );

    // Same window with `Always On Top` on: `show_pinned_window` places it in the topmost band via
    // `band_place()` — the setting is the only mechanism, never a foreground request.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    // Safety: same stand window as above.
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert!(
        unsafe { window_holds_the_topmost_band(film.pin_hwnd) },
        "with `Always On Top` on the pin is in the band above everything, which is the placement's \
         doing and not a request for the foreground"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// `pin_lifecycle.rs::hold_the_band_for_the_arrival` arms `PIN_BAND_HELD` before the show (needs
/// `a_pin_may_hold_the_front`: pinned, `Always On Top` off, not collapsed, `Move to Top` on), so
/// `band_place()` answers `HWND_TOPMOST` for the first placement. `show_pinned_window` sees
/// `PIN_BAND_HELD` and keeps that band instead of calling `take_the_band_and_give_it_back` for
/// the appearance — the first frame never lands in the ordinary band under the listing.
#[test]
fn an_arrivals_hold_puts_the_first_show_in_the_topmost_band() {
    use windows::Win32::UI::WindowsAndMessaging::{HWND_NOTOPMOST, HWND_TOPMOST};

    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);
    let band_before = PIN_BAND_HELD.load(Ordering::SeqCst);
    let following_before = PIN_FOLLOWING_BAND.swap(false, Ordering::SeqCst);

    stand_pin(None);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }
    install(take_up_pinned_window(
        Path::new("a-cold-pins-arrival.mkv"),
        film.box_,
    ));
    PIN_BAND_HELD.store(false, Ordering::SeqCst);
    assert_eq!(
        band_place(),
        HWND_NOTOPMOST,
        "with no hold taken the pin's placement is the ordinary band"
    );

    // Arm `PIN_BAND_HELD` ahead of the show (`hold_the_band_for_the_arrival`): `band_place()`
    // becomes topmost.
    hold_the_band_for_the_arrival();
    assert_eq!(
        band_place(),
        HWND_TOPMOST,
        "the arrival's hold is what the first placement is asked of"
    );

    // Safety: `film.pin_hwnd` is the stand's own window (`StandingFilm`); this test restores
    // `PIN_BAND_HELD`, `PIN_FOLLOWING_BAND` and config below.
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert!(
        unsafe { window_holds_the_topmost_band(film.pin_hwnd) },
        "the stand-in's first frame is in the topmost band, over the listing the press was made in"
    );
    assert!(
        PIN_BAND_HELD.load(Ordering::SeqCst),
        "and the show keeps the band it was placed in rather than giving it back on the appearance"
    );

    PIN_BAND_HELD.store(band_before, Ordering::SeqCst);
    PIN_FOLLOWING_BAND.store(following_before, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
}
