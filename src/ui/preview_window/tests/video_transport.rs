use super::*;

/// Box change on a pinned `NativeVideo` leaves the held frame at its own dimensions.
/// CONTRACT: `relayout_pinned_media` (`PinRelayoutRoad::BoxChange`) calls `video_player::resize`
/// only and never rewrites the held buffer (stride/dims stay 8x4); the band scales it until the
/// engine delivers a new-size frame. XREF: `src/ui/preview_window/pin_install.rs::relayout_pinned_media`.
#[test]
fn a_resized_pinned_video_keeps_the_frame_its_pixels_are() {
    let _room = the_room_to_itself();

    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut video = create_loading_media(8, 4);
    video.media_type = MediaType::NativeVideo;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let path = std::env::temp_dir()
        .join("rust-hover-preview-video-tests")
        .join("resized-pin.mp4");

    // 800x600 box vs 8x4 frame: `video_player::resize` must not reinterpret the held buffer's stride.
    relayout_pinned_media(
        &path,
        (0, 0, 800, 600),
        96,
        None,
        PinRelayoutRoad::BoxChange,
    );

    let frame = {
        let media = CURRENT_MEDIA
            .lock()
            .expect("the media is where it was left");
        let frame = media
            .as_ref()
            .and_then(|media| media.frames.first())
            .expect("the frame is where it was left");
        (frame.width, frame.height, frame.pixels.len())
    };

    assert_eq!(
        frame,
        (8, 4, 8 * 4 * 4),
        "the frame is the size its pixels are, whatever box the window has been dragged to"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
}

/// Seek on a paused `NativeVideo` moves `paused_at` and clears `seeking`.
/// CONTRACT: `PinTransport::sought` moves `paused_at` only when it is `Some`; when playing it
/// leaves `paused_at` `None` (the engine clock is `video_player::position`).
#[test]
fn a_seek_made_while_a_pinned_video_is_paused_moves_the_second_it_is_drawn_at() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::NativeVideo;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let path = std::env::temp_dir()
        .join("rust-hover-preview-video-tests")
        .join("paused-seek.mp4");

    // Held: `paused_at` moves to 90.0. Playing (`paused_at` None): `sought` leaves it None and only
    // clears `seeking`. Expect `(wanted, None)`.
    let cases: [(Option<f64>, Option<f64>); 2] = [(Some(30.0), Some(90.0)), (None, None)];

    for (paused_at, wanted) in cases {
        stand_pin(Some(PinnedPreview {
            path: path.clone(),
            hover_facts: None,
            info: PinInfo::default(),
            bound: Some(320),
            content: (0, 0, 320, 240),
            zoom: None,
            restore: None,
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            audio_scale: None,
            transport_bar: true,
            transport_live: true,
            frame: PinFrame::Shaped,
            overlay: true,
            hides_chrome: true,
            caption: pinned_caption_height(96, None),
            chrome: PinChrome::on_arrival(Instant::now()),
            collapsed: false,
            bubble_pause: None,
            bubble_run: false,
            hovered: None,
            pressed: None,
            last_press: None,
            tooltip: PinTooltip::default(),
            dragging: None,
            transport: PinTransport {
                duration: Some(120.0),
                paused_at,
                ..Default::default()
            },
            volume: PinVolume::default(),
            transport_animated: false,
            transport_controllable: false,
            fps: PinFps::default(),
            audio_hovered: None,
            audio_pressed: None,
            audio_window_buttons: false,
            audio_facts_hovered: false,
            audio_facts_rect: None,
            menu: PinMenu::default(),
        }));

        seek_pinned_playback(&path, (0, 0, 320, 240), 90.0);

        let transport = pin_state().and_then(|state| {
            state
                .pin()
                .map(|pin| (pin.transport.paused_at, pin.transport.seeking))
        });

        assert_eq!(
            transport,
            Some((wanted, None)),
            "a paused file is drawn at the second it was taken to, and a drag that is over is \
                 a drag that is over"
        );
    }

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// `PinTransport` begun at `from` with a live player (`up = true`, not holding): `started` is
/// `Some((now, from))`, `paused_at` `None`, `pending_hold` false.
fn transport_beginning_at(from: f64) -> PinTransport {
    let mut transport = PinTransport::default();
    transport.begun(from, true, false);
    transport
}

#[test]
fn a_player_begun_where_the_film_was_watched_from_is_the_one_the_bar_is_drawn_against() {
    let transport = transport_beginning_at(90.0);

    assert!(
        transport_playing(&transport, true),
        "a player that has been begun is playing until something says otherwise"
    );
    assert_eq!(
        transport.started.map(|(_, from)| from),
        Some(90.0),
        "and the bar's clock starts from the second it was told to begin at rather than from \
             the beginning, so a seek does not silently rewind what is on screen"
    );

    // Relaunch with no player process (`up = false`, not holding): `started` is None and `paused_at`
    // is None — nothing claims a clock or playback.
    let mut failed = PinTransport::default();
    failed.begun(90.0, false, false);
    assert!(
        !transport_playing(&failed, true),
        "a player that never came up is not one the bar may claim is playing"
    );
    assert!(
        failed.started.is_none(),
        "and nothing is left claiming a clock for a player that is not there"
    );
}

#[test]
fn a_hold_keeps_the_player_and_its_clock_so_a_resume_is_a_key_rather_than_a_start() {
    let mut transport = transport_beginning_at(0.0);

    transport.held(12.5);
    assert_eq!(
        transport.paused_at,
        Some(12.5),
        "a held file is drawn at the second it was stopped at"
    );
    assert!(
        !transport_playing(&transport, true),
        "and the bar stops claiming that it is playing"
    );
    assert!(
        transport.started.is_some(),
        "the player behind it is still the one that is running: a hold is a key, not a kill, \
             and the clock under it is what a resume continues from"
    );

    transport.released(12.5);
    assert_eq!(
        transport.paused_at, None,
        "letting go of the file clears the hold"
    );
    assert!(
        transport_playing(&transport, true),
        "and the same player is playing on from the second it was held at"
    );
    assert_eq!(
        transport.started.map(|(_, from)| from),
        Some(12.5),
        "with the clock re-based onto that second rather than left where it was: the position \
             of a file this app's player is playing is this app's own clock over a moment it began \
             the player, and a clock left running through a hold would make the playhead jump \
             forward by the length of the pause the instant the file was let go"
    );
}

#[test]
fn a_player_that_died_while_the_bar_believed_it_was_playing_leaves_no_stuck_glyph() {
    let mut transport = transport_beginning_at(0.0);

    transport.player_gone(41.0);
    assert!(
        !transport_playing(&transport, true),
        "nothing is playing a file whose player has gone, whatever this side wrote down"
    );
    assert_eq!(
        transport.paused_at,
        Some(41.0),
        "but the second it had reached is kept, so the bar still shows where the film stopped \
             and a press starts it from there rather than from the beginning"
    );
    assert_eq!(
        transport.started, None,
        "and the clock of a player that is not there is given up rather than left running"
    );
}

#[test]
fn a_file_that_dies_while_it_is_held_stays_a_hold_rather_than_becoming_a_play() {
    let mut transport = transport_beginning_at(0.0);
    transport.held(7.0);

    transport.player_gone(7.0);
    assert!(
        !transport_playing(&transport, true),
        "a hold and a dead player both draw a play button: neither is a file that is playing"
    );
    assert_eq!(
        transport.paused_at,
        Some(7.0),
        "and the second it was held at is the one a press would begin it from, because that is \
             where the film stopped rather than where it was taken"
    );
}

#[test]
fn a_seek_taken_while_a_file_is_held_moves_the_hold_with_it() {
    // Held: `paused_at` is the app's own written second, so `sought` must move it to 90.0.
    let mut held = transport_beginning_at(0.0);
    held.held(30.0);
    held.sought(90.0);
    assert_eq!(
        held.paused_at,
        Some(90.0),
        "a held file is drawn at the second it was taken to, and a drag that is over is a \
             drag that is over"
    );

    // Playing: no `paused_at` to move; `sought` clears `seeking` and writes no second (the engine's
    // own clock is what the bar reads, `pin_playback.rs::pin_playhead`).
    let mut playing = transport_beginning_at(0.0);
    playing.sought(90.0);
    assert_eq!(
        playing.paused_at, None,
        "a seek taken while the file is playing writes no position of its own; the player that \
             was begun at the new second is what the bar is measured against"
    );
}

/// Relaunch of a held FFmpeg film at a seek second keeps it held through the relaunch.
/// CONTRACT: ffplay has no command channel, so `seek_pinned_playback` relaunches with
/// `holding = pinned_is_held()`; the hold rides `PinTransport::begun(from, up, holding)`
/// (`paused_at = Some(from)`, `pending_hold = holding && up`) and is delivered later by
/// `video_retire.rs::settle_pending_hold`.
#[test]
fn a_seek_through_ffplays_player_comes_back_held_because_the_relaunch_owed_a_hold() {
    // Held file seeked to 90.0: relaunch `begun(90.0, true, true)` -> `paused_at = Some(90.0)`,
    // `pending_hold = true`.
    let mut transport = transport_beginning_at(0.0);
    transport.held(30.0);
    transport.begun(90.0, true, true);

    assert_eq!(
        transport.paused_at,
        Some(90.0),
        "a relaunch of a held file is begun at the second it was taken to and held there, or a \
             seek made while the file was paused would start it playing — which is what it did \
             before a hold was carried across the relaunch at all"
    );
    assert!(
        transport.pending_hold,
        "and the hold is left owing, because a player that has only just been begun has no \
             window for the key that holds it to be posted to"
    );
    assert!(
        !transport_playing(&transport, true),
        "so the bar draws a play button from the moment of the seek rather than a pause glyph \
             over a film that is playing for the tick it takes to be told otherwise"
    );

    // Delivery: `settle_pending_hold` computes `at = transport_clock(&transport)` (the player's own
    // clock, `from + elapsed`), then `held(at)` clears `pending_hold` and sets `paused_at = at`.
    let stopped = transport_clock(&transport).expect("a begun player has a clock");
    transport.held(stopped);
    assert!(
        !transport.pending_hold,
        "a player that has been told to hold owes nothing any more"
    );
    assert_eq!(
        transport.paused_at,
        Some(stopped),
        "and it is held at the second it reached, which is at or a tick past the second the \
             relaunch began at and never behind it"
    );
    assert!(
        transport.started.is_some(),
        "with the player still the one behind the bar, so the resume is a key rather than a \
             second start"
    );

    // Play press while a hold is owed: `released(paused_at)` clears `pending_hold` without a key —
    // an undelivered hold must never land on the released player.
    let mut resumed = transport;
    resumed.released(transport.paused_at.unwrap_or(0.0));
    assert!(
        !resumed.pending_hold && resumed.paused_at.is_none(),
        "letting go of a file whose hold was still owed cancels the hold, because the hand has \
             asked for the film to play and a pause arriving afterwards would be a press answered \
             by the opposite of what was asked"
    );
    assert!(
        transport_playing(&resumed, true),
        "and the file is playing from the second it was held at, off a clock rebased onto it"
    );

    // Dead player: `player_gone` clears `pending_hold` along with `started`; the owed flag cannot
    // outlive the player it was waiting for.
    let mut gone = transport;
    gone.player_gone(95.0);
    assert!(
        !gone.pending_hold,
        "there is no player left to owe a hold to, so nothing is left owing"
    );
}

#[test]
fn a_bar_never_claims_a_file_is_playing_once_the_player_behind_it_is_gone() {
    let transport = transport_beginning_at(0.0);

    assert!(
        transport_playing(&transport, true),
        "a player that is there and was begun at a second is a file that is playing"
    );
    assert!(
        !transport_playing(&transport, false),
        "liveness wins over every claim this app made about what the player was doing: a \
             player that has gone cannot be playing a file, however recently it was begun"
    );
    assert!(
        !transport_playing(&PinTransport::default(), true),
        "and a bar that never claimed a player cannot claim one is playing"
    );

    // Other side of the same gate: `player_gone` leaves `started = None` and `paused_at = Some(3.0)`,
    // so `transport_playing(_, true)` is false whatever the `up` flag says.
    let mut ended = transport_beginning_at(0.0);
    ended.player_gone(3.0);
    assert!(!transport_playing(&ended, true));
}

#[test]
fn a_relaunch_keeps_the_subtitle_track_it_was_asked_for() {
    let mut transport = PinTransport {
        subtitle: Some(1),
        ..PinTransport::default()
    };

    // `begun` touches only `started`, `paused_at`, `pending_hold`, `seeking`; `subtitle` is not
    // written by it or by `held`/`player_gone` below — the user's chosen track survives relaunch,
    // hold, and player death.
    transport.begun(90.0, true, false);
    assert_eq!(
        transport.subtitle,
        Some(1),
        "a player begun again at a new second is told which track to show, so the choice \
             survives the seek that caused it"
    );

    // `held` keeps `subtitle`; `player_gone` keeps it too.
    transport.held(90.0);
    assert_eq!(transport.subtitle, Some(1), "a hold keeps the track");
    transport.player_gone(95.0);
    assert_eq!(
        transport.subtitle,
        Some(1),
        "and a player that died keeps it too, so the film resumes on the track it was on"
    );
}

#[test]
fn a_replaced_player_is_ended_once_there_is_a_window_to_replace_it_with() {
    let waited = Duration::from_millis(200);

    assert!(
        retire_ready(true, true, waited),
        "a replacement with a window of its own is a replacement that has arrived, and the \
             player under it has served its purpose"
    );
    assert!(
        retire_ready(false, false, waited),
        "a replacement that is gone never will be, so waiting longer leaves the old player \
             playing over a file nothing is going to show"
    );
    assert!(
        retire_ready(false, true, Duration::from_secs(VIDEO_START_WAIT_SECS)),
        "a replacement that has been starting for longer than a start ever takes is one this \
             app has already given up on once today, and the wait is bounded by the same number"
    );
    assert!(
        !retire_ready(false, true, waited),
        "and a replacement still on its way is not an arrival: ending the only picture there \
             is now is the flash of the desktop that a relaunch has to avoid"
    );
}

/// A retired player's id and record are dropped only once its death is confirmed.
/// CONTRACT: `retire_end(alive)` -> `Asked`/`Gone`; `end_retired_player` terminates, then forgets
/// the `engine_processes` record only on `Gone`. The `Child` handle is gone and `VIDEO_PID` names
/// the replacement, so nothing else will ever ask.
/// XREF: `src/ui/preview_window/video_retire.rs::{retire_end, end_retired_player}`.
#[test]
fn a_retired_players_id_is_given_up_only_once_the_end_is_confirmed() {
    assert_eq!(
        retire_end(true),
        RetireEnd::Asked,
        "an end that has not taken is not an end, and a player this app has stopped holding is \
             asked for by nothing else: it stays parked, and its id stays held, until it is gone"
    );
    assert_eq!(
        retire_end(false),
        RetireEnd::Gone,
        "and a player confirmed gone is the end of the wait, so the record of it goes with it \
             rather than being left in the state file for the next run to pass over"
    );

    // Reachable without a live player: `u32::MAX` is not a process -> `Gone` -> its
    // `engine_processes` record is forgotten (the per-relaunch leak this covers).
    assert_eq!(
        end_retired_player(u32::MAX),
        RetireEnd::Gone,
        "a retired player that has already gone is confirmed gone the moment it is asked to \
             end, which is the path every settled retirement takes"
    );
}

/// Which settling a moved volume gets on a pinned FFmpeg video (`pin_level_settled_by`).
/// ORDER: `held && running` -> `OwedToTheNextPlayer`; else `playing || running` -> `Mixed`; else
/// `Recorded`. Inputs: `playing` = `pin_is_playing(&transport)`, `running` =
/// `is_video_process_running()`, `held` = `transport.paused_at.is_some()`.
/// `Mixed`: `ask_the_ffplay_its_level` + `playing_at = level` (nothing restarted).
/// `OwedToTheNextPlayer`: `playing_at` left stale -> level owed to the next player (no relaunch,
/// so `video_hw.rs::note_video_loop` record untouched). `Recorded`: `playing_at = level`.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::pin_level_settled_by`.
#[test]
fn pin_level_settled_by_tells_a_running_player_and_owes_a_held_one() {
    assert_eq!(
        pin_level_settled_by(true, false, false),
        PinLevelSettling::Mixed,
        "a player that is playing is told the level at its session"
    );
    assert_eq!(
        pin_level_settled_by(false, true, true),
        PinLevelSettling::OwedToTheNextPlayer,
        "a held file's level waits for the player that begins when the file is let go of"
    );
    assert_eq!(
        pin_level_settled_by(false, false, true),
        PinLevelSettling::Recorded,
        "and a pin with neither a claim nor a player behind it is owed nothing, held or not: the \
             level is written down and the player that begins when the file is let go of takes it \
             then"
    );
}

/// Whether a pause key must be refused for a held player whose level the pin has moved past.
/// CONTRACT: `held && !hold_owed && playing_at != level`
/// (`ffplay_window.rs::level_is_owed_to_the_next_player`).
/// WHY: a key resume would use the old level while the bar shows the new one; refused, the press
/// relaunches at the held second with the pin's level (`RestartReason::Engine`).
/// Allowed: `!held` (key stops a playing film) and `hold_owed` (key is what delivers the hold).
#[test]
fn a_held_player_at_a_level_the_pin_has_moved_on_from_cannot_be_let_go_of_with_a_key() {
    assert!(
        level_is_owed_to_the_next_player(true, false, 40, 80),
        "a held file whose player was begun at 40 with the bar drawn at 80 owes the level to the \
             player that begins when the file is let go of — and letting it go of the hold with a \
             key would start the film at 40, which is the level the hand moved away from"
    );
    assert!(
        !level_is_owed_to_the_next_player(true, false, 80, 80),
        "a held file whose player was begun at the level the bar is drawn at is owed nothing, and \
             the key is the whole of letting it go of the hold: the player that never stopped stays"
    );
    assert!(
        !level_is_owed_to_the_next_player(false, false, 40, 80),
        "a file that is not held has this key pressed on it to stop it, so the answer has to be \
             there: ending the player instead would leave the pin's band showing the desktop"
    );
    assert!(
        !level_is_owed_to_the_next_player(true, true, 40, 80),
        "and a hold that has not reached its player yet is not a player holding at any level: it is \
             a player playing, waiting for exactly this key, which is what delivers it"
    );
}

/// Loop rewind fires `video_launch::REWIND_MARGIN_SECS` (0.1 s) before a measured end.
/// CONTRACT: `rewind_due(playing, duration, position)` is true iff `playing`, `duration` is
/// `Some(d)` with `d > REWIND_MARGIN_SECS`, and `position >= d - REWIND_MARGIN_SECS`.
/// WHY: ffplay's window is already closed at EOF and the rewind is a relaunch
/// (`rewind_launch_seconds`); a held film must not jump; `d <= margin` would rewind at launch.
/// XREF: `src/ui/preview_window/video_launch.rs::rewind_due`.
#[test]
fn a_loop_this_app_gives_is_rewound_short_of_the_end_and_only_where_it_can_be() {
    assert!(
        video_launch::rewind_due(true, Some(8.0), 7.95),
        "a player within the margin of a measured end is sent back before it reaches it"
    );
    assert!(
        !video_launch::rewind_due(true, Some(8.0), 2.0),
        "a player in the middle of the file is left playing it"
    );
    assert!(
        !video_launch::rewind_due(false, Some(8.0), 7.95),
        "a held film is not rewound: a hold that jumped to the beginning would be a hold that \
             did nothing"
    );
    assert!(
        !video_launch::rewind_due(true, None, 7.95),
        "a file whose length nothing has read has no end to be near, and a player begun at zero \
             of it has nothing to be saved from"
    );
    assert!(
        !video_launch::rewind_due(true, Some(0.05), 0.04),
        "a file shorter than the margin is every second inside it, so rewinding it would send \
             the player back the instant it began"
    );
}

/// Only a seeked launch has its loop given by this app (`loop_is_ours(seeked) == seeked`).
/// GOTCHA: FFmpeg 9.0.2, 8 s clip: `-loop 0` alone wraps 0 -> 0; `-loop 0 -ss 6` wraps
/// 5.208 -> 5.208 (last ~2.5 s only). `false` keeps ffplay's `-loop 0` (0 s hover launch); `true`
/// omits it and the app rewinds (`video_launch.rs::rewind_due`).
#[test]
fn only_a_player_that_was_seeked_has_its_loop_given_by_this_app() {
    assert!(
        !video_launch::loop_is_ours(false),
        "a hover begins at zero, and a player wrapping to the beginning by itself is also what \
             keeps a hover from closing its own preview at the last frame of the file"
    );
    assert!(
        video_launch::loop_is_ours(true),
        "a player begun at a second wraps back to that second, so the loop is taken away from \
             it and given by the rewind instead"
    );
}

/// Subtitle filter value for copied/sidecar tracks and `escape_filter_path` spelling.
/// CONTRACT: `subtitle_filter(None, Some(copied), Some(1))` picks `copied.tracks[1]`
/// (subtitle-relative) and quotes it as `subtitles='...'`; `escape_filter_path` maps `\` -> `/`
/// and escapes `:` -> `\:`.
/// GOTCHA: unquoted `subtitles=D\:/...` lets the filtergraph eat the `\` and FFmpeg fails parsing
/// `original_size`; full escape set and the refused apostrophe: `video_launch.rs`.
/// XREF: `src/ui/preview_window/video_launch.rs::{subtitle_filter, escape_filter_path}`.
#[test]
fn subtitles_are_named_the_way_the_filter_that_reads_them_parses() {
    assert_eq!(
        video_launch::escape_filter_path(&PathBuf::from(r"D:\video\clip.srt")),
        "D\\:/video/clip.srt",
        "the colon after the drive letter is the filter's own separator, and the separators \
             themselves need no escaping because forward slashes are what a Windows path API takes"
    );

    let dir = std::env::temp_dir().join(format!("preview-subs-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let first = dir.join("sub0.ass");
    std::fs::write(&first, b"[Script Info]\n").expect("a stand-in copy is writable");
    let chosen = dir.join("sub1.ass");
    std::fs::write(&chosen, b"[Script Info]\n").expect("a stand-in copy is writable");
    let copied = DerivedSubtitles {
        tracks: vec![Some(first), Some(chosen)],
        fonts: None,
    };

    // Track 1 selects `copied.tracks[1]` (`sub1.ass`), not a hard-coded first; the value is quoted
    // once (`subtitles='...'`) so `escape_filter_path`'s backslashes survive the filtergraph parser.
    let filter = video_launch::subtitle_filter(None, Some(&copied), Some(1))
        .expect("a film with a copy has a filter to draw it with");
    assert!(
        filter.starts_with("subtitles='") && filter.contains("sub1.ass"),
        "the value is quoted so the escape survives the filtergraph parser, and the copy the pin \
         is remembering is the one the filter names rather than a hard-coded first: {filter}"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// Park a `MediaType::Video` (external player route) `MediaData` in `CURRENT_MEDIA`; returns the
/// previous slot for the caller to restore. The route is stood in per test
/// (`stand_mpv_in`/`stand_ffplay_in`/`stand_video_engine_in`).
fn stand_video_media() -> Option<MediaData> {
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }
    previous
}

/// Park a `MediaType::NativeVideo` (Windows media engine) `MediaData` in `CURRENT_MEDIA`; returns
/// the previous slot.
/// CONTRACT: `seek_pinned_playback`/`toggle_pinned_playback` dispatch on media kind, not
/// `video_route`, so this is the engine-route arm paired with `stand_video_media`.
fn stand_native_video_media() -> Option<MediaData> {
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::NativeVideo;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }
    previous
}

/// Pin over `film` at `content`, `PinChrome::always()`, transport begun at 30.0 s (duration
/// 200.0 s, subtitle 0), volume level 40 with `playing_at = 40`.
/// No process is begun: tests assert transport state and the commands `mpv_ipc` notes.
fn a_playing_pin(film: &Path, content: ScreenRegion) -> PinnedPreview {
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = film.to_path_buf();
    pin.transport.begun(30.0, true, false);
    pin.transport.duration = Some(200.0);
    pin.transport.subtitle = Some(0);
    pin.volume.level = 40;
    pin.volume.playing_at = 40;
    pin
}

/// Seek on a pinned film across routes: ffplay relaunches at the seek second, mpv sends
/// `seek <s> absolute` over IPC, `NativeVideo` seeks in place; neither mpv nor the engine restarts
/// (`restart_count`).
#[test]
fn a_seek_on_a_pinned_mpv_is_told_to_the_player_and_relaunches_ffplays() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("live-seek-film.mkv");
    clear_restart_count();
    mpv_ipc::clear_noted();

    // Ffplay: `seek_pinned_playback` calls `restart_pinned_player(..., RestartReason::Seek)` ->
    // `restart_count == 1`.
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    stand_pin(Some(a_playing_pin(&film, content)));
    seek_pinned_playback(&film, content, 90.0);
    assert_eq!(
        restart_count(),
        1,
        "a second asked of FFmpeg's player is a player ended and begun again at it"
    );

    // mpv: `mpv_ipc::seek_absolute(101, 90.0)` over the pipe; no relaunch (`restart_count == 0`),
    // bar clock rebased onto 90.0 (`PinTransport::started`).
    clear_restart_count();
    mpv_ipc::clear_noted();
    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    // The ffplay arm above began a player and published its own `VIDEO_PID`; restore 101 for the mpv
    // arm (`mpv_ipc::remember_pipe(101, "test-pipe", false)`).
    VIDEO_PID.store(101, Ordering::SeqCst);
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    stand_pin(Some(a_playing_pin(&film, content)));
    seek_pinned_playback(&film, content, 90.0);
    assert_eq!(
        restart_count(),
        0,
        "mpv is taken to the second while it runs"
    );
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}\n",
            r#"{"command":["seek",90.000,"absolute"],"async":true}"#
        )],
        "and the line names the second the bar was let go at"
    );
    assert_eq!(
        pin_state().and_then(|state| {
            state
                .pin()
                .map(|pin| pin.transport.started.map(|(_, from)| from))
        }),
        Some(Some(90.0)),
        "with the bar's own clock rebased onto that second, since no player was begun at it"
    );

    // NativeVideo: `video_player::seek` in place + `transport.sought(90.0)`; the held film's
    // `paused_at` moves to 90.0; `restart_count == 0`.
    stand_native_video_media();
    clear_restart_count();
    let mut held = a_playing_pin(&film, content);
    held.transport.held(30.0);
    stand_pin(Some(held));
    seek_pinned_playback(&film, content, 90.0);
    assert_eq!(
        restart_count(),
        0,
        "the engine is taken to the second while it runs, which is the arm this pins down"
    );
    assert_eq!(
        pin_state().and_then(|state| state.pin().map(|pin| pin.transport.paused_at)),
        Some(Some(90.0)),
        "and a held file's bar is drawn at the second the engine was taken to"
    );

    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
}

/// Pause/resume on a pinned film: ffplay key post fails for the noted test player (no window) ->
/// relaunch; mpv sends `set_property pause` true/false; `NativeVideo` toggles engine pause state.
/// XREF: `src/ui/preview_window/pin_playback.rs::toggle_pinned_playback`.
#[test]
fn a_pause_on_a_pinned_mpv_is_told_to_the_player_and_relaunches_ffplays_resume() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("live-pause-film.mkv");
    clear_restart_count();
    mpv_ipc::clear_noted();

    // Ffplay resume: no window for the noted player -> `video_key_pause()` false ->
    // `restart_pinned_player` at 30.0 (`RestartReason::Engine`), `restart_count == 1`.
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    let mut held = a_playing_pin(&film, content);
    held.transport.held(30.0);
    held.transport.started = None;
    stand_pin(Some(held));
    let transport = pinned_playback_state().expect("a pin is up").2;
    toggle_pinned_playback(&film, content, transport);
    assert_eq!(
        restart_count(),
        1,
        "a resume with no window to post a key to is a player begun again"
    );

    // mpv: first toggle holds (`set_paused(true)` + `held(playhead)`), second resumes
    // (`set_paused(false)` + `released(from)`); `restart_count == 0`.
    clear_restart_count();
    mpv_ipc::clear_noted();
    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    // The ffplay arm above began a player and published its own `VIDEO_PID`; restore 101 for the mpv
    // arm (`mpv_ipc::remember_pipe(101, "test-pipe", false)`).
    VIDEO_PID.store(101, Ordering::SeqCst);
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    stand_pin(Some(a_playing_pin(&film, content)));
    let transport = pinned_playback_state().expect("a pin is up").2;
    toggle_pinned_playback(&film, content, transport);
    let transport = pinned_playback_state().expect("a pin is up").2;
    toggle_pinned_playback(&film, content, transport);
    assert_eq!(
        restart_count(),
        0,
        "mpv is told to hold and to go: nothing is begun"
    );
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![
            format!(
                "{}\n",
                r#"{"command":["set_property","pause",true],"async":true}"#
            ),
            format!(
                "{}\n",
                r#"{"command":["set_property","pause",false],"async":true}"#
            ),
        ],
        "the hold and the release are mpv's own pause property"
    );

    // NativeVideo: `video_player::set_paused(playing)` + `held`/`released`; no relaunch and no mpv IPC
    // line.
    stand_native_video_media();
    clear_restart_count();
    mpv_ipc::clear_noted();
    stand_pin(Some(a_playing_pin(&film, content)));
    let transport = pinned_playback_state().expect("a pin is up").2;
    toggle_pinned_playback(&film, content, transport);
    assert_eq!(
        restart_count(),
        0,
        "the engine's own pause is a state, not a player begun again"
    );
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "and the engine listens on no pipe for one to be written to"
    );

    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
}

/// A play press on a film held at its own end relaunches ffplay at the top.
/// WHY: ffplay has no key/command channel and resuming at EOF plays the tail out and lets its
/// window close (band = desktop behind the play button). `toggle_pinned_playback` treats
/// `paused_at >= duration > 0` as finished and calls
/// `restart_pinned_player(path, content, 0.0, false, RestartReason::End)`.
/// XREF: `src/ui/preview_window/pin_playback.rs::toggle_pinned_playback`.
#[test]
fn a_press_over_a_finished_ffplay_film_begins_it_again_at_the_top() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("finished-film.mkv");
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    clear_restart_count();
    ffplay_window::clear_pause_posts();

    // Film held at its own end (`paused_at == duration == 200.0`, `started == None`), as
    // `video_retire.rs::loop_ended_pinned_player`'s Pause hold leaves it.
    let mut finished = a_playing_pin(&film, content);
    finished.transport.held(200.0);
    finished.transport.started = None;
    stand_pin(Some(finished));
    let transport = pinned_playback_state().expect("a pin is up").2;
    toggle_pinned_playback(&film, content, transport);

    assert_eq!(
        restart_count(),
        1,
        "the film is begun again rather than resumed where it stands"
    );
    assert_eq!(
        ffplay_window::pause_posts(),
        0,
        "and the player is never told to hold: a resume at the end of the file is the last frames of \
         it played out of a player that then closes its own window"
    );
    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert_eq!(
        transport.started.map(|(_, from)| from),
        Some(0.0),
        "and the second it is begun at is the top of the file"
    );
    assert_eq!(transport.paused_at, None);
    assert!(pin_is_playing(&transport));

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
}

/// Play pressed on a collapsed pin's bubble with a written park
/// (`Preview Settings -> Video -> Pin Mode -> Pause on Minimize` on).
/// CONTRACT: `toggle_pinned_by_key` with `pin_is_collapsed()` and `pin_bubble_pause() == Some`
/// gives the park back via `put_back_bubble_playback` (restart at the park second) and clears it,
/// and sets `pin.bubble_run = true`; `settle_bubble_playback` then returns early (no re-park).
/// A second press finds no park -> ordinary `toggle_pinned_playback` hold; the hold survives
/// `restore_pin` (not a park, nothing to give back).
/// XREF: `src/ui/preview_window/pin_playback.rs::toggle_pinned_by_key`,
/// `src/ui/preview_window/pin_bubble.rs::settle_bubble_playback`.
#[test]
fn a_play_on_a_collapsed_pins_bubble_gives_the_park_back_and_keeps_it() {
    let _room = the_room_to_itself();
    let _switches = PausePreviewSettings::stood_at(true, true);
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("bubble-play-film.mkv");
    clear_restart_count();
    mpv_ipc::clear_noted();

    // Ffplay park state: `bubble_pause = Some(BubblePause::Player(30.0))`, transport held at 30.0 with
    // `started = None` (player ended at the park second, `bubble_playback_to_park`).
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    let mut parked = a_playing_pin(&film, content);
    parked.collapsed = true;
    parked.bubble_pause = Some(BubblePause::Player(30.0));
    parked.transport.held(30.0);
    parked.transport.started = None;
    stand_pin(Some(parked));

    let mut started = None;
    let mut offset = 0.0;
    toggle_pinned_by_key(&mut started, &mut offset, &mut None);

    assert_eq!(
        restart_count(),
        1,
        "the press begins the player again: the park the collapse wrote is given back the road a \
              restore gives one back"
    );
    assert!(
        pin_bubble_pause().is_none(),
        "the bubble holds no park for the film it has just given back"
    );
    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("a pin is up");
    assert_eq!(
        transport.started.map(|(_, from)| from),
        Some(30.0),
        "and it is begun at the second the park wrote down"
    );
    assert!(pin_is_playing(&transport), "the film is going again");

    // `settle_bubble_playback` on the collapsed pin: `bubble_run == true` makes it stand down, so
    // nothing is re-parked and the film stays playing.
    settle_bubble_playback(&mut started, &mut offset);
    assert!(
        pin_bubble_pause().is_none(),
        "the switches do not park the film back over the hand that asked for it"
    );
    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("a pin is up");
    assert!(
        transport.started.is_some() && transport.paused_at.is_none(),
        "and the film is still going, which is what the press asked for"
    );

    // Second press: ordinary hold (`hold_pinned_player_without_a_key` here — no window for the key),
    // not a park; `restore_pin` leaves the hold standing.
    toggle_pinned_by_key(&mut started, &mut offset, &mut None);
    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("a pin is up");
    assert!(
        transport.paused_at.is_some(),
        "the press again holds the film where it stands"
    );
    assert!(
        pin_bubble_pause().is_none(),
        "and holds it as a hold rather than as a park: there is nothing for a restore to give back"
    );

    restore_pin(&a_restored_window(), PinRestore::Pressed);
    assert!(
        !pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.collapsed))
            .expect("a pin is up"),
        "the pin is up again"
    );
    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("a pin is up");
    assert!(
        transport.paused_at.is_some(),
        "and the hold is still there: what is not playing is not parked"
    );

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
}

/// Play pressed on a collapsed pin's bubble with no park written (film already held from the bar
/// before collapse -> `bubble_playback_to_park` returns `None` for a non-playing film).
/// CONTRACT: `toggle_pinned_by_key` toggles the player on (relaunch at the held second) and sets
/// `pin.bubble_run = true`; the next `settle_bubble_playback` sees `taken_over` and does not park
/// the film again. Film stays playing until restore or the same press holds it.
/// XREF: `src/ui/preview_window/pin_bubble.rs::settle_bubble_playback`.
#[test]
fn a_play_on_a_collapsed_pins_bubble_that_parked_nothing_keeps_the_film_going() {
    let _room = the_room_to_itself();
    let _switches = PausePreviewSettings::stood_at(true, true);
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("bubble-play-paused-film.mkv");
    clear_restart_count();
    ffplay_window::clear_pause_posts();

    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));

    // Film paused from the bar before collapse: `pin_is_playing` false ->
    // `bubble_playback_to_park` returns `None` (nothing to park).
    let mut paused = a_playing_pin(&film, content);
    paused.collapsed = true;
    paused.transport.held(30.0);
    paused.transport.started = None;
    stand_pin(Some(paused));

    let mut started = None;
    let mut offset = 0.0;
    toggle_pinned_by_key(&mut started, &mut offset, &mut None);

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("a pin is up");
    assert!(
        pin_is_playing(&transport),
        "the press sets the held film going again"
    );

    // `settle_bubble_playback`: switches see the pin collapsed and the film playing, but
    // `pin.bubble_run == true` makes them stand down -> zero pause-key posts, still playing, no park.
    ffplay_window::clear_pause_posts();
    settle_bubble_playback(&mut started, &mut offset);
    assert_eq!(
        ffplay_window::pause_posts(),
        0,
        "the switches do not park the film back: no hold is delivered to any player"
    );
    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("a pin is up");
    assert!(
        pin_is_playing(&transport),
        "the film the hand asked for is still going"
    );
    assert!(
        pin_bubble_pause().is_none(),
        "and the bubble wrote no park for it"
    );

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
    ffplay_window::clear_pause_posts();
}
/// Loop wrap of a pinned film across routes: mpv sends `seek 0 absolute` then `set_property pause
/// false` (resume); ffplay/non-mpv relaunch at `rewind_launch_seconds()` (0.0).
/// XREF: `src/ui/preview_window/video_hw.rs::video_loop_tick`.
#[test]
fn a_loop_wrap_on_a_pinned_mpv_is_told_to_the_player_and_restarts_ffplays() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (0, 0, 320, 240);
    let film = PathBuf::from("live-loop-film.mkv");
    stand_pin(Some(a_playing_pin(&film, content)));
    clear_restart_count();
    mpv_ipc::clear_noted();

    // Pin end of file = Loop (`Preview Settings -> Video -> Pin Mode -> End of File`), hover loop off:
    // the wrap is seek + resume for mpv; a Pause end is held at the top instead, covered by
    // `the_tick_takes_a_pausing_film_back_to_its_top_and_holds_it_there`.
    let _jumps = VideoJumps::set(false, PinEndOfFile::Loop);

    // Move the record's pass origin 9 s back on a duration 8.0 s record: next tick's `rewind_due` is
    // true.
    let a_pass_has_run = || {
        if let Ok(mut slot) = VIDEO_LOOP.lock() {
            if let Some(loop_) = slot.as_mut() {
                loop_.at = Instant::now() - Duration::from_secs(9);
            }
        }
    };

    // Ffplay route: `video_loop_tick` falls to
    // `restart_pinned_player(..., 0.0, false, RestartReason::End)` -> `restart_count == 1`.
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    note_video_loop(101, &film, content, 0.0, Some(8.0));
    a_pass_has_run();
    assert!(video_loop_tick(true, true), "the tick takes the film back");
    assert_eq!(
        restart_count(),
        1,
        "a loop FFmpeg's player cannot be told takes a player begun again"
    );

    // mpv route: `seek_absolute(101, 0.0)` + `set_paused(101, false)`; the process stays
    // (`restart_count == 0`).
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
    clear_restart_count();
    mpv_ipc::clear_noted();
    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    // The ffplay arm above began a player and published its own `VIDEO_PID`; restore 101 for the mpv
    // arm (`mpv_ipc::remember_pipe(101, "test-pipe", false)`).
    VIDEO_PID.store(101, Ordering::SeqCst);
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    note_video_loop(101, &film, content, 0.0, Some(8.0));
    a_pass_has_run();
    assert!(video_loop_tick(true, true), "the tick sends the film back");
    assert_eq!(
        restart_count(),
        0,
        "mpv is told to go back rather than begun again"
    );
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![
            format!(
                "{}\n",
                r#"{"command":["seek",0.000,"absolute"],"async":true}"#
            ),
            format!(
                "{}\n",
                r#"{"command":["set_property","pause",false],"async":true}"#
            ),
        ],
        "the wrap is a seek to the beginning, which is the only second a loop can restart at, and \
         then the play that brings back a film mpv had paused on its last frame: mpv keeps a pause \
         across a seek, so a wrap that arrived after the pass had ended would otherwise leave the \
         film standing at its first frame, silent, for good"
    );

    // Non-mpv route: mpv stood out (`stand_mpv_in(false)`), so `video_route` is not `Mpv` (the Mpv
    // choice falls back to Best; Ffmpeg absent -> Native/NoPreview); the rewind arm relaunches ->
    // `restart_count == 1`.
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(false));
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
    clear_restart_count();
    mpv_ipc::clear_noted();
    VIDEO_PID.store(101, Ordering::SeqCst);
    note_video_loop(101, &film, content, 0.0, Some(8.0));
    a_pass_has_run();
    assert!(
        video_loop_tick(true, true),
        "the tick takes the engine's film back"
    );
    assert_eq!(
        restart_count(),
        1,
        "a loop nothing can be told takes a player begun again on the engine's route too"
    );

    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
}

/// The loop clock starts when the film begins playing (`PlayerWait::Arrived`), not at process
/// spawn: mpv spawn -> first frame is 0.2-0.4 s with `--hwdec=auto` (measured on 0.41.0), and a
/// clock started at spawn reaches the pass end early, cutting that startup time off every wrap's
/// tail.
/// XREF: `src/ui/preview_window/video_hw.rs::rebase_video_loop_clock`.
#[test]
fn the_loop_clock_is_moved_onto_the_moment_the_film_began_playing() {
    let _room = the_room_to_itself();

    let content = (0, 0, 320, 240);
    let film = PathBuf::from("slow-to-open-film.mkv");
    note_video_loop(101, &film, content, 0.0, Some(8.0));

    let position = || {
        VIDEO_LOOP
            .lock()
            .ok()
            .and_then(|slot| slot.as_ref().map(|loop_| loop_.position()))
            .unwrap_or_default()
    };
    // Launch state: clock started at spawn, 2 s ahead of the picture (record `at = now - 2 s`).
    let ahead_by = |seconds: u64| {
        if let Ok(mut slot) = VIDEO_LOOP.lock() {
            if let Some(loop_) = slot.as_mut() {
                loop_.at = Instant::now() - Duration::from_secs(seconds);
            }
        }
    };

    ahead_by(2);
    assert!(
        position() >= 2.0,
        "a clock started at the spawn stands ahead of the picture by the time the player spent \
         opening the file, which is what the rewind is posted early by"
    );

    rebase_video_loop_clock(101);
    assert!(
        position() < 0.5,
        "the frame the player has just put up is the beginning of the pass, so the clock is moved \
         onto this moment and measures the film from where it actually is"
    );

    // Another pid (`202`): `rebase_video_loop_clock` is pid-guarded, so the record keeps its 2 s-ahead
    // clock.
    ahead_by(2);
    rebase_video_loop_clock(202);
    assert!(
        position() >= 2.0,
        "a clock belonging to another player is left where it stands"
    );

    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
}

/// Test guard for the two end-of-file settings a film on screen obeys: hover loop
/// (`config.video_loop`) and pin end of file (`config.pin_mode_video_end_of_file`); restores both
/// on drop.
struct VideoJumps {
    hover: bool,
    pin: PinEndOfFile,
}

impl VideoJumps {
    fn set(hover: bool, pin: PinEndOfFile) -> Self {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = VideoJumps {
            hover: config.video_loop,
            pin: config.pin_mode_video_end_of_file,
        };
        config.video_loop = hover;
        config.pin_mode_video_end_of_file = pin;
        was
    }
}

impl Drop for VideoJumps {
    fn drop(&mut self) {
        if let Ok(mut config) = CONFIG.lock() {
            config.video_loop = self.hover;
            config.pin_mode_video_end_of_file = self.pin;
        }
    }
}

/// A pinned mpv film with `Pause` end of file is taken to its first frame and held there.
/// CONTRACT: `video_loop_tick` mpv arm: `seek_absolute(pid, 0.0)` ->
/// `pin_video_pauses_at_the_top(path)` -> `set_paused(pid, true)` -> clock `from = 0.0`,
/// `at = now` -> `transport.held(0.0)`. No seek on the play press (`toggle_pinned_playback`): a
/// seek against a player stopped at EOF restarts mpv's chain and drops the picture.
/// XREF: `src/ui/preview_window/video_hw.rs::video_loop_tick`.
#[test]
fn the_tick_takes_a_pausing_film_back_to_its_top_and_holds_it_there() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (0, 0, 320, 240);
    let film = PathBuf::from("paused-at-the-top-film.mkv");
    stand_pin(Some(a_playing_pin(&film, content)));
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    mpv_ipc::clear_noted();

    let _jumps = VideoJumps::set(false, PinEndOfFile::Pause);
    assert!(
        pin_video_pauses_at_the_top(&film),
        "the film on screen is the pinned one whose end of file pauses"
    );
    note_video_loop(101, &film, content, 0.0, Some(8.0));
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        if let Some(loop_) = slot.as_mut() {
            loop_.at = Instant::now() - Duration::from_secs(9);
        }
    }

    assert!(
        video_loop_tick(
            true,
            pin_video_loops(&film) || pin_video_pauses_at_the_top(&film)
        ),
        "the tick takes the film back, which is the one road this end of file has for mpv"
    );
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![
            format!("{}\n", r#"{"command":["seek",0.000,"absolute"],"async":true}"#),
            format!(
                "{}\n",
                r#"{"command":["set_property","pause",true],"async":true}"#
            ),
        ],
        "the film is taken to its top and *held* there: the pause is the half a seek cannot do, and \
         it is what leaves the play button a plain resume to make"
    );

    let (from, at) = VIDEO_LOOP
        .lock()
        .ok()
        .and_then(|slot| slot.as_ref().map(|loop_| (loop_.from, loop_.at)))
        .expect("the loop's clock is where it was left");
    assert_eq!(from, 0.0, "the pass the film waits on begins at its top");
    assert!(
        at.elapsed() < Duration::from_secs(1),
        "and from this moment, which is when it was taken there"
    );

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert_eq!(
        transport.paused_at,
        Some(0.0),
        "and the bar stands at the top with the picture rather than at the end"
    );
    assert!(
        !pin_is_playing(&transport),
        "so the button over it is the play button a held film is owed"
    );

    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A pinned film's loop follows the pin's end of file (`pin_video_loops(path)`), not the hover
/// loop it was launched under. An adopted mpv player is not begun again at take-up, so the tick
/// asks live: `pin_video_loops` -> `current_pin_mode_video_end_of_file() == Loop`. End of File =
/// Loop then wraps with hover loop off, and Continue steps unopposed.
/// XREF: `src/ui/preview_window/video_playback.rs::pin_video_loops`, `video_hw.rs::video_loop_action`.
#[test]
fn a_pinned_films_loop_is_the_pins_own_end_of_file_and_not_the_hovers() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (0, 0, 320, 240);
    let film = PathBuf::from("pinned-loop-film.mkv");
    stand_pin(Some(a_playing_pin(&film, content)));
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    mpv_ipc::clear_noted();
    clear_restart_count();

    // Record as a hover launch left it: pass origin 9 s ago on a duration 8.0 s record -> wrap due.
    let a_pass_has_run = || {
        if let Ok(mut slot) = VIDEO_LOOP.lock() {
            if let Some(loop_) = slot.as_mut() {
                loop_.at = Instant::now() - Duration::from_secs(9);
            }
        }
    };

    // Hover loop off + pin end of file Loop: `pin_video_loops(film)` is true -> tick wraps
    // (seek 0.0 + pause false).
    let _jumps = VideoJumps::set(false, PinEndOfFile::Loop);
    assert!(
        pin_video_loops(&film),
        "the end of file of the film on screen is the pin's rather than the hover's, which is what a \
         record made for the hover's player has to be read by"
    );
    note_video_loop(101, &film, content, 0.0, Some(8.0));
    a_pass_has_run();
    assert!(
        video_loop_tick(true, pin_video_loops(&film)),
        "and the tick takes it back: for a pinned mpv film this tick is the only road the loop has, \
         the player being one a take-up does not begin again"
    );
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![
            format!(
                "{}\n",
                r#"{"command":["seek",0.000,"absolute"],"async":true}"#
            ),
            format!(
                "{}\n",
                r#"{"command":["set_property","pause",false],"async":true}"#
            ),
        ],
        "the wrap is the seek and the play, the same as a hover's"
    );

    // Other way: hover loop on + pin end of file Continue -> `pin_video_loops` false -> tick returns
    // false and posts nothing; the walk owns the end.
    drop(_jumps);
    let _jumps = VideoJumps::set(true, PinEndOfFile::Continue);
    assert!(
        !pin_video_loops(&film),
        "a pinned film the pin's end of file steps on rather than loops is not one this app gives a loop to"
    );
    note_video_loop(101, &film, content, 0.0, Some(8.0));
    a_pass_has_run();
    mpv_ipc::clear_noted();
    assert!(
        !video_loop_tick(true, pin_video_loops(&film)),
        "so the tick leaves it alone, and the end is the walk's to answer (see \
         `loop_ended_pinned_player`)"
    );
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "and nothing was told to the player at all"
    );

    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
}

/// A `MediaType::Video` pin whose noted player (`PlayerProcess::Noted(101)`) is still up.
/// INVARIANT: `is_video_process_running` reads `CURRENT_MEDIA.video_process` and `try_wait`s it;
/// `Noted` returns `Ok(None)`, so it counts as running forever — stand-in for mpv
/// (`--keep-open=yes --keep-open-pause=no`) holding its last frame at EOF. Noted ids are odd;
/// nothing is spawned. XREF: `src/ui/preview_window/video_playback.rs::PlayerProcess`.
fn stand_live_video_media() -> Option<MediaData> {
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    video.video_process = Some(video_playback::PlayerProcess::Noted(101));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }
    previous
}

/// Set the transport clock to stand `reached` seconds ago from `from = 0.0`, modelling a live
/// player whose pass has already run out.
fn a_pass_that_has_run_out(reached: Duration) {
    update_pin_transport(|transport| {
        transport.started = Some((Instant::now() - reached, 0.0));
    });
}

/// A live pass ends at the file's own length, with no grace.
/// CONTRACT: `pass_ended(reached, duration)` = `duration > 0 && reached >= duration`;
/// `player_end` keeps `FILM_END_GRACE_SECONDS` (5.0 s) for a gone player (`playing && !retiring`),
/// which must not be applied to a live one (that started the next file 5 s early).
/// XREF: `src/ui/preview_window/video_retire.rs::{pass_ended, player_end}`.
#[test]
fn a_pass_still_being_played_ends_at_the_length_of_its_file() {
    assert!(
        !pass_ended(195.0, Some(200.0)),
        "five seconds of a film still to play is not its end"
    );
    assert!(
        pass_ended(200.0, Some(200.0)),
        "the length of the file is, and it is the only reading that is"
    );
    assert!(pass_ended(201.0, Some(200.0)));
    assert!(
        !pass_ended(30.0, None),
        "a file whose length nothing has read has no end to be at"
    );
    assert_eq!(
        player_end(true, 195.0, Some(200.0), false),
        PlayerEnd::Finished,
        "while the gone-player reading keeps the grace it was written for"
    );
}

/// A live mpv film with `Pause` end of file is left to `video_loop_tick`'s rewind when
/// `rewind_due` holds, and settled here only when the rewind cannot take it home.
/// CONTRACT: `loop_ended_pinned_player` returns false for `pin_video_pauses_at_the_top(path)` &&
/// `rewind_due(true, duration, reached)`; the later `video_loop_tick` seeks to top, pauses and
/// writes `held(0.0)`. Writing `held` here would make `video_loop_action` take its `Held` arm
/// (`!playing`) and skip the rewind. A film `rewind_due` refuses (`duration <= 0.1 s`) falls
/// through to the Pause hold arm: `player_gone(duration.unwrap_or(reached).min(reached))`.
/// XREF: `src/ui/preview_window/video_retire.rs::loop_ended_pinned_player`.
#[test]
fn the_end_of_file_that_pauses_is_left_to_the_rewind_where_it_can_take_the_film() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_live_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("live-end-film.mkv");
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    stand_pin(Some(a_playing_pin(&film, content)));
    let _jumps = VideoJumps::set(false, PinEndOfFile::Pause);

    assert!(
        is_video_process_running(),
        "the film's player is the one thing this reading is about, and this test stood one up"
    );

    // Clock 200 s ago on a 200 s duration: `pass_ended` true; mpv is still live (`Noted`).
    a_pass_that_has_run_out(Duration::from_secs(200));

    let mut wait = None;
    assert!(
        !loop_ended_pinned_player(None, &mut wait, false),
        "the rewind owns this end of file, and what it is owed is a film this app still reads as \
         playing"
    );
    assert!(
        wait.is_none(),
        "an end of file that pauses asks for no walk, and no player begun again"
    );

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert!(
        transport.paused_at.is_none(),
        "nothing is written down as held here: the by-passed reading of the film's end is what the \
         rewind is asked to take it home for"
    );
    assert!(transport.started.is_some());
    assert!(
        pin_is_playing(&transport),
        "so the button goes on saying that something is playing, which is what the rewind is owed"
    );

    // `duration = 0.05` <= `REWIND_MARGIN_SECS` 0.1: `rewind_due` false, so the Pause hold arm owns
    // this end (`player_gone(0.05)` -> `paused_at = Some(0.05)`, `started = None`).
    update_pin_transport(|transport| transport.duration = Some(0.05));
    a_pass_that_has_run_out(Duration::from_millis(50));
    let mut wait = None;
    assert!(
        loop_ended_pinned_player(None, &mut wait, false),
        "the end of a film too short to be rewound is answered here"
    );
    assert!(wait.is_none(), "and it asks for no walk either");

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert_eq!(
        transport.paused_at,
        Some(0.05),
        "with the bar stopped at the film's own end rather than sweeping past it"
    );
    assert!(transport.started.is_none());
    assert!(!pin_is_playing(&transport));

    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Action for a `NativeVideo` pinned pass end (`answer_native_pass_end`); returns whether it acted.
/// `Hold`: `video_player::seek(rewind_launch_seconds())` (0.0) + `set_paused(true)` +
/// `PinTransport::held(0.0)`. `Walk`: `video_player::stop()` + `ask_pin_walk(path, 1, anchor)` +
/// `*wait = Some(PinWait::new())`. `Nothing`: no-op.
/// The engine loops itself (`SetLoop = pin_video_loops(path)`), so `Loop` never reaches here.
/// XREF: `src/ui/preview_window/video_retire.rs::answer_native_pass_end`.
#[test]
fn a_native_pass_end_takes_its_film_home_or_asks_for_the_next_one() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let content = (0, 0, 320, 240);
    let film = PathBuf::from("native-end-film.mkv");
    stand_pin(Some(a_playing_pin(&film, content)));

    let mut wait = None;
    assert!(
        answer_native_pass_end(NativePassEnd::Hold, &film, None, &mut wait),
        "the end of a pass that pauses is answered here"
    );
    assert!(wait.is_none(), "a pause asks for no walk");

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert_eq!(
        transport.paused_at,
        Some(0.0),
        "with the bar held at the top the film has been taken to rather than at the end of the file"
    );
    assert!(!pin_is_playing(&transport));
    assert!(
        transport.started.is_some(),
        "and the clock a pass is measured by is left where it was: the engine's own position is what \
         this bar is read from while the film is held"
    );

    // `Walk`: `video_player::stop()` clears the engine session, `ask_pin_walk` queues the next file,
    // and `*wait` is armed.
    assert!(
        answer_native_pass_end(NativePassEnd::Walk, &film, None, &mut wait),
        "an end of file that steps on asks for the next file"
    );
    assert!(wait.is_some(), "and waits for the answer");
    assert!(
        !answer_native_pass_end(NativePassEnd::Nothing, &film, None, &mut wait),
        "while an end of file that asks for nothing writes nothing at all"
    );

    // Clear the queued walk from `PIN_JOBS.0` so another test cannot see it.
    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }

    stand_pin(previous_pin);
}

/// Pure decision for a `NativeVideo` pinned pass end:
/// `native_pass_end(end_of_file, playing, due_home)`.
/// CONTRACT: `!playing || !due_home` -> `Nothing`; `Loop` -> `Nothing` (engine loops itself via
/// `SetLoop = pin_video_loops(path)`); `Continue` -> `Walk`; `Pause` -> `Hold`. `due_home` is
/// `video_launch::rewind_due(true, duration, position)` (0.1 s before the end).
/// XREF: `src/ui/preview_window/video_retire.rs::native_pass_end`.
#[test]
fn a_native_films_end_of_file_is_read_off_the_engines_own_clock() {
    assert_eq!(
        native_pass_end(PinEndOfFile::Loop, true, true),
        NativePassEnd::Nothing,
        "a film the engine loops itself is not one this app answers the end of"
    );
    assert_eq!(
        native_pass_end(PinEndOfFile::Continue, true, true),
        NativePassEnd::Walk,
        "an end that steps on is the walk's next file"
    );
    assert_eq!(
        native_pass_end(PinEndOfFile::Pause, true, true),
        NativePassEnd::Hold,
        "and an end that pauses is the film taken home and held there"
    );
    assert_eq!(
        native_pass_end(PinEndOfFile::Continue, true, false),
        NativePassEnd::Nothing,
        "a pass with its margin still to run asks for nothing"
    );
    assert_eq!(
        native_pass_end(PinEndOfFile::Pause, true, false),
        NativePassEnd::Nothing
    );
    assert_eq!(
        native_pass_end(PinEndOfFile::Pause, false, true),
        NativePassEnd::Nothing,
        "and a film this app is holding is not taken home again"
    );
}

/// A pinned live ffplay film with `Pause` end of file is relaunched at 0.0 held, one
/// `REWIND_MARGIN_SECS` (0.1 s) before its end (before it, e.g. 199 of 200 s, nothing happens).
/// CONTRACT: within margin on route `Ffplay`, `loop_ended_pinned_player` calls
/// `restart_pinned_player(path, content, 0.0, true, RestartReason::End)` -> `begun(0.0, pid != 0,
/// true)` -> `paused_at = Some(0.0)` + `pending_hold` (delivered by `settle_pending_hold`).
/// WHY: ffplay has no command channel and closes its window at EOF (band = desktop); a hover's
/// 0 s ffplay keeps `-loop 0` (`loop_is_ours(false)`), and a pin adopts it unrelaunched.
/// XREF: `src/ui/preview_window/video_retire.rs::loop_ended_pinned_player`.
#[test]
fn the_end_of_file_that_pauses_takes_a_ffplay_film_home_and_holds_it() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_live_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("live-pausing-film.mkv");
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    stand_pin(Some(a_playing_pin(&film, content)));
    let _jumps = VideoJumps::set(true, PinEndOfFile::Pause);
    clear_restart_count();

    assert!(
        !pin_video_pauses_at_the_top(&film),
        "a rewind this app can only answer with a player begun again at zero is not this route's"
    );

    // Record with a wrap due (origin 201 s ago, duration 200 s), but `loops` is false: pin end of file
    // Pause and `pin_video_pauses_at_the_top` requires `VideoRoute::Mpv`, so `video_loop_tick` returns
    // `CarryOn` and leaves the record untouched (a rewind here would relaunch a playing player).
    note_video_loop(101, &film, content, 0.0, Some(200.0));
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        if let Some(loop_) = slot.as_mut() {
            loop_.at = Instant::now() - Duration::from_secs(201);
        }
    }
    assert!(
        !video_loop_tick(
            true,
            pin_video_loops(&film) || pin_video_pauses_at_the_top(&film)
        ),
        "so the tick leaves it where it is rather than beginning it again"
    );
    assert_eq!(
        restart_count(),
        0,
        "which is the whole of the fault: a rewind here is a player begun again, playing"
    );
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }

    // `reached = 199` of 200: `rewind_due` false (needs >= 199.9); `loop_ended_pinned_player` returns
    // false and nothing restarts.
    a_pass_that_has_run_out(Duration::from_secs(199));
    let mut wait = None;
    assert!(
        !loop_ended_pinned_player(None, &mut wait, false),
        "a film with a second of its pass still to run is left alone"
    );
    assert_eq!(restart_count(), 0, "and nothing is begun for it");

    // `reached = 200`: inside the margin -> restart at 0.0 with `holding = true`.
    a_pass_that_has_run_out(Duration::from_secs(200));
    assert!(
        loop_ended_pinned_player(None, &mut wait, false),
        "the last tenth of a second is where the film is taken home"
    );
    assert!(wait.is_none(), "a pause asks for no walk");
    assert_eq!(
        restart_count(),
        1,
        "FFmpeg's player cannot be taken anywhere while it runs: the film comes home as a player \
         begun again at the top"
    );

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert_eq!(
        transport.paused_at,
        Some(0.0),
        "with the bar held at the top the film was taken to rather than at the end it was at"
    );
    assert!(
        transport.pending_hold,
        "and the hold owed to the player whose window is not up yet, which the tick delivers"
    );

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
}

/// A pinned live ffplay film with `Pause` end of file whose duration `rewind_due` always refuses
/// (`duration <= REWIND_MARGIN_SECS`, 0.1 s) is held at its end here.
/// CONTRACT: a 0.05 s film falls through to the Pause hold arm: `held = 0.05`; live `Ffplay` ->
/// `video_key_pause()` (one `PAUSE_POSTS` count; no window for the noted player -> false) ->
/// `hold_pinned_player_without_a_key(0.05)` -> `player_gone(0.05)`.
/// WHY: such an ffplay may carry `-loop 0` from hover launch and wrap itself; the posted pause key
/// is its only command channel.
/// XREF: `src/ui/preview_window/video_retire.rs::loop_ended_pinned_player`.
#[test]
fn the_end_of_file_that_pauses_stops_a_film_the_rewind_cannot_take_home() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_live_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("live-pausing-film.mkv");
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    let mut tiny = a_playing_pin(&film, content);
    tiny.transport.duration = Some(0.05);
    stand_pin(Some(tiny));
    let _jumps = VideoJumps::set(true, PinEndOfFile::Pause);
    ffplay_window::clear_pause_posts();
    clear_restart_count();

    assert!(
        !pin_video_pauses_at_the_top(&film),
        "a rewind this app can only answer with a player begun again at zero is not this route's"
    );

    // `reached = 0.05`, duration 0.05: `rewind_due` false; Pause hold arm -> `video_key_pause` (one
    // counted post, no window) -> `hold_pinned_player_without_a_key(0.05)`.
    a_pass_that_has_run_out(Duration::from_millis(50));
    let mut wait = None;
    assert!(
        loop_ended_pinned_player(None, &mut wait, false),
        "the end of a film whose player cannot be taken home is answered here"
    );
    assert!(wait.is_none(), "a pause asks for no walk");
    assert_eq!(
        ffplay_window::pause_posts(),
        1,
        "the player is held where it is by the same key the play button posts"
    );

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert_eq!(
        transport.paused_at,
        Some(0.05),
        "the bar stands at the film's own end rather than sweeping past it"
    );
    assert!(!pin_is_playing(&transport));

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
}

/// A pinned `Continue` film waits for its own end (`pass_ended`, no grace) and stops the bar there
/// while the walk is out.
/// CONTRACT: `reached < duration` -> false, no wait (196 of 200 s); `reached >= duration` ->
/// `ask_pin_walk(path, 1, anchor)` + `*wait = Some(PinWait::new())`, then `player_gone(duration)`
/// -> `paused_at = Some(200.0)`, `started = None`.
/// WHY: the 5 s gone-player grace (`FILM_END_GRACE_SECONDS`) cut the tail off live films.
/// XREF: `src/ui/preview_window/video_retire.rs::loop_ended_pinned_player`.
#[test]
fn the_end_of_file_that_continues_waits_for_the_films_own_end() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_live_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("live-continue-film.mkv");
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    stand_pin(Some(a_playing_pin(&film, content)));
    let _jumps = VideoJumps::set(false, PinEndOfFile::Continue);

    // `reached = 196` of 200: inside the 5 s grace but `pass_ended` has no grace -> no action, no
    // walk.
    a_pass_that_has_run_out(Duration::from_secs(196));
    let mut wait = None;
    assert!(
        !loop_ended_pinned_player(None, &mut wait, false),
        "a film with four seconds still to play is not a film that has ended"
    );
    assert!(wait.is_none(), "and no walk is asked for yet");

    // `reached = 201`: pass ended -> walk asked + wait armed; bar held at 200.0 via
    // `player_gone(200.0)`.
    a_pass_that_has_run_out(Duration::from_secs(201));
    assert!(
        loop_ended_pinned_player(None, &mut wait, false),
        "the film's own end is where the next file is asked for"
    );
    assert!(wait.is_some(), "and the answer is waited for");

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert_eq!(
        transport.paused_at,
        Some(200.0),
        "the bar stands at the film's end while the walk is out, not sweeping past it"
    );
    assert!(transport.started.is_none());
    assert!(!pin_is_playing(&transport));

    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// An mpv pipe wrap moves the pin's bar onto the new pass as well as the loop clock.
/// CONTRACT: `video_loop_tick` mpv arm sets loop `from = 0.0`, `at = now`, and when
/// `pinned_path() == path` calls `transport.released(0.0)` (rebases `started = Some((now, 0.0))`,
/// clears `paused_at`) or `held(0.0)` for `pin_video_pauses_at_the_top` (sets `paused_at` only).
/// A pipe wrap is not a relaunch, so `transport.begun` never runs.
/// XREF: `src/ui/preview_window/video_hw.rs::video_loop_tick`.
#[test]
fn an_mpv_wrap_moves_the_pins_bar_onto_the_pass_it_began() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("live-wrap-film.mkv");
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    stand_pin(Some(a_playing_pin(&film, content)));
    let _jumps = VideoJumps::set(true, PinEndOfFile::Loop);
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    mpv_ipc::clear_noted();

    note_video_loop(101, &film, content, 0.0, Some(8.0));
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        if let Some(loop_) = slot.as_mut() {
            loop_.at = Instant::now() - Duration::from_secs(9);
        }
    }

    assert!(video_loop_tick(true, true), "a pass that has run out wraps");
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![
            format!(
                "{}\n",
                r#"{"command":["seek",0.000,"absolute"],"async":true}"#
            ),
            format!(
                "{}\n",
                r#"{"command":["set_property","pause",false],"async":true}"#
            ),
        ],
        "the wrap is still the seek and the play, and nothing else is told to the player"
    );

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert_eq!(
        transport.started.map(|(_, from)| from),
        Some(0.0),
        "the bar's clock is moved onto the second the wrap began the pass at"
    );
    assert!(
        transport
            .started
            .is_some_and(|(at, _)| at.elapsed() < Duration::from_secs(1)),
        "and from this moment, which is where the picture is"
    );
    assert!(
        transport.paused_at.is_none(),
        "a wrapped pass is a playing one"
    );

    drop(_jumps);
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// An mpv pipe seek rebases the loop clock with the bar (`rebase_video_loop_clock_to(pid,
/// seconds)`), so the next tick does not read the seek as a finished pass and wrap.
/// XREF: `src/ui/preview_window/video_hw.rs::rebase_video_loop_clock_to`.
#[test]
fn an_mpv_seek_moves_the_loops_clock_onto_the_second() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("live-seek-clock-film.mkv");
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    stand_pin(Some(a_playing_pin(&film, content)));
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    mpv_ipc::clear_noted();

    // Pass clock 199 s into a 200 s film: next tick's `rewind_due` would be true without the rebase.
    note_video_loop(101, &film, content, 0.0, Some(200.0));
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        if let Some(loop_) = slot.as_mut() {
            loop_.at = Instant::now() - Duration::from_secs(199);
        }
    }

    seek_pinned_playback(&film, content, 150.0);
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}\n",
            r#"{"command":["seek",150.000,"absolute"],"async":true}"#
        )],
        "the seek is a command to the player, and nothing else is told to it"
    );

    let (from, at) = VIDEO_LOOP
        .lock()
        .ok()
        .and_then(|slot| slot.as_ref().map(|loop_| (loop_.from, loop_.at)))
        .expect("the loop's clock is where it was left");
    assert_eq!(
        from, 150.0,
        "the pass is measured from the second it was taken to"
    );
    assert!(
        at.elapsed() < Duration::from_secs(1),
        "and from this moment, which is when the seek was sent"
    );

    // Bar clock also moved: `seek_pinned_playback` writes `started = Some((now, 150.0))`.
    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert_eq!(transport.started.map(|(_, from)| from), Some(150.0));

    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Play press on a film the tick holds at its top is `set_property pause=false` and no seek.
/// CONTRACT: `paused_at = Some(0.0)`, `duration = 200.0` -> not finished ->
/// `toggle_pinned_playback` calls `set_paused(pid, false)` -> `released(0.0)` +
/// `rebase_video_loop_clock_to(pid, 0.0)`. Seek is only for `paused_at >= duration` (next test):
/// seeking a player stopped at EOF restarts mpv's chain (`video_hw.rs::video_loop_tick` GOTCHA).
/// XREF: `src/ui/preview_window/pin_playback.rs::toggle_pinned_playback`.
#[test]
fn a_film_the_tick_holds_at_its_top_is_resumed_by_one_command() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_live_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("held-at-the-top-film.mkv");
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    stand_pin(Some(a_playing_pin(&film, content)));
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    mpv_ipc::clear_noted();
    clear_restart_count();
    note_video_loop(101, &film, content, 0.0, Some(200.0));

    // State the rewind leaves: film held at the top (`held(0.0)`), `started` kept.
    update_pin_transport(|transport| transport.held(0.0));

    let (path, content, transport, _) = pinned_playback_state().expect("the pin is up");
    toggle_pinned_playback(&path, content, transport);

    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}\n",
            r#"{"command":["set_property","pause",false],"async":true}"#
        )],
        "the film is at its top already, so the press only sets it going: a seek here is the chain \
         restart the hold was written to avoid"
    );

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert!(transport.paused_at.is_none(), "the pin is playing again");
    assert_eq!(
        transport.started.map(|(_, from)| from),
        Some(0.0),
        "and its clock is at the top with the picture"
    );

    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Play press on a film held at its own end seeks mpv to 0.0, then resumes it.
/// CONTRACT: `paused_at >= duration > 0` is finished -> `from = 0.0`; mpv sends
/// `seek_absolute(pid, 0.0)`, then `set_paused(pid, false)`, then `released(0.0)` +
/// `rebase_video_loop_clock_to(pid, 0.0)`. Resuming on the last frame would end the pass at once.
/// XREF: `src/ui/preview_window/pin_playback.rs::toggle_pinned_playback`.
#[test]
fn a_film_held_at_its_end_plays_again_from_the_top() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_live_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("live-replay-film.mkv");
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    stand_pin(Some(a_playing_pin(&film, content)));
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    mpv_ipc::clear_noted();
    note_video_loop(101, &film, content, 0.0, Some(200.0));

    // State the Pause end-of-file hold leaves: `player_gone(200.0)` -> `paused_at = Some(200.0)`,
    // `started = None`.
    update_pin_transport(|transport| transport.player_gone(200.0));

    let (path, content, transport, _) = pinned_playback_state().expect("the pin is up");
    toggle_pinned_playback(&path, content, transport);

    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![
            format!(
                "{}\n",
                r#"{"command":["seek",0.000,"absolute"],"async":true}"#
            ),
            format!(
                "{}\n",
                r#"{"command":["set_property","pause",false],"async":true}"#
            ),
        ],
        "the film is taken to the top first and set going there, rather than let go of on its last \
         frame"
    );

    let transport = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("the pin is up");
    assert!(transport.paused_at.is_none(), "the pin is playing again");
    assert_eq!(
        transport.started.map(|(_, from)| from),
        Some(0.0),
        "and its clock is at the top with the picture"
    );

    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A pin taken up on a film the hover has been playing starts its bar where the picture is.
/// CONTRACT: `take_up_pinned_window_with_facts` sets `transport.started = Some((now, reached))`
/// for `MediaType::Video`, `reached = video_loop_playhead(VIDEO_PID, path)` clamped to
/// `[0, duration]`. The hover's mpv is adopted (`start_mpv_video_playback` records `our_loop`);
/// a bar begun at 0 would make every end of file late by the hover's play time.
/// XREF: `src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts`.
#[test]
fn a_pin_taken_up_on_a_film_already_playing_starts_where_the_picture_is() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("adopted-pass-film.mkv");
    note_video_loop(101, &film, content, 0.0, Some(200.0));
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        if let Some(loop_) = slot.as_mut() {
            loop_.at = Instant::now() - Duration::from_secs(30);
        }
    }

    let pin = take_up_pinned_window(&film, content);
    let reached = pin.transport.started.map(|(_, from)| from).unwrap_or(-1.0);
    assert!(
        (29.0..=31.0).contains(&reached),
        "the bar starts at the second the hover's player had reached, not at zero (was {reached})"
    );

    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = None;
    }
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A film let go of behind a bubble resumes from the held second, and the bubble shows the frame
/// it stopped on while the new read lands its first frame.
/// CONTRACT: `transport_clock` = 5.0 + 6 = 11 s -> `bubble_stream::settle` asks a read at 11 s;
/// SPACE (no window -> `hold_pinned_player_without_a_key`) sets `paused_at = 11.0`,
/// `started = None`; on the paused settle the old-keyed stand-in stream becomes `Stream::Held` and
/// `keep_bubble_frame` seeds `BUBBLE_FRAME` with its frame. SPACE again relaunches at 11 s; the
/// new read is asked at 11 s and `bubble_art` falls back to that still, not the collapse still.
/// Regressions: resume at the collapse second; collapse still flashed on resume.
/// XREF: `src/ui/preview_window/bubble_stream.rs::settle`,
/// `src/ui/preview_window/pin_bubble.rs::keep_bubble_frame`.
#[test]
fn a_film_let_go_of_behind_a_bubble_is_shown_the_second_it_was_held_at() {
    let _room = the_room_to_itself();
    // Pause-on-minimize switches off (`PausePreviewSettings::stood_at(false, false)`): a collapsed
    // pin is not parked (`pin_bubble.rs::bubble_playback_to_park`), so the film keeps playing.
    let _switches = PausePreviewSettings::stood_at(false, false);
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();
    let previous_still = BUBBLE_FRAME.lock().ok().and_then(|mut frame| frame.take());
    bubble_stream::stand_no_stream();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("bubble-let-go-film.mkv");
    clear_restart_count();
    mpv_ipc::clear_noted();

    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));

    // Collapsed on a film 6 s into a pass begun at 5.0 s: `transport_clock` = 11.0 s (the only
    // position recorded for an external player, `pin_playback.rs::pin_playhead`).
    let mut pin = a_playing_pin(&film, content);
    pin.transport.started = Some((Instant::now() - Duration::from_secs(6), 5.0));
    pin.collapsed = true;
    stand_pin(Some(pin));

    let box_ = (300, 300, 364, 364);
    let side = bubble_side(box_);

    // `settle(true, box_)` asks the bubble stream at `pinned_playhead` = 11 s.
    bubble_stream::settle(true, Some(box_));
    let asked = bubble_stream::take_noted_streams();
    assert_eq!(asked.len(), 1, "a playing film is read beside its player");
    assert!(
        (asked[0].1 - 11.0).abs() < 1.0,
        "from the second the film is at rather than the one the pin was collapsed at (was {})",
        asked[0].1
    );

    // `started.0` = launch instant, part of `StreamKey` (`bubble_stream.rs`). Read before the SPACE
    // press: holding without a key clears the played state (`started = None`,
    // `hold_pinned_player_without_a_key`), which would change the key.
    let begun = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport.started))
        .flatten()
        .expect("a player was begun")
        .0;

    // SPACE: key post fails (no window) -> hold without key -> `paused_at = ~11.0`, `started = None`.
    let mut started = None;
    let mut offset = 0.0;
    toggle_pinned_by_key(&mut started, &mut offset, &mut None);
    let held = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("a pin is up");
    assert!(
        (held.paused_at.unwrap_or(-1.0) - 11.0).abs() < 1.0,
        "the press holds the film at the second it is at (was {:?})",
        held.paused_at
    );

    // Stand in the stream keyed on `(film, begun, side)` with one landed frame: a test build starts no
    // process (`stand_a_running_stream`).
    let frame = [90u8, 90, 90, 255]
        .iter()
        .cycle()
        .take(side as usize * side as usize * 4)
        .copied()
        .collect::<Vec<u8>>();
    bubble_stream::stand_a_running_stream(film.clone(), begun, side, frame.clone());
    bubble_stream::settle(false, Some(box_));
    assert_eq!(
        bubble_stream::latest_frame(),
        Some((frame.clone(), side)),
        "a held film's bubble shows the frame it stopped on"
    );

    // SPACE again: `toggle_pinned_playback` resumes at 11.0 -> relaunch at 11.0
    // (`RestartReason::Engine`), new `started` -> new `StreamKey`.
    toggle_pinned_by_key(&mut started, &mut offset, &mut None);
    let let_go = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport))
        .expect("a pin is up");
    let from = let_go.started.map(|(_, from)| from).unwrap_or(-1.0);
    assert!(
        (from - 11.0).abs() < 1.0,
        "the player is let go at the second it was held at (was {from})"
    );

    bubble_stream::settle(true, Some(box_));
    let asked = bubble_stream::take_noted_streams();
    assert_eq!(
        asked.len(),
        1,
        "and the film is read beside its player again"
    );
    assert!(
        (asked[0].1 - 11.0).abs() < 1.0,
        "from the second the film went on at (was {})",
        asked[0].1
    );

    // While the new read lands its first frame (`Stream::Refused` in a test build -> `latest_frame()`
    // = None) `bubble_art` falls back to `BUBBLE_FRAME`, which the paused settle seeded with the held
    // frame via `keep_bubble_frame`.
    match bubble_art(side).0 {
        BubbleArtOwned::Picture(pixels, _, _, _) => assert_eq!(
            pixels, frame,
            "a film let go of is shown the frame it stopped on rather than the still the collapse \
             grabbed"
        ),
        _ => panic!("a film let go of has a picture in its bubble"),
    }

    bubble_stream::stand_no_stream();
    if let Ok(mut still) = BUBBLE_FRAME.lock() {
        *still = previous_still;
    }
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
}
