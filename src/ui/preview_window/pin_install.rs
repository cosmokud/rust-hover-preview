//! Putting a loaded media into a pin: the answer off the worker thread, the relayout it asks
//! for, and the install that gives it the window.

use super::pin_trace::note_pin_trace;
use super::*;

/// The wait a pinned window is in, in the form a repaint can draw: the millisecond its arc
/// began turning at, counted from [`PIN_ARC_BASE`], and `0` for a window that is waiting for
/// nothing.
///
/// It is a global rather than a field of the wait because a repaint is not the loop: the arc
/// is drawn by whatever paint is asked for — a tick of the loop's own, or a window message
/// from a hand that moved across the caption — and all a paint needs to know is whether one is
/// up and how far round it has come. The wait itself belongs to the loop, which is what
/// started it and what takes the answer (see `PinLoad` and `paint_pin_spinner`).
pub(super) static PIN_ARC: AtomicU64 = AtomicU64::new(0);

/// What [`PIN_ARC`] counts from: this module's own first moment, so that a moment of a wait
/// fits in the `u64` an atomic can hold rather than in an `Instant` it cannot.
pub(super) static PIN_ARC_BASE: Lazy<Instant> = Lazy::new(Instant::now);

/// Cohesive install/pick coordination state (file in flight, active pick road, cold-pin debounce).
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

/// Route pin install/swap surface presentation through the `PinWindow` seam.
#[allow(dead_code)]
pub(super) fn install_pin_surface_on(window: &dyn PinWindow, box_: ScreenRegion) {
    window.install_pin_surface(box_);
}

/// Note the file the pin is now on its way to, or `None` where nothing is in flight any more.
///
/// Published to the Explorer hook as well as held here: the hook is what offers a pick, and the file one
/// is already on its way to is the one it must not offer again. What crosses is the file's fingerprint
/// rather than the file, because the hook may not allocate (see `app::seam::PIN_FILE_IN_FLIGHT`).
pub(super) fn note_the_pin_file_in_flight(path: Option<&Path>) {
    if let Ok(mut state) = PIN_INSTALL_STATE.lock() {
        state.file_in_flight = path.map(Path::to_path_buf);
    }

    crate::app::seam::publish_the_pin_file_in_flight(path);
}

/// The file the pin has already been asked for and is not showing yet, if there is one.
pub(super) fn pin_file_in_flight() -> Option<PathBuf> {
    PIN_INSTALL_STATE
        .lock()
        .ok()
        .and_then(|state| state.file_in_flight.clone())
}

/// Which road asked the pin for the file it is being shown: a pick in the listing behind it
/// (`PickUpdate`), or a step of the pin's own walk — a caption button, an arrow key, a film's end of
/// file, a shuffle's next (`PickWalk`).
///
/// It is written where a pick is taken up and read where the file is swapped in and installed, so
/// that a run can tell the two apart: the click road is the one the pin's picture had to be kept
/// across, and every line of a swap carries the number of the press it belongs to (see
/// `note_the_pick` and `install_pinned_media`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PickRoad {
    Update,
    Walk,
}

impl PickRoad {
    /// The road, as a trace names it.
    pub(super) fn as_str(self) -> &'static str {
        match self {
            PickRoad::Update => "PickUpdate",
            PickRoad::Walk => "PickWalk",
        }
    }
}

/// The number of picks this run has seen: one per file the pin was asked for, so that a swap's own
/// lines can be read against the press that caused them (see `note_the_pick`).
static PICK_SEQUENCE: AtomicU64 = AtomicU64::new(0);

/// Note the pick the pin is being shown a file for, and answer its number.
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

/// The pick the pin is being shown a file for, as the last one taken up noted it.
pub(super) fn the_pick() -> (u64, PickRoad) {
    PIN_INSTALL_STATE
        .lock()
        .map(|state| state.pick)
        .unwrap_or((0, PickRoad::Update))
}

/// Show a pinned window another file: what is on screen is taken down — the frame this app holds,
/// the player it started, the browser another engine draws in — and the file that replaces it is
/// put up in the box the pin's media occupies.
///
/// What this is handed is the whole of a load's answer, already loaded (`pin_media_load`): what is
/// left here is everything that has to be asked of this thread, which is the browser a document is
/// handed to, the media engine a video is played through, and the player a film or a sound is
/// begun with — FFmpeg's player for a sound, and whichever engine the route named for a film (see
/// `start_video_playback`). A load that has run for `spinner_delay_ms` puts an arc in the middle of
/// the pin's media while it runs, so a file whose read or decode is slow is a wait the pin is painted
/// for rather than a window frozen for as long as the disk takes (see `PinLoad` and
/// `paint_pin_spinner`).
///
/// What is installed is put up by the take-up that follows, so a swap reaches the window by the
/// same path a first pin does. Nothing is answered where the file cannot be shown: the pin keeps
/// the file it is showing, which is the only other thing a window that is already up can do for a
/// file that has no preview — and a step of the pin's own walk that lands on one is stepped over
/// rather than stopped at (see `PinStep`).
///
/// A video the media engine plays is the one kind this does not finish: the engine's first frame
/// is a tick of its own away, and installing the placeholder in the meantime is a flash of the
/// backdrop the tray keeps for pictures every time a caption's **Next** steps onto a film. So
/// that one is started here and held, and the file the pin is already showing keeps drawing
/// until the engine has actually drawn something (see `PinSwapHold`).
///
/// **A film FFmpeg's player or mpv draws is held too, for the same reason and by a different
/// question.** The picture standing on the pin is the Shell's thumbnail of the outgoing player's own
/// window, and what the box is cropped to is that picture's shape: a box of the next film's shape
/// over the previous film's frame is the frame cut to a keyhole where the picture is larger than the
/// box, and — a box larger than the picture on either axis — the whole frame stretched into it, which
/// is the previous film's last frame drawn as the next film's shape (see `the_thumbnail_box`). So a
/// swap that keeps a picture standing is held until the incoming player's source has taken the host
/// over, and the box and the picture go in together; a swap that took the picture down has nothing
/// to keep and goes in at once, exactly as it always did (see `PinSwapHold` and
/// `pin_film_thumbnail::hand_the_picture_over`).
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

    // **Every line this swap writes carries the press it belongs to**: the pick's number and the
    // road it came by, so that a run can be read against the click or the key that caused it (see
    // `PickRoad` and `note_the_pick`).
    let (pick, road) = the_pick();
    note_pin_trace!(
        "swap {pick} by {} for {}",
        road.as_str(),
        pin_trace::path_name(&path)
    );

    // A file nothing could read — not there, still in the cloud, a decode that came back with
    // nothing at all — is a file the walk steps over, and there is no frame of it for any of
    // what follows to be asked about (see `refuse_pinned_media`).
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

    // The pin is being shown another file, so the copy of the film it was showing is dropped:
    // the pass reads the whole film, and the film the window is actually showing is the one
    // worth that read (see `subtitle_files`). A copy for this same file is kept, which is what
    // a pin taken up over a hover's own extraction needs.
    subtitle_files::keep_extraction_for(Some(&file.path));

    // Whether a player of this app's is coming for this file decides how the file replaces the one
    // on screen, and there are three answers.
    //
    // **A film that is the picture is not taken down at all.** It is the source the pin's host is
    // drawing, so it keeps drawing while the incoming player opens its file, and the loop ends it
    // once the new source has taken the picture over (see `retire_replaced_player`). Ending it here
    // is the band the host's black shows through for the length of a decode, which is the flash this
    // road exists to remove.
    //
    // **A video the media engine plays is held rather than installed**, which is the whole of what
    // the hold below is for: its first frame is a tick or more away, and a swap that installed the
    // placeholder would leave the window standing on nothing for the length of that wait. So its
    // take-down is this call's and the frame in hand is the pin's until the engine draws.
    //
    // **Everything else takes the picture down first**, because for those the file that replaces it
    // paints itself the moment this returns, and a player that would still be running behind it is
    // a player playing over the file that replaced it.
    let player_coming = pinned_player_is_coming(file.media.media_type, &file.path);
    // **The picture the pin keeps is the one the standing registration draws**, which is a question
    // about the band rather than about `VIDEO_PID`: during a step's own wait the newest pid is the
    // player that has not drawn anything yet, and the frame the user is looking at belongs to the
    // one before it (see `pin_film_host::the_picture_stands_to_keep`). Asked of the newest pid — and
    // recorded beside the host as the launched player — a second pick made while a step is still
    // waiting read the step's own player as the picture, took nothing down, and left the film that
    // was really on screen to be ended by nothing at all.
    let keeping_the_picture = player_coming && pin_film_host::the_picture_stands_to_keep();
    // And the player that *is* that picture, which is what is held where it stands and retired once
    // the incoming film has taken the band over (see `pin_film_host::the_player_on_the_band`). `0`
    // is a still this app painted for a relaunch whose player it has already ended.
    let on_the_band = pin_film_host::the_player_on_the_band();
    if keeping_the_picture && on_the_band != 0 {
        // **The picture the pin keeps is held where it is**, rather than left playing on under the
        // incoming file's wait: mpv would draw the frames that follow the one the user stepped away
        // from, and the last of them is not the frame the pin is meant to keep. The hold is mpv's
        // own word, and a player with no pipe is not told anything (see `mpv_ipc::set_paused`).
        mpv_ipc::set_paused(on_the_band, true);
    }
    if file.media.media_type.is_native_video() {
        stop_pinned_player();
    } else if !keeping_the_picture {
        // The file the media on screen is of is the pin's own, which is still the outgoing one here:
        // the two names are what says whether a browser standing in the band is navigated to this file
        // rather than taken down for it (see `take_down_pinned_media`).
        let showing = pinned_path().unwrap_or_else(|| file.path.clone());
        take_the_pinned_media_down_for_a_swap(&showing, &file.path);
    }

    if file.media.media_type.is_engine() {
        // A document or a specimen is drawn by the browser in a window of its own, and the engine
        // the old document was in is the same engine: what it is told is another file and the box
        // it goes in, which is a navigation rather than a browser started again (see
        // `webview_preview` and `restore_pin`, which asks it the same way).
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
        // Every other kind is drawn here, so a browser still up — a document the pin was showing
        // before this file — comes down with the frame that replaces it.
        webview_preview::hide();
    }

    if file.media.media_type.is_native_video() {
        // A video the media engine plays is started before it is shown, for the reason a hover
        // starts one before its preview goes up: an engine that will not play the file is a file
        // with no preview rather than a box of the placeholder pixels a video is loaded with.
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
            // A refusal rather than a wait, and it is the refusal this has always given: the
            // engine would not take the file at all, which is a file the walk steps over rather
            // than one a frame is waited for. The standing file is still taken down first, exactly
            // as it was before the hold existed — nothing was drawn in the meantime, so there is
            // nothing to keep (see `refuse_pinned_media`) — and a *bubble* is the one pin that keeps
            // what it has instead, because what it is showing is a frame of that very media (see
            // `take_the_pinned_media_down_for_a_swap`).
            let showing = pinned_path().unwrap_or_else(|| file.path.clone());
            take_the_pinned_media_down_for_a_swap(&showing, &file.path);
            return PinSwap::Refused {
                path: file.path,
                walk: file.walk,
            };
        }

        // And the file is not installed. What the load came back with is the buffer a video is
        // always loaded with — of the right size, and holding nothing, which every frame the
        // engine draws afterwards is written into, and out of which nothing is read until the
        // engine has reported a frame of its own (see `take_native_video_frame`) — and the
        // first of those arrives on a tick of its own. So the pin keeps the file it is
        // showing, at the frame it had stopped on, and the loop's own per-tick take is kept off
        // the standing file until the wait is over: a frame pulled into the media the pin is
        // still showing is a frame of the *new* film in the *old* file's buffer at the old
        // file's size, which is a worse thing to see than the flash this answers (see
        // `PinSwapHold`).
        //
        // The arc is the load's own, carried into the hold rather than dropped with the load: the
        // pin is still waiting for a file, and what the user is shown while it does is the file
        // it already had with the arc turning over it.
        return PinSwap::Holding(PinSwapHold {
            file,
            arc,
            started: Instant::now(),
        });
    }

    if player_coming {
        // FFmpeg's player or mpv draws it in a window of its own, which the take-up puts in the
        // pin's media band — and a player that would not start is the same answer an engine that will not
        // play gets: there is nothing of the file to show, so the pin keeps the file it has. The
        // player of the file the pin was showing may have survived its own stop (a dropped handle,
        // a kill nobody confirmed), and one of those playing over the file that replaces it is what
        // the sweep before every other player start is for (see `start_audio_playback`).
        //
        // **A player that is the picture is not swept**: it is the source the pin's host is
        // drawing, and it is retired by the loop once the player begun below has taken the picture
        // over (see `retire_replaced_player`). `VIDEO_PID` is the one handle the sweep acts on, and
        // until this start writes its own it names that player.
        if !keeping_the_picture {
            kill_stray_video_process();
        }

        // The track is the new file's own choice, which is the one the take-up that
        // installs this file writes down beside it — so the player and the bar
        // agree from the first frame rather than the bar being corrected by the
        // first seek (see `PinTransport::subtitle`).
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
            // A player that would not start is a file that never took the picture from the one on
            // screen: the film standing on the pin is still its own, and the walk steps over this
            // file (see `refuse_pinned_media`). A film this call paused goes on playing, and the
            // band a step held goes back to the setting with nothing coming to take it.
            if keeping_the_picture && on_the_band != 0 {
                mpv_ipc::set_paused(on_the_band, false);
            }
            unsafe { pin_lifecycle::give_the_step_band_back() };
            return PinSwap::Refused {
                path: file.path,
                walk: file.walk,
            };
        };

        // **The player the pin was showing is retired rather than ended**, so the picture it draws
        // stays on the pin until the source that replaces it has taken the host over (see
        // `retire_replaced_player` and `pin_film_thumbnail::hand_the_picture_over`). It is the one
        // on the band: a step that has not handed the picture over yet leaves `VIDEO_PID` naming a
        // player that is not the picture at all.
        if keeping_the_picture && on_the_band != 0 {
            retire_replaced_player(on_the_band, process.id());
        }

        file.media.video_process = Some(process);

        // **The box is held with the picture, and the picture is the host's.** The film standing on
        // the pin is drawn through a registration over the outgoing player's window, and that
        // registration is what the box crops: resizing the box now would crop — or stretch — the
        // frame of the film being left behind into the shape of the one that has not drawn yet. So
        // the file waits, at the box the pin is already at, until the incoming source has taken the
        // host over (see `PinSwapHold` and `pin_film_thumbnail::hand_the_picture_over`).
        //
        // **Only where a picture is standing to keep.** A swap that took the media down has emptied
        // the band, and a file installed into an empty band is installed exactly as it always was:
        // there is no frame of the previous file for the new box to be the wrong shape for.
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

    // A sound is started here, the way it is started for a hover, and where it is started *from* is
    // read the way the pin's own setting decides: the tray's `Volume → Pin Mode
    // Audio Seek` decides, and a share of a length nothing has read yet is kept for
    // the tick that can ask for it (see `audio_seek::start_position`). A sound no
    // player will take is a card with no clock behind it, which is the same answer
    // the load path gives one.
    //
    // At the level the plan was made with rather than at the tray's, which is the level a film two
    // arms above is started at and the level the card is about to be drawn at: a knob moved on this
    // window's own bar is a level the next sound is played at, and a player begun at the tray's
    // under a card that says otherwise is a sound the card and the user's ear disagree about (see
    // `PinVolume`).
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

        // A same-file swap through the native engine keeps its session (see the fast path
        // in `start_audio_playback_at`): move it to this swap's start so the bar restarts
        // rather than carrying on from where the old pass was.
        if file.media.video_process.is_none() {
            video_player::seek(start);
        }

        // What the loop's clock is written down from, read before the media is handed on: a sound
        // is timed from the player this app started, and there is one to time from exactly where
        // one was started — a file nothing would play, at any level, gets none, and a card whose
        // clock ran anyway would be a sound it says is playing that is not.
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

/// Whether a file of this kind is one a player of this app's is going to be put up for.
///
/// **A video, and only where the route names a player that is on this machine.** Both engines that
/// draw such a film in a window of their own are answered for here — FFmpeg's player, and mpv where
/// `Best` preferred it — and a file the route hands to neither has no player at all. It is why every
/// road that depends on the answer asks this rather than the kind on its own: the start a step
/// makes, and the take-down the file on screen is owed where there is no player coming for it.
///
/// The route is asked rather than FFmpeg's install alone, which is the difference a machine whose
/// only player is mpv makes: a film there is begun as mpv is begun, and answering a machine-wide
/// "no FFmpeg" for it took the road a file no player can play takes — no player begun, and a pin
/// whose media is read as a player that is never coming (see `video_route`). The media engine's route is
/// answered here too, and it is the one that has no player: its frames are drawn into this app's own
/// surface and nothing is waited for.
///
/// It is asked once per road rather than carried across the ticks between them, so the two readings
/// that must agree are the two sides of one decision — the start and the take-down — made together
/// in `swap_pinned_media`. A later tick asking again and getting a different answer is a film being
/// left behind by a pin whose player is never begun, which `pin_media_is_alive` reads as a player
/// still on its way (see `reconcile_swap_take_up`).
pub(super) fn pinned_player_is_coming(media_type: MediaType, path: &Path) -> bool {
    match media_type {
        MediaType::Video => matches!(video_route(path), VideoRoute::Ffplay | VideoRoute::Mpv),
        // A model is drawn by a window of somebody else's on every road, and the pin's host is the
        // window that shows it — so what decides whether a player is coming is whether there is a
        // viewer to begin at all (see `f3d_player`).
        MediaType::Model => f3d_render::available(),
        _ => false,
    }
}

/// Whether FFmpeg's player is on this machine, the half of [`pinned_player_is_coming`] that is
/// about the machine rather than about the file.
///
/// It is asked through here rather than inline so that a test can stand an answer in for it, and it
/// has to be: the arm this exists for is one a machine with no FFmpeg takes every time and a machine
/// with one never takes at all, so nothing on a machine this is developed on can reach it (see
/// `stand_ffplay_in`). Standing the installs in is the half of a hermetic route that is about the
/// machine; a test whose arm also needs the configured choice stands that in beside it (see
/// `stand_video_engine_in`).
pub(super) fn ffplay_is_here() -> bool {
    #[cfg(test)]
    if let Some(answer) = ffplay_stand_in() {
        return answer;
    }

    codecs::ffplay_available()
}

/// Whether mpv is on this machine, the other half of [`pinned_player_is_coming`] and the answer the
/// route's own preference is read through.
///
/// It is asked through here rather than inline for the same reason FFmpeg's player is, and for a
/// second one on top of it: mpv is not installed on the machine this is developed on, so without a
/// slot to stand one in the route mpv makes could not be asked about at all (see `stand_mpv_in`).
/// Standing the installs in answers only what the machine has: the route is also asked of the
/// configured choice, so a test whose arm needs mpv to win stands the choice in beside the
/// installs, or it inherits whichever engine that run's `config.ini` names (see
/// `stand_video_engine_in`).
pub(super) fn mpv_is_here() -> bool {
    #[cfg(test)]
    if let Some(answer) = mpv_stand_in() {
        return answer;
    }

    codecs::mpv_available()
}

/// Stand an answer for [`mpv_is_here`] in place of the machine's own, or give the machine's own
/// answer back with `None` — the same one slot `stand_ffplay_in` keeps, put back the same way.
#[cfg(test)]
pub(super) fn stand_mpv_in(answer: Option<bool>) {
    if let Ok(mut held) = MPV_STAND_IN.lock() {
        *held = answer;
    }
}

/// The answer [`mpv_is_here`] is given while a test stands one in, read under the slot's lock.
#[cfg(test)]
fn mpv_stand_in() -> Option<bool> {
    MPV_STAND_IN.lock().ok().and_then(|held| *held)
}

/// The answer [`mpv_is_here`] is given while a test stands one in (see `stand_mpv_in`).
#[cfg(test)]
static MPV_STAND_IN: Mutex<Option<bool>> = Mutex::new(None);

/// The answer [`ffplay_is_here`] is given while a test stands one in, read under the slot's lock.
#[cfg(test)]
fn ffplay_stand_in() -> Option<bool> {
    FFPLAY_STAND_IN.lock().ok().and_then(|held| *held)
}

/// Stand an answer for [`ffplay_is_here`] in place of the machine's own, or give the machine's own
/// answer back with `None`.
///
/// One slot for the whole process, so it is put back by the tests that set it rather than left to
/// whichever test the runner reaches next.
#[cfg(test)]
pub(super) fn stand_ffplay_in(answer: Option<bool>) {
    if let Ok(mut held) = FFPLAY_STAND_IN.lock() {
        *held = answer;
    }
}

/// The answer [`ffplay_is_here`] is given while a test stands one in (see `stand_ffplay_in`).
#[cfg(test)]
static FFPLAY_STAND_IN: Mutex<Option<bool>> = Mutex::new(None);

/// Where the player a sound's card is drawn against was started, read by the caller into the clock
/// the loop draws that card from — the instant a player this app started began, the second of the
/// file it was begun at, and a start that was a share of a length nothing has read yet, which is
/// asked for on the first tick a player can answer (see `audio_clock`).
pub(super) struct SwappedAudio {
    pub(super) started: Option<Instant>,
    pub(super) from: f64,
    pub(super) share: Option<AudioSeek>,
}

/// The loop's own bookkeeping about what a pinned window is showing, borrowed for the one tick
/// that changes it.
///
/// It is a struct of borrows rather than a list of `&mut` parameters because there are fifteen of
/// them and a call that lists fifteen arguments is a call nobody can read. What an install writes
/// is scattered across the loop's locals because each of them is a fact some *other* part of the
/// tick reads — where a player's window belongs, the hover a take-down ends, the clock a sound's
/// card is drawn against, the request that puts the window up — and none of them belongs to the
/// swap. Bundling the borrows names the whole of what a swap reaches out of the loop, which is
/// the one thing a reader of `install_pinned_media` cannot see from its own arguments and wants
/// to know: a swap that looks like it returns a frame and nothing else is in fact rewriting a
/// good deal of the loop.
///
/// It is put together by `pin_install` rather than written out as a literal at either call site,
/// so that the list of what a swap touches is one list and not one per caller. There are two
/// callers, and they are two because of the only interesting thing about a swap: one of them
/// runs the tick a load answers on and the other runs the tick a held video's first frame lands
/// on, and the install has to be the *same* install both times or a film reached by pressing
/// **Next** is not the film a listing pick would have shown (see `PinSwapHold`).
pub(super) struct PinInstall<'a> {
    /// The walk a file that cannot be shown is stepped on from, and the walk the file being
    /// installed came from is put back into as the walk behind what is on screen (see
    /// `pin_step_off`).
    pub(super) walk: &'a mut Option<PinStep>,
    /// The load the mark for a file that could not be shown is queued as, which a refusal queues
    /// one of where the walk has nothing left to offer (see `show_pin_failure`).
    pub(super) load: &'a mut Option<PinLoad>,
    /// When the player behind what is on screen now was started, which is what tells a player
    /// that is gone from a file that refused it rather than from a film that ended or a window
    /// the user closed — and is `None` for every kind this app's own player does not draw (see
    /// `pin_media_failed_before_a_frame`).
    pub(super) player_started: &'a mut Option<Instant>,
    /// Where the player a sound's card is drawn against was started.
    pub(super) audio_started: &'a mut Option<Instant>,
    /// The second of the file that player was begun at.
    pub(super) audio_start_offset: &'a mut f64,
    /// A seek asked for at a share of a length nothing has read yet, kept for the tick that can
    /// ask for it (see `audio_seek::start_position`).
    pub(super) audio_share_seek: &'a mut Option<AudioSeek>,
    /// Where a sound the user held was let go of, and for how long: a file swapped into the
    /// window is not held, whatever the file it replaced was doing.
    pub(super) audio_paused: &'a mut Option<f64>,
    /// When the card was last repainted, which a swap restarts so that the new card is drawn at
    /// once rather than at the end of the old one's cadence.
    pub(super) audio_repaint_at: &'a mut Instant,
    /// The display the card is laid out for.
    pub(super) audio_card_dpi: &'a mut u32,
    /// The marquee a name too long for its card scrolls across, which is the card's own box —
    /// the frame that has just been loaded, rather than the one it replaced.
    pub(super) audio_name_scroll: &'a mut Option<audio_preview::NameScroll>,
    /// The marquee a facts line the room the clock leaves has no place for scrolls across, which is
    /// the same card's box (see `audio_preview::facts_scroll`).
    pub(super) audio_facts_scroll: &'a mut Option<audio_preview::NameScroll>,
    /// Where a player's window belongs while a pin is up: the pin's media band, which is what the
    /// tick's own re-assertion of the order reads.
    pub(super) video_pos: &'a mut (i32, i32, i32, i32),
    /// The file a player this app started is playing, which is the one whose window is put on top
    /// again every tick.
    pub(super) current_video_path: &'a mut Option<PathBuf>,
    /// The hover the media behind the pin is the answer to, which a take-down ends and a walk is
    /// matched against.
    pub(super) current_show: &'a mut Option<PreviewMessage>,
    /// The pin's own request for the next tick, which is the take-up of what is installed here.
    pub(super) request: &'a mut Option<PreviewMessage>,
}

/// Borrow the loop's own bookkeeping about what the pin is showing, for one install or one
/// refusal.
///
/// The sixteen arguments are the sixteen the struct carries and the order is the struct's, so
/// that reading the two side by side is reading one list rather than two that have to be matched
/// up by hand — which is the only way a list this long can be kept right when a swap grows
/// another thing to write. Nothing is copied and nothing is read: every one of them is a mutable
/// borrow of a local that outlives the call, and the borrow ends with it (see `PinInstall`).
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

/// Put a file a pinned window is being shown another one into the window.
///
/// It is the one install there is, and both roads a swap can take run through it: the tick a load
/// answers on for every kind but a video the media engine plays, and the tick that video's first
/// frame lands on (see `PinSwapHold`). Anything the swap did to what it is not itself is done
/// here — the arc comes down, the walk behind what is on screen is rewritten, a sound's card
/// gets its clock — because the whole of what "the pin is showing this file now" means to the
/// rest of the loop is written here and nowhere else, and two copies of it would be two files
/// that drift apart over a run (see `PinInstall`).
///
/// The media is installed last of the loop's own facts and before the request, so that the tick
/// which takes the request up reads a loop that already agrees with the window: the request
/// carries only the file and the box, and everything else about the file being on screen is
/// state the take-up reads rather than state it is handed.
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

    // Everything a swap is taking up with, before this file's own facts are written over the
    // loop's: a relaunch nothing will ever show is reaped here rather than left in flight, and a
    // box request the outgoing file made is dropped (see `reconcile_swap_take_up`).
    reconcile_swap_take_up();

    // **The file the pin was on its way to is the file it is showing now**, so nothing is in flight
    // any more: a pick after this one is a pick for another file (see `THE_FILE_IN_FLIGHT`).
    let (pick, road) = the_pick();
    note_pin_trace!(
        "install {pick} by {}: {}",
        road.as_str(),
        pin_trace::path_name(&path)
    );
    note_the_pin_file_in_flight(None);

    // The pin is not waiting for a file any more, whatever the file it was waiting for turned
    // out to be: an arc left up over a window showing a video is a spinner for a question nobody
    // is asking, and one of them is on screen for as long as it is left there (see `pin_arc_set`).
    pin_arc_set(None);

    // The walk that made the file now on screen becomes the pin's own, kept rather than
    // spent with the load: an engine that takes this file and then never draws a frame of it
    // says so a tick or three from here, with nothing left to step on. A file the user named
    // in the walk's own folder keeps the playlist it joins instead (see `install_walk`).
    //
    // It is written to the pin rather than to a loop local because it is the pin's session and
    // not this install's: the next press — or a film's end of file, or a sound's — steps the
    // same walk, with the playlist in it (see `PinUp::walk`).
    //
    // And the file the window is showing is the file it was just shown: a press answers from
    // it rather than from the file the pin was taken up on, and everything the pin reads its
    // own file for — the caption, the hand-off buttons, the player behind it — reads this one
    // (see `step_pinned_file`).
    // The facts the caption says after the file's name, gathered for the file just installed from
    // the directory entry and the probes the load already answered: the swap road never passes a
    // take-up, so the pin's facts are written here beside its path.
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
            // The file the window is showing is the one the side that asks what is pinned reads, and it
            // is written here rather than at the install's end because a swap never passes through one
            // (see `seam::publish_the_pinned_path`).
            crate::app::seam::publish_the_pinned_path(Some(pin.path.as_path()));
        }
    }

    // A volume popup floating over the media belongs to the box it was opened over, and that box
    // has just been given another file: it is put away rather than left where the hand left it
    // (see the box change below, which does the same).
    close_pin_volume();

    // A sound's card is drawn against the clock of the player this app started, and the clock is
    // the loop's rather than the media's: where that player was started and from which second is
    // read here the way the load path reads it, so a card swapped into a pin ticks like a card a
    // hover put up (see `audio_clock`). The marquee its name needs is the card's own box, which
    // is the frame that has just been loaded.
    if let Some(start) = audio {
        let card_width = media.current_width();

        *install.audio_started = start.started;
        *install.audio_start_offset = start.from;
        *install.audio_share_seek = start.share;
        // A file swapped into the window is not held, whatever the file it replaced was doing:
        // the sound a card is drawn at belongs to the sound behind it.
        *install.audio_paused = None;
        *install.audio_repaint_at = Instant::now();
        *install.audio_card_dpi = dpi;
        *install.audio_name_scroll = Some(audio_preview::NameScroll::of(
            &audio_preview::name_of(&path),
            card_width,
            dpi,
            current_audio_options(),
        ));
        // And the facts line of that card, against the room the clock in it leaves: a file whose
        // facts are wider than the card is scrolled by them rather than drawn without the tail of
        // them (see `audio_preview::facts_scroll`).
        let (elapsed, duration) = audio_clock(&path, start.started, start.from, None);
        *install.audio_facts_scroll =
            audio_facts_marquee(&path, elapsed, duration, card_width, dpi);
    }

    // Where a player's window belongs while a pin is up is the pin's media band, which is what
    // the tick's own re-assertion reads.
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
    // When the player behind what is on screen now was started, which is what tells a player
    // that is gone from a file that refused it rather than from a film that ended or a window
    // the user closed (see `pin_media_failed_before_a_frame`).
    *install.player_started = (media.media_type == MediaType::Video).then(Instant::now);

    // The frames a picture that plays was taken up with are frames this pin can show again without
    // walking the file: a drag that comes back to the part of the file that has been on screen is
    // served from them (see `pin_scrub`).
    if media.media_type.is_animation() {
        pin_scrub::remember(&path, &media.frames);
    }
    // And a picture whose every frame costs a walk to reach — a GIF's, an APNG's and an animated
    // WebP's — is read once in the background, at the size this pin draws it, so that a hand on its
    // track is shown whatever frame it names at once (see `pin_index`). A box change asks for it
    // again on its own road, which is the one that knows the box the picture has been laid out at.
    //
    // **Only a picture the index has frames for is asked for its run, and it is asked before
    // anything else that reads the file.** The walk behind that answer reads the whole file up to
    // the decode budget before it knows what the file is (`animation_frames::timeline`), so asking
    // it of a film is a film read end to end on the thread that draws: measured on a cold 1080p
    // episode, 4.3 seconds of a dead pin, on every install, for a question a film can never answer.
    // And it is the three kinds an index is built for rather than every played picture, since a
    // HEIF or a JXL sequence is held whole by the engine and the walk would be a read taken for a
    // number nothing uses (see `is_an_indexed_picture`).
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
    // Invalidate/refresh cached taskbar still so swaps while collapsed/minimized never keep stale aspect.
    pin_taskbar_mirror::invalidate_or_refresh_pin_picture();

    // What the loop's own bookkeeping is about is the file on screen, and the pin is showing
    // another one now: the card a sound is drawn from, the render tier's own record, and the
    // hover a take-down ends are all read of this.
    *install.current_show = Some(PreviewMessage::Show(
        path.clone(),
        content.0,
        content.1,
        None,
    ));

    *install.request = Some(PreviewMessage::Pin {
        path,
        rect: content,
        // A swap's install is a file stepping onto a pin that is up, never the pin arriving: the
        // arrival is the file the key asked for, and it is the loop's own request (see
        // `pin_what_is_on_screen` and `the_pin_takes_the_file_up`).
        arriving: false,
    });

    // **A swap's install is on the tick that draws, so its own cost is a hand's wait.** The
    // take-up is asked for a tick or more after this, and a cold file is the one whose install does
    // work a warm one's did not: a line here is which half of the wait the wait was (see `tick_at`
    // in the loop and `pin_swap_awaits`).
    if install_at.elapsed().as_millis() >= 100 {
        note_pin_trace!("install took {}ms", install_at.elapsed().as_millis());
    }
}

/// The answer a swap of a pinned window's file gives where there is nothing to show for it: the
/// walk is asked for the next file rather than left standing on one that cannot be shown, and
/// where the walk has nothing left to ask for, the mark for the file is what the window is left
/// over.
///
/// It is a function rather than an `if let` at the call site for the same reason the install is
/// one: a swap can be refused on the tick its load answers *or* on the tick a held video's wait
/// is given up on, and the second is a road that did not exist before the hold did. A refusal on
/// it is not a new answer — the file is installed the way it would have been, and the machinery
/// that watches a video for a player that never drew a frame runs on afterwards exactly as it
/// does for a swap that was never held (see `pin_media_failed_before_a_frame`).
///
/// The mark is not queued where something else is already on its way, which is the one
/// condition: a load in hand is a read and a decode that have not been paid for yet, and putting
/// the mark over it would throw that work away for a window that is about to be shown the file it
/// was for (see `show_pin_failure`).
pub(super) fn refuse_pinned_media(install: PinInstall<'_>, path: PathBuf, walk: Option<PinStep>) {
    pin_arc_set(None);

    // Nothing is in flight for this file any more: the pin keeps what it has, and a pick of the
    // same file again is a new press rather than a duplicate of one that never landed (see
    // `THE_FILE_IN_FLIGHT`).
    note_the_pin_file_in_flight(None);

    pin_step_off(walk, install.walk);

    if install.walk.is_none() && install.load.is_none() {
        show_pin_failure(&path, install.load);
    }
}

/// A file a pinned window is loading, and the wait it is.
///
/// A load a hover waits for has a `PendingLoad`: the media is a thread's work, the window shows
/// the spinner's own box at the hand that asked, and the answer is matched against a generation
/// so that a load the pointer has left is dropped rather than shown. A pin has none of that — the
/// file was picked rather than hovered, so there is no hand to put a spinner at and no generation
/// to match against — but it has what the whole of that is for: the file on screen is a window
/// with a caption, and a window that freezes for as long as a large decode takes says nothing at
/// all. So the load is a thread's work here too, and what the wait shows is the arc in the middle
/// of the pin's own media (see `paint_pin_spinner`).
///
/// The file the load is for, the box it was laid out for and the walk it is a step of are all
/// kept, because the answer is taken up a tick or more after the load was started: what the answer
/// is installed with is the plan made when the file was picked, and a file that could not be shown
/// is a step the walk is asked to carry on from (see `PinStep`).
pub(super) struct PinLoad {
    pub(super) path: PathBuf,
    /// The box the file's media is loaded for, and the level the pin plays it at — the plan the
    /// pick was made with, kept rather than asked for again so that the answer and the plan can
    /// never disagree.
    pub(super) update: PinUpdate,
    /// The arc painted while this load runs.
    pub(super) arc: PinArc,
    /// The thread's answer, taken where it lands (see `take_pin_load`).
    pub(super) answer: Receiver<Option<MediaData>>,
    /// The walk this load is a step of, which is stepped on where the file cannot be shown.
    pub(super) walk: Option<PinStep>,
    /// The decode's own stop flag, set where this wait is put down without its answer being installed
    /// (see [`PinLoadCancel`]).
    pub(super) cancel: Option<PinLoadCancel>,
}

/// The stop flag of a decode a pinned window is waiting for: **a wait put down unanswered is a decode
/// nothing is waiting for any more**, and a picture that plays decodes on in a thread nobody will ever
/// show — or parks in `await_frame_queue_room` behind a queue nobody drains — unless it is told to
/// stop here (see `PinLoad`).
///
/// It is a type with a `Drop` rather than a field the caller has to remember to clear, so that every
/// road out of a wait — a window closed mid-load, a newer pick replacing it, a swap that lands first
/// — stops the decode by the same line.
pub(super) struct PinLoadCancel(Option<Arc<AtomicBool>>);

impl PinLoadCancel {
    pub(super) fn new(cancel: Arc<AtomicBool>) -> Self {
        Self(Some(cancel))
    }

    /// Let go of the flag without setting it: an answer taken up is a media holding this same flag
    /// as its own stream's stop, so a stop set here would stop the file it has just installed (see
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
    /// Start loading the file a pick was made for, and answer the wait it is.
    ///
    /// The thread is started here and the answer is left on a channel rather than handed over,
    /// because the loop is what owns the window and everything installed into it: a frame read
    /// on a thread of its own is installed by the thread that draws (see `take_pin_load`).
    pub(super) fn start(path: &Path, update: PinUpdate, walk: Option<PinStep>) -> Self {
        let width = (update.content.2 - update.content.0).max(1) as u32;
        let height = (update.content.3 - update.content.1).max(1) as u32;
        // A take-up stands the pin on a file it has not been on, so nothing of a place carries onto
        // it: the file is read from its first frame (see `pin_media_load`).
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

    /// A load that has already answered, for the mark a file that could not be shown is drawn as.
    ///
    /// The channel is the one every load answers on, and it is answered before the load is
    /// handed over rather than by a thread: there is no read and no decode behind a cross, so a
    /// thread would be a wait for nothing, and `take_pin_load` reads the answer with `try_recv` —
    /// which is what makes this one taken up on the tick it is queued on (see `show_pin_failure`).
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
            // Nothing is being decoded behind a mark, so there is nothing to stop.
            cancel: None,
        }
    }
}

/// The arc a wait is painted on: when it began, how long before it is put up, and when it was
/// last turned.
///
/// Whether a wait is due a paint: once it has run for the delay `spinner_delay_ms` names — the
/// same moment a hover's own wait is given — and then once per turn of the arc for as long as it
/// stands. The turn is the spinner's own cadence, the one `MediaType::Loading` advances at,
/// because it is the same arc (see `MediaData::update_loading_frame`). It is measured from the
/// last turn rather than from the start of the wait, so the moment the delay runs out is one
/// paint and not one paint a tick until the cadence catches up with it.
pub(super) struct PinArc {
    pub(super) started: Instant,
    pub(super) spinner_delay: Duration,
    /// When the arc was last turned, and nothing while it has not been put up at all.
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

    /// Note that the arc has been turned, so that the next turn is a cadence away rather than
    /// due at once.
    pub(super) fn spun(&mut self) {
        self.turned = Some(Instant::now());
    }
}

/// How often a pin load waiting on a whole-document conversion looks for it: the conversion
/// runs on an engine thread of its own and answers in the document cache, so the wait is a
/// cache read on this thread — often enough that the swap lands within a frame or so of the
/// conversion, and no oftener than the hover's own wait for a page is floored at (see
/// `engine_page_answer`).
const WHOLE_PDF_POLL: Duration = Duration::from_millis(100);

/// Wait, on a pin load's own thread, for the whole document a pin of `path` is owed — and
/// answer whether the load goes on.
///
/// A pin of a document whose engine ranges its hover owes the whole document where the row
/// asks for it and the conversion has neither landed nor been turned down
/// (`pdf_viewer::whole_pdf_is_owed`): the conversion is commissioned here, where the load is
/// — one ask, on this thread, for every road a pin load starts on — and waited on in the
/// cache it answers in. Landed, the load that follows answers the document and the swap is
/// one step from what stood there to Chromium's page. Turned down, the wait ends the same
/// way and the load that follows answers the hover's first page instead: the fallback is a
/// page the pin already had or can read, never the mark for a file nothing could show.
///
/// `false` is a wait put down — the flag a dropped load sets (see `PinLoadCancel`): the
/// thread answers nothing, because the receiver went with the load that set it.
fn wait_for_the_whole_document(path: &Path, cancel: &AtomicBool) -> bool {
    // The pin's own mode gates the wait as it gates the placement: a pin turned back to the
    // page it draws itself is not waited on for a whole document nobody will open, however
    // the setting stands (see `the_pinned_document_is_full`).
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

/// Load the frame a pinned window is about to show, on a thread of its own.
///
/// This is the whole of what a swap can be waited for: everything the file is drawn *by* — the
/// browser a document hands to, the media engine a video is played through, FFmpeg's player — is
/// this thread's and cannot be moved, and all of it is asked for once the frame is in hand
/// (see `swap_pinned_media`). The read and the decode are not, and those are what a slow file
/// spends its time on.
///
/// The call is the one a hover's own load makes and the one a pin's own relayout makes, at the
/// same box, so what is drawn is what any other preview of the file would be. Nothing of the pin
/// is touched while it runs, which is what lets a wait be shown over the file the pin is still
/// showing: the old file is the pin's until the new one has answered.
#[allow(clippy::too_many_arguments)] // The box, the display's scales, the reader's size and the wait's place.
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
    // The size the reader has put the page on screen to, where what is on screen is a page: a page's
    // size is the pin's own rather than the configuration's, so a load asked for while one is up is
    // asked at that size — the file that follows it in a walk as much as the box it is laid out again
    // in. Read here rather than on the thread below, because the page it is read off is the one on
    // screen now.
    let reader_size = reader_text_size();

    std::thread::spawn(move || {
        // The same apartment a hover's loader takes before its first load: a PDF page is
        // rendered through Windows.Data.Pdf and a picture of a format this app has no decoder
        // for is decoded by the codec Windows has, and this is a thread of its own either way.
        pdf_preview::initialize_apartment();
        wic_image::initialize_apartment();

        // **A document whose whole conversion a pin is owed waits for the whole document
        // before it is loaded at all** (see `wait_for_the_whole_document`): what stands on
        // screen until this load answers — the outgoing file on a walk, the stand-in arc on
        // a cold pin, the hover's page behind a settled take-up's second wait — is the pin's
        // until the answer lands, and the answer is then the document in one swap rather
        // than a page followed by the document. Where the wait is put down, nothing is
        // answered: the load it belonged to is gone with the flag that put it down.
        if !wait_for_the_whole_document(&path, &cancel) {
            return;
        }

        // A panic in a decoder is a file with no preview rather than a thread this app's own
        // that takes the window down with it, which is what the hover's loader answers the same
        // way (see `spawn_load_worker`).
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

/// The font size the reader has put the page on screen to, where the pin is showing one.
///
/// It is the size a pinned page is drawn at — the reader's own rather than the configuration's — and
/// what a load asked for while that page is up is asked at too: the box it is being laid out again
/// in, and the file the walk goes on to (see `step_pinned_text_size` and `keep_text_place`). It is
/// also the size a page already up is stepped from by the wheel and given up by the tray's own
/// `Font Size` row (see `redraw_pinned_page`). A pin showing anything else has no page of its own to
/// read a size off, and answers nothing at all.
pub(super) fn reader_text_size() -> Option<u32> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .map(|state| state.options.font_scale_percent)
    })
}

/// A pinned window's load, answered: the file, the plan it was loaded for, the frame, and the
/// walk the load is a step of.
pub(super) struct PinAnswer {
    pub(super) path: PathBuf,
    pub(super) update: PinUpdate,
    /// The frame the load came back with, or nothing at all for a file this app cannot read — a
    /// file that is not there, a file still in the cloud, a file whose decode is nothing. It is
    /// the walk that answers that, and not the pin: the file it is showing stays on screen
    /// (see `PinStep`).
    pub(super) media: Option<MediaData>,
    pub(super) walk: Option<PinStep>,
    /// The arc the load painted while it ran, carried out of the load with the answer rather than
    /// dropped with it. It is the one part of the wait that is not over when the answer is: a
    /// swap that is then held for a video's first frame is still a wait to the person looking at
    /// the pin, and taking the arc down the moment the load answered is what left a frozen file
    /// with nothing over it saying the window was still asking (see `PinSwapHold`).
    pub(super) arc: PinArc,
}

/// What a decode thread has answered, or `None` where it has not answered yet — which is the
/// ordinary case for the first ticks after a load is asked for, and what the pin keeps showing
/// its own frame over until the answer lands.
///
/// A thread that is gone with nothing to say — a panic on the way out, a sender dropped — is
/// answered as a file with no frame, which is what it is.
pub(super) fn answered(answer: Option<&Receiver<Option<MediaData>>>) -> Option<Option<MediaData>> {
    match answer?.try_recv() {
        Ok(media) => Some(media),
        Err(TryRecvError::Empty) => None,
        Err(TryRecvError::Disconnected) => Some(None),
    }
}

/// Take a pinned window's load, where it has answered.
///
/// `None` is a load still running: what the pin is showing is the file it already had, and the
/// arc is due for the wait or is up (see `PinLoad`).
pub(super) fn take_pin_load(pin_load: &mut Option<PinLoad>) -> Option<PinAnswer> {
    let media = answered(pin_load.as_ref().map(|load| &load.answer))?;
    let mut load = pin_load.take()?;
    // **The decode this wait was for has answered, and the flag it holds is the media's own now**: a
    // stop set here would stop the file it just decoded, which is the same trap `PinRelayout` is
    // written down for (see `PinLoadCancel`).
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

/// The pin a window is taken up with: the whole of what a `PreviewMessage::Pin` builds, from the
/// media's own box to the window that stands around it.
///
/// It is a function rather than an arm of the loop's match for the reason `install_pinned_media` is
/// one: it is the *only* place a pinned window's state is written from whole, and both roads that
/// reach it — a pick out of the listing and a swap's own install — must build the same pin, or a
/// window that has just been shown another file is a window with different geometry from one that
/// has just been shown its first. A test that could not ask this question of it could only assert
/// the arithmetic, which is why the state dump of a taken-up window is taken here (see
/// `ws_m_frame_truth`).
///
/// `rect` is the media's own box: the hover's preview box for a first pin, and the box the swap
/// laid the incoming file out in for the other road. Everything else is read off the machine and
/// off the pin being replaced, and the caller publishes the result.
#[cfg(test)]
pub(super) fn take_up_pinned_window(path: &Path, rect: ScreenRegion) -> PinnedPreview {
    take_up_pinned_window_with_facts(path, rect, None)
}

pub(super) fn take_up_pinned_window_with_facts(
    path: &Path,
    rect: ScreenRegion,
    hover: Option<Arc<HoverFacts>>,
) -> PinnedPreview {
    // **A picture a hand was holding on its frame is let go of with the pin that held it.** A pin
    // taken down mid-drag never reaches the release that would let go, and the hold is a static
    // rather than a field of the pin — so a hold left standing is a picture the next pin of that file
    // stands on the frame the last hand left it on, and never plays again (see
    // `hold_the_picture_on_its_frame`). Every take-up road passes here, the cold pin's included.
    hold_the_picture_on_its_frame(false);

    // The mode this pin starts a document in: the setting's where no pin stands, the mode a
    // repin asked this take-up to start in where the pin is being taken up again through its
    // hover in the other mode, and the standing pin's own where a swap's install takes the
    // same pin up again on the file it just installed (see `begin_a_take_up`). Every road
    // that would load, place or paint this pin's document asks it from there rather than
    // from the setting.
    begin_a_take_up();

    let hover = hover
        .filter(|facts| facts.probe.path() == path)
        .unwrap_or_else(|| Arc::new(HoverFacts::read(path)));
    // The media's kind, and the share its sound's card frame was
    // painted at, read in one look: the take-up is the moment a
    // pin's card is first its own, and the pin remembers the share
    // that moment painted at, so the pin's remembered share and
    // its frame's are one value (see `PinnedPreview::audio_scale`).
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
    // Asked only of the browser's two kinds, and only they read it: the question behind the
    // overlay of an SVG or a specimen is whether the page in the band runs, and every other
    // kind's answer is the kind's own (see `pin_overlay_chrome`).
    let page_runs = matches!(kind, Some(MediaType::EngineSvg | MediaType::EngineFont))
        && webview_preview::page_runs(path);
    // `begin_a_take_up` above has just put the mode this pin starts in where the frame, the chrome
    // and every road that asks whether the band is Chromium's read it from (see
    // `the_pinned_document_is_full`).
    let document_is_full = the_pinned_document_is_full();
    let overlay = pin_overlay_chrome(kind, page_runs, document_is_full);
    let hides_chrome = pin_hides_chrome(kind, page_runs, document_is_full);
    let caption = pinned_caption_height(dpi, kind);

    // A sound's card is not the box its hover was: a hover's card carries no
    // controls — a hover's own window is a window nobody is in — and the row of
    // controls a pinned one carries is taller than the bar it stands in for, so
    // a pin that took the hover's box would be a window with the bottom of the
    // card cut off it (see `pinned_audio_card_box`).
    let rect = match kind {
        Some(MediaType::Audio) => pinned_audio_card_box(
            rect,
            path,
            dpi,
            audio_scale.unwrap_or_else(current_audio_scale),
        ),
        _ => rect,
    };

    // The window is the media's box with the chrome around it, and it is the
    // *window* that is held to the display rather than the media: a hover can
    // sit flush against the top of the screen — the placement above it has
    // nowhere else to go — and a caption drawn above that would be a caption
    // off the top of the screen, with the buttons that close the pin on it.
    // So the box the media is given is the media's box shifted back into the
    // display by however much of the chrome fell off it.
    let window = clamp_pinned_box_within_top(
        pinned_window_box_of(rect, dpi, transport_bar, overlay, caption),
        dpi,
        &DESKTOPS,
    );
    let content = content_box_of(window, dpi, transport_bar, overlay, caption, 0);

    // Whether the file this pin is coming up on is a sound, which is what says
    // which of the tray's two level settings the level it plays at is read of:
    // `Volume → Audio` for a sound, because that is the setting its preview was
    // playing at, and `Volume → Video` for every other kind. From the moment the
    // pin is up the level is this window's own, so it is asked of the pin where
    // it is holding one and of the tray where it is not (see `pin_volume_taken_up`
    // and `PinVolume`).
    let audio_kind = matches!(kind, Some(MediaType::Audio));

    // A pin taken up over another one — the file it was showing was picked by the
    // pointer or the keyboard while it was up (see `PinUpdate`) — is the same
    // window showing another file, so what belongs to the window rather than to
    // the file is carried over: a maximized pin stays maximized and restores to
    // the box it would have restored to, a level moved on its own bar stays where it
    // was moved to, and chrome that is showing over a picture is not brought back as
    // if the window had just arrived. A sound's card is the one kind that shows no
    // maximize of its own — a card is its own size, offers no maximize to stay in
    // (`PinFrame::None`) — but the state the window was in when the card arrived is
    // the state the file after the card is laid out under, which is the box that
    // file is fitted to (see `pin_update_content`); a walk through a sound that
    // un-maximized the window would be a window the user maximized once and every
    // file after the sound came at its own bound. There is nothing to carry for a
    // first pin, which is why the take-up below reads exactly as it always did.

    // The length the file plays is asked before the pin's own lock is taken: the answer
    // comes from the geometry cache, which is a lock and the file's own metadata besides, and a
    // take-up is no place to hold the pin across either (see `cached_video_geometry`).
    //
    // **A film's length is the file's rather than a player's, so it is answered with no player
    // begun**, and on a machine with no FFmpeg it comes from the media stack's own read of the
    // container (see `video_duration`). A route that reaches this with nothing measured — a film
    // no header could be read for — is a bar with no length to draw a playhead against, which is
    // the answer it always gave.
    let duration = video_duration(path);

    // And the second the player has already got to, where this app has a clock for it: a pin
    // taken up on a film the hover has been playing for a while is not a film at its beginning,
    // and a bar — and every end of file read off its clock — started at zero would count the
    // whole hover's stretch of the film again before the pass it is drawing was over. The clock
    // is the loop's own, which is the one position a player that reports nothing can be read at
    // (see `video_loop_playhead`), and it is clamped to the film's length so a film that has
    // already ended takes the pin up at its end rather than somewhere past it.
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

    // A pin collapsed into its bubble is collapsed whatever file is installed in it: the bubble is
    // a fact about the *window* rather than about the file, and the walk this take-up serves is the
    // one road that reaches here with one up (see `pin_update_plan` and `show_pinned_window`).
    let collapsed = pin_is_collapsed();

    // The two facts that have to be read before the pin's own lock is
    // taken, because each of them is a read of the machine rather than of
    // the state in hand: `pin_keeps_its_box` is
    // answered by a content probe that takes `CONFIG` over a file read,
    // and the Shell's own answer to "which program opens this" is two
    // `AssocQueryStringW` calls. None of them belongs inside a guard
    // that the window procedure takes for every mouse move, press,
    // release and paint — a take-up holding `PINNED` across any of them
    // is a window whose buttons stop answering for as long as the disk
    // or the Shell takes. One that pumps or re-enters while the lock is
    // held is worse still: the window procedure would be asking for a
    // lock this thread already owns, which is not a wait but a stop (see
    // `pin_media_is_alive` for the same rule, written down for the media).
    //
    // A take-up runs for every file a walk lands on rather than once per
    // pin, so it is the arrow keys, the two step buttons and a pick in the
    // listing alike that pay it.
    let keeps_its_box = pin_keeps_its_box_of(&hover);

    // The name the hand-off button says is asked of the planner rather
    // than here, for the same reason and by the same rule: it is a
    // question about the machine's own associations, and the pin is
    // answered about the file it holds until it holds another one (see
    // `PinTooltip`). The button is drawn without a name until the
    // answer lands rather than the take-up waiting for it.
    ask_pin_open_with(path.to_path_buf());

    // The bound the files after this one are fitted into, read once: a line writes it beside the one
    // the window had before this take-up (see `pin_bound_after`).
    // UseScalingSettings drops carried bound so pin.bound resets to the newly scaled content box.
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

    // The facts the caption says after the name, gathered once here from what the hover and the
    // layout already read: a take-up runs for every file a walk lands on, so nothing here may open
    // the file again for the standard set (see `PinInfo`).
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
        // A pin taken up over another one keeps the bound the window has:
        // what a swap is measured against is the size the window was given
        // rather than the size the file it is showing came out at. A pin
        // without one keeps none while the file on screen is drawn to its
        // own box, and takes the longest side of the box the first file
        // with a shape of its own came out at — which is where a pin taken
        // up on a picture gets its bound too (see `pin_bound_after`).
        bound,
        // A picture the wheel zooms arrives filling its window: every take-up is a whole window
        // built around the file it landed on, so there is no view of another picture to carry — a
        // walk from a zoomed-in photograph to the one beside it is the new file at the size the window
        // was given, which is what a walk has always been (see `reset_pin_zoom`).
        zoom: kind
            .is_some_and(|kind| kind.is_zoomable_picture())
            .then(|| PinZoom::filling(content)),
        restore: carried.and_then(|(restore, ..)| restore),
        dpi,
        screen_height,
        // The share the card was taken up at, which the card is
        // drawn at for as long as this pin is up: written only for a
        // sound, whose card is the one kind every repaint of it and
        // every piece of its own control arithmetic asks the options
        // of (see `pinned_audio_options`). A pin of another kind has
        // no card to remember, and a take-up that finds no media in
        // the slot has no share to remember either.
        audio_scale: match kind {
            Some(MediaType::Audio) => audio_scale,
            _ => None,
        },
        transport_bar,
        // Both kinds of video carry a bar that does something, and for
        // opposite reasons: the engine answers every question the bar asks,
        // and FFmpeg's player answers the two that are keys.
        transport_live: pin_transport_live(kind),
        transport_animated: is_played_picture(kind),
        // A picture that plays is paused by this app's own loop rather than by a player: its bar
        // carries a button even though nothing behind it can be told anything (see
        // `PinnedPreview::transport_controllable`).
        transport_controllable: is_played_picture(kind),
        frame: pin_frame(kind, document_is_full),
        overlay,
        hides_chrome,
        caption,
        chrome: match carried {
            // Chrome belongs to the kind it was drawn over: one kind's
            // strip has nothing to say about another's, so a swap that
            // changes it arrives as the new kind's own does. What is
            // compared is whether the kind draws its chrome over its
            // media and whether it can hide it at all — a picture's
            // arrived-and-gone title bar is a strip of chrome, and a kind
            // that keeps its chrome in bands has never shown one (see
            // `pin_hides_chrome`).
            //
            // **A step of the same kind carries the chrome as it stands**,
            // because the pointer is the one thing a step changes nothing
            // about: a hand resting on the caption of the film just left is
            // resting on the caption of the film that replaced it, and a
            // strip that went down with the step and came back on the tick
            // after it is a caption blinking out from under that hand. What
            // is not carried is an arrival window: that belongs to the file
            // the window arrived on, and a step is not an arrival.
            Some((_, chrome, _, was_overlay, was_hiding, _))
                if was_overlay == overlay && was_hiding == hides_chrome =>
            {
                PinChrome {
                    until: None,
                    ..chrome
                }
            }
            _ => {
                // An install with no chrome of its own kind to carry — a first pin, a file of
                // another kind, a relaunch — brings the chrome up hidden: there is no answer
                // of the pointer's to carry, and a strip standing where a new picture arrives is
                // a strip flashing over it. Only the pointer asks a strip back (see
                // `refresh_pin_chrome`). A kind whose chrome is in bands around its media keeps
                // its chrome, which is `PinChrome::always` and not an arrival.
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
        // The name the hand-off button says. It is left empty here
        // and filled in when the planner's answer lands, because
        // the Shell is asked on a thread of its own and this
        // take-up must not wait for it (see `ask_pin_open_with`).
        // The name is still asked once per format per run, as it
        // was below the lock before (see `default_app_name`).
        tooltip: PinTooltip::default(),
        dragging: None,
        transport: PinTransport {
            // The length the probe read, and where a player this app
            // started has got to: a video FFmpeg plays has been running
            // since before the pin existed, and its own clock starts
            // here — which is the best that can be said about a player
            // that reports nothing at all (see `PinTransport`).
            // The length the probe read, and — for a picture that plays — the length of its own
            // run of frames, which is a walk of the container rather a watch of nothing: there is
            // no player behind the bar to report one (see `animation_frames`).
            duration: duration.or_else(|| {
                is_played_picture(kind)
                    .then(|| {
                        crate::formats::animation_frames::timeline(path)
                            .map(|timeline| timeline.seconds())
                    })
                    .flatten()
            }),
            started: (kind == Some(MediaType::Video)).then_some((Instant::now(), reached)),
            // Which subtitle track this pin opens on, which is the
            // player's own choice for the file until a key says
            // otherwise — written down rather than left unnamed, so that
            // the first seek does not quietly replace it (see
            // `video_subtitles`).
            subtitle: video_subtitles(path).chosen(),
            ..Default::default()
        },
        // The file's own pace, read out of its frames before the window stands on it — the same
        // walk the bar's track is measured by (see `animation_frames` and `PinFps`).
        fps: PinFps {
            detected: is_played_picture(kind)
                .then(|| {
                    crate::formats::animation_frames::timeline(path).map(|timeline| timeline.rate())
                })
                .flatten()
                .unwrap_or(0.0),
            ..PinFps::default()
        },
        // A level carried onto a file of the same kind is that file's
        // own and is carried; one carried onto a file of another kind
        // is that other kind's bar having been turned, and is not
        // carried — the file arrives at the level the tray names for
        // it, and the level walked off is kept so that walking back is
        // answered by the pin rather than by the setting (see
        // `pin_volume_taken_up`).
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

/// Lay the pinned media out again for the box its window has been given — one it was maximized
/// to, restored from, or resized to.
///
/// What it costs is what a hover of the same file costs: the media is laid out at the size it
/// is now drawn at, and a frame the image cache already holds is handed back rather than
/// decoded, so a box that changed once is paid for once. For the kinds something else draws it
/// is cheaper still: a player's window is resized and its picture scales with it, and a browser
/// is told the new bounds of the page it is already showing.
///
/// It runs on the preview thread, and that is deliberate for everything a box change asks of
/// *another* window — a player's window to move, a browser's to travel with the band, a card to be
/// laid out again — because all of that is a message to a window this thread owns and nothing else
/// can send it.
///
/// What it asks of this thread's own decoding is not, and is not asked here any more. A decode is
/// the one thing in this function with no bound on it, and it was being run inline on the thread
/// that pumps the pinned window's messages: a large picture or a long document resized on the
/// loop is a tick that takes seconds, and a tick is a stretch of the loop in which no window
/// message is dispatched at all — so the drag under the hand stops answering, the caption's
/// buttons stop answering, and the window is the frozen one this function's own comment used to
/// call a deliberate trade. It is the same wait a swap already waits on, and it is waited on the
/// same way: the read and the decode go to a thread of their own and the loop installs what comes
/// back (see `PinRelayout`). Nothing is lost by the frame not being there the instant the box
/// changes, because the band is already filled from the frame that *is* there and scaled into the
/// new box — the same answer a resized video is given for as long as the engine's next frame is
/// on its way (see `compose_media_into_band`).
///
/// **`road` is what tells the kinds whose answer differs which of the roads is asking** (see
/// `PinRelayoutRoad`): every other kind lays its media out again wherever the box came from, but a
/// video's box change is a player being ended and begun again, and that is the one thing a take-up is
/// not doing — and a page of text's box change owes no read at all, where its take-up is owed the one
/// that draws it in full mode (see the arms below). It is also what says what the box is a box *of* —
/// a window's own room, or the size a picture has been zoomed to — and so what scale the file is
/// decoded at, which is read from `the_scale_a_road_lays_out_at` (its one exception is a picture
/// that plays).
pub(super) fn relayout_pinned_media(
    path: &Path,
    content: ScreenRegion,
    dpi: u32,
    card: Option<AudioCardClock>,
    road: PinRelayoutRoad,
) -> Option<PinRelayout> {
    let width = (content.2 - content.0).max(1) as u32;
    let height = (content.3 - content.1).max(1) as u32;
    // The screen height the pin stands on, which a page of text's font size is a share of.
    // A road with no pin behind it — the box test harnesses hand this function directly —
    // is answered at the height the 100% size is anchored to, the same scale 96 DPI gave.
    let screen_height =
        pinned_screen_height().unwrap_or(crate::text::text_paint::TEXT_FONT_REFERENCE_HEIGHT);

    // What is on screen, read in one look: what it is decides which arm answers below, how big its
    // frame is decides whether this box owes it anything at all (see `box_is_covered`), and the place
    // its playhead is at is where a decode asked for here begins — read once, at the ask, because a
    // decode that lands is the place the *next* ask carries from the media installed by it (see
    // `pin_media_load`). It is read before the scale because the scale is a question about the kind
    // as well as the road.
    let (kind, held, place, has_page) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media.as_ref().map(|media| {
                (
                    Some(media.media_type),
                    Some((media.current_width(), media.current_height())),
                    media.current_frame_of_file().unwrap_or(0),
                    // Whether what is on screen is a page being worked in, which is what
                    // decides the box-change arm for a listing below: an archive still
                    // standing as its hover's painted tree has no page for the seat to
                    // lay out, and its box change is owed the read like any frame's.
                    media.text_state.is_some(),
                )
            })
        })
        .unwrap_or((None, None, 0, false));

    // What the box is a box *of*, which the road and the kind decide between them (see
    // `the_scale_a_road_lays_out_at`). A zoom past the size the file holds has nothing left to
    // decode, and a picture that plays — whose frames are *held* rather than one frame stretched —
    // is read at its own size on every road, so a box change or a take-up of one is the band
    // stretching the run it holds rather than a decode inventing the pixels above it.
    let scale = the_scale_a_road_lays_out_at(road, kind);

    // A box change carries the place, and so does a take-up of a picture that plays: the run the pin
    // was playing is kept around the answer (see `keep_animation_place`), so the decode begins where
    // the picture is rather than at the file's first frame — a place it would otherwise walk the file
    // to reach, with the picture it was asked to unfreeze standing still until it did. Any other
    // take-up is a file this window has not stood on, and a zoom is the one road a picture that plays
    // takes without a decode at all (see `PinRelayoutRoad`).
    let place = match road {
        PinRelayoutRoad::TakeUp if kind.is_some_and(|kind| kind.is_animation()) => place,
        PinRelayoutRoad::BoxChange => place,
        PinRelayoutRoad::TakeUp | PinRelayoutRoad::Zoom => 0,
    };

    match kind {
        // A film — FFmpeg's player's or mpv's — is drawn through a host of this app's, and the
        // Shell stretches the source into whatever box the host reports. So the box that changed
        // is one rectangle, and the picture follows it on the next frame; nothing is resized and
        // nothing is begun again (see `pin_film_thumbnail`).
        Some(MediaType::Video) => {
            // **A film is drawn through a host, and a box change is the host fitted to the new
            // box — no player is ended for it.** The source was placed once at the film's own size
            // and the Shell stretches it into whatever destination the pin's host reports, so a
            // resize is a rectangle and the picture plays on through it (see `pin_film_thumbnail`
            // and `ensure_pinned_sibling_box`).
            //
            // This is what a resize, a maximize and a take-up all are, and the restart the film
            // used to take here — a player ended and another begun at the same second — is gone
            // with the child-window film that needed it.
            None
        }
        // The media engine draws into a surface of the size it was started at, and this window
        // draws the frames it hands back: both are resized, and the picture follows.
        Some(MediaType::NativeVideo) => {
            // What is deliberately *not* done here is redeclaring the frame to be the size of the
            // box: the frame holds the pixels of the size it was drawn at, and a buffer of one
            // width read as a buffer of another is a picture sheared a row at a time — the
            // diagonal striping a resize used to flash for the moment before the engine handed
            // the next frame over. The band is filled from the frame that is there, scaled, which
            // is exactly what it is filled with while the edge is still under the hand, and the
            // frame that lands on the next tick is the one at the size the window now is (see
            // `compose_media_into_band`).
            video_player::resize(width, height);
            None
        }
        // The browser draws in a window of its own, so the band that changed is a window that has
        // to travel with the box: it is moved rather than only asked again — a document still on
        // its way is moved too, by the want it will land on (see `webview_preview::place`).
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
        // A sound's card, which is a page of text laid out again rather than a file decoded —
        // and the one kind whose layout needs something the loop holds rather than the media:
        // where the player it started is, how far a name it had no room for has been scrolled,
        // and where a key put it on hold (see `AudioCardClock`).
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
        // **A page of text answers its own box, and the seat of the box change has already laid it
        // out.** `relayout_text_for_the_box` draws the page again for the box the window has just
        // been given, at the line the reader was on, keeping the selection and the size they put it
        // to — and it runs on the same box before this question is answered. A read here would begin
        // at the first line, because nothing carries `first_line` into a frame that is not the one
        // being replaced, so the load is that page laid out a second time from the top;
        // `keep_text_place` then copies the reader's line back onto a frame still showing the first
        // one, and the next notch — which scrolls from the state's line — is the jump back to where
        // they were. So the frame and the state are left alone instead, both of them the page the
        // seat drew.
        //
        // The road is what decides this rather than the kind. A take-up still owes the read, because
        // the pin is being built whole for a file it has not stood on, the page is drawn in full mode
        // with the gutter, and the take-up's own arm asks for exactly that (see
        // `PinRelayoutRoad::TakeUp`). And a zoom never reaches a page at all.
        Some(MediaType::Text) if matches!(road, PinRelayoutRoad::BoxChange) => None,
        // An archive's listing in a pin is such a page now (see `load_archive_preview`), and
        // takes this arm while it is one — its seat has laid it out for the box. Before its
        // take-up read has landed it is still the hover's painted tree, which no seat lays
        // out, so its box change falls through to the read below like any frame's.
        Some(MediaType::Archive | MediaType::Peazip)
            if has_page && matches!(road, PinRelayoutRoad::BoxChange) =>
        {
            None
        }
        // **And a frame that plays is not laid out again by a zoom, whatever box the picture has
        // been taken out to.** A decode begins the file at its first frame, so the frame a relayout
        // installs over an animation is the animation *started again*: where it had got to is the
        // whole of what it was showing, and a wheel turned a notch at a time puts it back at the
        // beginning on every notch it settles at, rather than growing a picture that plays on. The
        // band stretches the frame the pin already holds into the box the picture is drawn at,
        // which is the answer a picture that fills its window is given and the one a still picture
        // is drawn from while a decode of it is in flight (see `compose_media_into_band`).
        //
        // A box change is not this, and it is not the restart it used to be either. A box the frames
        // in hand already cover — a pin dragged small, and every step of a drag back out until the
        // box outgrows them — owes no decode at all (see `box_is_covered`): the band stretches the
        // bigger frame down into the smaller box, which keeps the animation's place *and* the pixels
        // the way back out is stretched from. And a box they do not cover is a decode that carries
        // that place across, the frames of the new media being the same file's frames in the same
        // order (see `keep_animation_place`). A take-up has no frame of this file to keep at all.
        Some(kind) if kind.is_animation() && matches!(road, PinRelayoutRoad::Zoom) => None,
        // And a box change that the frame on screen already covers owes nothing at all: the band is
        // the window's own box and stretches whatever frame is there into it, so a decode here would
        // be paid to *replace* pixels the smaller box already has — and it is those pixels that
        // every later enlargement is stretched from, which is what makes a window dragged small and
        // opened again soft until a whole decode of the file lands (see `box_is_covered`).
        //
        // shortcut: a pin left smaller than its frame keeps the pixels it was decoded at, so a
        // repaint copies a frame bigger than the box it fills; upgrade to a decode at the settled box
        // if that ever shows as a stutter while an edge is under the hand.
        Some(kind) if box_is_covered(kind, road, held, width, height) => None,
        // **A pinned page owes no read here, whatever the row says.** `Document → Pin Mode → Full Mode` on, the
        // box is Chromium's and the page is laid out by the browser: what this app holds is a kind and a
        // pixel of no picture at all, so a decode is a whole file read for a frame nothing will paint
        // (see `paint::the_document_holds_the_band` and `a_documents_media`). Off, it is the page this
        // app draws and the arm below is the one that reads it.
        Some(MediaType::Pdf) if the_pinned_document_is_full() => None,
        // A frame this app draws for itself: the media is read and decoded again at the box it
        // is now shown in, which is the same call a hover's own load makes — and the same
        // wait one is, on a thread of its own. The decode used to run here, inline, which
        // put an unbounded stretch of unpumped loop in front of a window the hand was
        // still dragging; it is now answered a tick or more later by `take_pin_relayout`,
        // and the band is filled from the frame that is there until it lands.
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
                    // A settled zoom frame is dead weight in the shared frame cache: while
                    // the larger frame is held the next smaller box is already covered by
                    // it (`box_is_covered`), and the hover, take-up and box-change frames
                    // stay cached as they always were.
                    !matches!(road, PinRelayoutRoad::Zoom),
                ),
                cancel: Some(cancel),
                decoded: None,
            })
        }
        None => None,
    }
}

/// Arm a picture that plays as the pin's own when the pin is taken up out of its hover.
///
/// A hover hands a pin the media it was drawing, and everything that media was decoded for was the
/// hover's: its box, its share of the display, and the `ANIMATION_RETAINED_BYTES` room every hover
/// keeps its animation in. A pin draws the same picture in its own band and holds runs at its own
/// budget, so the frames the hover decoded are kept for a hand on the track, the run a hand reads is
/// built at the size the pin draws it, and a media the hover could not finish is decoded again at the
/// pin's size (see `a_pinned_picture_needs_its_own_run` and `relayout_pinned_media`).
///
/// Answers the decode the pin owes for a media it cannot play as it stands, and nothing for one that
/// is already the picture the pin would decode for itself.
pub(super) fn take_up_pinned_picture(
    path: &Path,
    content: ScreenRegion,
    dpi: u32,
) -> Option<PinRelayout> {
    // Everything read in one look and the lock let go of before anything below takes it again: the
    // frames are cloned rather than borrowed, because `pin_scrub` and `pin_index` each take locks of
    // their own and one of them reads this very media back (see `pin_index::start`).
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

    // **The frames a hover decoded are frames this pin can show again without walking the file**, and
    // a hand that comes back to one is served from them (see `pin_scrub`). The run a hand reads is the
    // one this pin reads once in the background at the size it draws the picture (see `pin_index`).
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

/// Whether a picture a pin has taken up from its hover has to be decoded again as the pin's own: its
/// decode stopped short of the file, it gave frames back under the hover's smaller room, or its
/// frames are smaller than the box the pin draws it in.
///
/// **All three are the same question** — is the media in hand the picture the pin would decode for
/// itself — and each of them is a run the pin cannot play as it stands: a stopped pass is a run that
/// holds the file's tail and waits for a frame nothing will deliver (see `MediaData::run_stopped_short`),
/// a released run is one short of the frames the pin's own budget would have kept, and a frame
/// smaller than the band is a picture drawn soft where the file has the pixels for it. A media that
/// answers no to all three is the picture the pin would decode, at the size it would decode it, and
/// a decode of it here would be the same frames paid for twice.
pub(super) fn a_pinned_picture_needs_its_own_run(
    held: (u32, u32),
    content: (u32, u32),
    stopped_short: bool,
    released: bool,
) -> bool {
    stopped_short || released || held.0 < content.0 || held.1 < content.1
}

/// Whether the frame the pin is already drawing covers the box it has just been given — which is a
/// box change that owes no decode at all.
///
/// The frame answers this, not the cache and not the file. A pin's band is its own window's box and
/// the media is stretched into it (see `render_pinned_preview_at` and `compose_media_into_band`), so
/// a frame decoded for a bigger box is every pixel the smaller box would have been given.
///
/// What that saves is not only the decode: it is the frame the *next* enlargement is stretched from.
/// A window dragged small and opened again stays sharp, where decoding the smaller box would have
/// left a thumbnail of it under a window the size of the display until a full decode of the file
/// landed — the one road on which a frame smaller than its box is not merely cheaper to avoid.
///
/// The kinds are the ones a box gives another *size* rather than another page. A picture is one, and
/// so is a page: a PDF, the page Office, the render engine or Calibre drew, and a plate out of a
/// comic are each a page rasterized at the box it is shown in, and what that box decides is how many
/// pixels the page is drawn at rather than what is on it — so the pixels a bigger frame already
/// holds are every one the smaller box would have been given. What is left out is the kinds a box
/// lays out again rather than scales, so that a frame of one stretched into a box it was not laid out
/// for is a different pageful rather than the same one smaller. A page of text is the one of those
/// that is not answered below: half the box is half the lines at the same size, and the seat of the
/// box change has already drawn it at those lines, so no read is owed at all (see the arm above). A
/// listing and a sound's card are the others, and each is laid out again as it always was — the card
/// above, where its clock is, and the listing below.
///
/// **A frame that plays is one of these kinds too, and the one the rule matters most for.** Its
/// frames are decoded at a box as a picture's are, so the frames a smaller box would be given are
/// frames it already has — and every later enlargement is stretched from *those*, which is a pin
/// dragged small and opened again played back out of a thumbnail for as long as it stands. What the
/// decode it saves costs is more than sharpness too: a box they do not cover is a read of the file
/// however faithfully it carries the place, and a box they do cover owes none at all (see
/// `keep_animation_place`).
///
/// A *take-up* is never covered, whatever the frame says: the media on screen is the file the pin is
/// leaving, and the size of its frame says nothing about the file arriving (see `PinRelayoutRoad`).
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

/// The scale a relayout decodes at, read off the road that asked for it and the kind it is asked of.
///
/// **An animation's frames are paid for per frame**, so a decode past the file's own pixels is
/// pixels it does not have bought at a price the file's authored delay cannot cover: the decoder
/// streams a frame at a time through a queue with a bound on it (`ANIMATION_QUEUE_FRAMES`,
/// `ANIMATION_RETAINED_BYTES`), and a window maximized on a large display asks it to invent
/// millions per frame, so the playhead advances at the rate the decode keeps rather than at the
/// delay the file wrote — an animation in slow motion, half speed above all on a high-DPI display.
/// A box a frame is stretched into costs nothing: the band stretches the frame the pin already
/// holds into whatever box the window is (see `compose_media_into_band`), which is the answer a
/// still picture is drawn from while its decode is in flight. And it is the same sentence
/// `PinRelayoutRoad::Zoom` already says, for the same reason.
///
/// `Percent(100)` is the fit of the file into the box, and never a scale above one (see
/// `scale_in_room`), so a bigger box never invents pixels and a smaller one still shrinks it — which
/// is also the answer a zoom has always given. Every other kind keeps the room the road gives it: a
/// take-up is a file laid out for the display, and a box change of a page, a still picture, a listing,
/// a card, a film or a sound is one laid out for the box its window is at.
pub(super) fn the_scale_a_road_lays_out_at(
    road: PinRelayoutRoad,
    kind: Option<MediaType>,
) -> PreviewScale {
    // **A picture that plays is read at its own size whatever road it is laid out on.** A take-up is
    // the same run of held frames a box change is, so it is the same answer: a window it arrives in,
    // or was dragged out to, stretches the frames it holds rather than paying for a decode of them at
    // that size (see `PinRelayoutRoad` and `compose_media_into_band`).
    if kind.is_some_and(|kind| kind.is_animation()) {
        return PreviewScale::Percent(100);
    }
    match road {
        PinRelayoutRoad::Zoom => PreviewScale::Percent(100),
        PinRelayoutRoad::TakeUp | PinRelayoutRoad::BoxChange => PreviewScale::FitToScreen,
    }
}

/// Which of the roads asked for a relayout, for the kinds of media whose answer differs and for the one
/// size it is asked at.
///
/// Every kind lays its media out again in whatever box it is given, so for most of them the road
/// decides nothing — a video needs it for the one *size* the file is decoded at, and a box change for
/// a film is the host fitted to the new box and nothing else, no player ended for it (see
/// `pin_film_thumbnail`). A page of text needs it for whether it is laid out here at all: the box
/// change has already been drawn by its own seat, at the line the reader was on, and a take-up is the
/// road that still owes the read (see `relayout_pinned_media`).
///
/// The box a zoom is laid out for is the other thing a road decides, and it is the only one the scale
/// below is read from (see `relayout_pinned_media`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinRelayoutRoad {
    /// A take-up: the pin is being built whole for a file this window has not stood on before. No
    /// hand is in it and no player was killed.
    TakeUp,
    /// A box change: the window the pin stands in has been given another box — a resize, a
    /// maximize, a reset. The film follows it as a thumbnail and no player is ended for it (see
    /// `pin_film_thumbnail`).
    BoxChange,
    /// A zoom: the wheel has taken a picture past the box its window has, so what is laid out again is
    /// not a window's own room but the size the picture is drawn at.
    ///
    /// It is the one road a *picture* takes without its window having changed size, and the one road on
    /// which the box is not a box the window has but a box the picture has — which is why it is the road
    /// that decides the scale the file is decoded at, rather than the kind (see `relayout_pinned_media`).
    Zoom,
}

/// A relayout of a pinned window's own media, waited for on a thread of its own.
///
/// The wait is held by the loop rather than inside the tick that started it, for the reason a
/// `PinLoad` is: the read and the decode are a thread's work, so the question is still out when
/// the tick that asked it ends and the answer to it arrives on one of the next.
///
/// There is no arc for this wait, and no spinner, and that is deliberate rather than an
/// oversight. A relayout answers a box the window has *already* been given: the file on screen is
/// the right file at a size it is being taken to, so there is nothing to wait *for* as far as the
/// person looking at it is concerned — the picture is there, scaled into the new box, and the frame
/// that is drawn for that box arrives when it arrives. An arc over it would say a thing that is
/// not true: that the window has nothing to show yet. It is the same answer a resized video is
/// given while the media engine's next frame is on its way.
pub(super) struct PinRelayout {
    /// The file being decoded, which is what the answer is installed over: a relayout left in
    /// flight across a swap would otherwise install a frame of the file the pin has left behind,
    /// at a box belonging to the one it is now showing.
    pub(super) path: PathBuf,
    /// Where the answer arrives, asked for at the place the pin was at when the box changed.
    pub(super) answer: Receiver<Option<MediaData>>,
    /// The decode's own stop flag: the answer sitting on a channel is a decode already done, and a
    /// decode still running is told to stop here when the ask it belongs to is put down — a box
    /// that changed a second time asks for a decode of its own, and one left walking the file for a
    /// place nobody is asking about any more is a walk the whole relayout waits behind (see
    /// `take_pin_relayout`).
    ///
    /// **It is taken away once the answer is installed, and it is an `Option` for exactly that.**
    /// `pin_media_load` hands this same arc to the decoder thread *and* into the media it answers
    /// with, as that media's `stream_cancel` — so the flag that stops a relayout nothing is waiting
    /// for any more is the flag the installed media's own stream reads. A relayout that has answered
    /// is dropped the moment its answer is taken out of it, and setting the flag there told the
    /// media it had just installed to stop: a run no further frame ever arrived in, holding its
    /// startup frames and marking itself fully loaded with no file's head among them, which is a
    /// picture that holds its last frame for ever (see `MediaData::frame_of_file_start`).
    pub(super) cancel: Option<Arc<AtomicBool>>,
    /// The answer, once it has arrived, kept here while it is behind the pin: the decode began at
    /// the place the box change found the pin at, so it is a frame or three short of the place the
    /// pin has played to by the time it lands, and what it is short of is waited for rather than
    /// installed (see `take_pin_relayout`).
    pub(super) decoded: Option<MediaData>,
}

impl Drop for PinRelayout {
    /// A relayout put down unanswered is a decode nothing is waiting for any more — a newer box has
    /// asked for one of its own, or the pin is gone. Its frames are a thread of this app's, so it is
    /// told to stop here rather than left decoding for a window that no longer wants them.
    fn drop(&mut self) {
        // A decode still in flight is stopped where it stands, and one that has answered has its
        // stream stopped: either way nothing is left walking a file for a place nobody asked for.
        //
        // The flag is asked for rather than set, because an answer that was *installed* is an
        // answer whose stream is the media's now and is taken away from here (see `PinRelayout`).
        if let Some(cancel) = self.cancel.take() {
            cancel.store(true, Ordering::Release);
        }
        if let Some(media) = self.decoded.as_mut() {
            media.cancel_background_work();
        }
    }
}

/// Take a relayout that has answered, install it, and answer whether a frame was installed.
///
/// One still running is the ordinary case for the first few ticks after a window is dragged to a
/// new size: what is on screen is the frame already decoded, and this is where it is replaced by
/// one drawn for the box the window is now at.
///
/// **The answer is what the caller paints on, and nothing else on the tick it lands is looking for
/// one.** A frame that has just been installed is a frame the window has not drawn: a picture that is
/// not moving has no frame to advance and no clock to repaint for, so a relayout no one repaints for
/// is a sharper frame the user never sees — which is exactly what a picture settled at a size the
/// wheel took it to would be (see `render_layered_preview`).
///
/// The frame is installed here, on the loop's own thread, because `CURRENT_MEDIA` is the loop's
/// (see `swap_pinned_media` for the same rule on a swap's answer) — and `keep_text_place` is asked
/// of the media being replaced *before* that lock is taken, for the reason it takes the lock
/// itself: a lock this thread already holds is not a lock it can wait for.
pub(super) fn take_pin_relayout(relayout: &mut Option<PinRelayout>) -> bool {
    // The answer is taken out of the channel once and kept here while it is behind the pin, which is
    // the other half of what a box change costs a picture that plays. The decode is asked for at the
    // place the pin is at when the box changes and it lands a tick or more later, so the frame it
    // holds is the frame the pin *was* on: installed the moment it arrived, it put the picture back
    // by however long the decode took — a loop of those frames on every box the frames in hand did
    // not cover, seen as a stutter while an edge was pulled out. So what is waited for is the place
    // the pin has played to, which the answer's own stream decodes its way up to (see
    // `keep_animation_place`).
    let Some(pending) = relayout.as_mut() else {
        return false;
    };
    if pending.decoded.is_none() {
        match answered(Some(&pending.answer)) {
            // Still a thread's work, and the frame on screen is the one drawn for the box until it
            // answers (see `PinRelayout`).
            None => return false,
            Some(None) => {
                relayout.take();
                return false;
            }
            Some(Some(media)) => pending.decoded = Some(media),
        }
    }

    // The answer's own stream is filled in here, once a tick, while it waits: a decode is handed over
    // as soon as it has its startup frames (see `load_animated_gif`), so an answer that lands after the
    // pin has played on is behind the place below and only its own stream can reach it — and nothing
    // else pumps it, the frames being nobody's until they are installed.
    if let Some(decoded) = pending.decoded.as_mut() {
        decoded.sync_shared_frames();
    }

    // The place the pin has played to while this was out, and the size of the frame it is showing
    // — both read in one look, before either lock below is taken. A frame that has not been answered
    // for a place at all — a picture that does not play, a pin with no media — has nothing to catch up
    // to. And whether that media is one the pin can play as it stands: a run whose decode stopped
    // short or one that gave frames back is a picture the answer is *for*, however small it is (see
    // `adds_nothing` below).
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

    // The answer is the one to install once it holds the place the picture has played to, or one
    // past it — which is a frame skipped rather than a picture put back. Short of it, the frames on
    // screen are still the ones drawn for the box, and the answer waits for its own stream.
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
        // **A decode that has stopped short of the place the picture has played to will never reach
        // it**, and waiting for it is the picture frozen on the frame the box change found it on — the
        // answer holds the file's tail and nothing will deliver the places between. It is dropped, its
        // thread stopped with it, and the run in hand is what the band goes on drawing until a decode
        // the pin asks for itself lands (see `a_pinned_picture_needs_its_own_run`).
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

    // A relayout is only an answer while the pin is still standing on the file it was asked for.
    // A swap that landed first, or a pin that has been closed, leaves it asking a question about
    // a window that is no longer there, and its frame must not be installed over whatever is
    // there now — and its frames are told to stop, nobody wanting them.
    if pinned_path().as_deref() != Some(pending.path.as_path()) {
        let mut media = media;
        media.cancel_background_work();
        return false;
    }

    // **An answer no bigger than the frame in hand is dropped rather than installed**, and that is
    // what a box change asks of a picture that plays: the decode is at the file's own pixels (see
    // `the_scale_a_road_lays_out_at`), so a window taken past those pixels — maximized, or carried to
    // the other display — asks for frames it already has. Installing them put the picture back to the
    // place the decode began at and started the file's stream over from there, which is the picture
    // snapping back a few frames and stalling while the stream decodes its way up again. The band
    // stretches the frames already playing into the box, which is the answer a resized video is given.
    //
    // **A media the pin cannot play as it stands is not the frame in hand, however small it is.** A
    // run whose decode stopped short holds the file's tail and waits for a frame nothing will
    // deliver, and one that gave frames back is short of the picture the pin's own room would have
    // kept: for either of them the answer is the run, size or no size — dropping it is a frozen
    // picture the decode was asked for to unfreeze (see `a_pinned_picture_needs_its_own_run`).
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

    // **The stop flag is taken away from the relayout here, and that is the whole of what
    // installing an answer is.** The decode this answer came off holds this very flag as its
    // stream's stop flag, and the relayout is dropped the moment its answer is taken out of it —
    // so a flag left standing here is a media told to stop on the tick it was installed, which is
    // a run that never grows past its startup frames and a picture stuck on the frame the box
    // change found it on (see `PinRelayout`).
    pending.cancel.take();

    let media = keep_text_place(media);
    let media = keep_animation_place(media);
    // The frames this answer carries are frames of the file that can be shown again without walking
    // it: a hand that comes back to a place it has already been is not walked there twice (see
    // `pin_scrub`).
    if media.media_type.is_animation() {
        pin_scrub::remember(&pending.path, &media.frames);
    }
    let Ok(mut current) = CURRENT_MEDIA.lock() else {
        return false;
    };
    // A picture a hand paused stays paused across the decode a seek asked for: the answer is a new
    // media, and the button at the bar's start is a state of the file rather than of the run the
    // decode happened to land (see `hold_the_picture_itself`).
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

    // And the run the index reads is the run of the box the window has *now*: a box change is the
    // same picture drawn at another size, and a run of the size it was is a run to read again (see
    // `pin_index`). It answers nothing for a picture whose own run holds every place of the file —
    // which is the ordinary case a resize leaves (see `keep_animation_place`) — and it is the run
    // a hand reads for one too long to be held whole, which the merged run alone cannot be.
    //
    // **A kind that is not one an index is built for is asked nothing, for the reason the install
    // gives where the same walk is asked of a file being put on the window**: the answer costs a read
    // of the whole file, and a window being resized over a film is the last place to pay it.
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

/// Carry where a page of text was up to — the line its frame starts at, what was selected, and the
/// size the reader put it to — from the media being replaced onto the one that replaces it.
///
/// A pinned text preview is still laid out again on the roads that are not a box — a take-up, and the
/// walk or step onto another file, which takes one (see `PinRelayoutRoad`) — and each of those
/// installs a page read from the first line of its document. A box no longer comes through here: the
/// seat of the box change lays the page out for the new box itself, at the line the reader is on (see
/// `relayout_text_for_the_box`). So without this a pin stepped onto another document would put the
/// reader back at the top of it. The place and the selection survive being carried because they are
/// places in the document rather than points on the screen (see `Selection`), and the size is carried
/// because it is the reader's own rather than the file's — the next file of a walk is drawn at it
/// too, and only closing the pin or picking the tray's own `Font Size` row gives it up (see
/// `step_pinned_text_size` and `redraw_pinned_page`). The rest of the state — the lines, the
/// scrollbar, what can be reached — belongs to the box the new media was laid out in.
///
/// **What is deliberately not carried is the find bar.** A match is a place in the document that was
/// searched, and the next file of a walk is another document: a bar standing over it at a query it
/// never searched would say the reader had found something in a file they had not read yet. So the
/// bar goes with the file it was opened on — the state the new media arrives with has it closed, at
/// no query and no matches — and only a box change, which is the same document laid out again, keeps
/// it (see `FindState` and `relayout_text_for_the_box`).
///
/// It takes the lock itself and is called *before* the one above is taken, for the reason the
/// deadlock in `pin_media_is_alive` is written down as: a lock this thread already holds is not a
/// lock it can wait for.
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

/// Carry where a playing animation had got to — the frame it was on, and how much of that frame's
/// wait it had already served — from the media being replaced onto the one that replaces it.
///
/// A decode used to begin every file at its opening frame, so the frame a box change installed was the
/// animation *started again*: a pin put into another box is the same picture at another size, and the
/// one thing the resize must not spend for it is where the picture had got to. A decode asked for by a
/// box change now begins at the place the pin is at (see `pin_media_load`), and what this lands is the
/// answer — the frame carrying the place, which is the answer's first frame down to a decoder that had
/// nothing left to decode before it. A frame carries the index it has from the file's first frame
/// (see `ImageFrame::file_index`), so the place is the same number whatever the decoder began at and
/// whatever the player has given back behind it: a released window and a file decoded again from its
/// first frame are the two halves of what a bare index among the frames in hand got wrong.
///
/// The clock carries beside the index because a frame's delay is the file's own. The new media arrives
/// with `last_frame_time` at the instant it was decoded, which would hold the frame the pin is already
/// showing for one of its delays again — a beat of the animation shown twice — so the wait that frame
/// has already served is subtracted from it, and the next frame falls due when it would have without
/// the resize. A frame the new media has not decoded yet is one the tick catches up on as it arrives,
/// which is the road a streamed animation takes: the playhead is the frame the place names, and the
/// rest of the file is skipped forward as it lands.
///
/// It takes the lock itself and is called *before* the one above is taken, for the reason
/// `keep_text_place` is.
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
    // **How long the file is survives the box change too**, which is what keeps a run that already
    // holds every place of the file from stopping on its last frame while the pass that sharpens the
    // file's head is still running: the answer's own decode may not have read the file to its end yet
    // (see `known_frame_count` and `has_all_file_frames`).
    let known_total = old.known_frame_count();

    let mut media = media;
    // The pace a hand asked for travels with the place: a decode begun at a frame a hand chose is
    // the same picture at the same pace, and a picture put back to its file's own pace on every
    // scrub would be a slider that did nothing but snap (see `AnimationPlayback`).
    media.animation.wanted = old.animation.wanted;
    // **The whole of the run the pin was playing survives the box change**, and the answer's own
    // startup frames take the places in it they name. A decode asked for by a box change answers
    // `ANIMATION_STARTUP_FRAMES` frames from the place the pin was at, which is a picture whose run
    // begins four frames past where the file does and stops there until the rest arrives: a hand on
    // the track then finds no frame for every place the file has but that little run does not, and
    // the playhead put down on one of them names a place the run no longer holds. Held instead, the
    // old frames are still the file's positions — the same file, the same order, another size — and
    // the frames that arrive at this size take their places in it
    // (see `MediaData::sync_shared_frames`).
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

/// Hold the run the pin was playing around the answer a box change brought, and point the answer at
/// the place inside it.
///
/// **A frame carries the place it has in the file and not its place in the list** (see
/// `ImageFrame::file_index`), which is what lets one file's run be put together out of two decodes:
/// the answer's frames are the file at the box the window now has, and the run it is put into is the
/// same file at the box it had. What is kept is the finer of the two at every place — a frame drawn
/// for a box the window has is the one the window is drawn at, and a frame drawn for the box before
/// it is a picture of the size the window is no longer — and the playhead is left naming the place it
/// was, rather than whichever of the two lists it happens to have landed among.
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

/// How long one press is answered for.
///
/// A press count the loop drains is a hook's, and a hook may write it twice for one hand — a key and the
/// button bound beside it, or one edge read on two ticks — which would be two take-ups of one file: the
/// window the first put up ended and another built in its place. It is shorter than any wait the loop has
/// between two ticks, so a second press a hand really made is always a second press.
///
/// shortcut: a tick slower than this that read the same press bit twice would raise a second window; the
/// waits it is compared against are `STATIC_PIN_WAIT_MS` and `PIN_TRANSPORT_REPAINT_MS`.
const A_COLD_PIN_PRESS_IS_ANSWERED_FOR: Duration = Duration::from_millis(20);

/// The file a cold pin press named, taken from what the Explorer hook published: `None` where the press
/// named nothing, or where this same press has already been answered.
///
/// It is taken rather than read, which is the whole of what makes the answer the press's (see
/// `crate::app::seam::take_the_pointer_file`).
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

/// Whether a press of the pin key over a file is one that raises a window at all: it is, where no pin stands.
///
/// A pin that is up — standing, or put away as its bubble — is the window the press is about, and what a
/// second press over it is owed is the answer every press over a standing pin gets rather than a second
/// window built over the first (see `take_up_a_cold_pin` and the key's own arm in `event_loop`).
pub(super) fn a_cold_press_raises_a_window() -> bool {
    !pinned()
}

/// **A file the pin key names with nothing on screen to take up is the pin arriving on it**, and the box it
/// arrives at is the pin's own, because there is no hover to have measured one.
///
/// `Preview Enabled` off is a run where no preview is ever raised, and `Pin Mode` is a setting of its own:
/// the pin key pressed in one names the file under the hand, and what the user asked for is a window of it.
/// The hover cannot be that window — it is the one thing the setting turned off — so nothing of it is sized,
/// placed or painted: the box comes out of `a_cold_pins_box`, which is the rule every other take-up and swap
/// is laid out by.
///
/// **Only a settled box raises a window.** A file an engine, a read or a probe still owes a box to is the
/// wait, and the pin comes up where that answer lands (see `take_a_cold_pins_answer`): a window built around
/// the wait's own box is a window the spinner's size, which is neither the file's shape nor its `Scaling`
/// row. A file nothing here draws — no kind for it, or a kind whose engine this machine has not got — is a
/// press on something nothing can show: no window, no cross (see `a_cold_pins_file_is_owed`).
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

    // What the file is owed, asked before anything is built: a box to wait for is no window at all, and
    // nothing here draws it is the press that answers nothing (see `a_cold_pins_file_is_owed`).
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

    // A file still owed its box, and a file nothing here draws, are both the press that raises no window.
    //
    // The mode a repin noted for this take-up is given back on this refusal, here where the
    // refusal is decided: no window is built, so no `begin_a_take_up` (inside
    // `take_up_pinned_window_with_facts` below) ever takes it, and a note left standing
    // would be taken by the next pin this process takes up — an ordinary pin coming up in
    // a mode nobody asked for (see `clear_the_next_pins_document_mode`). The `PinCold`
    // arm gives it back on the same refusal for its own road; the two clears are one
    // answer, and this one also covers the cold-wait answer that calls here.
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

    // **A window of the engine's is the media's own, and a hover hands that kind over with the slot empty.**
    // A pin taken up cold has no hover to have done it, and a pin with no media behind it is one the liveness
    // read takes straight back down (see `pin_media_is_alive` and `pinned_engine_media`).
    //
    // Every other kind is stood in by a frame of this app's own carrying the file's kind and nothing of the
    // file, so the take-up below asks its chrome — the caption, the bar, the band — of the file rather than
    // of a spinner, and the arc turns in that band until the load lands (see
    // `create_loading_media_of_kind` and `take_up_pinned_window`). The slot is written whole: what it held
    // was the last hover's, and the box just measured is this file's.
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

    // A pin comes up under a pointer that may be anywhere, and it holds no keyboard until the hand presses
    // it — the rule every take-up keeps (see `pin_set_focusable`).
    if !pin_is_its_own_window() {
        pin_set_focusable(hwnd, true);
    }

    // The engine's own window is placed in the pin's band, which is the road that draws it (see
    // `place_pinned_siblings`).
    //
    // The window comes up at the press, on the stand-in above: opaque and arc-carrying for the
    // kinds this app draws (see `create_loading_media_of_kind`), and held by `show_pinned_window`
    // itself where an engine's page is the picture, until the page is on the screen. The load's
    // install then swaps the real frame in — the press is answered at once, and at no point is
    // the backdrop standing where the file belongs.
    //
    // **The arrival's band is held before the show.** `show_pinned_window` places the window in the
    // band `band_place` names, and a hold taken only after it would leave the stand-in's first
    // placement in the ordinary band — under the listing the press was made in — and raise it only
    // once the show had returned (see `hold_the_band_for_the_arrival` and `note_the_pin_arrived`).
    hold_the_band_for_the_arrival();
    show_pinned_window(hwnd);
    // A film adopted cold is told whose setting governs its window now, as a hover's is
    // (see `settle_pinned_mpv_ontop`).
    settle_pinned_mpv_ontop();
    place_pinned_siblings();
    publish_pointer_hold(pinned_window());

    note_the_pin_file_in_flight(Some(path));
    note_the_pick(PickRoad::Update, path);

    Some(())
}

/// The shape a cold pin's file is taken up at, and nothing where it has no box to be taken up at: a box still
/// being read, probed or drawn for, and a file nothing here draws, are both the press that raises no window
/// (see `take_up_a_cold_pin`).
pub(super) fn a_cold_pins_shape(
    measured: Option<(u32, u32)>,
    owed: ColdPinOwed,
) -> Option<(u32, u32)> {
    measured.filter(|_| owed == ColdPinOwed::TheFile)
}

/// The box a cold pin's file is taken up at: the pin's own rule, and never the hover's.
///
/// A pin has the whole display to stand in rather than the wedge beside the hand, and what it gives the file
/// is the work area with its own chrome taken off it (see `pinned_room`) and the file fitted into that at the
/// share its kind's `Scaling` row names (see `effective_preview_scale`, which is the share a fresh take-up is
/// given). A kind that holds no shape of its own — a page of text, a listing, a sound's card — is laid out
/// in that room and centred on it, exactly as the `keeps-its-box` arm of a swap does (see
/// `pin_update_content`); every other file is fitted into the room by `pin_update_box`.
///
/// The chrome is asked of the file's own kind (see `a_cold_pins_kind_of`), which is the whole of what makes a
/// film's box a band short and a picture's not: a take-up's own chrome is read off `CURRENT_MEDIA`, which is
/// the stand-in this box is measured for.
#[cfg(test)]
pub(super) fn a_cold_pins_box(
    path: &Path,
    shape: (u32, u32),
    bounds: ScreenBounds,
    dpi: u32,
) -> ScreenRegion {
    a_cold_pins_box_of(&HoverFacts::read(path), shape, bounds, dpi)
}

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
    // The mode the take-up this box is measured for will start in: a cold pin's own take-up has
    // not written `PIN_DOCUMENT_FULL` yet, so the answer is the next take-up's rather than a
    // standing pin's (see `the_take_ups_document_mode`). A Preview Mode PDF is a shaped page while
    // a Full Mode one is Chromium's viewer, and its room is chromed in bands accordingly.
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

/// The kind of media a cold pin's file will be drawn as, anticipated from the file itself: what a router
/// refuses to name is answered with nothing, which is the spinner this app stands in with its default share
/// and its no-chrome band.
///
/// It exists because **the take-up's chrome is read off the slot**, and a cold pin has no hover to have filled
/// it (see `take_up_pinned_window`): a film put up with a spinner in the slot is a film with a caption and no
/// transport bar, and a film's box is measured a bar's rows too tall for it. The kind named here is the
/// stand-in's, and the ordinary `install_pinned_media` renews the pin with the media the loader really
/// answered — so a wrong anticipation costs one take-up's chrome and is put right a tick later.
pub(super) fn a_cold_pins_kind_of(hover: &HoverFacts) -> Option<MediaType> {
    let path = hover.probe.path();
    if pinned_engine_media(path).is_some() {
        return None;
    }

    let routed = hover.routed_kind()?;

    // A picture that plays is the one kind a name cannot settle, and the goods are only worth the read when
    // two shares differ at all (see `animated_scale_for`).
    if routed == PreviewType::Images && animated_scale_for(path, hover.scales).is_some() {
        return Some(MediaType::AnimatedGif);
    }

    // A file the browser draws is the engine's kind, and the pin reads it the way a hover's handover leaves
    // it (see `engine_kind_of`).
    match engine_kind_of(path) {
        Some(PreviewType::Vector) | Some(PreviewType::Text) => return Some(MediaType::EngineSvg),
        Some(PreviewType::Fonts) => return Some(MediaType::EngineFont),
        _ => {}
    }

    // A document or a book already converted whole is a page pin the load will answer with the
    // kind alone (see `load_media_of_kind`), so the stand-in anticipates that kind rather than
    // the engine's raster it will never carry: Full Mode off, or nothing converted yet, keeps
    // the anticipation the match below names. A document whose whole conversion is still owed
    // (see `pdf_viewer::whole_pdf_is_owed`) anticipates it too: the window rose on its first
    // page, the load behind it waits for the whole document, and the band the document holds
    // is the one the arc turns in meanwhile — a stand-in of the raster kind would be corrected
    // at the swap either way, and the document's frame is the truer wait.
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
        // A specimen is the engine's on every road, and `engine_kind_of` above has already answered
        // for every machine that draws one: a font this app will not draw is one nothing here draws.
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

///
/// **It is a decision about the file rather than about the pin**, which is the whole of why it can be asked
/// before there is a window: the box it measures is the file's own, wherever the pin would stand it (see
/// `a_cold_pins_box`), so what is left is what the file owes — an engine's page, picture or listing
/// (`page_is_on_the_way`, asked here through the same `request_engine_render` a hover uses), a video nothing
/// has probed (`video_probe_due`), and a box whose read the measure has just started (`measure_waiting`).
///
/// `measured` is the box the measure came out at, and nothing at all is the one answer no reader of this
/// app's can improve on: a file nothing here measures is a file nothing here draws.
///
/// `waiting` is the file the pin is standing on and has nothing of yet. It is written where something really
/// is coming and left alone where nothing is — and a page the ask answers nothing for is the one case no
/// reader of this app's can improve on: the tier is not installed or the kind's row is switched off, so
/// nothing else here draws the file and the press is the no-window-no-cross a folder gets (see the hover's
/// own `requested.is_none` arm).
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

pub(super) fn a_cold_pins_file_is_owed_of(
    hover: &HoverFacts,
    generation: u64,
    room: (u32, u32),
    measured: Option<(u32, u32)>,
    waiting: &mut Option<PathBuf>,
) -> ColdPinOwed {
    let path = hover.probe.path();
    // **No box is no window**, whatever the file is: a measure is what lays a preview out to stand a window
    // in, and a file it measured nothing of — a name no list claims, a kind switched off, a reader with no
    // box for the file — is the press on something nothing can show (see `take_up_a_cold_pin`).
    if measured.is_none() {
        *waiting = None;
        return ColdPinOwed::Nothing;
    }

    let unprobed = video_probe_due(hover);
    let paging = page_is_on_the_way(path);
    let reading = measure_waiting(path);

    // **Asked once per file while the wait is out**: a re-plan after every answer would ask the same engine
    // for the same page again, which is a second launch for work already running. A fresh press — `waiting`
    // naming no file — is the ask.
    let mut asked = false;
    if waiting.as_deref() != Some(path) {
        if unprobed {
            spawn_video_probe(path.to_path_buf(), generation);
        }
        if paging {
            // Which reader owes the file its page is the router's answer, and the ask is the same call a
            // hover makes at the moment its preview is raised (see `request_engine_render`).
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

    // **What a page already being written for is a wait, whichever reader is writing it.** `asked` is the
    // ask this call made; where the wait is already out, the ask is the one that found it out — a file in
    // `waiting` is one an engine has been asked for (see `take_up_a_cold_pin`).
    let owing_a_page = paging && (asked || waiting.as_deref() == Some(path));

    let owed = if unprobed || reading || owing_a_page {
        ColdPinOwed::TheBox
    } else if paging {
        // A page nothing here writes: a tier this machine has not got, or a kind whose row is switched off.
        // No reader of this app's drew the file either, so nothing is coming and no window belongs over it —
        // which is the answer the hover comes down on too (see `page_is_on_the_way`).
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

/// What a cold pin's file is owed, in the three answers the window is built around: a file to load, a box
/// to wait for, or nothing here can show.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum ColdPinOwed {
    /// Everything the file was owed for its box is in hand: it is loaded for the box the take-up gave it,
    /// and every video and sound gets its player from the swap that follows (see `swap_pinned_media`).
    TheFile,
    /// An engine, a read or a probe still owes the file its box: the window stands on a stand-in until the
    /// answer lands.
    TheBox,
    /// Nothing here draws the file and nothing is coming for it: no window at all (see `take_up_a_cold_pin`).
    Nothing,
}

/// The plan a file whose box is in hand is loaded with, and nothing where there is no plan to be made.
///
/// The plan is the cold one — the plan a pick of that same file is given, with the refusal of the file on
/// screen left out (see `plan_the_pin_file`). It is asked only once the pin is up on the file, because a plan
/// for a file still waiting is the wait itself (see `pin_swap_awaits`), and it is asked of the pin by name
/// rather than with `PinUpdate`, which is the road a hover's own message takes.
pub(super) fn a_cold_pins_plan(path: &Path) -> Option<PinUpdate> {
    match pin_cold_update_plan(&path.to_path_buf()) {
        Some(PinPlan::Show(update)) => Some(update),
        _ => None,
    }
}

/// The answer whatever owed a cold pin's file its box has given, which is the pin arriving where the file really
/// has a box.
///
/// `NotThisFiles` is an answer that was not this file's, and the caller goes on to treat it as a hover's.
/// Otherwise the file is asked what it still owes — the same question the press asked (see
/// `a_cold_pins_file_is_owed`), of the box the measure now answers with — and what comes of it is one of three
/// things: still a wait, so nothing is built and the wait goes on; nothing here draws the file, so nothing is
/// built either; or a box is in hand, and **the pin is taken up at it** and loaded for it on the next tick (see
/// `take_up_a_cold_pin` and `PinLoad`).
///
/// **Nothing was stood up while the wait was out**, so what this raises is the pin's first window and never a
/// second one over a wait's own: a press answered here is a press over nothing, which is what
/// `a_cold_press_raises_a_window` says, and a press that raised a window some other way is left alone rather
/// than built over.
///
/// The answer says whether it was this file's and whether it actually raised a window, so the loop can hold
/// the band for an arrival that came off the wait as it does for one the press raised directly (see
/// `note_the_pin_arrived`).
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
        // An engine or a reader that turned the file down is the wait answered with nothing: no window is
        // built for a file nothing here draws, and one a press raised some other way goes rather than turning
        // an arc over an answered question (see `Reason::MediaGone`).
        *waiting = None;
        if pinned() {
            *request = Some(end_pin_state(Reason::MediaGone));
        }
        return ColdPinAnswer::Answered;
    }

    // The display the pin is taken up on, read the way the press read it: a point under the hand is the
    // display's, and its room and its scale are what the file is laid out in (see `a_cold_pins_box`).
    let at = cursor_screen_point().unwrap_or_default();
    let bounds = work_area_at(at.0, at.1);
    let shape = media_dimensions(
        path,
        bounds,
        dpi_at(at.0, at.1),
        screen_height_at(at.0, at.1),
    );

    match a_cold_pins_file_is_owed(path, generation, bounds.room(), shape, waiting) {
        // A second reader still owes its box, and the wait the loop watches for is already out (see
        // `pin_cold_wait`).
        ColdPinOwed::TheBox => ColdPinAnswer::Answered,
        ColdPinOwed::Nothing => {
            if pinned() {
                *request = Some(end_pin_state(Reason::MediaGone));
            }
            ColdPinAnswer::Answered
        }
        ColdPinOwed::TheFile => {
            // A window that is already up is taken up by nothing: the take-up is the pin arriving, and one a
            // press raised some other way while the wait was out is shown the file it has (see
            // `a_cold_press_raises_a_window`).
            let raised_window = a_cold_press_raises_a_window().then(|| {
                // Safety: the take-up is the loop's own and answers the window this message arrived with.
                unsafe { take_up_a_cold_pin(hwnd, path, at, generation, bounds.room(), waiting) }
            });

            // What is loaded next is for the box the take-up just installed, and the plan is the one a swap
            // begins with (see `a_cold_pins_plan`).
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

    /// **Each `ColdPinAnswer` says whether the wait was answered and whether a window was
    /// raised.** `NotThisFiles` leaves the answer for the hover the message belongs to;
    /// `Answered` spends the wait without a window; `Raised` spends it and notes the arrival.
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

    /// The wait a pin load spends on a whole document ends where the owing ends: a whole
    /// conversion turned down (the `-full` mark) and a whole document already in hand both
    /// let the load go on at once — to the document where it landed, to the hover's first
    /// page where it was turned down — and neither asks the engine for anything. The file is
    /// a LibreOffice kind's, whose whole artifact is the `-full` name here under test
    /// (see `pdf_viewer::whole_pdf_is_owed`).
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
