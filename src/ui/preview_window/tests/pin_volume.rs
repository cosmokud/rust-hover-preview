use super::*;

// Win32 message types matching the wheel hook's signature (`src/shell/wheel_input.rs::wheel_hook_proc`).
use windows::Win32::Foundation::{LPARAM, LRESULT, POINT, WPARAM};
use windows::Win32::UI::WindowsAndMessaging::{HC_ACTION, MSLLHOOKSTRUCT, WM_MOUSEWHEEL};

/// Volume popup lifetime (`refresh_pin_chrome` -> `refresh_pin_volume`): kept while the pointer is
/// on the button rect, the panel rect expanded by `PIN_CHROME_NEAR_PIXELS` (DPI-scaled) or either
/// `pin_chrome_near` band, and held while `PinVolume::dragging`; closed once the pointer leaves
/// all of them, which returns true (repaint owed).
///
/// CONTRACT: `refresh_pin_chrome` forces the bar on while `transport_bar && volume.open`; when the
/// popup closes that force drops, so the closing poll reports a change (true).
#[test]
fn a_volume_popup_is_kept_on_its_control_and_put_away_once_the_pointer_has_left_it() {
    let _room = the_room_to_itself();
    let now = Instant::now();
    let content = (100, 100, 500, 400);
    let far = Some((-1000, -1000));

    let mut pin = overlay_pin(content, PinChrome::always());
    pin.transport_bar = true;
    pin.volume = PinVolume {
        level: 40,
        playing_at: 40,
        open: true,
        dragging: false,
        ..Default::default()
    };

    let window = pin.window_box();
    let (width, height) = pin.window_size();
    let strip = pinned_transport_height(pin.dpi, true);
    let popup = pin_chrome::volume_popup_layout(
        width,
        (height - strip).max(0),
        strip,
        pin.dpi,
        pin_chrome::clock_width(pin_duration(&pin.transport), pin.dpi),
    );
    let on_the_popup = Some((
        window.0 + (popup.panel.left + popup.panel.right) / 2,
        window.1 + (popup.panel.top + popup.panel.bottom) / 2,
    ));

    // Pointer on the panel keeps the popup open, and `volume.open` forces the transport bar back on
    // (`refresh_pin_chrome` bar rule): the popup is drawn in the pin window's rows above that strip,
    // and a hidden bar would take the button that opened it with it.
    pin.chrome = PinChrome {
        caption: false,
        bar: false,
        until: None,
    };
    assert!(refresh_pin_chrome(&mut pin, now, on_the_popup));
    assert!(pin.volume.open);
    assert!(pin.chrome.bar);

    // Pointer on the bottom transport strip (button rect / `pin_chrome_near` bottom band) keeps it:
    // no change, so `refresh_pin_chrome` returns false.
    let at_the_button = Some((window.0 + width - 20, window.1 + height - 15));
    assert!(!refresh_pin_chrome(&mut pin, now, at_the_button));
    assert!(pin.volume.open);

    // `dragging`: `refresh_pin_volume` early-returns false, so a held knob keeps the popup wherever
    // the pointer goes (a drag off the panel is a level taken to an end, not a dismissal).
    pin.volume.dragging = true;
    assert!(!refresh_pin_chrome(&mut pin, now, far));
    assert!(pin.volume.open);

    // Pointer far from button, panel and chrome bands: `refresh_pin_volume` clears `open`; the
    // forced bar drops; `refresh_pin_chrome` returns true (repaint owed).
    pin.volume.dragging = false;
    assert!(refresh_pin_chrome(&mut pin, now, far));
    assert!(!pin.volume.open);

    // Popup already closed: `refresh_pin_volume` early-returns false (`!open`) and nothing else
    // changed, so the second poll returns false.
    assert!(!refresh_pin_chrome(&mut pin, now, far));
    assert!(!pin.volume.open);
}

/// With both `Remember Level` rows off, a level moved on a standing pin is the pin's own:
/// `set_pin_volume(12)` moves `pinned_volume_level` to 12 while `Volume → Video` keeps its setting.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::remember_pin_volume` writes `CONFIG` only
/// when the matching Remember switch is on.
#[test]
fn a_level_moved_on_a_pin_is_the_pins_and_not_the_setting() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    // `PinLevels::remembering(false, false)` clears both Remember rows regardless of the machine's
    // defaults; the snapshotted levels are restored on drop.
    let mut _levels = PinLevels::set(100, 100);
    _levels.remembering(false, false);

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::NativeVideo;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }
    stand_pin(Some(overlay_pin((100, 100, 420, 340), PinChrome::always())));

    let setting = current_video_volume();
    set_pin_volume(12);

    assert_eq!(pinned_volume_level(), 12, "the pin is playing at 12");
    assert_eq!(
        current_video_volume(),
        setting,
        "`Volume → Video` is left exactly where the user put it"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Detached window (`detach_the_pinned_window`) owns its volume: its pin inherits `PinVolume.level`
/// for its kind and the shared setting for the other kind; `set_pin_volume` + `settle_pin_volume`
/// move the window's own level without touching `CONFIG`, the config file or `config_generation`,
/// and later `tray_volume_moved` rows reach nothing.
/// CONTRACT: even with both `Remember` rows on, no `CONFIG` field, config file byte or
/// `config_generation` changes.
#[test]
fn a_detached_window_keeps_its_own_volume_and_writes_no_setting() {
    let _room = the_room_to_itself();
    let _config_file = crate::config::config::ConfigFolderOfItsOwn::take();
    let mut levels = PinLevels::set(30, 20);
    levels.remembering(true, true);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();
    let previous_generation = crate::app::seam::config_generation();

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::NativeVideo;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let config_file = crate::config::config::AppConfig::config_path()
        .expect("the test's own config folder names a file");
    {
        let config = CONFIG.lock().expect("the configuration");
        config.save();
    }
    let on_disk = std::fs::read(&config_file).expect("the seeded configuration was written");

    let mut pin = overlay_pin((100, 100, 420, 340), PinChrome::always());
    pin.volume = PinVolume {
        audio: false,
        level: 30,
        playing_at: 30,
        ..Default::default()
    };
    stand_pin(Some(pin));
    let _detached = DetachedForTheTest;
    super::super::pin_detach::detach_the_pinned_window();
    assert!(
        crate::app::detach::is_detached(),
        "the pin is a window of its own to begin with"
    );
    assert_eq!(pinned_volume_level(), 30, "at the level it stood at");
    assert_eq!(
        current_video_volume(),
        30,
        "and the window's own film level is that level"
    );
    assert_eq!(
        current_audio_volume(),
        20,
        "while its sound level is the setting it inherited"
    );

    set_pin_volume(12);
    settle_pin_volume();

    assert_eq!(pinned_volume_level(), 12, "the window is at 12");
    assert_eq!(
        current_video_volume(),
        12,
        "and its own film level moved with the knob"
    );
    {
        let config = CONFIG.lock().expect("the configuration");
        assert_eq!(
            config.video_volume, 30,
            "the shared film setting is left where the user put it"
        );
        assert_eq!(
            config.audio_volume, 20,
            "and the shared sound setting is untouched"
        );
    }
    assert_eq!(
        std::fs::read(&config_file).expect("the configuration file is there"),
        on_disk,
        "and the configuration file was never rewritten"
    );
    assert_eq!(
        crate::app::seam::config_generation(),
        previous_generation,
        "and no configuration generation was published by the knob"
    );

    // Shared setting moved later (`set_levels`) plus both tray rows: detached levels stay 12 / 20.
    levels.set_levels(90, 85);
    tray_volume_moved(false);
    tray_volume_moved(true);
    assert_eq!(
        pinned_volume_level(),
        12,
        "the detached window keeps its own level"
    );
    assert_eq!(
        current_video_volume(),
        12,
        "and its own film level, not the shared setting's"
    );
    assert_eq!(
        current_audio_volume(),
        20,
        "and its own sound level, not the shared setting's"
    );

    drop(_detached);
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Detach seeds the window's kind levels from the standing pin
/// (`src/ui/preview_window/pin_detach.rs::detach_the_pinned_window` -> `pin_level_for`), even an
/// unremembered 33 while
/// `Volume → Video` says 70; the window keeps its own 0 through `pin_volume_taken_up(None, false)`.
/// After `DetachedForTheTest` drops, the shared setting, `current_video_volume()` and the next
/// normal take-up are back at 70.
#[test]
fn a_detached_window_keeps_its_level_through_a_retake_and_leaves_the_normal_next_pin_the_settings()
{
    let _room = the_room_to_itself();
    let _config_file = crate::config::config::ConfigFolderOfItsOwn::take();
    let mut levels = PinLevels::set(70, 40);
    levels.remembering(false, false);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::NativeVideo;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    // Standing pin at 33, `Volume → Video` at 70, both Remember rows off.
    let mut pin = overlay_pin((100, 100, 420, 340), PinChrome::always());
    pin.volume = PinVolume {
        audio: false,
        level: 33,
        playing_at: 33,
        ..Default::default()
    };
    stand_pin(Some(pin));
    assert_eq!(current_video_volume(), 70);

    let detached = DetachedForTheTest;
    super::super::pin_detach::detach_the_pinned_window();
    assert_eq!(
        current_video_volume(),
        33,
        "the window inherits the pin's level, not the setting it never wrote"
    );

    // Knob to 0: the detached window's own film level; its next take-up starts at 0.
    set_pin_volume(0);
    assert_eq!(current_video_volume(), 0);
    stand_pin(None);
    assert_eq!(
        pin_volume_taken_up(None, false).level,
        0,
        "the window's next pin starts at the window's own level"
    );

    // After `drop(detached)`: ordinary process, setting and next take-up answer 70 again.
    drop(detached);
    assert_eq!(current_video_volume(), 70);
    assert_eq!(
        pin_volume_taken_up(None, false).level,
        70,
        "while a normal pin's next take-up still starts from the setting"
    );
    assert_eq!(
        CONFIG.lock().expect("the configuration").video_volume,
        70,
        "and the shared setting is still its own 70"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Detached sound card: `set_pin_volume(55)` + `save_remembered_pin_volume(55)` move only the
/// window's own audio level (55) and leave `Volume → Audio` (40), `Volume → Video` (70) and the
/// config file bytes untouched; the save road early-returns when detached.
#[test]
fn a_detached_sounds_level_is_its_own_and_writes_nothing() {
    let _room = the_room_to_itself();
    let _config_file = crate::config::config::ConfigFolderOfItsOwn::take();
    let mut levels = PinLevels::set(70, 40);
    levels.remembering(true, true);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let mut sound = create_loading_media(320, 240);
    sound.media_type = MediaType::Audio;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(sound);
    }

    let config_file = crate::config::config::AppConfig::config_path()
        .expect("the test's own config folder names a file");
    {
        let config = CONFIG.lock().expect("the configuration");
        config.save();
    }
    let on_disk = std::fs::read(&config_file).expect("the seeded configuration was written");

    let mut pin = sound_pin();
    pin.volume = PinVolume {
        audio: true,
        level: 40,
        playing_at: 40,
        ..Default::default()
    };
    stand_pin(Some(pin));
    let _detached = DetachedForTheTest;
    super::super::pin_detach::detach_the_pinned_window();

    set_pin_volume(55);
    save_remembered_pin_volume(55);

    assert_eq!(pinned_audio_level(), 55, "the card is at 55%");
    assert_eq!(
        current_audio_volume(),
        55,
        "and the window's own sound level moved with it"
    );
    assert_eq!(
        current_video_volume(),
        70,
        "while its film level stayed at the inherited setting"
    );
    {
        let config = CONFIG.lock().expect("the configuration");
        assert_eq!(
            config.audio_volume, 40,
            "the shared sound setting is unchanged"
        );
        assert_eq!(config.video_volume, 70, "and so is the shared film setting");
    }
    assert_eq!(
        std::fs::read(&config_file).expect("the configuration file is there"),
        on_disk,
        "and the configuration file was never rewritten"
    );

    drop(_detached);
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Ordinary pin with `Remember Level` on: `set_pin_volume(77)` + `settle_pin_volume` move
/// `Volume → Video`, save `video_volume=77` to the config file, and the next take-up starts at 77.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::{remember_pin_volume, save_remembered_pin_volume}`.
#[test]
fn a_normal_pins_level_still_reaches_the_setting_and_the_next_pin() {
    let _room = the_room_to_itself();
    let _config_file = crate::config::config::ConfigFolderOfItsOwn::take();
    let mut levels = PinLevels::set(30, 20);
    levels.remembering(true, true);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::NativeVideo;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let mut pin = overlay_pin((100, 100, 420, 340), PinChrome::always());
    pin.volume = PinVolume {
        audio: false,
        level: 30,
        playing_at: 30,
        ..Default::default()
    };
    stand_pin(Some(pin));

    set_pin_volume(77);
    settle_pin_volume();

    assert_eq!(current_video_volume(), 77, "the shared setting moved");
    assert_eq!(pinned_volume_level(), 77);
    assert_eq!(
        pin_volume_taken_up(None, false).level,
        77,
        "and the next normal pin starts from the moved setting"
    );
    let config_file = crate::config::config::AppConfig::config_path()
        .expect("the test's own config folder names a file");
    let written = std::fs::read_to_string(&config_file).expect("the setting file was written");
    assert!(
        written.lines().any(|line| line.trim() == "video_volume=77"),
        "the level was written to the setting file"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// `CONFIG`'s `video_volume`/`audio_volume` override guard for one test: `set` snapshots the
/// machine's values and overrides both; `Drop` restores them (even on panic).
struct PinLevels {
    video: u32,
    audio: u32,
    /// `(remember_audio_volume, remember_video_volume)` as `remembering` set them; `None` until
    /// `remembering` runs, restored by `Drop`.
    remember: Option<(bool, bool)>,
}

/// Detached-window state guard for one test: `Drop` calls
/// `src/app/detach.rs::forget_this_window_is_its_own` (clears the flag, remembered always-on-top
/// and both detached volume latches) even on a panic.
struct DetachedForTheTest;

impl Drop for DetachedForTheTest {
    fn drop(&mut self) {
        crate::app::detach::forget_this_window_is_its_own();
    }
}

impl PinLevels {
    fn set(video: u32, audio: u32) -> Self {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = PinLevels {
            video: config.video_volume,
            audio: config.audio_volume,
            remember: None,
        };
        config.video_volume = video;
        config.audio_volume = audio;

        was
    }

    /// Override `config.remember_audio_volume` / `config.remember_video_volume` (args in that
    /// order), storing the previous pair in `self.remember` for `Drop`.
    fn remembering(&mut self, audio: bool, video: bool) {
        if let Ok(mut config) = CONFIG.lock() {
            self.remember = Some((config.remember_audio_volume, config.remember_video_volume));
            config.remember_audio_volume = audio;
            config.remember_video_volume = video;
        }
    }

    /// Overwrite `config.video_volume` / `config.audio_volume` without touching the snapshot `set`
    /// stored; models a setting read back from elsewhere (`Drop` still restores the snapshot).
    fn set_levels(&mut self, video: u32, audio: u32) {
        if let Ok(mut config) = CONFIG.lock() {
            config.video_volume = video;
            config.audio_volume = audio;
        }
    }
}

impl Drop for PinLevels {
    fn drop(&mut self) {
        if let Ok(mut config) = CONFIG.lock() {
            config.video_volume = self.video;
            config.audio_volume = self.audio;
            if let Some((audio, video)) = self.remember {
                config.remember_audio_volume = audio;
                config.remember_video_volume = video;
            }
        }
    }
}

/// A pin's level is per kind (`pin_level_for`): a sound pin at `Volume → Audio` 100% resolves
/// `pinned_audio_level()` 100 but `pinned_volume_level()` (film kind) 0, because `Volume → Video`
/// is 0%; a film pin holding `audio: false, level: 12` resolves `pinned_volume_level()` 12.
#[test]
fn a_film_stepped_onto_from_a_sound_is_played_at_the_films_own_level() {
    let _room = the_room_to_itself();

    let _levels = PinLevels::set(0, 100);
    let previous_pin = take_pin_for_a_test();

    // Sound pin up at `Volume → Audio` 100%.
    stand_pin(Some(PinnedPreview {
        transport_animated: false,
        transport_controllable: false,
        fps: PinFps::default(),
        volume: PinVolume {
            audio: true,
            level: 100,
            playing_at: 100,
            ..Default::default()
        },
        ..sound_pin()
    }));

    assert_eq!(
        pinned_audio_level(),
        100,
        "the sound is at `Volume → Audio`"
    );
    assert_eq!(
        pinned_volume_level(),
        0,
        "the film that replaces it is at `Volume → Video`, so it is silent"
    );

    // Film-kind pin (`audio: false`, level 12): `pinned_volume_level()` reads the pin's own level,
    // not `Volume → Video` — the per-kind half, not the step from a sound.
    stand_pin(Some(PinnedPreview {
        volume: PinVolume {
            audio: false,
            level: 12,
            playing_at: 12,
            ..Default::default()
        },
        ..overlay_pin((100, 100, 420, 340), PinChrome::always())
    }));

    assert_eq!(
        pinned_volume_level(),
        12,
        "a level moved on a film's bar is the next film's too"
    );

    stand_pin(previous_pin);
}

/// `set_pin_volume` records the media kind in `PinVolume::audio` (`current_media_type()`), so a
/// knob turned while the pin still holds a sound pin's volume (`audio: true, level: 100`) makes
/// the level the film's own: `pinned_volume_level()` 30, `pinned_audio_level()` stays 100.
#[test]
fn a_level_moved_on_a_films_bar_is_the_films_and_not_the_sounds() {
    let _room = the_room_to_itself();

    let _levels = PinLevels::set(0, 100);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    // `CURRENT_MEDIA` is `NativeVideo` (non-Audio kind) while the pin's volume still says `audio: true`.
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::NativeVideo;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }
    stand_pin(Some(PinnedPreview {
        volume: PinVolume {
            audio: true,
            level: 100,
            playing_at: 100,
            ..Default::default()
        },
        ..overlay_pin((100, 100, 420, 340), PinChrome::always())
    }));

    // Knob moved on the film: `set_pin_volume` sets `audio = false`.
    set_pin_volume(30);

    assert_eq!(
        pinned_volume_level(),
        30,
        "a level moved on a film's bar is the pin's, and is kept for the next film"
    );
    assert_eq!(
        pinned_audio_level(),
        100,
        "and the sound it walked off is still at `Volume → Audio`, which the knob was not on"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Sound card -> film -> sound round trip, both Remember settings:
/// - `Volume → Audio` Remember on (`levels.remembering(true, false)`): the knob's 100% on the sound
///   is recorded in `PinVolume::kept` as `Some((true, 100))` by `pin_volume_taken_up` when the film
///   is taken up; the in-memory `audio_volume` is then reset to 10% (`set_levels`, modelling a
///   read-back), yet the returning sound still resolves 100 via `pin_level_for`'s `kept` arm
///   (sound Remember still on).
/// - Both Remember rows off: `kept` is `None`, nothing is written to `CONFIG`; every switch
///   resolves the tray setting (10%), so the returning sound plays at 10%.
///
/// INVARIANT: `kept` is the only place a kind-walk level survives while the setting is re-read;
/// `pin_level_is_remembered(kind)` gates both its write and its read.
#[test]
fn a_sound_stepped_back_onto_from_a_film_is_at_the_level_its_own_card_was_left_at() {
    // Serialize against every other pin test (`src/ui/preview_window/tests.rs::the_room_to_itself`)
    // before standing pins and taking `CURRENT_MEDIA`.
    let _room = the_room_to_itself();

    let mut levels = PinLevels::set(0, 10);
    levels.remembering(true, false);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let mut sound = create_loading_media(320, 240);
    sound.media_type = MediaType::Audio;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(sound);
    }

    // Sound pin up at the tray's 10%; knob turned to 100% (`remember_pin_volume` writes the
    // in-memory `audio_volume`, no file save here).
    stand_pin(Some(PinnedPreview {
        volume: PinVolume {
            audio: true,
            level: 10,
            playing_at: 10,
            ..Default::default()
        },
        ..sound_pin()
    }));
    set_pin_volume(100);

    // Film stepped onto: `pin_volume_taken_up(holding, false)` resolves `Volume → Video` 0% and
    // stores the sound's 100% in `kept`.
    stand_pin(Some(PinnedPreview {
        volume: pin_volume_taken_up(pin_holding(), false),
        ..overlay_pin((100, 100, 420, 340), PinChrome::always())
    }));
    assert_eq!(
        pinned_volume_level(),
        0,
        "the film is at `Volume → Video`, so it is silent"
    );

    // Model a setting read-back: `set_levels(0, 10)` resets `CONFIG` (including `audio_volume` to
    // 10%) as if re-read from the file (no `save_remembered_pin_volume` ran in this fixture).
    levels.set_levels(0, 10);

    // Sound stepped back onto (`pin_volume_taken_up(holding, true)`): `kept` restores 100%.
    stand_pin(Some(PinnedPreview {
        volume: pin_volume_taken_up(pin_holding(), true),
        ..sound_pin()
    }));
    assert_eq!(
        pinned_audio_level(),
        100,
        "the sound is at the level its own card was left at, and not at what the setting says"
    );

    // Same round trip with both Remember rows off: `pin_level_is_remembered` stores no `kept` and
    // `remember_pin_volume` writes no config value, so every switch resolves the setting (10%).
    levels.remembering(false, false);
    stand_pin(Some(PinnedPreview {
        volume: PinVolume {
            audio: true,
            level: 10,
            playing_at: 10,
            ..Default::default()
        },
        ..sound_pin()
    }));
    set_pin_volume(100);
    stand_pin(Some(PinnedPreview {
        volume: pin_volume_taken_up(pin_holding(), false),
        ..overlay_pin((100, 100, 420, 340), PinChrome::always())
    }));
    assert_eq!(
        current_audio_volume(),
        10,
        "and nothing was written down, so there is nothing to read back either"
    );

    stand_pin(Some(PinnedPreview {
        volume: pin_volume_taken_up(pin_holding(), true),
        ..sound_pin()
    }));
    assert_eq!(
        pinned_audio_level(),
        10,
        "the knob's 100% went with the sound it was turned on, and the setting is what is left"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Standing pin's `PinVolume` (`None` with no pin), passed as `holding` to `pin_volume_taken_up`.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::pin_volume_taken_up`.
fn pin_holding() -> Option<PinVolume> {
    pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.volume))
}

/// `put_remembered_pin_volume` decides a config save purely from the Remember switch for the
/// kind, never from whether `config` already holds `level`:
/// CONTRACT: matching Remember on -> `true` (even with `audio_volume == 100` / `video_volume == 0`
/// already equal); switch off or kind without its own slot (`MediaType::Pdf`) -> `false`.
/// WHY: `remember_pin_volume` writes `level` into the same in-memory `CONFIG` on every drag step
/// (and on a no-op click before release), so a "differs?" test would always say no and the file
/// would never be saved. XREF: `src/ui/preview_window/pin_chrome_layout.rs::put_remembered_pin_volume`.
#[test]
fn a_remembered_level_is_written_even_where_the_configuration_already_holds_it() {
    let mut config = AppConfig {
        remember_audio_volume: true,
        remember_video_volume: true,
        audio_volume: 100,
        video_volume: 0,
        ..Default::default()
    };

    assert!(
        put_remembered_pin_volume(&mut config, Some(MediaType::Audio), 100),
        "the level is in the configuration already, which is what a drag is, and the file is \
             written all the same"
    );

    assert!(
        put_remembered_pin_volume(&mut config, Some(MediaType::Video), 0),
        "and a film's own row is asked the same question of its own level"
    );

    // Remember switches off: the knob moves only the window, nothing to save.
    config.remember_audio_volume = false;
    config.remember_video_volume = false;
    assert!(
        !put_remembered_pin_volume(&mut config, Some(MediaType::Audio), 100),
        "with the row off the knob moves the window alone"
    );

    // `MediaType::Pdf` has no Remember row: false.
    assert!(
        !put_remembered_pin_volume(&mut config, Some(MediaType::Pdf), 100),
        "a page has no level to remember"
    );
}

/// A level moved on a pinned film is told to the running player and begins no new player
/// (`restart_count` stays 0):
/// - FFmpeg route: `pin_level_is_immediate()` is false in this fixture (`CURRENT_MEDIA` has
///   `video_process: None`, so `ffplay_holds_the_level()` is false), so `set_pin_volume(70)` sets
///   no `pending`; `settle_pin_volume` picks `PinLevelSettling::Mixed`
///   (`pin_is_playing` true via `VIDEO_PID` 101), calls `ask_the_ffplay_its_level` (gated by
///   `ffplay_holds_the_level`, a no-op here) and sets `playing_at = level`. No mpv pipe write.
/// - mpv route: `mpv_takes_a_level_as_it_moves()` is true; `flush_pin_volume_level` writes
///   `set_property volume` over the remembered pipe 101 and moves `playing_at`; a stale-claim
///   `settle_pin_volume` re-asserts over the pipe and still begins nothing.
/// - `NativeVideo`: `pin_level_is_immediate()` is true (`pending` set), nothing written to mpv's pipe.
///
/// Both Remember rows off: the test never writes the config file.
#[test]
fn a_level_moved_on_a_pinned_player_is_told_to_it_and_begins_nothing() {
    let _room = the_room_to_itself();

    let mut levels = PinLevels::set(100, 50);
    levels.remembering(false, false);
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let content = (100, 100, 420, 340);
    let film = PathBuf::from("pin-live-volume-film.mkv");
    let stand = |level: u32, playing_at: u32| {
        let mut pin = overlay_pin(content, PinChrome::always());
        pin.path = film.clone();
        pin.transport.begun(30.0, true, false);
        pin.transport.duration = Some(200.0);
        pin.volume.level = level;
        pin.volume.playing_at = playing_at;
        stand_pin(Some(pin));
    };

    clear_restart_count();
    mpv_ipc::clear_noted();

    // FFmpeg route (`stand_video_engine_in(Ffmpeg)`): `settle_pin_volume` takes the `Mixed` arm
    // (`playing_at = level`), writes no mpv pipe line and begins nothing.
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    stand(70, 40);
    set_pin_volume(70);
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "FFmpeg's player has no pipe, so nothing is written to one"
    );
    settle_pin_volume();
    assert_eq!(
        restart_count(),
        0,
        "FFmpeg's player takes the level at its mixer session, so none is begun again"
    );
    assert_eq!(
        pinned_playback_state().map(|(_, _, _, volume)| volume.playing_at),
        Some(70),
        "and the claim moves to the level the pin was given: the Mixed arm sets playing_at even \
         though the mixer ask is gated out here"
    );

    // mpv route (`stand_video_engine_in(Mpv)` + `remember_pipe(101, "test-pipe", false)`):
    // `set_pin_volume` sets `pending`; `flush_pin_volume_level` writes `volume` over the pipe and
    // moves `playing_at`; neither knob nor settle begins a player.
    clear_restart_count();
    mpv_ipc::clear_noted();
    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    // `VIDEO_PID` must be the piped player 101 (`set_the_pin_players_level` loads it); the test
    // swapped it to 101 at the top and the FFmpeg half left it there, so this store only makes
    // the dependency explicit.
    VIDEO_PID.store(101, Ordering::SeqCst);
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    stand(70, 40);
    set_pin_volume(70);
    flush_pin_volume_level();
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}\n",
            r#"{"command":["set_property","volume",70],"async":true}"#
        )],
        "the level is set on mpv's own property as the knob moves, which is the whole point of \
         the route"
    );
    assert_eq!(restart_count(), 0, "and the knob begins nothing");

    // `settle_pin_volume` with a stale claim (`playing_at` 40 vs `level` 70): the mpv arm
    // re-asserts over the pipe, moves `playing_at` and begins nothing.
    stand(70, 40);
    settle_pin_volume();
    assert_eq!(
        restart_count(),
        0,
        "mpv takes a level while it runs, so its settle begins nothing again"
    );

    // Native media engine: `set_pin_volume` marks `pending` (`NativeVideo` is immediate) but
    // writes nothing to mpv's pipe and begins nothing.
    stand_native_video_media();
    clear_restart_count();
    mpv_ipc::clear_noted();
    stand(70, 40);
    set_pin_volume(70);
    assert_eq!(
        restart_count(),
        0,
        "the engine takes the level while it runs, so the knob begins nothing"
    );
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "and the engine listens on no pipe for a level to be written to"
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

/// A level dragged up from 0 on a pinned mpv film asks the audio track back: a film begun at
/// `Volume → Video` 0% gets `--aid=no` rather than a silent track
/// (`src/ui/preview_window/video_launch.rs::mpv_args` / `launched_without_audio`), so a volume
/// property write alone would stay silent.
/// ORDER (`src/ui/preview_window/mpv_ipc.rs::set_volume`): write `set_property volume` first, then
/// if `level > 0` and `HeldPlayer::audio_off`, write `set_property aid auto` (`ask_for_a_track`)
/// and clear `audio_off`; later drag steps write `volume` only. `playing_at` moves only with a
/// landed write. Both Remember rows off: the test never writes the config file.
#[test]
fn a_level_moved_up_from_nothing_on_a_pinned_mpv_asks_the_track_back() {
    let _room = the_room_to_itself();

    let mut levels = PinLevels::set(0, 50);
    levels.remembering(false, false);
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let content = (100, 100, 420, 340);
    let film = PathBuf::from("pin-muted-launch-film.mkv");
    let stand = |level: u32, playing_at: u32| {
        let mut pin = overlay_pin(content, PinChrome::always());
        pin.path = film.clone();
        pin.transport.begun(30.0, true, false);
        pin.transport.duration = Some(200.0);
        pin.volume.level = level;
        pin.volume.playing_at = playing_at;
        stand_pin(Some(pin));
    };

    // Fake the player `mpv_args` launches at level 0: pipe 101 remembered with `audio_off = true`
    // (`--aid=no`, no track).
    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    mpv_ipc::remember_pipe(101, "a-muted-launch-pipe", true);
    clear_restart_count();
    mpv_ipc::clear_noted();
    stand(0, 0);

    // Knob to 60: `flush_pin_volume_level` sends `volume` then `aid auto` (ORDER in
    // `src/ui/preview_window/mpv_ipc.rs::set_volume`), and `playing_at` follows the landed write.
    set_pin_volume(60);
    flush_pin_volume_level();
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![
            format!(
                "{}\n",
                r#"{"command":["set_property","volume",60],"async":true}"#
            ),
            format!(
                "{}\n",
                r#"{"command":["set_property","aid","auto"],"async":true}"#
            ),
        ],
        "a level above nothing on a player begun at nothing is the level and the track together"
    );
    assert_eq!(
        pinned_playback_state().map(|(_, _, _, volume)| volume.playing_at),
        Some(60),
        "and the claim of what the player is playing at moves only with a level it was told"
    );

    // Next step (80): `audio_off` is cleared, so only `volume` is written; `settle_pin_volume`
    // begins nothing (`restart_count` 0).
    set_pin_volume(80);
    flush_pin_volume_level();
    assert_eq!(
        mpv_ipc::noted_lines()[2..],
        [format!(
            "{}\n",
            r#"{"command":["set_property","volume",80],"async":true}"#
        )],
        "the track is asked for once per player, not once per step of a drag"
    );
    clear_restart_count();
    settle_pin_volume();
    assert_eq!(
        restart_count(),
        0,
        "mpv took the level while it ran, so the settle begins nothing"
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

/// A tray `Volume → Audio/Video` row moved while a pin is up is applied to that pin at once by
/// `tray_volume_moved` -> `set_pin_volume(row_level)` + `settle_pin_volume()` (the knob's own
/// road; without it the pin keeps its take-up level and the tray row reads as dead).
/// CONTRACT: a row of the pin's own kind moves it (FFmpeg route via `Mixed`, mpv route via the
/// pipe); the other kind's row leaves the film untouched; a sound row on a sound pin sets
/// `PIN_AUDIO_VOLUME` for the loop's next tick (`settle_pinned_audio_volume`), not a player begun
/// here. Both Remember rows off: the test never writes the config file.
#[test]
fn a_level_moved_in_the_tray_is_given_to_the_pin_that_is_up() {
    let _room = the_room_to_itself();

    let mut levels = PinLevels::set(10, 50);
    levels.remembering(false, false);
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let content = (100, 100, 420, 340);
    let film = PathBuf::from("tray-live-volume-film.mkv");
    let stand = |level: u32, playing_at: u32| {
        let mut pin = overlay_pin(content, PinChrome::always());
        pin.path = film.clone();
        pin.transport.begun(30.0, true, false);
        pin.transport.duration = Some(200.0);
        pin.volume.level = level;
        pin.volume.playing_at = playing_at;
        stand_pin(Some(pin));
    };

    // Film pin (100) + FFmpeg route: row turns `Volume → Video` to 0; `tray_volume_moved(false)`
    // runs `set_pin_volume(0)` + `settle_pin_volume`: `Mixed` arm calls `ask_the_ffplay_its_level`
    // (gated by `ffplay_holds_the_level`, a no-op with no noted process here) and sets `playing_at` 0.
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    clear_restart_count();
    stand(100, 100);
    levels.set_levels(0, 50);
    tray_volume_moved(false);
    assert_eq!(pinned_volume_level(), 0, "the pin is playing at 0%");
    assert_eq!(
        restart_count(),
        0,
        "FFmpeg's player takes the level at its mixer session, so the row begins nothing"
    );
    assert_eq!(
        pinned_playback_state().map(|(_, _, _, volume)| volume.playing_at),
        Some(0),
        "and the claim moves to the level the pin was given: the Mixed arm sets playing_at even \
         though the mixer ask is gated out here"
    );

    // mpv route: the row is written down the remembered pipe 101 (`set_property volume`) during
    // `settle_pin_volume`'s flush and nothing is begun again.
    clear_restart_count();
    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    // `VIDEO_PID` must be the piped player 101 (`set_the_pin_players_level` loads it); the test
    // swapped it to 101 at the top and the FFmpeg half left it there, so this store only makes
    // the dependency explicit.
    VIDEO_PID.store(101, Ordering::SeqCst);
    mpv_ipc::remember_pipe(101, "tray-live-volume-pipe", false);
    mpv_ipc::clear_noted();
    stand(0, 0);
    levels.set_levels(100, 50);
    tray_volume_moved(false);
    assert_eq!(pinned_volume_level(), 100, "the pin is playing at 100%");
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}\n",
            r#"{"command":["set_property","volume",100],"async":true}"#
        )],
        "mpv is told the level while it runs, which is what makes the row free for it"
    );
    assert_eq!(restart_count(), 0, "and nothing is begun again");

    // Other kind's row (`tray_volume_moved(true)` on a film pin): `pin.volume.audio != audio`, so
    // `tray_volume_moved` is a no-op for a standing pin; the film stays at 100 and no pipe line is
    // written.
    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    clear_restart_count();
    stand(100, 100);
    levels.set_levels(100, 0);
    tray_volume_moved(true);
    assert_eq!(
        pinned_volume_level(),
        100,
        "a sound's row is not a hand on the film on screen"
    );
    assert_eq!(restart_count(), 0);
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "and nothing is written to a pipe for it"
    );

    // Sound pin + sound row: `set_pin_volume(0)` moves `pinned_audio_level` to 0 at once;
    // `settle_pin_volume`'s Audio arm sets `PIN_AUDIO_VOLUME` (no engine road: the card's ffplay
    // player is the loop's, drained next tick by `settle_pinned_audio_volume`).
    let mut sound = create_loading_media(320, 240);
    sound.media_type = MediaType::Audio;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(sound);
    }
    PIN_AUDIO_VOLUME.store(false, Ordering::SeqCst);
    stand_pin(Some(PinnedPreview {
        volume: PinVolume {
            audio: true,
            level: 100,
            playing_at: 100,
            ..Default::default()
        },
        ..sound_pin()
    }));
    levels.set_levels(50, 0);
    tray_volume_moved(true);
    assert_eq!(
        pinned_audio_level(),
        0,
        "the sound's own row is a hand on the card under it, and it is at 0%"
    );
    assert!(
        PIN_AUDIO_VOLUME.load(Ordering::Acquire),
        "and the loop is told to begin the player a card has at the new level"
    );
    PIN_AUDIO_VOLUME.store(false, Ordering::SeqCst);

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

/// `PinVolume::dragging` owns the level: `tray_volume_moved` early-returns while `dragging`, so a
/// tray row (`Volume → Video` moved to 80) leaves `pinned_volume_level()`, `playing_at` (37) and
/// the open popup untouched.
#[test]
fn a_tray_row_moved_while_the_knob_is_held_leaves_the_level_in_hand() {
    let _room = the_room_to_itself();

    let mut levels = PinLevels::set(10, 50);
    levels.remembering(false, false);
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let mut pin = overlay_pin((100, 100, 420, 340), PinChrome::always());
    pin.path = PathBuf::from("tray-held-volume-film.mkv");
    pin.transport.begun(30.0, true, false);
    pin.transport.duration = Some(200.0);
    pin.volume.level = 37;
    pin.volume.playing_at = 37;
    pin.volume.open = true;
    pin.volume.dragging = true;
    stand_pin(Some(pin));

    levels.set_levels(80, 50);
    tray_volume_moved(false);

    assert_eq!(
        pinned_volume_level(),
        37,
        "a knob being dragged is the level in hand, not the row's"
    );
    assert_eq!(
        pinned_playback_state().map(|(_, _, _, volume)| volume.playing_at),
        Some(37),
        "and the level the player was told is the one the drag took it to"
    );
    assert!(
        pin_volume_open(),
        "the popup in hand is left open where the drag put it"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Set the standing `CURRENT_MEDIA` type to `MediaType::NativeVideo` (media engine road);
/// `pin_level_is_immediate`, `remember_pin_volume` and `settle_pin_volume` dispatch on
/// `current_media_type()`.
fn stand_native_video_media() {
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(media) = media.as_mut() {
            media.media_type = MediaType::NativeVideo;
        }
    }
}

/// `audio_gain_filter` formats the file's measured gain only (`volume=<gain:.4>`), never the app's
/// level (that goes to the mixer session, `src/ui/preview_window/audio_session.rs::ask_the_mixer`).
/// CONTRACT: `None` (unmeasured) -> `None` (no `-af` filter, file plays as-is); a measured gain
/// formats, even `1.0` (`volume=1.0000`) or at level 0.
/// XREF: `src/ui/preview_window/audio_engine.rs::audio_gain_filter`.
#[test]
fn a_sounds_filter_is_the_files_gain_and_never_the_apps_level() {
    assert_eq!(audio_gain_filter(None), None);
    assert_eq!(
        audio_gain_filter(Some(1.5)).as_deref(),
        Some("volume=1.5000")
    );
    assert_eq!(
        audio_gain_filter(Some(1.0)).as_deref(),
        Some("volume=1.0000"),
        "a gain of one is a gain, not the absence of one"
    );
}

/// `crate::app::seam::PIN_VOLUME_REGION` is the screen-space box of the volume control: the
/// transport strip's button alone while closed, the union of button and panel (`pinned_volume_panel`)
/// while `volume.open`, the sound card's button when there is no strip, and `None` with no pin.
/// XREF: `src/ui/preview_window/pin_input.rs::publish_pin_volume_region`.
#[test]
fn a_wheel_notch_over_the_volume_control_is_answered_by_the_box_that_control_is_drawn_in() {
    let _room = the_room_to_itself();
    let previous = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.transport_bar = true;
    let window = pin.window_box();
    let button = pinned_volume_button(&pin).expect("a strip carries a volume button");
    stand_pin(Some(pin));

    assert_eq!(
        crate::app::seam::PIN_VOLUME_REGION.get(),
        Some((
            window.0 + button.left,
            window.1 + button.top,
            window.0 + button.right,
            window.1 + button.bottom,
        )),
        "a closed popup leaves the notch the button's own box"
    );

    // Opening the panel (`volume.open = true`) widens the region to button ∪ panel: a notch
    // anywhere on the panel turns the level without finding the button again.
    let mut pin = take_pin_for_a_test().expect("the pin the test stands");
    pin.volume.open = true;
    let popup = pinned_volume_panel(&pin).expect("a panel to hang off the button");
    stand_pin(Some(pin));

    assert_eq!(
        crate::app::seam::PIN_VOLUME_REGION.get(),
        Some((
            window.0 + button.left.min(popup.panel.left),
            window.1 + button.top.min(popup.panel.top),
            window.0 + button.right.max(popup.panel.right),
            window.1 + button.bottom.max(popup.panel.bottom),
        )),
        "an open popup is the panel and the button it hangs from"
    );

    // Sound card (`transport_bar` false, `PinFrame::None`): `pinned_volume_button` falls back to
    // the card's own volume button; the region is that button's box.
    let sound = PinnedPreview {
        content,
        zoom: Some(PinZoom::filling(content)),
        frame: PinFrame::None,
        overlay: false,
        hides_chrome: false,
        caption: 0,
        ..PinnedPreview::for_test()
    };
    let sound_window = sound.window_box();
    let sound_button = pinned_volume_button(&sound).expect("a card carries a volume button");
    stand_pin(Some(sound));

    assert_eq!(
        crate::app::seam::PIN_VOLUME_REGION.get(),
        Some((
            sound_window.0 + sound_button.left,
            sound_window.1 + sound_button.top,
            sound_window.0 + sound_button.right,
            sound_window.1 + sound_button.bottom,
        )),
        "a sound's card button is the control with no transport strip to carry one"
    );

    stand_pin(None);
    assert_eq!(
        crate::app::seam::PIN_VOLUME_REGION.get(),
        None,
        "and no pin is no box"
    );
    stand_pin(previous);
}

/// `wheel_hook_proc` checks `PIN_VOLUME_REGION` before `PIN_ZOOM_REGION`: the button lies inside
/// the pin box zoom claims whole and the panel can float over a scrolling page, so the notch over
/// the volume control lands only in `PIN_VOLUME_DELTA` (zoom delta 0) and is swallowed (`LRESULT(1)`).
/// XREF: `src/shell/wheel_input.rs::wheel_hook_proc`.
#[test]
fn a_wheel_notch_over_the_volume_control_is_the_levels_and_not_the_pins_zoom() {
    let _room = the_room_to_itself();
    let previous = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.transport_bar = true;
    pin.volume.open = true;
    let button = pinned_volume_button(&pin).expect("a strip carries a volume button");
    let window = pin.window_box();
    stand_pin(Some(pin));

    crate::app::seam::publish_pin_always_on_top(true);
    crate::app::seam::publish_preview_under_the_pointer(false);
    let _ = crate::app::seam::take_pin_volume_delta();
    let _ = crate::app::seam::take_pin_zoom_delta();

    let info = MSLLHOOKSTRUCT {
        pt: POINT {
            x: window.0 + (button.left + button.right) / 2,
            y: window.1 + (button.top + button.bottom) / 2,
        },
        mouseData: (WHEEL_DELTA as u32) << 16,
        flags: 0,
        time: 0,
        dwExtraInfo: 0,
    };
    let swallowed = unsafe {
        crate::shell::wheel_input::wheel_hook_proc(
            HC_ACTION as i32,
            WPARAM(WM_MOUSEWHEEL as usize),
            LPARAM(&info as *const MSLLHOOKSTRUCT as isize),
        )
    };

    assert_eq!(
        crate::app::seam::take_pin_volume_delta(),
        WHEEL_DELTA,
        "the notch over the button is the level being turned"
    );
    assert_eq!(
        crate::app::seam::take_pin_zoom_delta(),
        0,
        "and it is not also the picture being zoomed"
    );
    assert_eq!(
        swallowed,
        LRESULT(1),
        "and the notch is not left for the listing behind the pin"
    );

    crate::app::seam::publish_pin_always_on_top(false);
    stand_pin(None);
    stand_pin(previous);
}

/// `refresh_pin_volume`: a sound card's popup stays open while the cursor is on the card's volume
/// button itself (`pinned_volume_button` rect tested exactly), returning false (no change).
#[test]
fn a_volume_popup_opened_over_a_sounds_button_is_kept_while_the_pointer_is_on_it() {
    let content = (100, 100, 500, 400);
    let mut sound = PinnedPreview {
        content,
        zoom: Some(PinZoom::filling(content)),
        frame: PinFrame::None,
        overlay: false,
        hides_chrome: false,
        caption: 0,
        ..PinnedPreview::for_test()
    };
    sound.volume.open = true;
    let button = pinned_volume_button(&sound).expect("a card carries a volume button");
    let window = sound.window_box();
    let cursor = Some((
        window.0 + (button.left + button.right) / 2,
        window.1 + (button.top + button.bottom) / 2,
    ));

    assert!(
        !refresh_pin_volume(&mut sound, cursor),
        "the pointer on the button that opened the panel does not put it away"
    );
    assert!(sound.volume.open, "and the panel the notch opened stays up");
}

/// `volume_after_wheel_delta` / `volume_from_wheel_units`: one `WHEEL_DELTA` notch = +5%
/// (`WHEEL_LEVEL_UNITS_PER_PERCENT` units/percent), smooth sub-notch deltas accumulate exactly, and
/// both ends clamp to 0..=100.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::volume_after_wheel_delta`.
#[test]
fn a_wheel_notch_steps_the_level_by_five_percent_and_stops_at_the_ends() {
    let notch = |level: u32, notches: i64| {
        let units = (0..notches.abs()).fold(
            i64::from(level) * WHEEL_LEVEL_UNITS_PER_PERCENT,
            |units, _| volume_after_wheel_delta(units, WHEEL_DELTA * notches.signum() as i32),
        );
        volume_from_wheel_units(units)
    };
    assert_eq!(notch(50, 1), 55, "up is louder");
    assert_eq!(notch(50, -1), 45, "and down is quieter");
    assert_eq!(notch(98, 1), 100, "the top holds");
    assert_eq!(notch(2, -1), 0, "and so does nothing");
    assert_eq!(notch(50, -100), 0, "however far the wheel turns");

    // Twelve 10-unit messages = one `WHEEL_DELTA` notch (120 units): smooth-wheel travel is kept in
    // wheel units with no per-message rounding and lands on exactly +5%.
    let mut units = 50 * WHEEL_LEVEL_UNITS_PER_PERCENT;
    for _ in 0..(WHEEL_DELTA / 10) {
        units = volume_after_wheel_delta(units, 10);
    }
    assert_eq!(
        units,
        50 * WHEEL_LEVEL_UNITS_PER_PERCENT + WHEEL_DELTA as i64,
        "twelve sub-notch messages carry exactly one notch, with nothing dropped"
    );
    assert_eq!(
        volume_from_wheel_units(units),
        55,
        "and exactly one notch on"
    );
    assert_eq!(
        volume_from_wheel_units(volume_after_wheel_delta(
            100 * WHEEL_LEVEL_UNITS_PER_PERCENT - 1,
            10
        )),
        100,
        "the top clamps the fine carry too"
    );
    assert_eq!(
        volume_from_wheel_units(volume_after_wheel_delta(1, -10)),
        0,
        "and so does nothing"
    );
}

/// `wheel_base_units`: the carry is kept only when `glide_pending` or it still rounds to `level`
/// (`volume_from_wheel_units(carry) == level`); otherwise re-based to `level * per`, so a drag,
/// tray row or key move is not overridden by an older carry.
/// GOTCHA: `glide_pending` keeps the carry whole even while the drawn `level` differs (sub-notch
/// travel survives a `ramp_pin_volume` glide).
#[test]
fn a_wheel_notch_starts_from_the_level_in_hand_unless_a_glide_is_still_running() {
    let per = WHEEL_LEVEL_UNITS_PER_PERCENT;
    let fresh = 60 * per;

    // Level moved to 60 while the carry still sits at 30%: re-based to 60%.
    assert_eq!(wheel_base_units(Some(30 * per), 60, false), fresh);
    // Carry above the drawn level (90% vs 60%): also re-based.
    assert_eq!(wheel_base_units(Some(90 * per), 60, false), fresh);
    // Carry that still rounds to `level` (60% + 5 fine units) is kept, sub-notch fraction included.
    let travelling = fresh + 5;
    assert_eq!(volume_from_wheel_units(travelling), 60);
    assert_eq!(wheel_base_units(Some(travelling), 60, false), travelling);
    // `glide_pending` keeps the 30% carry whole though it does not round to 60%.
    assert_eq!(wheel_base_units(Some(30 * per), 60, true), 30 * per);
    // No carry -> fresh, whichever `glide_pending`.
    assert_eq!(wheel_base_units(None, 60, false), fresh);
    assert_eq!(wheel_base_units(None, 60, true), fresh);
}

/// `flush_pin_volume_level` coalesces a burst: three `set_pin_volume` calls (41, 55, 70) in one tick
/// write nothing until the flush, then one mpv `set_property volume` line for 70, with `playing_at`
/// following it; a second flush sends nothing.
#[test]
fn a_level_burst_reaches_mpv_once_per_tick_with_the_latest_level() {
    let _room = the_room_to_itself();

    let mut levels = PinLevels::set(100, 50);
    levels.remembering(false, false);
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let content = (100, 100, 420, 340);
    let film = PathBuf::from("pin-coalesced-volume-film.mkv");
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = film;
    pin.transport.begun(30.0, true, false);
    pin.transport.duration = Some(200.0);
    pin.volume.level = 40;
    pin.volume.playing_at = 40;
    stand_pin(Some(pin));

    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    mpv_ipc::remember_pipe(101, "coalesced-volume-pipe", false);
    clear_restart_count();
    mpv_ipc::clear_noted();

    // Three `set_pin_volume` steps in one tick (no flush between them).
    set_pin_volume(41);
    set_pin_volume(55);
    set_pin_volume(70);
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "nothing is written while the hand is still moving"
    );

    flush_pin_volume_level();
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}\n",
            r#"{"command":["set_property","volume",70],"async":true}"#
        )],
        "one command, and it is the latest level"
    );
    assert_eq!(
        pinned_playback_state().map(|(_, _, _, volume)| volume.playing_at),
        Some(70),
        "the claim follows the one level that was actually told"
    );

    // `pending` cleared by the first flush: a second flush writes nothing.
    flush_pin_volume_level();
    assert_eq!(mpv_ipc::noted_lines().len(), 1, "no second command");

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

/// A wheel burst and a knob release begin no player on the FFmpeg route: each `set_pin_volume`
/// restarts `PinVolume::quiet` (`PIN_VOLUME_SETTLE_TICKS`), `settle_pin_volume_after_quiet` only
/// counts it down then calls `settle_pin_volume` (which moves `playing_at`), and `restart_count`
/// stays 0 throughout.
#[test]
fn a_wheel_burst_and_a_release_begin_no_player() {
    let _room = the_room_to_itself();

    let mut levels = PinLevels::set(100, 50);
    levels.remembering(false, false);
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let content = (100, 100, 420, 340);
    let film = PathBuf::from("pin-quiet-volume-film.mkv");
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = film;
    pin.transport.begun(30.0, true, false);
    pin.transport.duration = Some(200.0);
    pin.volume.level = 40;
    pin.volume.playing_at = 40;
    stand_pin(Some(pin));

    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    clear_restart_count();

    // One notch per tick: each `set_pin_volume` resets `quiet`, then one quiet step counts it down.
    for level in [45, 50, 55, 60, 65] {
        set_pin_volume(level);
        settle_pin_volume_after_quiet();
        assert_eq!(
            restart_count(),
            0,
            "the player is not replaced while the wheel is still turning"
        );
    }
    assert_eq!(restart_count(), 0, "a burst of notches begins nothing");

    // Hand stops: `PIN_VOLUME_SETTLE_TICKS` quiet steps reach `quiet == 1` and call
    // `settle_pin_volume` (FFmpeg `Mixed` arm, `playing_at` moves); nothing begun.
    for _ in 0..PIN_VOLUME_SETTLE_TICKS {
        settle_pin_volume_after_quiet();
    }
    assert_eq!(
        restart_count(),
        0,
        "the level is the session's, so nothing is begun for it"
    );

    // Release (`settle_pin_volume`) settles immediately regardless of `quiet`, and begins nothing.
    set_pin_volume(80);
    settle_pin_volume();
    assert_eq!(
        restart_count(),
        0,
        "a release is the end of the drag and begins no player"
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

/// `PIN_VOLUME_REGION` is published (`publish_pin_volume_region`), not resolved from `PIN_STATE`:
/// with `PIN_STATE` held for the whole call, the hook still answers a notch from the published box
/// (a try-lock fallback would drop notches to Explorer).
/// XREF: `src/shell/wheel_input.rs::wheel_hook_proc`, `src/app/seam.rs::PIN_VOLUME_REGION`.
#[test]
fn a_wheel_notch_is_answered_by_the_volume_box_while_the_pin_state_is_held() {
    let _room = the_room_to_itself();
    let previous = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.transport_bar = true;
    let button = pinned_volume_button(&pin).expect("a strip carries a volume button");
    let window = pin.window_box();
    stand_pin(Some(pin));

    crate::app::seam::publish_pin_always_on_top(true);
    crate::app::seam::publish_preview_under_the_pointer(false);
    let _ = crate::app::seam::take_pin_volume_delta();

    // Hold `PIN_STATE` (std `Mutex`, non-reentrant) across both the region read and the hook call:
    // the hook must not wait on it.
    let held = pin_state().expect("the pin state the test published");

    assert_eq!(
        crate::app::seam::PIN_VOLUME_REGION.get(),
        Some((
            window.0 + button.left,
            window.1 + button.top,
            window.0 + button.right,
            window.1 + button.bottom,
        )),
        "the box is read without the lock the preview thread is holding"
    );

    let info = MSLLHOOKSTRUCT {
        pt: POINT {
            x: window.0 + (button.left + button.right) / 2,
            y: window.1 + (button.top + button.bottom) / 2,
        },
        mouseData: (WHEEL_DELTA as u32) << 16,
        flags: 0,
        time: 0,
        dwExtraInfo: 0,
    };
    let swallowed = unsafe {
        crate::shell::wheel_input::wheel_hook_proc(
            HC_ACTION as i32,
            WPARAM(WM_MOUSEWHEEL as usize),
            LPARAM(&info as *const MSLLHOOKSTRUCT as isize),
        )
    };
    assert_eq!(
        crate::app::seam::take_pin_volume_delta(),
        WHEEL_DELTA,
        "the notch is the level's even with the pin held by another thread"
    );
    assert_eq!(swallowed, LRESULT(1), "and it is not left for Explorer");
    drop(held);

    crate::app::seam::publish_pin_always_on_top(false);
    stand_pin(None);
    stand_pin(previous);
}

/// `set_pin_volume_target` + `ramp_pin_volume`: one 120-unit notch from 50% glides `applied`
/// monotonically to the target in under 60 ticks, never past it, lands on exactly 55% and clears
/// `target` (`PIN_VOLUME_RAMP_SHARE` 0.35 of the gap per tick, at least 1 unit).
#[test]
fn a_wheel_notchs_level_glides_to_its_target_and_lands_on_it_exactly() {
    let _room = the_room_to_itself();
    let previous = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.transport_bar = true;
    pin.volume = PinVolume {
        level: 50,
        playing_at: 50,
        ..Default::default()
    };
    stand_pin(Some(pin));

    let per = WHEEL_LEVEL_UNITS_PER_PERCENT;
    let target = volume_after_wheel_delta(50 * per, WHEEL_DELTA);
    set_pin_volume_target(target);

    let held = || {
        pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.volume))
            .expect("the pin the test stands")
    };

    assert_eq!(
        held().level,
        50,
        "the popup is still drawn where the level is"
    );
    assert_eq!(
        held().target,
        Some(target as u32),
        "and the notch is owed a glide"
    );

    let mut applied = 0;
    let mut level = 0;
    let mut ticks = 0;
    loop {
        ramp_pin_volume();
        ticks += 1;
        let volume = held();
        assert!(
            volume.applied >= applied,
            "the glide only ever climbs toward the target"
        );
        assert!(
            i64::from(volume.applied) <= target,
            "and it never goes past it"
        );
        assert!(volume.level >= level, "and the drawn level with it");
        applied = volume.applied;
        level = volume.level;

        if volume.target.is_none() {
            assert_eq!(
                i64::from(volume.applied),
                target,
                "the glide stops exactly on the target"
            );
            break;
        }
        assert!(
            ticks < 60,
            "a five percent notch is a handful of ticks, not a second of them"
        );
    }

    // Landing check: one 120-unit notch is exactly 5% (50 -> 55).
    assert_eq!(
        i64::from(held().level) * per,
        target,
        "the notch settles on its own fine level"
    );
    assert_eq!(held().level, 55, "which is five percent on");

    stand_pin(previous);
}

/// `set_pin_volume` applies at once and drops a pending wheel glide: `target = None`, `applied`
/// re-based to the new level; a `set_pin_volume_target` issued mid-drag is replaced by the next
/// `set_pin_volume` and `ramp_pin_volume` then has nothing to glide toward.
#[test]
fn a_dragged_knob_moves_the_level_at_once_and_drops_a_wheels_glide() {
    let _room = the_room_to_itself();
    let previous = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.transport_bar = true;
    pin.volume = PinVolume {
        level: 50,
        playing_at: 50,
        ..Default::default()
    };
    stand_pin(Some(pin));

    let held = || {
        pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.volume))
            .expect("the pin the test stands")
    };

    set_pin_volume(64);
    assert_eq!(held().level, 64, "the drag is heard at once");
    assert_eq!(held().target, None, "with nothing left to glide toward");

    // Wheel target set after the drag's 64: `set_pin_volume_target` moves only `target`; the next
    // `set_pin_volume(20)` replaces it.
    let per = WHEEL_LEVEL_UNITS_PER_PERCENT;
    set_pin_volume_target(volume_after_wheel_delta(64 * per, WHEEL_DELTA));
    assert_eq!(held().level, 64, "the request alone moves no level");
    set_pin_volume(20);
    assert_eq!(held().level, 20);
    assert_eq!(held().target, None);
    assert_eq!(
        i64::from(held().applied),
        20 * per,
        "the glide starts from the level in hand"
    );
    ramp_pin_volume();
    assert_eq!(held().level, 20, "and there is nothing to glide toward");

    stand_pin(previous);
}

/// Three `set_pin_volume_target` notches: each adds one `WHEEL_DELTA` to `target` while `level`
/// stays 50 (`applied` re-based to `50 * per` each call, never advanced here); the target ends at
/// 65%.
#[test]
fn a_burst_of_wheel_notches_moves_the_target_five_percent_a_notch() {
    let _room = the_room_to_itself();
    let previous = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.transport_bar = true;
    pin.volume = PinVolume {
        level: 50,
        playing_at: 50,
        ..Default::default()
    };
    stand_pin(Some(pin));

    let per = WHEEL_LEVEL_UNITS_PER_PERCENT;
    let mut units = 50 * per;
    for notch in 1..=3 {
        units = volume_after_wheel_delta(units, WHEEL_DELTA);
        set_pin_volume_target(units);
        let volume = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.volume))
            .expect("the pin the test stands");
        assert_eq!(
            volume.target,
            Some(units as u32),
            "notch {notch} is another five percent of the range"
        );
        assert_eq!(volume.level, 50, "and the applied level has not jumped");
    }
    assert_eq!(volume_from_wheel_units(units), 65, "three notches up");

    stand_pin(previous);
}

/// `pin_chrome_owes_a_repaint`: `AUDIO_CARD_DIRTY` (set by `set_pin_volume_target`) drains once
/// per call for non-`PreviewType::Audio` pins, so many notches in one tick cost one repaint; an
/// audio card is excluded (its paint is the card, redrawn by its own arm) and keeps the flag.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::pin_chrome_owes_a_repaint`.
#[test]
fn a_wheel_notch_on_a_film_owes_one_chrome_repaint_a_tick() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let content = (100, 100, 500, 400);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.transport_bar = true;
    pin.volume = PinVolume {
        level: 50,
        playing_at: 50,
        ..Default::default()
    };
    stand_pin(Some(pin));
    AUDIO_CARD_DIRTY.store(false, Ordering::Release);

    // Two target sets in one tick: `AUDIO_CARD_DIRTY` set twice; the first drain owes one repaint.
    let per = WHEEL_LEVEL_UNITS_PER_PERCENT;
    set_pin_volume_target(50 * per);
    set_pin_volume_target(55 * per);
    assert!(
        pin_chrome_owes_a_repaint(),
        "a notch on a film asks for the chrome the thumb is drawn in"
    );
    assert!(
        !pin_chrome_owes_a_repaint(),
        "and the notch after it is the same repaint, not another"
    );

    // Audio kind: `pin_chrome_owes_a_repaint` returns false without draining, leaving
    // `AUDIO_CARD_DIRTY` for the card's own arm.
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(media) = media.as_mut() {
            media.media_type = MediaType::Audio;
        }
    }
    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
    assert!(
        !pin_chrome_owes_a_repaint(),
        "a sound's card is not owed the film's chrome repaint"
    );
    assert!(
        AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "and the flag is still the card's own to spend"
    );

    AUDIO_CARD_DIRTY.store(false, Ordering::Release);
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A dragged knob on an FFmpeg-played pin reaches the mixer session on every tick of the drag, for
/// a film and a sound card alike: each `set_pin_volume` sets `PinVolume::pending` (through
/// `pin_level_is_immediate` -> `ffplay_holds_the_level`), `flush_pin_volume_level` spends it via
/// `ask_the_ffplay_its_level`, and `playing_at` follows.
/// Fixture: `PlayerProcess::Noted(101)` + `note_player_process(101, FFPLAY_IMAGE_NAME)` keep
/// `is_video_process_running()` true; `restart_count` stays 0 (the level is a session's).
#[test]
fn a_dragged_level_on_a_pin_ffmpeg_plays_reaches_it_tick_by_tick() {
    let _room = the_room_to_itself();

    let mut levels = PinLevels::set(100, 50);
    levels.remembering(false, false);
    let previous_image = video_process_image();
    let previous_pid = VIDEO_PID.load(Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    video.video_process = Some(video_playback::PlayerProcess::Noted(101));
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }
    note_player_process(101, FFPLAY_IMAGE_NAME);
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    clear_restart_count();

    let held = || pin_holding().expect("the pin the test stands");
    let mut pin = overlay_pin((100, 100, 420, 340), PinChrome::always());
    pin.path = PathBuf::from("pin-ffplay-dragged-level-film.mkv");
    pin.transport.begun(30.0, true, false);
    pin.transport.duration = Some(200.0);
    pin.volume.level = 40;
    pin.volume.playing_at = 40;
    stand_pin(Some(pin));

    assert!(
        ffplay_holds_the_level(),
        "the player on screen is FFmpeg's and still holds a process"
    );

    // Film: three drag steps, each followed by its own flush tick.
    for level in [45, 55, 70] {
        set_pin_volume(level);
        assert_eq!(held().level, level, "the step {level} is heard at once");
        assert!(
            held().pending,
            "and the tick is owed it, rather than the release being"
        );
        flush_pin_volume_level();
        assert!(!held().pending, "the tick spends what it was owed");
        assert_eq!(
            held().playing_at,
            level,
            "the claim follows the level the mixer was asked for"
        );
    }

    // Sound card (`MediaType::Audio`): same per-tick `pending`/flush road.
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(media) = media.as_mut() {
            media.media_type = MediaType::Audio;
        }
    }
    let mut sound = sound_pin();
    sound.path = PathBuf::from("pin-ffplay-dragged-level-sound.mp3");
    sound.volume = PinVolume {
        audio: true,
        level: 40,
        playing_at: 40,
        ..Default::default()
    };
    stand_pin(Some(sound));
    for level in [50, 60] {
        set_pin_volume(level);
        assert!(held().pending, "a sound's card is owed its level live too");
        flush_pin_volume_level();
        assert_eq!(held().playing_at, level, "and it is told on the same tick");
    }

    assert_eq!(
        restart_count(),
        0,
        "the level is a session's, so the drag begins, ends and restarts nothing"
    );
    settle_pin_volume();
    assert_eq!(
        restart_count(),
        0,
        "and a release the claim already agrees with begins nothing either"
    );

    note_player_process(previous_pid, previous_image);
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    clear_restart_count();
}

/// `PinVolume::held`: while `dragging`, `pinned_volume_panel` returns the box captured at the press
/// verbatim even after `chrome`/`transport_bar` change under the hand (unfrozen layout is a
/// different box, here `None`); `close_pin_volume` clears `dragging` and `held`.
#[test]
fn a_drag_keeps_the_popup_it_began_on_while_the_pins_chrome_relays_out() {
    let _room = the_room_to_itself();
    let previous = take_pin_for_a_test();

    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.transport_bar = true;
    pin.volume = PinVolume {
        level: 50,
        playing_at: 50,
        open: true,
        ..Default::default()
    };
    let frozen = pinned_volume_panel(&pin).expect("a strip carries a volume panel");
    stand_pin(Some(pin));

    // Press: capture the box in `held`, start dragging, and drop chrome + `transport_bar`.
    with_pin(|pin| {
        pin.volume.dragging = true;
        pin.volume.held = Some(frozen);
        pin.chrome = PinChrome {
            caption: false,
            bar: false,
            until: None,
        };
        pin.transport_bar = false;
    });
    let dragging_panel = pin_state()
        .and_then(|pinned| pinned.pin().map(pinned_volume_panel))
        .flatten()
        .expect("a held drag always answers a panel");
    assert_eq!(
        dragging_panel, frozen,
        "the panel and the groove the hand is measured against are the press's own"
    );

    // Unfrozen layout answers a different box (`None`: no strip and no card button), the jump the
    // freeze prevents.
    with_pin(|pin| pin.volume.dragging = false);
    let unfrozen = pin_state()
        .and_then(|pinned| pinned.pin().map(pinned_volume_panel))
        .flatten();
    assert_ne!(
        unfrozen,
        Some(frozen),
        "the chrome's own layout has moved the panel out from under the hand"
    );

    // `close_pin_volume` ends the drag and clears `held` with it.
    assert!(close_pin_volume(), "the popup was open");
    let after = pin_holding().expect("the pin the test stands");
    assert!(!after.dragging, "and the knob is no longer held");
    assert_eq!(after.held, None, "the frozen box goes with the drag");

    stand_pin(previous);
}
