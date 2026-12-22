//! What every setting starts at, and the reduction a hand-edited `config.ini` is read
//! through: a bound, a default, or a clamp. Everything here answers "what is this setting
//! allowed to be" rather than "what does it hold", so it is the half of the configuration
//! that knows nothing about the file it is written to.

use std::fs;
use std::fs::File;
use std::io::Read;
use std::path::Path;

use crate::readers::tone_map::Curve;

use super::setting_types::{OfficeEngine, OfficeFallback, VideoEngine};

pub(super) const CONFIG_SECTION: &str = "settings";
/// The language the UI is written in unless `config.ini` says otherwise: Windows' own UI language
/// where this build carries a translation of it, and English where it does not (see `lang`). A
/// fresh installation speaks the machine the user is already reading rather than an English menu
/// that has to be found before it can be changed, and the tray's `System → Language` row is where
/// one that is not wanted is changed.
pub const DEFAULT_LANGUAGE: &str = "system";
pub const DEFAULT_WEBP_PLAYBACK_FPS: u32 = 90;
pub const MAX_WEBP_PLAYBACK_FPS: u32 = 90;
/// The top a pinned animation's FPS slider opens at unless the file says otherwise:
/// the fastest pace a picture that plays is offered by this app's own control.
///
/// It is a ceiling rather than a pace: a file that plays slower than this plays at the pace it was
/// written at, and a hand that asks for more is answered up to here. A `config.ini` of the user's
/// own may name another top for it, up to `MAX_ANIMATED_FPS_MAX` (see `sanitize_animated_fps_max`).
pub const DEFAULT_ANIMATED_FPS_MAX: u32 = 180;
/// The ceiling a hand-edited `animated_fps_max` is reduced to. Past a display's own
/// refresh there is nothing a frame a second more can be seen at, and the figure
/// leaves room for a file whose own pace is read out on the way up to it.
pub const MAX_ANIMATED_FPS_MAX: u32 = 960;
/// The volume a video is played at unless the file says otherwise: silent, so a hover
/// never makes a sound the pointer did not ask for.
pub const DEFAULT_VIDEO_VOLUME: u32 = 0;
/// The volume a sound file is played at unless the file says otherwise.
///
/// It is not the video's zero, and the difference is deliberate: a video is hovered for its
/// picture, and its soundtrack is as likely to be a distraction as anything — while a sound
/// file *is* the sound, and a preview of one at zero is a card with nothing behind it. Quiet
/// rather than loud, so a pointer crossing a folder of music is a few seconds of something
/// half-heard rather than a jukebox.
pub const DEFAULT_AUDIO_VOLUME: u32 = 10;
/// The bottom of the band a pinned sound's beat card follows, which `beat_hz` names the top
/// of: `20 Hz`, the low end of what is heard as a beat rather than as the file's own rumble.
pub const MIN_BEAT_HZ: u32 = 20;
/// The highest top that band may be given, and the ceiling a hand-edited `beat_hz` is reduced
/// to: `16 kHz`, past which a card is reading the whole of what is heard rather than the beat
/// it is drawn for.
pub const MAX_BEAT_HZ: u32 = 16_000;
/// Whether a sound's measured loudness is brought to one level before it is played, so that a
/// folder of files is heard at one level rather than at each file's own.
///
/// It is off where the app starts — the measurement costs a decode of the file, so a
/// folder is heard at each file's own level until one asks for the single one — and
/// FFmpeg is what makes it possible at all: the loudness is
/// measured by FFmpeg's own scanner and the gain is applied by FFmpeg's own player, where the
/// engine Windows has can only quieten a file — a level is attenuation there, and full volume
/// is as loud as it goes (see `codecs::normalize_available`).
pub const DEFAULT_NORMALIZE_VOLUME: bool = false;
/// Whether a video's soundtrack is brought to the same level before it is played, on the same
/// terms and by the same measurement as a sound file's own (see above).
///
/// It is off where the app starts, on the same terms as the sound's own: the cost of the
/// measurement — a decode of the whole film, rather than the small file a sound is — is
/// the one thing a hover of a film should not be made to pay before its picture is up,
/// so a folder of films is heard at each film's own level until one asks for the single
/// one (see above).
pub const DEFAULT_NORMALIZE_VIDEO_VOLUME: bool = false;
/// Whether a sound's previewed level is kept between hovers, or whether the level the setting
/// names is the level every sound is previewed at.
///
/// It is on where the app starts: a level that is kept is what a person who turned it up once
/// meant for the rest of the folder, and a level that is not is a quiet app that plays every
/// file the same way until it is asked otherwise (see `remember_audio_volume`).
pub const DEFAULT_REMEMBER_AUDIO_VOLUME: bool = true;
/// And the video's own, which is the same question asked about a soundtrack and is on for the
/// same reason the sound's own is: a level that is kept is what a person who turned it up once
/// meant for the rest of the folder (see `remember_video_volume`).
pub const DEFAULT_REMEMBER_VIDEO_VOLUME: bool = true;
/// Whether a video is decoded on the graphics card, which is the `Video` row under
/// `Performance → Hardware Acceleration` in the tray.
///
/// It is on where the app starts, because the answer is a machine's rather than a person's: a film
/// previewed in software decoding costs a core for as long as the hover lasts, and mpv decodes on
/// the card on a machine that has one. It is mpv's switch and nothing else's, so the default stands
/// for every config already written and is read as off on a machine with no `mpv.exe` (see
/// `video_hw_accel_wanted`).
pub const DEFAULT_VIDEO_HW_ACCEL: bool = true;
/// The levels either volume is offered at: silence, the one step above it, and the decades
/// between — smallest first here, and listed the other way round in the tray, loudest first.
///
/// One table for both menus rather than one apiece, because the question a user asks of either
/// is the same — how loud is this — and the two are the same setting applied to two kinds of
/// preview. `1%` is in the list because a hover that makes a sound at all is sometimes wanted
/// without its being audible across a room, and the list stops at `100%` because past it is an
/// amplification this app has no business applying to someone else's file.
pub const VOLUME_CHOICES: [u32; 10] = [0, 1, 5, 10, 20, 35, 50, 65, 80, 100];

/// A volume reduced to what the app allows.
///
/// A hand-edited `config.ini` is the only way past the menu's own list, and what it can ask for
/// is an amplification (`volume=10.0` on FFmpeg's filter is ten times the file) or a number the
/// players read differently from a percentage. What is kept is anything from silence to the
/// whole of it, so a level the menu does not offer — `37` — is honoured as written rather than
/// rounded to the nearest, the same way a delay the menu does not offer is.
/// The `language` setting's own value: trimmed, with nothing read as the machine's own — and
/// anything else left as written, a code no loaded file answers to included. A code that answers
/// nothing reads as English while the file keeps the choice that was made, which is how an
/// unreadable theme's name is kept too: the tray marks what is really in force, and the value a
/// hand wrote is not quietly rewritten under it (see `lang`).
pub fn sanitize_language(value: &str) -> String {
    let value = value.trim();
    if value.is_empty() {
        DEFAULT_LANGUAGE.to_string()
    } else {
        value.to_string()
    }
}

pub fn sanitize_volume(volume: u32) -> u32 {
    volume.min(MAX_VOLUME)
}

/// The loudest a preview may play at.
pub const MAX_VOLUME: u32 = 100;
pub const DEFAULT_PREVIEW_SCALE_PERCENT: u32 = 100;
pub const MIN_PREVIEW_SCALE_PERCENT: u32 = 1;
pub const MAX_PREVIEW_SCALE_PERCENT: u32 = 1000;
/// The share of its own size a video is drawn at unless asked otherwise.
///
/// A video is measured by a probe and drawn from its first frame, and that frame is a
/// bitmap like a picture — so the share means the same thing here as it does there, a
/// percentage of the size the file asks for, and the setting starts at the same place
/// the picture's does.
pub const DEFAULT_VIDEO_SCALE_PERCENT: u32 = 100;
/// The share of its own size an animated picture is drawn at unless asked otherwise.
///
/// An animation is drawn from the frames it decodes, which are bitmaps like a picture's,
/// so the share means the same thing here as it does for one — a percentage of the size
/// the file asks for — and the setting starts at the same place the picture's does.
pub const DEFAULT_ANIMATED_SCALE_PERCENT: u32 = 100;
/// The share of the display a sound's card is drawn at unless the
/// configuration says otherwise.
///
/// A sound's card holds no bitmap the file asks to be drawn at a size — what it
/// holds is the sound, a name, a seek bar and the facts about the file, laid
/// out over whatever room it is given — so the share is of the display rather
/// than of the file, as it is for the drawings and documents. It starts at a
/// tenth of the display: the size the card was measured at across the files it
/// was tried on, which is the size a sound's card wants to be.
pub const DEFAULT_AUDIO_SCALE_PERCENT: u32 = 10;
pub const MIN_AUDIO_SCALE_PERCENT: u32 = 1;
pub const MAX_AUDIO_SCALE_PERCENT: u32 = 100;
/// The share of the display a font specimen is drawn at unless asked otherwise.
///
/// A font has no size it asks to be drawn at — a file holds outlines, and the text they are
/// drawn as is whatever size a caller asks for — so what the preview is sized by is the box
/// `font_preview` measures it at, narrowed to this share of the room the display has: half
/// of the room is where a specimen starts, the same starting point an SVG document has.
pub const DEFAULT_FONT_SCALE_PERCENT: u32 = 50;
/// Which face of a collection a specimen is drawn from, as the menu numbers faces: `1` is
/// the first face a `.ttc` holds, which is what every collection starts at.
pub const DEFAULT_TTC_FACE: u32 = 1;
/// The last face the setting can name.
///
/// A collection a machine carries is one to four faces — a family's regular, bold, italic
/// and bold italic — and the widest ones, the pan-CJK collections, hold ten; the setting
/// stops at the tenth rather than at whatever a crafted file could claim, since what the
/// menu offers is the whole range the setting holds.
pub const MAX_TTC_FACE: u32 = 10;
/// Whether a page of HTML is drawn by the browser engine rather than shown as its markup.
///
/// It is off where the app starts: a `.htm` and a `.html` are text files, and what the text
/// lists claim is a page of text drawn at a fixed font size. The setting is what a file of
/// those two names is previewed by instead — the same page the browser would show, in the
/// engine's own window — and it is answered by whether the runtime is on the machine, so a
/// machine without it keeps the text preview however the setting is written (see
/// `webview_preview::draws`).
pub const DEFAULT_RENDER_HTML: bool = false;
/// Whether the app asks GitHub for a newer release on its own.
///
/// It is on where the app starts: the check is a read of a four-kilobyte file, on a thread of
/// its own, and the row above the `System` submenu is how a newer release is offered. Three
/// moments ask for one, and the `update_check_hours` period is what keeps them from asking more
/// often than that: the run's start, every opening of the tray menu, and the timer the tray loop
/// keeps, so a run checks of its own accord however long no menu is opened (see `request_check`,
/// `due_for_check` and `TIMER_CHECK`). Off, nothing is asked at any moment, and the row never
/// appears.
pub const DEFAULT_CHECK_FOR_UPDATES: bool = true;
/// Whether an update a check finds is put on without asking.
///
/// It is off where the app starts: a check asks GitHub one question, and putting on what the
/// answer names is a larger thing to do unasked than leaving the check on agreed to. On, any
/// check installs what it finds — the same fetch and the same silent installer the `Auto`
/// answer runs — but only while the app is idle, so nothing of the user's is ever closed by it:
/// a check that found an update over a pin or an open menu is owed rather than spent, and the
/// tray's short tick takes it the moment the screen is empty (see `the_app_is_idle` and
/// `AWAITING_INSTALL`).
pub const DEFAULT_SILENT_AUTO_UPDATE: bool = false;
/// Whether Windows starts this app **as administrator** when it starts it with Windows — the
/// `System -> Run as Administrator` row, off where the app starts.
///
/// Off, this app is the ordinary one it has always been. On, the startup entry becomes a scheduled
/// task with the logon trigger and the highest run level, which is the only mechanism Windows has
/// for starting a program elevated at a logon without a UAC prompt: a `Run` value is never elevated
/// (see `app::startup` and `app::task`).
pub const DEFAULT_RUN_AS_ADMINISTRATOR: bool = false;

/// What this app does with what it hands over while it is elevated — the
/// `System -> Elevate Hand-Offs (Warning)` row.
///
/// **Off is the safe side of the warning.** An elevated copy's children inherit its elevated
/// token, and an ordinary program that inherits one is a program running as administrator with no
/// prompt raised for it: a browser, a text editor, a media player, `winrar`, a file an association
/// points at. Off, everything under this app that is a hand-off to such a program is started
/// with the Shell's own token instead — the token of the process at the desk, duplicated, which is
/// what `explorer.exe` starts its own children with — and `winget` installs into this user's
/// profile rather than into whichever administrator the elevated token belongs to.
///
/// On, children are started as they always were, which is what a user is told the warning is for:
/// some program of their own may be one that only works as an administrator.
pub const DEFAULT_ELEVATE_HAND_OFFS: bool = false;

/// How often the update checks may ask GitHub, in hours — the one period both `System` rows
/// share, since a silent install is an answer to a check and never a schedule of its own.
///
/// Six hours is often enough for a release, and a menu opening is no reason to ask GitHub
/// anything sooner. Nothing about it is written down that outlives the run — a run has no record
/// of the run before it — so its start is always its first check (see `check_interval`).
pub const DEFAULT_UPDATE_CHECK_HOURS: u64 = 6;
/// The shortest period the setting can name, in hours.
pub const MIN_UPDATE_CHECK_HOURS: u64 = 1;
/// The longest period the setting can name: a week, which is as long as a check that never
/// happens is still a check the user asked for.
pub const MAX_UPDATE_CHECK_HOURS: u64 = 168;
/// The period a file names, read as a period rather than as a switch: `0` is the shortest
/// period rather than "ask on every opening", which is a thing no setting has to say — every
/// opening of the tray menu asks anyway (see `request_check`).
pub fn sanitize_update_check_hours(value: u64) -> u64 {
    value.clamp(MIN_UPDATE_CHECK_HOURS, MAX_UPDATE_CHECK_HOURS)
}
/// Whether a preview is made where a **browse dialog** is showing — the Common Item Dialog every
/// program draws for itself: Chrome's or Notepad's `Ctrl`+`O`, a `Save As`, a folder pick.
///
/// It is on where the app starts: the dialog is a listing the shell draws its own rows in, and a
/// user choosing a file in one is looking at the same file a folder view shows. Off, it is no
/// listing at all and the app behaves exactly as it did before the dialog was one — the class the
/// hook reads stays a dialog's class, and it is the preview that is not made there (see
/// `listing_class_matches` and `a_listing_is_previewed`).
pub const DEFAULT_BROWSE_DIALOG_PREVIEW_ENABLED: bool = true;
/// Whether a preview is made where **voidtools Everything** is showing its results, hovered or walked
/// with the keyboard.
///
/// It is on where the app starts, for the reason the dialog's is: a results list is a listing of files
/// the user is looking through, and a row of it is a file as surely as a row of a folder view is. Off,
/// Everything's window is no listing at all and the app behaves exactly as it did before one was — the
/// class the hook reads stays Everything's class, and it is the preview that is not made there (see
/// `everything_class_matches` and `a_listing_is_previewed`).
pub const DEFAULT_EVERYTHING_PREVIEWS: bool = true;
/// Whether a preview is made where **Q-Dir** is showing its panes, hovered or walked with the keyboard.
///
/// It is on where the app starts, for the reason the two above are: a pane is a listing of files the
/// user is looking through, and a row of it is a file as surely as a row of a folder view is. Off,
/// Q-Dir's frame is no listing at all and the app behaves exactly as it did before one was — the class
/// the hook reads stays Q-Dir's class, and it is the preview that is not made there (see
/// `q_dir_class_matches` and `a_listing_is_previewed`).
pub const DEFAULT_Q_DIR_PREVIEWS: bool = true;
/// Whether a preview is made where **rustyfiles** (github.com/gelenmedya/rustyfiles) is showing a
/// folder, hovered or walked with the keyboard.
///
/// It is on where the app starts: rustyfiles is a GPUI file manager that draws its rows itself and
/// exposes them through AccessKit/UI Automation, so a row of it is a file as surely as a row of a
/// folder view is. Off, its windows are no listing at all and the app behaves exactly as it did
/// before rustyfiles was one (see `gpui_class_matches`, `window_process_image_matches` and
/// `a_listing_is_previewed`).
pub const DEFAULT_RUSTYFILES_PREVIEWS: bool = true;
/// Whether a preview is made where **Arke** (github.com/Koimsurai/Arke) is showing a folder, hovered or
/// walked with the keyboard.
///
/// It is on where the app starts, for the reason rustyfiles' is: Arke draws its rows with GPUI and
/// exposes them through AccessKit/UI Automation, and its window class is its own (`ArkeWindow`). Off,
/// Arke's windows are no listing at all and the app behaves exactly as it did before Arke was one.
pub const DEFAULT_ARKE_PREVIEWS: bool = true;
/// Whether a preview is made in **any other GPUI application** — the Zed editor and every program built
/// on the same GPU-drawn UI framework, whose window class is stock GPUI's (`Zed::Window`) or rf-gpui's
/// (`GPUI::PlatformWindow`).
///
/// It is off where the app starts: the class is every GPUI window's, so turning it on points UI
/// Automation at programs that are not file managers, and what a generic GPUI window offers a hover
/// is a row name and a path bar that may or may not be there. It is the switch a user turns on when a
/// GPUI program they use exposes the file path of the row under the pointer (see
/// `gpui_class_matches` and `a_listing_is_previewed`).
pub const DEFAULT_GPUI_APP_PREVIEWS: bool = false;
/// The key that turns the gates on or off wherever it is pressed. F7 by default,
/// so the switch has a shortcut without taking a key another program may be using.
pub const DEFAULT_TOGGLE_KEY: &str = "f7";
pub const DEFAULT_TEXT_FONT_SCALE_PERCENT: u32 = 125;
pub const MIN_TEXT_FONT_SCALE_PERCENT: u32 = 1;
pub const MAX_TEXT_FONT_SCALE_PERCENT: u32 = 1000;
pub const DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS: f32 = 40.0;
pub const MAX_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS: f32 = 1000.0;
/// Whether an extensionless file is previewed by the text preview by default.
pub const DEFAULT_TEXT_SHOW_EXTENSIONLESS: bool = false;
/// Whether to refuse previewing secret and sensitive files by default.
pub const DEFAULT_TEXT_DONT_PREVIEW_SECRETS: bool = true;
/// Whether a pinned document's viewer takes the caret as it is revealed — `Preview Settings → Document →
/// Pin Mode → Get Focused`, on where the app starts.
///
/// **On is the document being worked in**: the viewer asks Chromium for the focus, so a notch over
/// the page scrolls it and `Ctrl` zooms it rather than being posted here by the wheel seam, and the
/// arrow keys are the document's own rather than the pin's walk (see
/// `engines::pdf_viewer::Host::take_the_caret`).
///
/// **Off is the pin keeping the keyboard**, which is what a reader walking a folder with the arrow
/// keys wants: the document stands in the band as a picture to look at, a notch over it is handed to
/// the browser by the seam, and the pin's own key table answers the arrows, the key that puts the pin
/// away and the key that ends it. Nothing about the document is different — every key it would have
/// answered by itself is one the pin answers instead.
pub const DEFAULT_PDF_AUTOFOCUS: bool = true;

/// Whether EXIF is read, shown on the details card and applied to a picture. On by default:
/// orientation, the one piece of metadata that changes how every camera's picture is drawn,
/// lives there (see `formats::metadata`).
///
/// The five beside it are off: IPTC, XMP, C2PA and MakerNotes are facts about a file rather
/// than instructions for drawing it, and an ICC profile is off because most pictures are
/// already sRGB and a colour conversion is a whole-frame cost to ask for by choice.
pub const DEFAULT_METADATA_EXIF: bool = true;
pub const DEFAULT_METADATA_IPTC: bool = false;
pub const DEFAULT_METADATA_XMP: bool = false;
pub const DEFAULT_METADATA_C2PA: bool = false;
pub const DEFAULT_METADATA_ICC: bool = false;
pub const DEFAULT_METADATA_MAKER_NOTES: bool = false;

/// Whether a pinned document is handed to Chromium's own viewer — `Preview Settings → Document → Pin Mode
/// → Full Mode`, on where the app starts.
///
/// **On, a pinned document is worked in.** `engines::pdf_viewer` asks the browser for a window of its
/// own and stands it in the pin's band at every box change, so the page scrolls, searches, selects
/// and zooms as it does in a browser, and the pin's own strips are the frame around it.
///
/// **Off, a pinned document is what a hovered one is**: the single page this app reads and draws
/// itself, in the pin's band, with the pin's own chrome — no browser, no second window, and nothing
/// of Chromium in the pin's path at all. It is the row for a machine where a browser per pinned
/// document is more than the preview is worth, and it is the same page the hover shows, so a pin
/// switched off reads as a picture to look at rather than as a reader to work in (see
/// `the_bands_pdf_viewer_is_owed`).
///
/// Read where a document would be asked for and where one would be let go of, so a row moved under a
/// pin that is up takes effect on the tick that follows it.
pub const DEFAULT_PDF_FULL_MODE: bool = true;
/// Whether a fresh document pin in a **solo pin mode** starts in `Full Mode` — the `Preview
/// Settings → Document → Pin Mode → Full Mode in Solo Pin Mode` row, off where the app starts.
///
/// A solo pin mode is a run where no hover can be raised and a pin can still be taken up by
/// hand (`Pin Mode Only` with the pin gate on, or `Both Mode` with the hover gate off and the
/// pin gate on — not `Hover Preview + Promotion`, which has no cold pin to take up). **Off,
/// the new behaviour and the default**, pressing the pin key in that run starts a document as
/// the single page this app reads and draws itself, the fast preview a hover of the same file
/// shows; **on, the previous behaviour**, `Full Mode` decides it as it does in every other
/// run. Neither answer touches a pin already standing, and a standing document pin's own
/// right-click menu still swaps that pin into the other mode.
pub const DEFAULT_SOLO_PIN_MODE: bool = false;
/// Master switch for user-defined custom preview presets; false routes all files to built-in previewers.
pub const DEFAULT_CUSTOM_PREVIEW_ENABLED: bool = true;
/// How long the pointer rests on a file before a preview is put up for it, in
/// milliseconds.
///
/// `0` is no wait at all, which is where the app starts: a hover is answered when it
/// happens, and a delay is for the machine that would rather it were not — which the
/// menu offers as a choice rather than making as one.
pub const DEFAULT_HOVER_DELAY_MS: u64 = 0;
/// How long the same file waits before a preview of it is put up again, in milliseconds.
///
/// A pointer crosses the file it has just left again on its way somewhere else as often
/// as it comes back to it, so a preview that has just been taken down is not put back up
/// for this long: a fifth of a second is enough for the hand that was going elsewhere,
/// while a hand that turns back is answered before the wait is over. `0` is a file that
/// previews again the moment it is hovered.
pub const DEFAULT_SAME_FILE_REHOVER_DELAY_MS: u64 = 200;
/// How long the pointer must be still before a preview is put up for what it is on,
/// in milliseconds.
///
/// A pointer crossing a list is on a new file every few dozen milliseconds, and what a
/// hover is about is the file the hand comes to rest on: while it is still moving, the
/// file under the cursor is one it is passing rather than the one being asked about. The
/// wait this names is that one, and `0` is the setting that asks for none of it — a
/// preview is put up for a new file even while the hand is still on its way to it, which
/// is where the app starts — so the machine that would rather see nothing until the
/// pointer has settled is the one that gives this a value. The pointer is the whole of
/// its subject: a keyboard preview is the keyboard's own and is not gated by it.
pub const DEFAULT_SETTLING_DELAY_MS: u64 = 0;
/// How often the app looks at the pointer's world while Explorer has focus, in
/// milliseconds: the loop's tick, and with it how soon a move is answered.
///
/// It is the one number that trades responsiveness against what the app costs while
/// it works: every look is a crossing into Explorer — the cursor is read, the item
/// under it is resolved, and the engines are asked about — and the loop never sleeps
/// for longer than this while a folder window is in front. A system tick is the floor
/// a wait can be honoured at, so the value is meant in whole ones: fifteen is one, and
/// the ladder the menu offers counts up from there. See `MIN_TICK_MS` and `MAX_TICK_MS`.
pub const DEFAULT_TICK_MS: u64 = 15;
/// The least a hand-edited tick is reduced to, in milliseconds: below half a system
/// tick the number asks for a wait the system cannot honour, and the loop would be
/// spinning for nothing.
pub const MIN_TICK_MS: u64 = 8;
/// The most a hand-edited tick is reduced to, in milliseconds: past a second the
/// number says nothing that turning previews off does not say better.
pub const MAX_TICK_MS: u64 = 1000;
/// How long a hover's load may run before the waiting spinner is put up for it.
///
/// The window is hidden while a load runs, so one that finishes inside this has gone
/// straight from nothing to the preview: the delay is what keeps a decode that takes a
/// few milliseconds from flashing a spinner on the way past. A quarter of a second is
/// where a wait starts to be worth showing, and `0` is a spinner that goes up with the
/// load. Every kind of preview is answered by it — a decode, a page Office is rendering,
/// a browser that has to start — because a wait is a wait to the pointer that is on the
/// file.
pub const DEFAULT_SPINNER_DELAY_MS: u64 = 250;
/// The ceiling a hand-edited delay is reduced to: past ten seconds a load this app
/// shows has finished or failed, and a larger number switches the spinner off by
/// arithmetic rather than by a setting of its own.
pub const MAX_SPINNER_DELAY_MS: u64 = 10_000;
/// How long the image inside a pinned window takes to swing back to its place once a zoom out has
/// brought the picture within a notch of the fit, in milliseconds.
pub const DEFAULT_PIN_ZOOM_BOUNCE_MS: u64 = 100;
/// The ceiling a hand-edited bounce duration is reduced to, in milliseconds.
pub const MAX_PIN_ZOOM_BOUNCE_MS: u64 = 10_000;
/// Whether the subtle bounce past center is enabled after the image moves home.
pub const DEFAULT_PIN_ZOOM_BOUNCE_GATE: bool = true;
/// How fast the image snaps back to the correct position after bouncing, in milliseconds.
pub const DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS: u64 = 0;
/// The ceiling a hand-edited bounce speed is reduced to, in milliseconds.
pub const MAX_PIN_ZOOM_BOUNCE_SPEED_MS: u64 = 5_000;
/// How far the bounce drifts past the correct position, as a fraction of the pan offset.
pub const DEFAULT_PIN_ZOOM_BOUNCE_POWER: f32 = 0.04;
/// The minimum bounce drift power factor.
pub const MIN_PIN_ZOOM_BOUNCE_POWER: f32 = 0.0;
/// The maximum bounce drift power factor.
pub const MAX_PIN_ZOOM_BOUNCE_POWER: f32 = 1.0;

/// The vertical pixel offset for the audio preview card mark beside the filename.
pub const DEFAULT_AUDIO_MARK_OFFSET_Y: f32 = 0.0;
/// The range a hand-edited audio mark vertical offset is clamped to, in pixels.
pub const MIN_AUDIO_MARK_OFFSET_Y: f32 = -100.0;
pub const MAX_AUDIO_MARK_OFFSET_Y: f32 = 100.0;

/// Memory the decoded-image cache may hold. A preview is decoded at the size the
/// layout asked for, so this is a ceiling on retained pixels rather than on
/// files: how many images fit depends entirely on how large they are shown.
///
/// A hundred and twenty-eight megabytes by default, which is one full-screen frame at 4K and
/// the frames beside it: a hit skips a full-resolution decode and its resample, which is the
/// most expensive thing a hover and a resize both do, and what is held is the preview-sized
/// frame in BGRA — a picture filling a large display is about thirty-three megabytes of it. A
/// budget below that holds nothing at all for such a picture, because a frame larger than the
/// whole budget is not trimmed to fit but left out of the cache, so every hover of it paid the
/// decode again; a hundred and twenty-eight holds that frame and the three after it.
///
/// The count matters more than it used to, because a frame is now the answer to a box it does
/// not exactly fit as well: a pinned window dragged smaller, or shut and grown back, is drawn from
/// the frame it was last decoded at rather than decoded again (see `box_is_covered`), and the
/// cache is what answers a pin taken up again at a size it was decoded at before. A budget that
/// has dropped those frames is a decode — of the file at its full resolution — after all.
pub const DEFAULT_IMAGE_CACHE_MB: u32 = 128;
pub const MAX_IMAGE_CACHE_MB: u32 = 16384;
/// The folder a document's page is kept in may hold, in megabytes. What a page costs is the
/// size of the file it is kept as — a PDF the engine that drew it exported, a slide's PNG, a
/// workbook's picture — and what is kept is the working set of the documents a user previews,
/// least recently used first: a page that has been given up is drawn again the next time the
/// document is hovered, and drawing one costs an Office start or a conversion rather than a
/// read, which is what makes holding them worth a folder of their own (see `document_cache`).
///
/// Two hundred and fifty-six megabytes by default, because the folder carries pages of three
/// different weights at once: a text page is a couple of hundred kilobytes, an ordinary
/// document a couple of megabytes, and the illustrated documents the engines that convert a
/// whole file leave — a LibreOffice drawing, a comic, and above all a scanned book — five to
/// thirty megabytes apiece, with a book of plates reaching a hundred. A budget of a hundred
/// and twenty-eight was one fat page away from full, and a page the trim gives up is the
/// Office start or the conversion that drew it paid again to bring it back. What holding
/// twice as much costs is disk rather than memory: nothing is read from the volume while it
/// is not in use.
pub const DEFAULT_DOCUMENT_CACHE_MB: u32 = 256;
pub const MAX_DOCUMENT_CACHE_MB: u32 = 131072;
/// The folder a developed picture is kept in may hold, in megabytes. What a picture costs is the
/// size of the PNG the image engine wrote — a few hundred kilobytes to a few megabytes at the
/// size a preview is shown — and what is kept is the pictures a user hovers, least recently used
/// first, so that a second hover and the next run are a read rather than a conversion.
///
/// Five hundred and twelve megabytes by default, because this budget covers the one thing the
/// image cache beside it cannot: a picture the engine developed for a preview larger than
/// `image_cache_mb` is not held in memory at all, so without a page here every hover of it pays
/// the launch again — a fraction of a second to a second, per hover, for a file that never
/// changed. It is disk rather than memory: nothing is read from the folder while it is not in
/// use. See `document_cache`.
pub const DEFAULT_IMAGE_DISK_CACHE_MB: u32 = 512;
pub const MAX_IMAGE_DISK_CACHE_MB: u32 = 131072;
/// The folder a film's extracted subtitle files are kept in may hold, in megabytes. What it
/// holds are the small files this app copied a film's own subtitle tracks into, with the fonts
/// that came out of the container dumped beside them (see `preview_window::subtitle_files`),
/// and what the folder buys is the whole point of that extraction: a hover whose subtitles are
/// embedded in the film otherwise streams the entire container before the first frame is
/// drawn — measured on this machine, a cold 1.4 GB MKV read 1 423 MB and took 14 904 ms to
/// show a frame with the embedded filter, against 492 ms and 41 MB for the same film drawn
/// from a 30 KB extracted `.ass`.
///
/// A hundred and twenty-eight megabytes by default, which is thousands of films: the measured
/// extraction of a 1.4 GB anime episode is a 30 KB `.ass`, and even a film whose tracks are
/// PGS bitmaps writes a few megabytes. It is a disk cache like the two beside it — nothing is
/// read from the folder while it is not in use — and the budget is what bounds a library's
/// worth of films hovered across months rather than anything a single film needs.
pub const DEFAULT_GENERAL_DISK_CACHE_MB: u32 = 128;
pub const MAX_GENERAL_DISK_CACHE_MB: u32 = 131072;
/// What one hover may decode or read for, in gigabytes: the ceiling every reader is
/// handed before it allocates — a picture's decode, a document's bytes, the page
/// Office exported, a theme a preview is painted with.
///
/// A gigabyte by default. A seventy-megapixel illustration decodes in about a quarter
/// of that, so a file someone meant to hover never reaches it, while a file that asks
/// for more memory than a preview could justify — a decompression bomb is the whole of
/// that idea — is answered with no preview instead of with an allocation the allocator
/// could abort on. For that reason there is no value that means *no limit*: a ceiling
/// that is not a positive number falls back to the default rather than opening the app
/// to what this exists to refuse.
pub const DEFAULT_DECODE_BUDGET_GB: f32 = 1.0;
pub const MIN_DECODE_BUDGET_GB: f32 = 0.25;
pub const MAX_DECODE_BUDGET_GB: f32 = 64.0;
/// How much of an animated WebP's (or a GIF's) run of frames one pinned window may hold decoded,
/// in megabytes.
///
/// It is a ceiling on what is *kept* rather than on what one decode may ask for, which is why it is
/// a setting of its own under `Performance → Decode Budget`: the run is what a hand on a picture's
/// track is shown a frame of without walking the file to it, and the whole of it has to be in
/// memory for that to be a frame of memory rather than a decode (see `pin_index`). The frames are
/// held at the pin's own size while they fit and at the largest size that does when they do not, so
/// the ceiling decides how sharp a dragged picture is and never whether the drag works.
///
/// Half a gigabyte by default: a few hundred frames at a preview's box, and small enough that a
/// long animation does not become the reason the app is using memory.
pub const DEFAULT_ANIMATED_WEBP_BUDGET_MB: u32 = 512;
pub const MIN_ANIMATED_WEBP_BUDGET_MB: u32 = 64;
pub const MAX_ANIMATED_WEBP_BUDGET_MB: u32 = 8192;
/// What the caches that are not measured in decoded frames may hold between hovers, in megabytes —
/// the tray's `Performance → Memory → Others`.
///
/// **It is the one memory budget under `Memory` that is not a stack of bitmaps**, which is why it
/// needed a name of its own: a parsed text document is its own text plus a line index, an archive's
/// listing is the names it walked, and the one picture the image converter develops for a preview
/// too large for the frame cache is the PNG it wrote. Those are the things a sweep of a folder
/// leaves behind, and what they cost is bounded by nothing a frame cache can see.
///
/// A hundred and twenty-eight megabytes by default, which is around what the three held between
/// them while each had a count of its own: a couple of dozen parsed documents — the cap is what
/// made a log or an NFO sweep re-parse on the way back — sixteen archive listings and one
/// developed picture. `0` is a cache that is switched off rather than a size to be corrected,
/// exactly as `image_cache_mb` reads, so a hand that asks to hold nothing between hovers is
/// answered as asking it.
pub const DEFAULT_OTHERS_CACHE_MB: u32 = 128;
pub const MAX_OTHERS_CACHE_MB: u32 = 16384;
/// The curve a picture whose samples are light is brought into eight bits with: an EXR, a
/// Radiance HDR and a float texture hold light rather than levels, so what they need is
/// the transfer function a PNG has already been through and a curve that brings a range
/// wider than the display's into it (see `tone_map`).
///
/// Reinhard by default. It is the curve that leaves a value the display can already show
/// very nearly where it was and brings everything above that down without clipping it, so
/// a render whose lamp is a hundred times white is a picture rather than a white patch;
/// `off` is the bare clamp the app drew before this existed, and `aces` is the filmic
/// answer: darker in the shadows and more saturated.
pub const DEFAULT_HDR_TONE_MAP: Curve = Curve::Reinhard;
/// How many stops those pictures are shifted by before the curve, which is what a file far
/// darker or brighter than a display can be is brought into range with. `0` is the picture
/// as the file holds it.
pub const DEFAULT_HDR_EXPOSURE: f32 = 0.0;
pub const MIN_HDR_EXPOSURE: f32 = -10.0;
pub const MAX_HDR_EXPOSURE: f32 = 10.0;
/// Which engine draws an Office document's page by default: the application that owns the
/// format, with the render engine beside it as the fallback for a family this machine has
/// no application for.
pub const DEFAULT_OFFICE_ENGINE: OfficeEngine = OfficeEngine::MicrosoftOffice;
/// Which engine is asked next when the one above cannot read a document: the best this
/// machine has, which is Microsoft Office, then LibreOffice, then the two command-line
/// converters, each skipped where it is not installed.
pub const DEFAULT_OFFICE_FALLBACK: OfficeFallback = OfficeFallback::Best;
/// Which engine plays a video unless the configuration says otherwise: the best this machine has.
/// That is mpv wherever it is installed; where it is not, it is `VideoEngine::Hybrid` — the media
/// engine for a small film and FFmpeg's player for a large one — and the media engine alone on a
/// machine without FFmpeg.
pub const DEFAULT_VIDEO_ENGINE: VideoEngine = VideoEngine::Best;
/// Whether an explicitly chosen engine that cannot play a file falls through to the others:
/// on, so a film no media-engine decoder reaches is still played rather than shown as nothing.
pub const DEFAULT_VIDEO_ENGINE_FALLBACK: bool = true;
/// The mpv a launch runs, by the path the user picked in the tray's `Engine → Video Engine → MPV`
/// submenu. It is empty until one is picked, which means the first install `codecs::mpv_installs`
/// finds — the one the router would have used anyway (see `codecs::resolve_mpv`).
///
/// It is the only setting that holds a path, which is why it has no shared shape with the
/// others: what it names is a file on the machine rather than one of this app's own values.
pub const DEFAULT_MPV_PATH: &str = "";
/// The folder's `ffplay.exe` an FFmpeg launch runs beside, by the path the user picked in the
/// tray's `Engine → Video Engine → FFmpeg` submenu: the `ffplay.exe` in the folder that holds
/// the whole install, from which `ffmpeg.exe` and `ffprobe.exe` beside it are taken (see
/// `codecs::ffmpeg_program_in`). It is empty until one is picked, which means the first
/// installation found.
pub const DEFAULT_FFMPEG_PATH: &str = "";
/// The `f3d.exe` a model is drawn by, which is nobody's pick until one is written: the first
/// installation found is the one run (see `f3d_render::program`).
pub const DEFAULT_F3D_PATH: &str = "";
/// The `soffice.exe` an Office document is converted by, which is nobody's pick until one
/// is written: the first installation found is the one run (see `libreoffice_render`).
pub const DEFAULT_LIBREOFFICE_PATH: &str = "";
/// The `docbuilder.exe` an Office document is converted by, which is nobody's pick until one
/// is written: the first installation found is the one run (see `onlyoffice_render::program`).
pub const DEFAULT_ONLYOFFICE_PATH: &str = "";
/// The `wordcraft-cli.exe` an Office document is converted by, which is nobody's pick until
/// one is written: the first installation found is the one run (see `wordcraft_render::program`).
pub const DEFAULT_WORDCRAFT_PATH: &str = "";
/// The `gridcraft-cli.exe` a workbook is converted by, which is nobody's pick until one is
/// written: the first installation found is the one run (see `cli_office_render::program`).
pub const DEFAULT_GRID_CRAFT_PATH: &str = "";
/// The `deckcraft-cli.exe` a presentation is converted by, which is nobody's pick until one
/// is written: the first installation found is the one run (see `cli_office_render::program`).
pub const DEFAULT_DECK_CRAFT_PATH: &str = "";
/// Whether a film's own subtitle tracks are probed for and copied out at
/// all: off, so a hover is a read of the film's header and nothing else,
/// and a film is played without subtitles rather than paid for on every
/// launch (see `preview_window::subtitle_files` and `video_probe`).
pub const DEFAULT_VIDEO_SUBTITLES: bool = false;
/// The resolution above which `VideoEngine::Hybrid` leaves a film to FFmpeg's player: 3.2 million
/// pixels, which is between 1080p and QHD, so a 1440p film is handed over and a 1080p one is drawn
/// here. It is total pixels and not an axis, because what it stands for is how much there is to
/// draw rather than how wide the picture is (see `video_hw::resolve_video_engine`).
pub const VIDEO_FFMPEG_ABOVE_PIXELS: u64 = 3_200_000;
/// The ceiling a hand-edited number of seconds is reduced to. Past a day there is
/// nothing a number says that `indefinitely` does not say better.
pub const MAX_OFFICE_ENGINE_IDLE_SECS: u64 = 86_400;
/// How long the run may go without hover, preview or pin activity before an engine set to `Away`
/// is let go, by default: one minute. What an engine costs is a process left
/// running, and a minute is long enough that stepping into another application and
/// straight back out of it is not a start paid for the visit.
pub const DEFAULT_AFK_TIMER_SECS: u64 = 60;
/// The ceiling a hand-edited `afk_timer_seconds` is reduced to, the same day the engine
/// idle times are bounded by — a number past it says nothing the top of the menu does not
/// say better. `0` is left as it is: it is the way to ask for an engine to go the moment the
/// activity clock starts.
pub const MAX_AFK_TIMER_SECS: u64 = 86_400;
/// How long an external converter is given before its give-up bound ends it, by default:
/// sixty seconds. What the bound is for is the engine that never returns — a document, picture,
/// archive or book an engine cannot read does not fail, it spins — while an ordinary conversion
/// is well under it. The bound is one setting for every converter — LibreOffice, the Office
/// command-line engines, Microsoft Office's worker, ImageMagick, PeaZip and Calibre — and it is
/// a hand-edited `config.ini` setting rather than a tray row (see `engine_give_up_seconds`).
pub const DEFAULT_ENGINE_GIVE_UP_SECS: u64 = 60;
/// The shortest give-up bound a hand-edited `engine_give_up_seconds` is reduced to: a bound of
/// nothing would end a conversion the moment it began.
pub const MIN_ENGINE_GIVE_UP_SECS: u64 = 1;
/// The ceiling a hand-edited `engine_give_up_seconds` is reduced to: an hour, which is as long
/// as waiting for a conversion that has stopped answering is still worth calling a wait.
pub const MAX_ENGINE_GIVE_UP_SECS: u64 = 3_600;
/// The give-up bound a hand-edited `engine_give_up_seconds` is read through, so that a number
/// past either end is brought to that end rather than taken as it is.
pub fn sanitize_engine_give_up_secs(seconds: u64) -> u64 {
    seconds.clamp(MIN_ENGINE_GIVE_UP_SECS, MAX_ENGINE_GIVE_UP_SECS)
}
/// The give-up bound in force: how long an external converter may run before it is ended,
/// read from the configuration and reduced to the range the setting has.
pub fn engine_give_up() -> std::time::Duration {
    let seconds = crate::CONFIG
        .lock()
        .map(|config| sanitize_engine_give_up_secs(config.engine_give_up_seconds))
        .unwrap_or(DEFAULT_ENGINE_GIVE_UP_SECS);
    std::time::Duration::from_secs(seconds)
}

/// Whether the away timer reaches the app's own memory caches as well as its engines, which is the
/// tray's `Performance → Memory → Respect Away Timer`.
///
/// It is on where the app starts, because what it buys is the whole of what the timer is for: an
/// engine set to `Away` is a process let go once the user has been elsewhere long enough, and a
/// cache of decoded pixels left holding a folder's worth of pictures is memory held for a hover
/// nobody is there to make. Off, the timer bounds the engines alone — what the app did before the
/// row existed — and what a sweep leaves behind is given up by the budgets under `Memory` and by
/// nothing else.
pub const DEFAULT_RESPECT_AWAY_TIMER: bool = true;

pub fn sanitize_webp_playback_fps(value: u32) -> u32 {
    match value {
        0 => DEFAULT_WEBP_PLAYBACK_FPS,
        1..=MAX_WEBP_PLAYBACK_FPS => value,
        _ => MAX_WEBP_PLAYBACK_FPS,
    }
}

/// The top of a pinned animation's FPS slider: `1` is left as it is, because a picture
/// held on one frame a second is a thing a hand can ask for, and anything past the
/// ceiling is reduced to it rather refused.
pub fn sanitize_animated_fps_max(value: u32) -> u32 {
    value.clamp(1, MAX_ANIMATED_FPS_MAX)
}

/// The decoded-image cache size in megabytes. `0` is a cache that is switched
/// off rather than a size that has to be corrected — it is the way to ask for
/// every preview to be decoded again — and anything past the ceiling is clamped
/// to it.
pub fn sanitize_image_cache_mb(value: u32) -> u32 {
    value.min(MAX_IMAGE_CACHE_MB)
}

/// What the caches under `Others` may hold, in megabytes. `0` is a cache switched off rather than
/// a size to be corrected, on the same terms as `image_cache_mb` beside it, and anything past the
/// ceiling is clamped to it.
pub fn sanitize_others_cache_mb(value: u32) -> u32 {
    value.min(MAX_OTHERS_CACHE_MB)
}

/// What the caches under `Others` may hold between hovers, in bytes.
///
/// Read from the configuration each time it is asked for rather than captured, so an edit to
/// `others_cache_mb` applies at the next hover rather than at a restart — the same rule
/// `animated_webp_budget_bytes` and the image cache's own limit are read by.
pub fn others_cache_limit_bytes() -> usize {
    let megabytes = crate::CONFIG
        .lock()
        .map(|config| sanitize_others_cache_mb(config.others_cache_mb))
        .unwrap_or(DEFAULT_OTHERS_CACHE_MB);

    megabytes as usize * 1024 * 1024
}

/// The tick the loop runs at, in milliseconds: what a hand-edited file is read
/// through, so that a number the system cannot honour — or one that would leave the
/// app looking asleep — is brought to the near end of the two bounds rather than
/// taken as it is (see `DEFAULT_TICK_MS`).
pub fn sanitize_tick_ms(value: u64) -> u64 {
    value.clamp(MIN_TICK_MS, MAX_TICK_MS)
}

/// The picked program path as the setting keeps it — the player's and the model renderer's alike:
/// trimmed, so a value written with spaces around it names the path it was meant to rather than a
/// different one. An empty value is nobody's pick and is kept as it is — it means the first
/// installation found, which is the default above (see `codecs::find_program`, which both are
/// found by).
pub fn sanitize_program_path(value: &str) -> String {
    value.trim().to_string()
}

/// The page cache's size in megabytes, which is the budget of the `Document` kind.
///
/// `0` is a cache that holds nothing rather than a preview tier that is switched off: a
/// document is drawn for the hover that asks for it either way, and the only question a size
/// answers is how much of what was drawn is kept between hovers.
pub fn sanitize_document_cache_mb(value: u32) -> u32 {
    value.min(MAX_DOCUMENT_CACHE_MB)
}

/// The budget of the folder a developed picture is kept in, which is the image converter's own
/// cache rather than the pages the document engines write.
///
/// `0` is a cache that holds nothing between hovers, the same as the one above: a picture is
/// developed for the hover that asks for it either way, and the only question a size answers is
/// whether the hover after it reads one back or pays for it again.
pub fn sanitize_image_disk_cache_mb(value: u32) -> u32 {
    value.min(MAX_IMAGE_DISK_CACHE_MB)
}

/// The budget of the folder a film's extracted subtitle files are kept in, which is the derived
/// subtitle files' own cache rather than the pages the document engines write or the pictures
/// an image converter develops.
///
/// `0` is a cache that keeps nothing, the same as the two above: at that size the whole-film
/// read an extraction pays for would be given straight back, so nothing is extracted at all
/// and a film whose subtitles are embedded is drawn without them (see `subtitle_files`).
pub fn sanitize_general_disk_cache_mb(value: u32) -> u32 {
    value.min(MAX_GENERAL_DISK_CACHE_MB)
}

/// The text preview font scale, where `0` and nonsense land back on the default.
/// Anything from 1% to 1000% is honored: the tray offers a handful of steps, but
/// the value is a percentage either way, so a hand-edited one is not rounded to
/// the nearest menu entry.
pub fn sanitize_text_font_scale_percent(value: u32) -> u32 {
    if value == 0 {
        DEFAULT_TEXT_FONT_SCALE_PERCENT
    } else {
        value.clamp(MIN_TEXT_FONT_SCALE_PERCENT, MAX_TEXT_FONT_SCALE_PERCENT)
    }
}

/// Which face of a collection a specimen is drawn from.
///
/// Faces are numbered from `1`, so a `0` — a key deleted by hand, or one written by an
/// older version of the app that had nothing to write — is the first face rather than a
/// face of its own, and a number past the last face the menu offers is that last face.
pub fn sanitize_ttc_face(value: u32) -> u32 {
    value.clamp(DEFAULT_TTC_FACE, MAX_TTC_FACE)
}

/// How far past the far edge of a text preview the pointer region reaches, in
/// logical pixels at the display's DPI.
///
/// Zero is a distance like any other — the region then ends at the preview, which
/// is what it did before the grace existed — so only a value that is not a number
/// at all falls back to the default.
pub fn sanitize_text_scroll_far_edge_grace_pixels(value: f32) -> f32 {
    if value.is_finite() {
        value.clamp(0.0, MAX_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS)
    } else {
        DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS
    }
}

/// The delay before a hover's load puts the spinner up, in milliseconds.
///
/// `0` is a delay like any other — the spinner then goes up with the load — so only a
/// number past the ceiling is corrected.
pub fn sanitize_spinner_delay_ms(value: u64) -> u64 {
    value.min(MAX_SPINNER_DELAY_MS)
}

/// The duration a pinned image bounce takes to swing back to place, in milliseconds.
pub fn sanitize_pin_zoom_bounce_ms(value: u64) -> u64 {
    value.min(MAX_PIN_ZOOM_BOUNCE_MS)
}

/// The speed a pinned image bounce takes to snap back, in milliseconds.
pub fn sanitize_pin_zoom_bounce_speed_ms(value: u64) -> u64 {
    value.min(MAX_PIN_ZOOM_BOUNCE_SPEED_MS)
}

/// The power / drift share a pinned image bounce moves past the correct position.
pub fn sanitize_pin_zoom_bounce_power(value: f32) -> f32 {
    if !value.is_finite() || value < 0.0 {
        return 0.0;
    }
    let factor = if value > 1.0 { value / 100.0 } else { value };
    factor.clamp(MIN_PIN_ZOOM_BOUNCE_POWER, MAX_PIN_ZOOM_BOUNCE_POWER)
}

/// The vertical pixel offset for the audio preview card mark beside the filename.
pub fn sanitize_audio_mark_offset_y(value: f32) -> f32 {
    if !value.is_finite() {
        DEFAULT_AUDIO_MARK_OFFSET_Y
    } else {
        value.clamp(MIN_AUDIO_MARK_OFFSET_Y, MAX_AUDIO_MARK_OFFSET_Y)
    }
}

/// The decode budget in gigabytes.
///
/// A value that is not a number at all, or one that is not positive, falls back to
/// the default rather than being read as "no limit" — the failure this guards against
/// takes the app with it, so it is not a setting that can be switched off. Anything
/// past the ceiling is clamped to it.
pub fn sanitize_decode_budget_gb(value: f32) -> f32 {
    if !value.is_finite() || value <= 0.0 {
        DEFAULT_DECODE_BUDGET_GB
    } else {
        value.clamp(MIN_DECODE_BUDGET_GB, MAX_DECODE_BUDGET_GB)
    }
}

/// The room one pinned picture's held run of frames may take, in megabytes.
///
/// A value that is not a number, or one that is zero, falls back to the default for the reason
/// every other ceiling here does: a run of nothing is a picture whose track cannot be dragged at
/// all, which is the failure this setting exists to bound rather than to cause. Anything past the
/// ceiling is clamped to it.
pub fn sanitize_animated_webp_budget_mb(value: u32) -> u32 {
    if value == 0 {
        DEFAULT_ANIMATED_WEBP_BUDGET_MB
    } else {
        value.clamp(MIN_ANIMATED_WEBP_BUDGET_MB, MAX_ANIMATED_WEBP_BUDGET_MB)
    }
}

/// What one pinned picture's held run of frames may take, in bytes.
///
/// Read from the configuration each time it is asked for rather than captured, the way the decode
/// budget is: an edit applies to the next pin without a restart.
pub fn animated_webp_budget_bytes() -> usize {
    let megabytes = crate::CONFIG
        .lock()
        .map(|config| sanitize_animated_webp_budget_mb(config.animated_webp_budget_mb))
        .unwrap_or(DEFAULT_ANIMATED_WEBP_BUDGET_MB);

    megabytes as usize * 1024 * 1024
}

/// The stops a picture whose samples are light is shifted by. A value that is not a number
/// falls back to the default, and one far outside what any picture would be shifted by is
/// clamped to the range: the shift is taken as a power of two of the number, and what an
/// exponent of a thousand is is an infinity.
pub fn sanitize_hdr_exposure(value: f32) -> f32 {
    if !value.is_finite() {
        return DEFAULT_HDR_EXPOSURE;
    }

    value.clamp(MIN_HDR_EXPOSURE, MAX_HDR_EXPOSURE)
}

/// What a reader may ask the allocator for, in bytes.
///
/// Read from the configuration each time it is asked for rather than captured, like
/// the cache sizes, so an edit applies to the next hover without a restart.
pub fn decode_budget_bytes() -> u64 {
    let gigabytes = crate::CONFIG
        .lock()
        .map(|config| sanitize_decode_budget_gb(config.decode_budget_gb))
        .unwrap_or(DEFAULT_DECODE_BUDGET_GB);

    (f64::from(gigabytes) * 1024.0 * 1024.0 * 1024.0) as u64
}

/// The budget above as the limits an `image` decoder is read under: no limit on a
/// picture's own dimensions, the budget on the memory the decode may ask for.
///
/// Every decoder in the app is handed these — the readers a hover opens a file with,
/// and the ones that draw what a render produced — so no decode reaches an allocator
/// without having asked.
pub fn image_decode_limits() -> image::Limits {
    let mut limits = image::Limits::no_limits();
    limits.max_alloc = Some(decode_budget_bytes());
    limits
}

/// The bytes a frame of this shape is, when they fit what one hover may decode for —
/// the question for the readers that allocate a canvas of their own rather than going
/// through a decoder's limits: the GIF's and the animated WebP's, and the codec
/// Windows is asked for a picture's pixels.
///
/// A picture's shape is itself unbounded: a seven-thousand by ten-thousand
/// illustration is an ordinary thing to hover and is decoded at the size it is, so
/// what a file may ask for is the budget rather than a cap on its dimensions (see
/// `decode_budget_bytes`). The product is taken in `u64`, so a shape whose frame
/// overflows a `u32` cannot wrap into a size that would pass.
pub fn frame_bytes_within_budget(width: u32, height: u32, bytes_per_pixel: u64) -> Option<usize> {
    let bytes = width as u64 * height as u64 * bytes_per_pixel;
    (bytes <= decode_budget_bytes()).then_some(bytes as usize)
}

/// A file's bytes, read whole, when the file is small enough to be read under the
/// budget. `None` is a file that is larger than a hover may ask for, which is answered
/// with no preview.
///
/// The size is asked of the directory entry first, so a file past the budget costs no
/// read at all, and the read itself is bounded as well, because a file can grow between
/// the two questions.
pub fn read_within_budget(path: &Path) -> Option<Vec<u8>> {
    let budget = decode_budget_bytes();

    let size = fs::metadata(path).map_or(u64::MAX, |meta| meta.len());
    if size > budget {
        return None;
    }

    let mut bytes = Vec::new();
    File::open(path)
        .ok()?
        .take(budget + 1)
        .read_to_end(&mut bytes)
        .ok()?;

    if bytes.len() as u64 > budget {
        return None;
    }

    Some(bytes)
}

pub(super) fn parse_text_font_scale(value: &str) -> Option<u32> {
    let normalized = value.trim().to_ascii_lowercase();
    let normalized = normalized.trim_end_matches('%').trim();
    normalized
        .parse::<u32>()
        .ok()
        .map(sanitize_text_font_scale_percent)
}

pub(super) fn sanitize_preview_scale_percent(value: u32) -> u32 {
    if value == 0 {
        DEFAULT_PREVIEW_SCALE_PERCENT
    } else {
        value.clamp(MIN_PREVIEW_SCALE_PERCENT, MAX_PREVIEW_SCALE_PERCENT)
    }
}

/// The share of the display a sound's card is laid out over, which a
/// hand-edited `config.ini` is read through: a share of nothing names no share
/// at all, so it is the tenth the setting starts at, and a share past the whole
/// display is the whole display — a card cannot be given more room than there
/// is. Anything between is honored as written, the same way a delay the menu
/// does not offer is.
pub(super) fn sanitize_audio_scale_percent(value: u32) -> u32 {
    if value == 0 {
        DEFAULT_AUDIO_SCALE_PERCENT
    } else {
        value.clamp(MIN_AUDIO_SCALE_PERCENT, MAX_AUDIO_SCALE_PERCENT)
    }
}
