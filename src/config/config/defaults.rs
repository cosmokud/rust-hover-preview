//! Config defaults, bounds and `config.ini` sanitizers: answers "what may this setting be"
//! (default, unit, hard bound, clamp), not "what does it hold". Runtime read/write of
//! `config.ini` lives in `src/config/config/ini_mapping.rs` and
//! `src/config/config/settings_io.rs`. Also hosts settings-derived runtime helpers
//! (`engine_give_up`, cache byte limits, `decode_budget_bytes`, `image_decode_limits`,
//! `frame_bytes_within_budget`, `read_within_budget`).

use std::fs;
use std::fs::File;
use std::io::Read;
use std::path::Path;

use crate::readers::tone_map::Curve;

use super::setting_types::{OfficeEngine, OfficeFallback, VideoEngine};

pub(super) const CONFIG_SECTION: &str = "settings";
/// Default UI language value `"system"`: Windows UI locale where a translation is loaded, else
/// English (`src/lang/mod.rs::resolve_system`). Changed from tray `System → Language`; a locale
/// code with no matching file resolves to English while the setting keeps what was written
/// (see `sanitize_language`, `src/lang/mod.rs::resolve`).
pub const DEFAULT_LANGUAGE: &str = "system";
pub const DEFAULT_WEBP_PLAYBACK_FPS: u32 = 90;
pub const MAX_WEBP_PLAYBACK_FPS: u32 = 90;
/// Default top of a pinned animation's FPS slider (`180`); slider range is `1..=top`.
/// CONTRACT: a ceiling, not a pace — a slower file plays at its written pace; hand-edited
/// `animated_fps_max` may set another top up to `MAX_ANIMATED_FPS_MAX` via
/// `sanitize_animated_fps_max` (see
/// `src/ui/preview_window/engine_render.rs::current_animated_fps_max`).
pub const DEFAULT_ANIMATED_FPS_MAX: u32 = 180;
/// Hard ceiling for hand-edited `animated_fps_max`:
/// `sanitize_animated_fps_max` clamps to `1..=960`; past display refresh extra FPS is unseen.
pub const MAX_ANIMATED_FPS_MAX: u32 = 960;
/// Default video volume: `0` (silent), so a hover never makes unrequested sound.
pub const DEFAULT_VIDEO_VOLUME: u32 = 0;
/// Default sound-file volume: `10` percent, not video's `0`.
/// WHY: a video is hovered for its picture and its soundtrack distracts; a sound file *is* the
/// sound, and a preview at zero is an empty card. Quiet keeps a folder sweep from becoming a
/// jukebox.
pub const DEFAULT_AUDIO_VOLUME: u32 = 10;
/// Bottom of the beat-card band whose top `beat_hz` names: `20` Hz (low end of a sensed beat
/// rather than speaker rumble; see `BeatHz` and
/// `src/ui/preview_window/audio_meter.rs::readings`).
pub const MIN_BEAT_HZ: u32 = 20;
/// Highest top the beat band may name, and clamp for hand-edited `beat_hz`: `16000` Hz; above
/// this the card would read the whole audible range instead of a beat band
/// (`src/config/config/setting_types.rs::sanitize_beat_hz`).
pub const MAX_BEAT_HZ: u32 = 16_000;
/// Whether a sound's measured loudness is normalized to one level (`false`), so a folder plays
/// at one level instead of each file's own.
/// UNIT: bool toggle; measurement costs a decode of the file.
/// WHY: FFmpeg is required — it measures loudness and applies gain, while Windows' media engine
/// can only attenuate (full volume is its max). See `codecs::normalize_available`; tray
/// `Normalize` row is greyed without FFmpeg.
pub const DEFAULT_NORMALIZE_VOLUME: bool = false;
/// Whether a video's soundtrack is normalized to the same level (`false`), same measurement and
/// terms as `DEFAULT_NORMALIZE_VOLUME`.
/// WHY off: measuring costs a decode of the whole film before the picture is up; off, each film
/// plays at its recorded level until opted in (tray `Normalize` row).
pub const DEFAULT_NORMALIZE_VIDEO_VOLUME: bool = false;
/// Whether a sound's knob-set volume persists between hovers (`true`): on, a level raised once
/// applies for the rest of the folder; off, every sound uses the configured default
/// (see `remember_audio_volume` and
/// `src/ui/preview_window/pin_chrome_layout.rs::pin_level_is_remembered`).
pub const DEFAULT_REMEMBER_AUDIO_VOLUME: bool = true;
/// Whether a video soundtrack's knob-set volume persists between hovers (`true`), same rule as
/// `DEFAULT_REMEMBER_AUDIO_VOLUME` (see `remember_video_volume`,
/// `pin_level_is_remembered`).
pub const DEFAULT_REMEMBER_VIDEO_VOLUME: bool = true;
/// Whether mpv decodes video on the GPU (`true`); tray row is under `Performance`:
/// `Hardware Acceleration (MPV Only)`.
/// WHY on: software decoding costs a core while a hover lasts; mpv uses the GPU where present.
/// CONTRACT: mpv's `--hwdec` switch only — FFmpeg is never given `-hwaccel`; read as off when
/// `mpv.exe` is absent
/// (`src/ui/preview_window/video_hw.rs::video_hw_accel_wanted`).
pub const DEFAULT_VIDEO_HW_ACCEL: bool = true;
/// Volume levels offered for both video and audio: `[0, 1, 5, 10, 20, 35, 50, 65, 80, 100]`.
/// UNIT: percent 0..=100. One table for both menus; tray lists levels reversed (loudest first)
/// while menu IDs keep this ascending index (`src/shell/tray/menus.rs`).
/// WHY `1` included: audible-at-all without being room-filling; capped at `100` to avoid
/// amplifying someone else's file.
pub const VOLUME_CHOICES: [u32; 10] = [0, 1, 5, 10, 20, 35, 50, 65, 80, 100];

/// `language` setting reduction: trim; empty -> `DEFAULT_LANGUAGE` (`"system"`); any other value
/// kept as written, including a code no loaded file answers to.
/// CONTRACT: an unknown code resolves to English for display while the config keeps the written
/// value (same pattern as unreadable theme names; tray marks what is actually in force; see
/// `src/lang/mod.rs::resolve`).
pub fn sanitize_language(value: &str) -> String {
    let value = value.trim();
    if value.is_empty() {
        DEFAULT_LANGUAGE.to_string()
    } else {
        value.to_string()
    }
}

/// Clamp a volume to `0..=MAX_VOLUME` (`100`).
/// CONTRACT: values not in `VOLUME_CHOICES` are honoured as written (`37` stays `37`); `0` is
/// silence; only `config.ini` can name a value outside the menu. WHY the ceiling: FFmpeg's
/// `volume=10.0` filter means 10x amplification, and players read large numbers differently.
pub fn sanitize_volume(volume: u32) -> u32 {
    volume.min(MAX_VOLUME)
}

/// Loudest preview volume: `100` percent (ceiling for `sanitize_volume`).
pub const MAX_VOLUME: u32 = 100;
pub const DEFAULT_PREVIEW_SCALE_PERCENT: u32 = 100;
pub const MIN_PREVIEW_SCALE_PERCENT: u32 = 1;
pub const MAX_PREVIEW_SCALE_PERCENT: u32 = 1000;
/// Video scale default: `100` percent of the film's own size (`PreviewScale::Percent`), same
/// starting point as the picture scale (`DEFAULT_PREVIEW_SCALE_PERCENT`).
/// First frame from the probe is a bitmap, so the share is of the file's own size.
pub const DEFAULT_VIDEO_SCALE_PERCENT: u32 = 100;
/// Animated-picture scale default: `100` percent of the file's own size
/// (`PreviewScale::Percent`), same starting point as the picture scale; decoded frames are
/// bitmaps.
pub const DEFAULT_ANIMATED_SCALE_PERCENT: u32 = 100;
/// Audio-card scale default: `10` percent of the display room (`PreviewScale::Percent(10)`).
/// UNIT: percent of display; clamp `1..=100`, `0` -> default (`sanitize_audio_scale_percent`).
/// Card holds no file bitmap — sound, name, seek bar and facts lay out over the given room — so
/// the share is of the display, as for drawings and documents; `10%` is the measured card size.
pub const DEFAULT_AUDIO_SCALE_PERCENT: u32 = 10;
pub const MIN_AUDIO_SCALE_PERCENT: u32 = 1;
pub const MAX_AUDIO_SCALE_PERCENT: u32 = 100;
/// Font-specimen scale default: `50` percent of the display room (`PreviewScale::Percent(50)`).
/// UNIT: percent of display. A font has no size of its own (outlines only), so the box
/// `font_preview` measures (`SPECIMEN_WIDTH`/`SPECIMEN_HEIGHT`) is narrowed to this share.
/// Not the SVG/vector start: `DEFAULT_VECTOR_SCALE` is `FitToScreen` (whole room).
pub const DEFAULT_FONT_SCALE_PERCENT: u32 = 50;
/// First face shown from a `.ttc` collection: `1`-based (`1` = first face; `0` clamps to `1` via
/// `sanitize_ttc_face`). Hand-edited `config.ini` only, no tray row (Advanced group in
/// `src/config/config/settings_io.rs`); `font_preview::configured_face` subtracts 1 for indexing.
pub const DEFAULT_TTC_FACE: u32 = 1;
/// Maximum `ttc_face`: `10`; `sanitize_ttc_face` clamps to `DEFAULT_TTC_FACE..=MAX_TTC_FACE`.
/// Typical collections carry 1-4 faces (regular/bold/italic/bold-italic), pan-CJK up to 10.
pub const MAX_TTC_FACE: u32 = 10;
/// Whether HTML pages (`.htm`, `.html`) are drawn by the WebView2 engine instead of the text
/// preview (`false`); tray `Render HTML`.
/// WHY off: `.htm`/`.html` are text files claimed by text lists at a fixed font size. On, the
/// browser shows the page in its own window; a machine without the runtime keeps text preview
/// whatever the setting (`engines::webview_preview::draws`).
pub const DEFAULT_RENDER_HTML: bool = false;
/// Whether the app checks GitHub for a newer release itself (`true`); tray
/// `System → Check for Updates`. Check = one 4 KB read (`src/app/updates.rs`), on its own
/// thread; the update-offer row above `System` appears only when on.
/// Three asking moments share `update_check_hours`: run start, every tray-menu open, and the
/// tray timer `TIMER_CHECK`; `due_for_check`/`request_check` enforce one check per period. Off:
/// nothing is asked at any moment.
pub const DEFAULT_CHECK_FOR_UPDATES: bool = true;
/// Whether a found update installs silently without asking (`false`); tray
/// `System → Silent Auto-Update`. On: runs the same fetch and silent installer as the `Auto`
/// answer.
/// INVARIANT: installs only while `the_app_is_idle` (no pin/preview/menu/dialog); an update
/// found over a pin or open menu is owed (`AWAITING_INSTALL`), taken by the tray short tick
/// (`TIMER_DUE`) once the screen is empty; nothing of the user's is closed.
pub const DEFAULT_SILENT_AUTO_UPDATE: bool = false;
/// Whether Windows starts this app elevated at logon (`false`); tray
/// `System → Run as Administrator`.
/// On: startup entry becomes a Task Scheduler task with logon trigger and highest run level —
/// the only way to start elevated at logon without UAC (a `Run` value is never elevated; see
/// `app::startup`, `app::task`).
pub const DEFAULT_RUN_AS_ADMINISTRATOR: bool = false;

/// Whether hand-offs from an elevated run keep the elevated token (`false`); tray
/// `System → Elevate Hand-Offs (Warning)`.
/// INVARIANT: off is the safe side — elevated children inherit the admin token with no prompt
/// (browser, editor, player, `winrar`, association targets). Off: hand-offs start with the
/// Shell's duplicated desktop token, as `explorer.exe` starts its children, and `winget`
/// installs into the desktop user's profile. On: previous behavior, needed for a user program
/// that requires administrator (`src/app/hand_off.rs::through_the_shell`).
pub const DEFAULT_ELEVATE_HAND_OFFS: bool = false;

/// Hours between update checks (`6`); one period for both `System` rows (silent auto-update is
/// an answer to a check, never a schedule of its own).
/// WHY 6: often enough for a release; the period applies to all three asking moments.
/// CONTRACT: no check time persists across runs (a run has no record of the previous one), so
/// run start is always a first check (`check_interval`).
pub const DEFAULT_UPDATE_CHECK_HOURS: u64 = 6;
/// Minimum `update_check_hours`: `1`.
pub const MIN_UPDATE_CHECK_HOURS: u64 = 1;
/// Maximum `update_check_hours`: `168` (a week).
pub const MAX_UPDATE_CHECK_HOURS: u64 = 168;
/// Clamp `update_check_hours` to `MIN_UPDATE_CHECK_HOURS..=MAX_UPDATE_CHECK_HOURS`.
/// `0` -> `1` (shortest period), not "every opening": every tray-menu opening asks anyway via
/// `request_check`/`due_for_check`.
pub fn sanitize_update_check_hours(value: u64) -> u64 {
    value.clamp(MIN_UPDATE_CHECK_HOURS, MAX_UPDATE_CHECK_HOURS)
}
/// Whether previews are made in browse dialogs (Common Item Dialog: `Ctrl+O`, `Save As`, folder
/// pick) (`true`).
/// WHY on: the dialog is a shell-drawn listing; off, the class match stays a dialog's class but
/// `a_listing_is_previewed` suppresses the preview (`file_dialog_class_matches`).
pub const DEFAULT_BROWSE_DIALOG_PREVIEW_ENABLED: bool = true;
/// Whether previews are made in voidtools Everything result lists, hovered or keyboard-walked
/// (`true`).
/// WHY on: a results list is a file listing; off, `everything_class_matches` stays true but
/// `a_listing_is_previewed` suppresses the preview.
pub const DEFAULT_EVERYTHING_PREVIEWS: bool = true;
/// Whether previews are made in Q-Dir panes, hovered or keyboard-walked (`true`).
/// Same rule as `DEFAULT_EVERYTHING_PREVIEWS`: a pane is a listing; off, class match remains
/// but `a_listing_is_previewed` suppresses the preview (`q_dir_class_matches`).
pub const DEFAULT_Q_DIR_PREVIEWS: bool = true;
/// Whether previews are made in rustyfiles folder windows (github.com/gelenmedya/rustyfiles),
/// hovered or keyboard-walked (`true`). GPUI file manager exposes rows through AccessKit/UI
/// Automation; match is class + process image (`gpui_class_matches`,
/// `window_process_image_matches`). Off: class match stays, `a_listing_is_previewed` suppresses.
pub const DEFAULT_RUSTYFILES_PREVIEWS: bool = true;
/// Whether previews are made in Arke folder windows (github.com/Koimsurai/Arke), hovered or
/// keyboard-walked (`true`). GPUI + AccessKit/UIA; own window class `ArkeWindow`. Off: class
/// match stays, `a_listing_is_previewed` suppresses.
pub const DEFAULT_ARKE_PREVIEWS: bool = true;
/// Whether previews are made in any other GPUI application (window classes `Zed::Window` or
/// rf-gpui's `GPUI::Window`) (`false`).
/// WHY off: the class is shared by all GPUI windows and generic rows may expose only a name and
/// path bar; enable only for a GPUI program that exposes the row's file path
/// (`gpui_class_matches` and `a_listing_is_previewed`).
pub const DEFAULT_GPUI_APP_PREVIEWS: bool = false;
/// Global toggle key (`"f7"`): turns preview gates on/off wherever pressed; F7 avoids stealing a
/// key most programs use.
pub const DEFAULT_TOGGLE_KEY: &str = "f7";
pub const DEFAULT_TEXT_FONT_SCALE_PERCENT: u32 = 125;
pub const MIN_TEXT_FONT_SCALE_PERCENT: u32 = 1;
pub const MAX_TEXT_FONT_SCALE_PERCENT: u32 = 1000;
pub const DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS: f32 = 40.0;
pub const MAX_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS: f32 = 1000.0;
/// Whether extensionless files preview as text (`false`).
pub const DEFAULT_TEXT_SHOW_EXTENSIONLESS: bool = false;
/// Whether secret/sensitive file names are refused a preview (`true`).
pub const DEFAULT_TEXT_DONT_PREVIEW_SECRETS: bool = true;
/// Whether a pinned document's Chromium viewer takes the keyboard on reveal (`true`); tray
/// `Preview Settings → Document → Pin Mode → Get Focused`.
/// On: viewer asks Chromium for focus — wheel scrolls the page, `Ctrl` zooms, arrows belong to
/// the document (`engines::pdf_viewer::Host::take_the_caret`). Off: the pin keeps the keyboard;
/// the wheel seam posts to the browser, and the pin's key table answers arrows, close keys.
/// Document content is otherwise unchanged.
pub const DEFAULT_PDF_AUTOFOCUS: bool = true;

/// Whether EXIF is read, shown on the details card and applied to pictures (`true`).
/// WHY on: orientation, the one metadata that changes how camera pictures are drawn (see
/// `formats::metadata`).
/// Five siblings default off: `IPTC`/`XMP`/`C2PA`/`MakerNotes` are file facts, not drawing
/// instructions; `ICC` off because most pictures are sRGB and conversion costs a whole frame.
pub const DEFAULT_METADATA_EXIF: bool = true;
pub const DEFAULT_METADATA_IPTC: bool = false;
pub const DEFAULT_METADATA_XMP: bool = false;
pub const DEFAULT_METADATA_C2PA: bool = false;
pub const DEFAULT_METADATA_ICC: bool = false;
pub const DEFAULT_METADATA_MAKER_NOTES: bool = false;

/// Whether a pinned document is handed to Chromium's own viewer (`true`); tray `Preview Settings
/// → Document → Pin Mode → Full Mode`.
/// On: `engines::pdf_viewer` opens a browser window in the pin band at take-up and every box
/// change after it — scroll, search, select, zoom as in a browser; pin strips frame it. Off: pinned
/// document is
/// the hover's single self-drawn page in the band, no browser or second window, nothing of
/// Chromium in the pin path (`the_bands_pdf_viewer_is_owed`,
/// `src/ui/preview_window/pin_lifecycle.rs`).
/// Read where a document would be asked for and let go of, so a row toggled under a live pin
/// applies on the next tick.
pub const DEFAULT_PDF_FULL_MODE: bool = true;
/// Whether a fresh document pin in a solo pin mode starts in `Full Mode` (`false`); tray
/// `Preview Settings → Document → Pin Mode → Full Mode in Solo Pin Mode`.
/// Solo pin mode = no hover can be raised but a hand-invoked pin is allowed: `Pin Mode Only`
/// with pin gate on, or `Both Mode` with hover gate off + pin gate on; `Hover Preview +
/// Promotion` is never solo (no cold pin; `only_a_hand_invoked_pin_is_available`).
/// Off (default/new): pin key in that run starts the document as the single self-drawn page
/// (hover's fast preview). On (previous): `pdf_full_mode` decides as in other runs. Neither
/// touches a standing pin; a standing document pin's right-click menu can still swap modes.
pub const DEFAULT_SOLO_PIN_MODE: bool = false;
/// Global switch for custom preview presets (`true`): `false` bypasses every preset so built-in
/// previewers handle all files.
pub const DEFAULT_CUSTOM_PREVIEW_ENABLED: bool = true;
/// Pointer rest time before showing a preview, milliseconds (`0` = immediate).
/// UNIT: ms; `0` is default (answer on hover). Tray offers a delay choice for slower machines.
pub const DEFAULT_HOVER_DELAY_MS: u64 = 0;
/// Re-hover guard after a preview is taken down, milliseconds (`200` = 0.2 s).
/// WHY: pointer crossing a just-left file on its way elsewhere often returns briefly; `0` =
/// preview again immediately on re-hover.
pub const DEFAULT_SAME_FILE_REHOVER_DELAY_MS: u64 = 200;
/// Time the pointer must stay still before a preview appears, milliseconds (`0` = no wait).
/// UNIT: ms. While moving, the file under the cursor is only passed over; `0` previews even
/// mid-travel (default). Applies to the pointer only — keyboard previews are not gated by it
/// (`src/shell/explorer_hook/main_loop.rs`).
pub const DEFAULT_SETTLING_DELAY_MS: u64 = 0;
/// Explorer-focus hook loop tick, milliseconds (`15` = one system tick; tray `Explorer Poll`
/// ladder starts here).
/// UNIT: ms. Trade-off: each tick crosses into Explorer (read cursor, resolve item, ask
/// engines); the loop never sleeps longer than this while a folder window is in front. Value in
/// whole system ticks; clamp `MIN_TICK_MS..=MAX_TICK_MS`.
pub const DEFAULT_TICK_MS: u64 = 15;
/// Lower clamp for hand-edited `tick_ms`: `8` ms. Below half a system tick the loop would spin
/// without a wait the system can honour.
pub const MIN_TICK_MS: u64 = 8;
/// Upper clamp for hand-edited `tick_ms`: `1000` ms (past 1 s, turning previews off is better).
pub const MAX_TICK_MS: u64 = 1000;
/// Delay after a hover load starts before the waiting spinner appears, milliseconds (`250`).
/// UNIT: ms; `0` = spinner with the load. The window is hidden while loading, so loads faster
/// than this go straight to content without flashing a spinner. Applies to every preview kind
/// (decode, Office render, browser start).
pub const DEFAULT_SPINNER_DELAY_MS: u64 = 250;
/// Upper clamp for hand-edited `spinner_delay_ms`: `10000` ms. Past 10 s any load has finished
/// or failed, so a larger value effectively disables the spinner.
pub const MAX_SPINNER_DELAY_MS: u64 = 10_000;
/// Phase-1 glide duration of a pinned image's return-to-place bounce once a zoom-out brings it
/// within a notch of fit, milliseconds (`100`); `0` disables the bounce
/// (`src/ui/preview_window/pin_zoom.rs::pin_zoom_bounce_seconds`).
pub const DEFAULT_PIN_ZOOM_BOUNCE_MS: u64 = 100;
/// Upper clamp for hand-edited `pin_zoom_bounce_ms`: `10000` ms.
pub const MAX_PIN_ZOOM_BOUNCE_MS: u64 = 10_000;
/// Whether the subtle phase-2 overshoot past center plays after the image moves home (`true`).
pub const DEFAULT_PIN_ZOOM_BOUNCE_GATE: bool = true;
/// Phase-2 overshoot duration after the image moves home, milliseconds (`0` = overshoot
/// disabled; also needs gate on and power > 0;
/// see `src/ui/preview_window/pin_zoom.rs::bounce_swing`).
pub const DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS: u64 = 0;
/// Upper clamp for hand-edited `pin_zoom_bounce_speed_ms`: `5000` ms.
pub const MAX_PIN_ZOOM_BOUNCE_SPEED_MS: u64 = 5_000;
/// Peak overshoot past center as a fraction of the pan offset (`0.04`); phase 2 swing is
/// `-power * sin(pi * t)` over `pin_zoom_bounce_speed_ms`
/// (`src/ui/preview_window/pin_zoom.rs::bounce_swing`).
pub const DEFAULT_PIN_ZOOM_BOUNCE_POWER: f32 = 0.04;
/// Minimum bounce power (`0.0`).
pub const MIN_PIN_ZOOM_BOUNCE_POWER: f32 = 0.0;
/// Maximum bounce power (`1.0`).
pub const MAX_PIN_ZOOM_BOUNCE_POWER: f32 = 1.0;

/// Vertical offset of the audio card's mark beside the filename (`0.0`); UNIT: logical pixels;
/// non-finite -> default, clamp `MIN_AUDIO_MARK_OFFSET_Y..=MAX_AUDIO_MARK_OFFSET_Y`
/// (`sanitize_audio_mark_offset_y`).
pub const DEFAULT_AUDIO_MARK_OFFSET_Y: f32 = 0.0;
/// Clamp range for hand-edited `audio_mark_offset_y`: `-100.0..=100.0` logical pixels
/// (`sanitize_audio_mark_offset_y`).
pub const MIN_AUDIO_MARK_OFFSET_Y: f32 = -100.0;
pub const MAX_AUDIO_MARK_OFFSET_Y: f32 = 100.0;

/// Decoded-image cache budget, megabytes (`128`, max `16384` via `sanitize_image_cache_mb`).
/// UNIT: MB. A preview is decoded at layout size, so this bounds retained pixels, not files.
/// Holds preview-sized BGRA frames (~33 MB for 4K / large display); 128 MB holds ~four.
/// CONTRACT: a frame larger than the whole budget is not trimmed — it is left out, so a budget
/// under 33 MB caches nothing for that frame and every hover pays the decode again
/// (`src/ui/preview_window/image_cache.rs::image_cache_put_into`).
/// A held frame also serves a box it does not exactly fit: a pin dragged smaller or restored
/// draws from the last decoded frame (`src/ui/preview_window/pin_install.rs::box_is_covered`), and
/// the cache answers a re-taken pin at a previously decoded size.
pub const DEFAULT_IMAGE_CACHE_MB: u32 = 128;
pub const MAX_IMAGE_CACHE_MB: u32 = 16384;
/// Document page cache budget on disk, megabytes (`256`, max `131072`). UNIT: MB.
/// Holds pages a user previewed, LRU: exported PDF/PNG/picture; a dropped page costs an Office
/// start or conversion (not a read) to redraw, hence a folder of its own
/// (`src/engines/document_cache.rs`).
/// WHY 256: three page weights — text page ~200 KB, ordinary document ~2 MB, whole-file engine
/// output (LibreOffice drawing, comic, scanned book) 5-30 MB, plate book ~100 MB. 128 was one
/// fat page from full, and a trimmed page is paid for again; 256 costs disk, not memory.
pub const DEFAULT_DOCUMENT_CACHE_MB: u32 = 256;
pub const MAX_DOCUMENT_CACHE_MB: u32 = 131072;
/// Developed-picture disk cache budget, megabytes (`512`, max `131072`). UNIT: MB. LRU folder
/// (`src/engines/document_cache.rs`) of PNGs the image engine wrote (hundreds of KB to a few MB at
/// preview size).
/// WHY 512: covers what `image_cache_mb` cannot — a developed picture whose preview exceeds the
/// in-memory budget is never held in memory; without this disk page every hover pays the engine
/// launch again (~fraction of a second to 1 s). Disk, not memory; untouched until used.
pub const DEFAULT_IMAGE_DISK_CACHE_MB: u32 = 512;
pub const MAX_IMAGE_DISK_CACHE_MB: u32 = 131072;
/// General disk cache budget, megabytes (`128`, max `131072`). UNIT: MB. Oldest-written folder
/// (mtime; `src/ui/preview_window/subtitle_files.rs::trim_folder`, `general_folder`) holding
/// film-subtitle extractions (`<film-key>/sub<i>.<ext>` + `fonts/`) and the audio-track memo files
/// (`audio-track-<hash>`, `src/readers/audio_track/disk.rs`); one budget for both.
/// WHY cache subtitles: embedded-subtitle hovers otherwise stream the whole container before
/// the first frame; measured on a 1.4 GB MKV: 1 423 MB / 14 904 ms with embedded filter vs
/// 492 ms / 41 MB from a 30 KB extracted `.ass`; 128 MB holds thousands of such files. Nothing
/// is read from the folder until use.
pub const DEFAULT_GENERAL_DISK_CACHE_MB: u32 = 128;
pub const MAX_GENERAL_DISK_CACHE_MB: u32 = 131072;
/// Per-hover decode/read budget, gigabytes (`1.0`, min `0.25`, max `64.0`). UNIT: GB. Ceiling
/// handed to every reader before allocation: picture decode, document bytes, exported page,
/// theme.
/// CONTRACT: non-finite or `<= 0` falls back to `DEFAULT_DECODE_BUDGET_GB`, never "no limit"
/// (`sanitize_decode_budget_gb`); positive values below min clamp to `0.25`. A 70 MP image
/// decodes in ~0.25 GB, so normal hovers fit while decompression bombs answer no preview rather
/// than an OOM abort.
pub const DEFAULT_DECODE_BUDGET_GB: f32 = 1.0;
pub const MIN_DECODE_BUDGET_GB: f32 = 0.25;
pub const MAX_DECODE_BUDGET_GB: f32 = 64.0;
/// Shared memory budget for a pinned animation's frames, megabytes (`512`, min `64`, max
/// `8192`); tray `Performance → Memory → Animated Image`.
/// UNIT: MB. Ceiling on what is KEPT, not per-decode ask. One budget is split between the pin's
/// retained run (`src/ui/preview_window/media_data.rs::retained_room`) and the frame index walked
/// for GIF/APNG/WebP (`src/ui/preview_window/pin_index.rs`; index gets budget minus held frames,
/// player capped at half while index fills).
/// Frames held at pin size while they fit, else largest fitting size: budget affects sharpness,
/// never whether dragging works.
pub const DEFAULT_ANIMATED_WEBP_BUDGET_MB: u32 = 512;
pub const MIN_ANIMATED_WEBP_BUDGET_MB: u32 = 64;
pub const MAX_ANIMATED_WEBP_BUDGET_MB: u32 = 8192;
/// Budget for non-frame in-memory caches between hovers, megabytes (`128`, max `16384`); tray
/// `Performance → Memory → Others`.
/// UNIT: MB. One budget for the three caches that are not decoded bitmaps (`others_cache`):
/// parsed text documents (text + line index), archive listings (names walked), and the one PNG
/// the image converter develops for previews too large for the frame cache.
/// `0` = cache off (hold nothing), same as `image_cache_mb = 0`.
pub const DEFAULT_OTHERS_CACHE_MB: u32 = 128;
pub const MAX_OTHERS_CACHE_MB: u32 = 16384;
/// Tone-mapping curve for float/light-sample pictures (EXR, Radiance HDR, float textures);
/// default `Curve::Reinhard`.
/// UNIT: `Curve` in `src/readers/tone_map.rs` — `Off` = bare clamp (legacy), `Srgb` = sRGB
/// transfer only, `Reinhard` = `x/(1+x)` + transfer (near-unchanged for in-display values, no
/// clipping), `Aces` = filmic (darker shadows, more saturated).
pub const DEFAULT_HDR_TONE_MAP: Curve = Curve::Reinhard;
/// Exposure stops applied before the tone curve (`0.0`, clamp `-10.0..=10.0` via
/// `sanitize_hdr_exposure`). UNIT: stops (base-2 exponent: `linear * 2^exposure`, see
/// `src/readers/tone_map.rs`). `0` = picture as held.
pub const DEFAULT_HDR_EXPOSURE: f32 = 0.0;
pub const MIN_HDR_EXPOSURE: f32 = -10.0;
pub const MAX_HDR_EXPOSURE: f32 = 10.0;
/// Default Office page engine: `OfficeEngine::MicrosoftOffice` (application owning the format;
/// LibreOffice fallback for families with no app; see `office_formats::page_engine`).
pub const DEFAULT_OFFICE_ENGINE: OfficeEngine = OfficeEngine::MicrosoftOffice;
/// Default Office fallback: `OfficeFallback::Best` — walks Microsoft Office, LibreOffice,
/// ONLYOFFICE, WordCraft, GridCraft, DeckCraft, skipping unavailable engines
/// (`office_formats::engine_chain`).
pub const DEFAULT_OFFICE_FALLBACK: OfficeFallback = OfficeFallback::Best;
/// Default video engine: `VideoEngine::Best`. Best = mpv if installed; else `Hybrid` rule
/// (media engine for small films, FFmpeg's player for large) and media engine alone without
/// FFmpeg (`src/ui/preview_window/video_hw.rs::resolve_video_engine`).
pub const DEFAULT_VIDEO_ENGINE: VideoEngine = VideoEngine::Best;
/// Whether an explicitly chosen video engine that cannot play a file falls through to other
/// engines (`true`): a film no media-engine decoder reaches still plays.
pub const DEFAULT_VIDEO_ENGINE_FALLBACK: bool = true;
/// Chosen `mpv.exe` path (`""` = none) from tray `Engine → Video Engine → MPV`.
/// Empty => first install `codecs::mpv_installs` returns; a chosen path that is no longer a file
/// also falls back to the first install (`codecs::resolve_mpv`). Shares the path-setting shape
/// with the other engine paths below, not unique.
pub const DEFAULT_MPV_PATH: &str = "";
/// Chosen FFmpeg install path (`""` = none) from tray `Engine → Video Engine → FFmpeg`.
/// Picked file may be `ffmpeg.exe`, `ffplay.exe` or `ffprobe.exe` (or a folder); programs are
/// resolved by name in that folder (`codecs::ffmpeg_named_program`), the player is `ffplay.exe`
/// (`codecs::resolve_ffmpeg`, `codecs::ffmpeg_installation_of`); empty => first install
/// `codecs::ffmpeg_installs`.
pub const DEFAULT_FFMPEG_PATH: &str = "";
/// Chosen `f3d.exe` path for models (`""` = none); first installation found otherwise
/// (`f3d_render::program`).
pub const DEFAULT_F3D_PATH: &str = "";
/// Chosen `soffice.exe` path for Office conversion (`""` = none); first installation found
/// otherwise (`libreoffice_render::program`).
pub const DEFAULT_LIBREOFFICE_PATH: &str = "";
/// Chosen `docbuilder.exe` path for ONLYOFFICE conversion (`""` = none); falls back to
/// `cli_office_render::program(OfficeEngine::OnlyOffice)`.
pub const DEFAULT_ONLYOFFICE_PATH: &str = "";
/// Chosen `wordcraft-cli.exe` path (`""` = none); falls back to
/// `cli_office_render::program(OfficeEngine::WordCraft)`.
pub const DEFAULT_WORDCRAFT_PATH: &str = "";
/// Chosen `gridcraft-cli.exe` path (`""` = none); falls back to
/// `cli_office_render::program(OfficeEngine::GridCraft)`.
pub const DEFAULT_GRID_CRAFT_PATH: &str = "";
/// Chosen `deckcraft-cli.exe` path (`""` = none); falls back to
/// `cli_office_render::program(OfficeEngine::DeckCraft)`.
pub const DEFAULT_DECK_CRAFT_PATH: &str = "";
/// Whether a film's subtitle tracks are probed and extracted (`false`).
/// Off: hover reads only the film header; film plays without subtitles instead of paying an
/// extraction per launch (see `src/ui/preview_window/subtitle_files.rs` and
/// `src/ui/preview_window/video_probe.rs`).
pub const DEFAULT_VIDEO_SUBTITLES: bool = false;
/// Total-pixel threshold above which `VideoEngine::Hybrid` hands a film to FFmpeg's player:
/// `3_200_000` (strictly `>` total pixels; between 1080p `2_073_600` and 1440p `3_686_400` — so
/// 1080p stays on the media engine, 1440p is handed over; unmeasured pixels are handed over
/// too). UNIT: total pixels (width * height), not an axis
/// (`video_hw::resolve_video_engine`).
pub const VIDEO_FFMPEG_ABOVE_PIXELS: u64 = 3_200_000;
/// Upper clamp for an engine TTL in seconds (`86400` = 1 day); beyond this `indefinitely` says
/// it better (`sanitize_engine_idle_secs`).
pub const MAX_OFFICE_ENGINE_IDLE_SECS: u64 = 86_400;
/// Default away timer, seconds (`60`): time without hover/preview/pin activity before an
/// `EngineIdle::Away` engine is let go. UNIT: s. A minute lets a quick app switch and return
/// avoid paying a restart (`app::afk`).
pub const DEFAULT_AFK_TIMER_SECS: u64 = 60;
/// Upper clamp for hand-edited `afk_timer_seconds` (`86400` = 1 day, same bound as engine TTLs).
/// `0` is kept: lets engines go as soon as the activity clock starts (`sanitize_afk_timer_secs`).
pub const MAX_AFK_TIMER_SECS: u64 = 86_400;
/// Default external-converter give-up bound, seconds (`60`). UNIT: s.
/// WHY: a converter that cannot read a file may spin rather than fail; ordinary conversions
/// finish well under this. One bound for all converters — LibreOffice, Office CLI engines,
/// Microsoft Office worker, ImageMagick, PeaZip, Calibre. Hand-edited `config.ini` only, no tray
/// row (`engine_give_up_seconds`).
pub const DEFAULT_ENGINE_GIVE_UP_SECS: u64 = 60;
/// Lower clamp for hand-edited `engine_give_up_seconds`: `1` s (`0` would end a conversion at
/// start).
pub const MIN_ENGINE_GIVE_UP_SECS: u64 = 1;
/// Upper clamp for hand-edited `engine_give_up_seconds`: `3600` s (1 hour).
pub const MAX_ENGINE_GIVE_UP_SECS: u64 = 3_600;
/// Clamp `engine_give_up_seconds` to `MIN_ENGINE_GIVE_UP_SECS..=MAX_ENGINE_GIVE_UP_SECS`
/// (`1..=3600`).
pub fn sanitize_engine_give_up_secs(seconds: u64) -> u64 {
    seconds.clamp(MIN_ENGINE_GIVE_UP_SECS, MAX_ENGINE_GIVE_UP_SECS)
}
/// Current converter give-up bound as `Duration`, read from `CONFIG` and clamped
/// (`sanitize_engine_give_up_secs`); lock failure -> `DEFAULT_ENGINE_GIVE_UP_SECS`.
pub fn engine_give_up() -> std::time::Duration {
    let seconds = crate::CONFIG
        .lock()
        .map(|config| sanitize_engine_give_up_secs(config.engine_give_up_seconds))
        .unwrap_or(DEFAULT_ENGINE_GIVE_UP_SECS);
    std::time::Duration::from_secs(seconds)
}

/// Whether the away timer also flushes app memory caches (`true`); tray `Performance → Memory →
/// Respect Away Timer`.
/// On: after the away timeout, decoded frames/caches and `Away` engines are released (memory not
/// held for an absent user). Off: timer bounds engines only; caches obey `Memory` budgets alone
/// (`app::away_flush`, `others_cache::flush`).
pub const DEFAULT_RESPECT_AWAY_TIMER: bool = true;

pub fn sanitize_webp_playback_fps(value: u32) -> u32 {
    match value {
        0 => DEFAULT_WEBP_PLAYBACK_FPS,
        1..=MAX_WEBP_PLAYBACK_FPS => value,
        _ => MAX_WEBP_PLAYBACK_FPS,
    }
}

/// Clamp `animated_fps_max` to `1..=MAX_ANIMATED_FPS_MAX`; `1` is valid (one frame per second),
/// values above the ceiling are reduced to it.
pub fn sanitize_animated_fps_max(value: u32) -> u32 {
    value.clamp(1, MAX_ANIMATED_FPS_MAX)
}

/// Clamp `image_cache_mb` to `0..=MAX_IMAGE_CACHE_MB`; `0` is a disabled cache (every preview
/// decoded again), not corrected to a minimum.
pub fn sanitize_image_cache_mb(value: u32) -> u32 {
    value.min(MAX_IMAGE_CACHE_MB)
}

/// Clamp `others_cache_mb` to `0..=MAX_OTHERS_CACHE_MB`; `0` switches the cache off, same as
/// `image_cache_mb`.
pub fn sanitize_others_cache_mb(value: u32) -> u32 {
    value.min(MAX_OTHERS_CACHE_MB)
}

/// Current `Others` cache budget in bytes (`megabytes * 1024 * 1024`), read from `CONFIG` each
/// call (not captured), so an `others_cache_mb` edit applies next hover; fallback
/// `DEFAULT_OTHERS_CACHE_MB`. Same re-read rule as `animated_webp_budget_bytes` and
/// `src/ui/preview_window/image_cache.rs::image_cache_limit_bytes`.
pub fn others_cache_limit_bytes() -> usize {
    let megabytes = crate::CONFIG
        .lock()
        .map(|config| sanitize_others_cache_mb(config.others_cache_mb))
        .unwrap_or(DEFAULT_OTHERS_CACHE_MB);

    megabytes as usize * 1024 * 1024
}

/// Clamp `tick_ms` to `MIN_TICK_MS..=MAX_TICK_MS` (`8..=1000`); both bounds applied.
pub fn sanitize_tick_ms(value: u64) -> u64 {
    value.clamp(MIN_TICK_MS, MAX_TICK_MS)
}

/// Trim a picked program path for all eight `*_path` keys (`mpv`, `ffmpeg`, `f3d`,
/// `libreoffice`, `onlyoffice`, `wordcraft`, `gridcraft`, `deckcraft`; see
/// `src/config/config/ini_mapping.rs`).
/// Empty stays empty = no pick, meaning each engine's first detected install (resolvers:
/// `codecs::resolve_mpv`, `codecs::resolve_ffmpeg`, `f3d_render::program`,
/// `libreoffice_render::program`, `cli_office_render::program`).
pub fn sanitize_program_path(value: &str) -> String {
    value.trim().to_string()
}

/// Clamp `document_cache_mb` to `0..=MAX_DOCUMENT_CACHE_MB`; `0` keeps no pages between hovers
/// (a document is still drawn for the hover that asks).
pub fn sanitize_document_cache_mb(value: u32) -> u32 {
    value.min(MAX_DOCUMENT_CACHE_MB)
}

/// Clamp `image_disk_cache_mb` to `0..=MAX_IMAGE_DISK_CACHE_MB`; `0` keeps no developed PNGs
/// between hovers (the picture is still developed for the current hover).
pub fn sanitize_image_disk_cache_mb(value: u32) -> u32 {
    value.min(MAX_IMAGE_DISK_CACHE_MB)
}

/// Clamp `general_disk_cache_mb` to `0..=MAX_GENERAL_DISK_CACHE_MB`; `0` keeps nothing, and
/// subtitle extraction is skipped entirely so embedded-subtitle films play without subtitles
/// (`subtitle_files`); the audio-track disk memo shares the budget
/// (`src/readers/audio_track/disk.rs`).
pub fn sanitize_general_disk_cache_mb(value: u32) -> u32 {
    value.min(MAX_GENERAL_DISK_CACHE_MB)
}

/// Clamp `text_font_scale_percent`: `0` -> `DEFAULT_TEXT_FONT_SCALE_PERCENT` (`125`); else
/// `1..=1000` kept as written (not rounded to tray steps). Unparsable config text is ignored by
/// `parse_text_font_scale`/`src/config/config/ini_mapping.rs`.
pub fn sanitize_text_font_scale_percent(value: u32) -> u32 {
    if value == 0 {
        DEFAULT_TEXT_FONT_SCALE_PERCENT
    } else {
        value.clamp(MIN_TEXT_FONT_SCALE_PERCENT, MAX_TEXT_FONT_SCALE_PERCENT)
    }
}

/// Clamp `ttc_face` to `DEFAULT_TTC_FACE..=MAX_TTC_FACE` (`1..=10`). Faces are 1-based; `0`
/// (deleted/old key) -> first face, above 10 -> last face. Hand-edited Advanced key, no tray
/// menu.
pub fn sanitize_ttc_face(value: u32) -> u32 {
    value.clamp(DEFAULT_TTC_FACE, MAX_TTC_FACE)
}

/// Clamp `text_scroll_far_edge_grace_pixels` to `0.0..=MAX_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS`
/// (`1000.0`); non-finite -> `DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS` (`40.0`).
/// UNIT: logical pixels at display DPI. `0` is valid: pointer region ends at preview edge
/// (pre-grace behavior).
pub fn sanitize_text_scroll_far_edge_grace_pixels(value: f32) -> f32 {
    if value.is_finite() {
        value.clamp(0.0, MAX_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS)
    } else {
        DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS
    }
}

/// Clamp `spinner_delay_ms` to `0..=MAX_SPINNER_DELAY_MS`; `0` is valid (spinner with the load);
/// only values past the ceiling are corrected.
pub fn sanitize_spinner_delay_ms(value: u64) -> u64 {
    value.min(MAX_SPINNER_DELAY_MS)
}

/// Clamp `pin_zoom_bounce_ms` to `0..=MAX_PIN_ZOOM_BOUNCE_MS`; `0` disables the return swing
/// (valid).
pub fn sanitize_pin_zoom_bounce_ms(value: u64) -> u64 {
    value.min(MAX_PIN_ZOOM_BOUNCE_MS)
}

/// Clamp `pin_zoom_bounce_speed_ms` to `0..=MAX_PIN_ZOOM_BOUNCE_SPEED_MS`; `0` disables the
/// overshoot phase.
pub fn sanitize_pin_zoom_bounce_speed_ms(value: u64) -> u64 {
    value.min(MAX_PIN_ZOOM_BOUNCE_SPEED_MS)
}

/// Sanitize `pin_zoom_bounce_power`: non-finite or negative -> `0.0`; values `> 1.0` are read as
/// percent (`value / 100.0`, e.g. `5` -> `0.05`); then clamp to `0.0..=1.0`.
/// UNIT: fraction of pan offset (`src/config/config/tests/settings.rs`).
pub fn sanitize_pin_zoom_bounce_power(value: f32) -> f32 {
    if !value.is_finite() || value < 0.0 {
        return 0.0;
    }
    let factor = if value > 1.0 { value / 100.0 } else { value };
    factor.clamp(MIN_PIN_ZOOM_BOUNCE_POWER, MAX_PIN_ZOOM_BOUNCE_POWER)
}

/// Sanitize `audio_mark_offset_y`: non-finite -> `DEFAULT_AUDIO_MARK_OFFSET_Y` (`0.0`); else
/// clamp to `MIN_AUDIO_MARK_OFFSET_Y..=MAX_AUDIO_MARK_OFFSET_Y` (`-100.0..=100.0` logical px).
pub fn sanitize_audio_mark_offset_y(value: f32) -> f32 {
    if !value.is_finite() {
        DEFAULT_AUDIO_MARK_OFFSET_Y
    } else {
        value.clamp(MIN_AUDIO_MARK_OFFSET_Y, MAX_AUDIO_MARK_OFFSET_Y)
    }
}

/// Sanitize `decode_budget_gb`: non-finite or `<= 0.0` -> `DEFAULT_DECODE_BUDGET_GB` (`1.0`),
/// never "no limit"; otherwise clamp to `MIN_DECODE_BUDGET_GB..=MAX_DECODE_BUDGET_GB`
/// (`0.25..=64.0`).
pub fn sanitize_decode_budget_gb(value: f32) -> f32 {
    if !value.is_finite() || value <= 0.0 {
        DEFAULT_DECODE_BUDGET_GB
    } else {
        value.clamp(MIN_DECODE_BUDGET_GB, MAX_DECODE_BUDGET_GB)
    }
}

/// Sanitize `animated_webp_budget_mb`: `0` -> `DEFAULT_ANIMATED_WEBP_BUDGET_MB` (`512`, so zero
/// never means "cannot drag"); else clamp to
/// `MIN_ANIMATED_WEBP_BUDGET_MB..=MAX_ANIMATED_WEBP_BUDGET_MB` (`64..=8192`).
pub fn sanitize_animated_webp_budget_mb(value: u32) -> u32 {
    if value == 0 {
        DEFAULT_ANIMATED_WEBP_BUDGET_MB
    } else {
        value.clamp(MIN_ANIMATED_WEBP_BUDGET_MB, MAX_ANIMATED_WEBP_BUDGET_MB)
    }
}

/// Current animation frame budget in bytes (`megabytes * 1024 * 1024`), read from `CONFIG` each
/// call; an edit applies to the next pin without restart; fallback
/// `DEFAULT_ANIMATED_WEBP_BUDGET_MB`.
pub fn animated_webp_budget_bytes() -> usize {
    let megabytes = crate::CONFIG
        .lock()
        .map(|config| sanitize_animated_webp_budget_mb(config.animated_webp_budget_mb))
        .unwrap_or(DEFAULT_ANIMATED_WEBP_BUDGET_MB);

    megabytes as usize * 1024 * 1024
}

/// Sanitize `hdr_exposure`: non-finite -> `DEFAULT_HDR_EXPOSURE` (`0.0`); else clamp to
/// `MIN_HDR_EXPOSURE..=MAX_HDR_EXPOSURE` (`-10.0..=10.0`).
/// WHY clamp: exposure is a base-2 exponent (`2^stops`, `src/readers/tone_map.rs`), so a huge value
/// overflows to infinity.
pub fn sanitize_hdr_exposure(value: f32) -> f32 {
    if !value.is_finite() {
        return DEFAULT_HDR_EXPOSURE;
    }

    value.clamp(MIN_HDR_EXPOSURE, MAX_HDR_EXPOSURE)
}

/// Current decode budget in bytes: `gigabytes * 1024^3` (computed via `f64`, cast to `u64`),
/// read from `CONFIG` each call so edits apply next hover; fallback
/// `DEFAULT_DECODE_BUDGET_GB`.
pub fn decode_budget_bytes() -> u64 {
    let gigabytes = crate::CONFIG
        .lock()
        .map(|config| sanitize_decode_budget_gb(config.decode_budget_gb))
        .unwrap_or(DEFAULT_DECODE_BUDGET_GB);

    (f64::from(gigabytes) * 1024.0 * 1024.0 * 1024.0) as u64
}

/// `image::Limits` for decoders: unlimited dimensions, `max_alloc = decode_budget_bytes()`.
/// Every hover decoder and every decoder of rendered output is handed these, so no decode
/// reaches the allocator without a budget.
pub fn image_decode_limits() -> image::Limits {
    let mut limits = image::Limits::no_limits();
    limits.max_alloc = Some(decode_budget_bytes());
    limits
}

/// `Some(bytes)` (`width * height * bytes_per_pixel`, computed in `u64` so a huge frame cannot
/// wrap a `u32`) when it is `<= decode_budget_bytes()`, else `None`.
/// Used where a reader allocates a canvas itself instead of using `image::Limits`: animated
/// GIF/APNG/WebP frames (`src/ui/preview_window/animated.rs`, `pin_index.rs`),
/// `src/readers/dds_image.rs`, `psd_image.rs`, `jxl_image.rs`, `webp_image.rs`,
/// `heif_sequence.rs`, `eps_image.rs`, `metafile_image.rs`, `wic_image.rs`, and
/// `src/ui/preview_window/pixels.rs` compositing.
/// Shape itself is unbounded (70 MP illustrations are ordinary), so the budget caps decode, not
/// dimensions.
pub fn frame_bytes_within_budget(width: u32, height: u32, bytes_per_pixel: u64) -> Option<usize> {
    let bytes = width as u64 * height as u64 * bytes_per_pixel;
    (bytes <= decode_budget_bytes()).then_some(bytes as usize)
}

/// Read whole file bytes when within `decode_budget_bytes()`, else `None` (no preview).
/// Checks `fs::metadata` length first (oversized files cost no read), then opens and reads
/// `take(budget + 1)` and rechecks length, because a file can grow between the two questions.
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

/// Clamp `audio_scale_percent`: `0` -> `DEFAULT_AUDIO_SCALE_PERCENT` (`10`); else `1..=100`
/// clamped. UNIT: percent of display room; > `100` becomes the whole display (a card cannot
/// exceed the room); values between are honoured as written.
pub(super) fn sanitize_audio_scale_percent(value: u32) -> u32 {
    if value == 0 {
        DEFAULT_AUDIO_SCALE_PERCENT
    } else {
        value.clamp(MIN_AUDIO_SCALE_PERCENT, MAX_AUDIO_SCALE_PERCENT)
    }
}
