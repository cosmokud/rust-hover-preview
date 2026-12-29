//! The configuration itself: every field a `config.ini` can hold, and the values a
//! configuration that has just been made starts at.

use crate::formats::lists;
use crate::readers::tone_map::Curve;
use std::path::Path;

use super::defaults::{
    DEFAULT_AFK_TIMER_SECS, DEFAULT_ANIMATED_FPS_MAX, DEFAULT_ANIMATED_SCALE_PERCENT,
    DEFAULT_ANIMATED_WEBP_BUDGET_MB, DEFAULT_ARKE_PREVIEWS, DEFAULT_AUDIO_MARK_OFFSET_Y,
    DEFAULT_AUDIO_VOLUME, DEFAULT_BROWSE_DIALOG_PREVIEW_ENABLED, DEFAULT_CHECK_FOR_UPDATES,
    DEFAULT_CUSTOM_PREVIEW_ENABLED, DEFAULT_DECK_CRAFT_PATH, DEFAULT_DECODE_BUDGET_GB,
    DEFAULT_DOCUMENT_CACHE_MB, DEFAULT_ELEVATE_HAND_OFFS, DEFAULT_ENGINE_GIVE_UP_SECS,
    DEFAULT_EVERYTHING_PREVIEWS, DEFAULT_F3D_PATH, DEFAULT_FFMPEG_PATH,
    DEFAULT_GENERAL_DISK_CACHE_MB, DEFAULT_GPUI_APP_PREVIEWS, DEFAULT_GRID_CRAFT_PATH,
    DEFAULT_HDR_EXPOSURE, DEFAULT_HDR_TONE_MAP, DEFAULT_HOVER_DELAY_MS, DEFAULT_IMAGE_CACHE_MB,
    DEFAULT_IMAGE_DISK_CACHE_MB, DEFAULT_LANGUAGE, DEFAULT_LIBREOFFICE_PATH, DEFAULT_METADATA_C2PA,
    DEFAULT_METADATA_EXIF, DEFAULT_METADATA_ICC, DEFAULT_METADATA_IPTC,
    DEFAULT_METADATA_MAKER_NOTES, DEFAULT_METADATA_XMP, DEFAULT_MPV_PATH,
    DEFAULT_NORMALIZE_VIDEO_VOLUME, DEFAULT_NORMALIZE_VOLUME, DEFAULT_OFFICE_ENGINE,
    DEFAULT_OFFICE_FALLBACK, DEFAULT_ONLYOFFICE_PATH, DEFAULT_OTHERS_CACHE_MB,
    DEFAULT_PDF_AUTOFOCUS, DEFAULT_PDF_FULL_MODE, DEFAULT_PIN_ZOOM_BOUNCE_GATE,
    DEFAULT_PIN_ZOOM_BOUNCE_MS, DEFAULT_PIN_ZOOM_BOUNCE_POWER, DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS,
    DEFAULT_PREVIEW_SCALE_PERCENT, DEFAULT_Q_DIR_PREVIEWS, DEFAULT_REMEMBER_AUDIO_VOLUME,
    DEFAULT_REMEMBER_VIDEO_VOLUME, DEFAULT_RENDER_HTML, DEFAULT_RESPECT_AWAY_TIMER,
    DEFAULT_RUN_AS_ADMINISTRATOR, DEFAULT_RUSTYFILES_PREVIEWS, DEFAULT_SAME_FILE_REHOVER_DELAY_MS,
    DEFAULT_SETTLING_DELAY_MS, DEFAULT_SILENT_AUTO_UPDATE, DEFAULT_SOLO_PIN_MODE,
    DEFAULT_SPINNER_DELAY_MS, DEFAULT_TEXT_DONT_PREVIEW_SECRETS, DEFAULT_TEXT_FONT_SCALE_PERCENT,
    DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS, DEFAULT_TEXT_SHOW_EXTENSIONLESS, DEFAULT_TICK_MS,
    DEFAULT_TOGGLE_KEY, DEFAULT_TTC_FACE, DEFAULT_UPDATE_CHECK_HOURS, DEFAULT_VIDEO_ENGINE,
    DEFAULT_VIDEO_ENGINE_FALLBACK, DEFAULT_VIDEO_HW_ACCEL, DEFAULT_VIDEO_SCALE_PERCENT,
    DEFAULT_VIDEO_SUBTITLES, DEFAULT_VIDEO_VOLUME, DEFAULT_WEBP_PLAYBACK_FPS,
    DEFAULT_WORDCRAFT_PATH,
};
use super::setting_types::{
    AudioSeek, AvoidMode, BeatHz, EngineIdle, HoverChromeBar, HoverInfoMode, InfoPanelMode,
    InfoPanelPosition, MarkdownMode, OfficeEngine, OfficeFallback, PinEndOfFile, PinInfoMode,
    PinMinimizeTo, PinNavFileTypes, PinOutOfFocus, PinScalingMode, PinShortcutsMode, PreviewMode,
    PreviewScale, TextTheme, ToggleKeyTarget, TransparentBackground, TriggerKeyMode, VideoEngine,
    DEFAULT_AUDIO_LOOP, DEFAULT_AUDIO_SCALE, DEFAULT_AUDIO_SEEK, DEFAULT_AVOID_MODE,
    DEFAULT_BEAT_HZ, DEFAULT_BYPASS_PLACEMENT, DEFAULT_DDS_BACKGROUND, DEFAULT_DESIGN_BACKGROUND,
    DEFAULT_DESIGN_SCALE, DEFAULT_DOCUMENT_SCALE, DEFAULT_EBOOK_SCALE, DEFAULT_FOLLOW_CURSOR,
    DEFAULT_FONT_BACKGROUND, DEFAULT_FONT_SCALE, DEFAULT_HOVER_CHROME_BAR,
    DEFAULT_HOVER_CHROME_TRANSPARENCY, DEFAULT_HOVER_INFO_MODE,
    DEFAULT_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE, DEFAULT_HTML_BACKGROUND,
    DEFAULT_IMAGE_BACKGROUND, DEFAULT_INFO_PANEL_HORIZONTAL, DEFAULT_INFO_PANEL_POSITION,
    DEFAULT_INFO_PANEL_VERTICAL, DEFAULT_MODEL_SCALE, DEFAULT_PIN_ALWAYS_ON_TOP,
    DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW, DEFAULT_PIN_CTRL_RIGHT_CLICK_MENU,
    DEFAULT_PIN_DOUBLE_CLICK_CENTER, DEFAULT_PIN_DOUBLE_CLICK_RESET_SIZE, DEFAULT_PIN_INFO_MODE,
    DEFAULT_PIN_MINIMIZE_TO, DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS,
    DEFAULT_PIN_MODE_AUDIO_END_OF_FILE, DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN,
    DEFAULT_PIN_MODE_AUDIO_SEEK, DEFAULT_PIN_MODE_AUDIO_SHUFFLE, DEFAULT_PIN_MODE_IMAGE_SHUFFLE,
    DEFAULT_PIN_MODE_VIDEO_END_OF_FILE, DEFAULT_PIN_MODE_VIDEO_SHUFFLE, DEFAULT_PIN_NAV_AUDIO,
    DEFAULT_PIN_NAV_IMAGE, DEFAULT_PIN_NAV_OTHERS, DEFAULT_PIN_NAV_VIDEO, DEFAULT_PIN_OPEN_KEY,
    DEFAULT_PIN_OUT_OF_FOCUS, DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP,
    DEFAULT_PIN_PAUSE_AUDIO, DEFAULT_PIN_PAUSE_VIDEO, DEFAULT_PIN_SCALING_MODE,
    DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY, DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE,
    DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP, DEFAULT_PIN_SHORTCUTS_MODE,
    DEFAULT_PIN_SHORTCUTS_PRIORITIZE, DEFAULT_PIN_UPDATE_ENABLED, DEFAULT_PIN_UPDATE_MOVE_TO_TOP,
    DEFAULT_PIN_UPDATE_ON_HOVER, DEFAULT_PREVIEW_MODE, DEFAULT_TEXT_SCALE,
    DEFAULT_TOGGLE_KEY_TARGET, DEFAULT_TRIGGER_KEY_AFFECT_PIN_MODE, DEFAULT_VECTOR_BACKGROUND,
    DEFAULT_VECTOR_SCALE, DEFAULT_VIDEO_LOOP, DEFAULT_ZOOM_BACKGROUND,
};

#[derive(Debug, Clone)]
pub struct AppConfig {
    pub is_first_run: bool,
    pub run_at_startup: bool,
    /// Whether Windows starts this app as administrator when it starts it with Windows — the
    /// `System -> Run as Administrator` row, off where the app starts.
    ///
    /// It is a choice about the **machine** rather than about a preview: on, `Run at Startup`
    /// stops writing a `Run` value and registers a scheduled task that starts this copy with the
    /// highest run level (see `app::startup` and `app::task`), and it is that task's presence that
    /// the row's checkmark is drawn from. A file that asks for it without asking for
    /// `run_at_startup` asks for nothing yet: the choise is kept and nothing is written until
    /// something is actually to be started at a logon.
    pub run_as_administrator: bool,
    /// What this app does with the programs it hands a file over to while it is running elevated:
    /// `System -> Elevate Hand-Offs (Warning)`. Off, the Shell's own unelevated token starts them
    /// (see `app::hand_off`); on, they inherit this process's, which is what a user of a program
    /// that only works as an administrator needs (see `DEFAULT_ELEVATE_HAND_OFFS`).
    pub elevate_hand_offs: bool,
    /// Whether the app asks GitHub for a newer release on its own, at startup, on every opening
    /// of the menu and once per `update_check_hours` — on where the app starts, and the
    /// `System → Check for Updates` row is the switch (see `DEFAULT_CHECK_FOR_UPDATES`).
    pub check_for_updates: bool,
    /// Whether an update a check finds is put on without asking — off where the app starts, and
    /// the `System → Silent Auto-Update` row is the switch. It installs only while the app is idle,
    /// and what a check finds over a pin or an open menu is owed until it is (see
    /// `DEFAULT_SILENT_AUTO_UPDATE` and `updates::the_app_is_idle`).
    pub silent_auto_update: bool,
    /// How often the update checks may ask GitHub, in hours — one period for both switches; the
    /// `System → Check for Updates` row and its `Silent Auto-Update` are what they answer. See
    /// DEFAULT_UPDATE_CHECK_HOURS.
    pub update_check_hours: u64,
    pub hover_delay_ms: u64,
    /// The hover half of the toggle key's gate: the switch the toggle key flips when its
    /// `toggle_key_target` names the hover gate (or under a hover solo mode) and the one the
    /// tray's **Enable Preview** row turns where that is the switch in force (see
    /// `toggle_key_switch_is_on`). It stands *after* the mode: a hover is raised only where
    /// `preview_mode` allows one and this is on (see `hover_gate_allows`).
    pub preview_enabled: bool,
    /// What this run shows at all, before either gate under it is asked — both hovers and pins,
    /// hovers with promotion-only pins, only hovers, or only pins (see `PreviewMode`).
    pub preview_mode: PreviewMode,
    /// Whether a preview is made where a **browse dialog** is showing — the Common Item Dialog
    /// another program draws for itself (see the `Preview Settings → General → Enable in Browse
    /// Dialogs` row and `DEFAULT_BROWSE_DIALOG_PREVIEW_ENABLED`).
    ///
    /// Off, a dialog is no listing the app answers for and every road reads it as the window it was
    /// before the feature: the class predicates stay dialog classes, because a hook callback may take
    /// no lock, and the setting is published and read where a preview is decided instead (see
    /// `app::seam::BROWSE_DIALOG_PREVIEWS`).
    pub browse_dialog_preview_enabled: bool,
    /// Whether a preview is made where **voidtools Everything** is showing its results (see the
    /// `Preview Settings → General → Enable in Everything` row and `DEFAULT_EVERYTHING_PREVIEWS`).
    ///
    /// Off, Everything's result window is no listing the app answers for and every road reads it as
    /// the window it was before the feature: the class predicate stays Everything's own, because a
    /// hook callback may take no lock, and the setting is published and read where a preview is
    /// decided instead (see `app::seam::EVERYTHING_PREVIEWS`).
    pub everything_previews: bool,
    /// Whether a preview is made where **Q-Dir** is showing its panes (see the `Preview Settings →
    /// General → Enable in Q-Dir` row and `DEFAULT_Q_DIR_PREVIEWS`).
    ///
    /// Off, a Q-Dir frame is no listing the app answers for and every road reads it as the window it
    /// was before the feature: the class predicate stays Q-Dir's own, because a hook callback may take
    /// no lock, and the setting is published and read where a preview is decided instead (see
    /// `app::seam::Q_DIR_PREVIEWS`).
    pub q_dir_previews: bool,
    /// Whether a preview is made where **rustyfiles** is showing a folder (see the `Preview Settings →
    /// General → Enable in rustyfiles` row and `DEFAULT_RUSTYFILES_PREVIEWS`).
    ///
    /// Off, a rustyfiles window is no listing the app answers for and every road reads it as the
    /// window it was before the feature: the class predicate stays the GPUI class, because a hook
    /// callback may take no lock, and the setting is published and read where a preview is decided
    /// instead (see `app::seam::RUSTYFILES_PREVIEWS`).
    pub rustyfiles_previews: bool,
    /// Whether a preview is made where **Arke** is showing a folder (see the `Preview Settings →
    /// General → Enable in Arke` row and `DEFAULT_ARKE_PREVIEWS`).
    ///
    /// Off, an Arke window is no listing the app answers for and every road reads it as the window it
    /// was before the feature: the class predicate stays Arke's own, and the setting is published and
    /// read where a preview is decided instead (see `app::seam::ARKE_PREVIEWS`).
    pub arke_previews: bool,
    /// Whether a preview is made in **any other GPUI application** — the Zed editor and every other
    /// program drawn by the same framework (see the `Preview Settings → General → Enable in GPUI App`
    /// row and `DEFAULT_GPUI_APP_PREVIEWS`).
    ///
    /// Off where the app starts, because the class is every GPUI window's: on, the app tries the
    /// generic path-and-row reader in every GPUI window it finds, and a window that names no path
    /// answers nothing. It is published like the two above (see `app::seam::GPUI_APP_PREVIEWS`).
    pub gpui_app_previews: bool,
    /// The key that turns the gates on or off wherever it is pressed,
    /// by the same spellings the trigger and pin keys accept.
    pub toggle_key: String,
    /// What that key turns on and off: both gates, the hover gate, or the pin gate — a gate
    /// after the mode, flipped and kept until it is pressed again (see `ToggleKeyTarget`).
    pub toggle_key_target: ToggleKeyTarget,
    /// The modifier the trigger key watches, by name.
    pub trigger_key: String,
    /// What holding it does: stop previews, or allow them.
    pub trigger_key_mode: TriggerKeyMode,
    /// Whether the trigger key is watched at all. Off means previews behave as if
    /// no key were held, whatever the mode says.
    pub trigger_key_enabled: bool,
    /// Whether the trigger key reaches a pinned preview: on, holding the key brings the pin
    /// down with the previews it stops, and off — where the app starts — the key is not read
    /// while a preview is pinned, up or collapsed into its bubble, since a pin is a window the
    /// user put there rather than a hover for the key to hold back. It is the `Hold to Disable
    /// Preview` mode the setting speaks for; the reverse mode is left as it is (see the
    /// `Preview Mode → Trigger Key` submenu).
    pub trigger_key_affect_pin_mode: bool,
    /// The pin half of the toggle key's gate (the switch the toggle key flips where it names
    /// pins, and no tray row of its own): the pin
    /// key is watched only where `preview_mode` allows a pin and this is on (see
    /// `pin_gate_allows`).
    pub pin_enabled: bool,
    /// Whether a pinned window stays always on top of other windows.
    pub pin_always_on_top: bool,
    /// Whether `Always on Top` also reaches a detached window: off where the app starts, so a
    /// window of its own keeps the answer it was detached with until the row beneath `Enable`
    /// is ticked (see `DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW` and
    /// `Pin Mode → Always on Top → Shared Across Windows`).
    pub pin_always_on_top_affect_detached_window: bool,
    /// The key that pins the preview on screen, by name — the same spellings the
    /// trigger key accepts, since both are read by the same table.
    pub pin_key: String,
    /// What a pinned window's minimize button puts it away as: the round bubble left on the
    /// desktop where the window stood, or the app's own button in the taskbar. It is where a
    /// window goes rather than what it is, which is why it sits beside the pin's key rather than
    /// in the walk (see `PinMinimizeTo`).
    pub pin_minimize_to: PinMinimizeTo,
    /// Whether pin swaps keep the window's current bound or recompute size from scaling settings.
    pub pin_scaling_mode: PinScalingMode,
    /// Whether a double-click on a pin puts the window in the middle of the screen it stands on,
    /// its size untouched: a window that has been carried off to a corner is put back where a
    /// window is looked at rather than dragged back by hand. A window already in the middle is
    /// left where it is — and a window fitted to the screen is already there, a fit being the
    /// whole of the work area's height.
    pub pin_double_click_center: bool,
    /// Whether a double-click on a pin also puts the window back to the size the scaling settings
    /// ask for the kind it is showing, rather than keeping the size a hand dragged it to: the size
    /// a fresh take-up of the same file would have been given, at the share its kind's own setting
    /// names, so that a window pulled small comes back to the size a preview of that file is
    /// shown at — and one pulled wider than that comes back down to it. Off, a double-click is the
    /// move alone, which is what the switch beside this one is (see `pin_double_click_center`).
    pub pin_double_click_reset_size: bool,
    /// Whether a pin collapsed into its bubble holds the video it is playing where it is:
    /// on, a film is paused the moment the window becomes a bubble and started again at the
    /// second it was stopped at when the pin comes back up, and off, it plays on behind the
    /// bubble as it always did (see the `Pin Mode` submenu).
    pub pin_pause_video: bool,
    /// The same question about a sound, which is a switch of its own because the two are two
    /// different things to want quiet — a film a user wants to hear while the bubble is up,
    /// and a podcast they want left alone while the pin beside it is restored (see
    /// `pin_pause_video`).
    pub pin_pause_audio: bool,
    /// Whether a pin is shown another file while it is up: a file the pointer clicks, or one
    /// the keyboard selects, becomes the pin's own — shown in the box the pin already has
    /// rather than as a second preview beside it (see the `Pin Mode` submenu).
    ///
    /// It is a setting of its own rather than part of the pin, because a pin is also a window
    /// to read or work in — a text frame, a video being watched — and one that swapped its file
    /// out from under the hand every time a key crossed the folder would be a window nobody
    /// could read. Off, the pin keeps the file it was taken up on until it is closed.
    pub pin_update_enabled: bool,
    /// Whether that following includes the pointer's own hover, or only what the user asks for
    /// with a click or a key: on, the pin is shown whatever the pointer settles on, one file
    /// after another, the way a Quick Look window does; off, moving the pointer across a
    /// listing leaves the pin alone (see `pin_update_enabled`).
    pub pin_update_on_hover: bool,
    /// Whether an update also brings the pin in front of the windows it was behind: on, the file
    /// the user picks is shown in a window that is put at the top of its own band, without taking
    /// the keyboard from the listing; off, the pin stays exactly where the user's own clicks put it
    /// (see `pin_update_enabled`).
    pub pin_update_move_to_top: bool,
    /// What a walk anchored on a picture steps through (see `DEFAULT_PIN_NAV_IMAGE`).
    pub pin_nav_image: PinNavFileTypes,
    /// What a walk anchored on a video steps through (see `DEFAULT_PIN_NAV_VIDEO`).
    pub pin_nav_video: PinNavFileTypes,
    /// What a walk anchored on a sound steps through (see `DEFAULT_PIN_NAV_AUDIO`).
    pub pin_nav_audio: PinNavFileTypes,
    /// What a walk anchored on any other file steps through (see `DEFAULT_PIN_NAV_OTHERS`).
    pub pin_nav_others: PinNavFileTypes,
    /// Whether the pin's menu is asked for with `Ctrl`+right-click rather than with a plain
    /// right-click, which then navigates: off where the app starts, so a right-click is the menu
    /// (see `DEFAULT_PIN_CTRL_RIGHT_CLICK_MENU` and `Pin Mode -> QoL`).
    pub pin_ctrl_right_click_menu: bool,
    /// How much a pinned window's caption says after the file's name: nothing but the name, the
    /// standard set of facts, or the standard set and what more can be read of the file (see
    /// `DEFAULT_PIN_INFO_MODE` and `Information -> Verbosity -> Pin Mode`).
    pub pin_info_mode: PinInfoMode,
    /// How much a hovered preview's chrome bar says after the file's name: standard, verbose,
    /// or more verbose (see `DEFAULT_HOVER_INFO_MODE` and
    /// `Information -> Verbosity -> Hover Preview`).
    pub hover_info_mode: HoverInfoMode,
    /// What chrome a hovered preview wears: an opaque title bar above the preview, a translucent
    /// bar over it, an info panel beside or around it, or none (see `DEFAULT_HOVER_CHROME_BAR`
    /// and `Information -> Info Panel`).
    pub hover_chrome_bar: HoverChromeBar,
    /// Where the hover info panel is placed relative to the preview (see
    /// `DEFAULT_INFO_PANEL_POSITION` and `Information -> Info Panel -> Position`).
    pub hover_info_panel_position: InfoPanelPosition,
    /// How the hover info panel arranges its facts when it sits on the top or bottom of the
    /// preview (see `DEFAULT_INFO_PANEL_HORIZONTAL` and `Information -> Info Panel -> Columns`).
    pub hover_info_panel_horizontal: InfoPanelMode,
    /// How the hover info panel arranges its facts when it sits on the left or right of the
    /// preview (see `DEFAULT_INFO_PANEL_VERTICAL` and `Information -> Info Panel -> Columns`).
    pub hover_info_panel_vertical: InfoPanelMode,
    /// Whether the hover info panel persists in Pin Mode, staying beside the pinned preview and
    /// following its updates when it is on (see `DEFAULT_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE`
    /// and `Information -> Info Panel -> Persist in Pin Mode`). Off where the app starts.
    pub hover_info_panel_persist_in_pin_mode: bool,
    /// How see-through the translucent hover chrome bar is, `0` solid to `100` gone (see
    /// `DEFAULT_HOVER_CHROME_TRANSPARENCY`). Hand-edited in `config.ini`.
    pub hover_chrome_transparency: u32,
    /// What a pinned window does when it loses the focus it held: nothing by default, which
    /// leaves it standing where the user put it, or closing it as soon as focus moves elsewhere —
    /// Explorer's next item included (see `DEFAULT_PIN_OUT_OF_FOCUS` and
    /// `Pin Mode → Out of Focus`). Detached pins are never closed by it.
    pub pin_out_of_focus: PinOutOfFocus,
    /// Whether `Out of Focus → Close` also closes an `Always on Top` pin: off where the app
    /// starts, so an always-on-top pin is left standing unless the row beneath `Close` is
    /// ticked (see `DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP` and
    /// `Pin Mode → Out of Focus → Affect Always On Top`).
    pub pin_out_of_focus_affect_always_on_top: bool,
    /// Which windows the pin mode shortcut reaches beyond the focused pin: `Global`,
    /// `ExplorerOnly` or `InFocusOnly` (see `DEFAULT_PIN_SHORTCUTS_MODE` and
    /// `Pin Mode → Shortcuts`). The two older switches beside it are kept in step with this one.
    pub pin_shortcuts_mode: PinShortcutsMode,
    /// Whether the pin mode shortcut works globally rather than only while a supported listing is
    /// in the foreground: off where the app starts (see `DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE` and
    /// `Pin Mode → Shortcuts → Global Mode`).
    pub pin_shortcuts_global_mode: bool,
    /// Whether `Explorer Only` is the pin shortcut's mode: off where the app starts, now that
    /// `In-Focus Only` is the default, so the pin key answers an unfocused pin only while
    /// Explorer or another supported listing is in front (see
    /// `DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY` and `Pin Mode → Shortcuts → Explorer Only`).
    pub pin_shortcuts_explorer_only: bool,
    /// Whether the pin shortcut's mode (`Global Mode`, `Explorer Only` or `In-Focus Only`)
    /// also answers an `Always on Top` pin that does not hold the keyboard: on where the app
    /// starts, so an always-on-top pin is answered like any other pin unless the row beneath the
    /// mode is unticked (see `DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP` and
    /// `Pin Mode → Shortcuts → Affect Always On Top`).
    pub pin_shortcuts_global_mode_affect_always_on_top: bool,
    /// Whether the pin mode shortcut wins over a conflicting Space shortcut of the file on screen
    /// (a video's pause, a sound's hold, a document's scroll): off where the app starts, so the
    /// file's own shortcut stays in charge (see `DEFAULT_PIN_SHORTCUTS_PRIORITIZE` and
    /// `Pin Mode → Shortcuts → Prioritize Shortcuts`).
    pub pin_shortcuts_prioritize: bool,
    /// The key that opens the file a focused pin shows in its default app: `Enter` where the app
    /// starts, by the same spellings the pin key accepts (see `DEFAULT_PIN_OPEN_KEY`).
    pub pin_open_key: String,
    pub follow_cursor: bool,
    pub bypass_placement: bool,
    /// How far a preview is placed clear of the item it is about, so the file the
    /// pointer is on or the keyboard is focused on stays readable while its preview is
    /// up. `Filename` by default, and it is the name that makes it so: the name of the
    /// file being previewed is part of what the preview is about, and a preview that
    /// covers it hides the one thing the pointer's item says, while the columns a row
    /// writes beside the name are not the file's own. What is kept off is the name
    /// where it is drawn rather than the column it sits in, so a short name leaves the
    /// rest of its column to be covered; `FilenameColumn` keeps previews off the whole
    /// of that column, `Details` off the columns beside it as well, and `Off` puts them
    /// back where the position modes alone would have them.
    pub avoid_mode: AvoidMode,
    /// How long the same file waits before a preview of it is put up again, in
    /// milliseconds: what keeps a pointer that crosses a file it has just left from
    /// putting the preview back up on its way past (see
    /// `DEFAULT_SAME_FILE_REHOVER_DELAY_MS`).
    pub same_file_rehover_delay_ms: u64,
    /// How long the pointer must be still before a preview is put up for what it is on,
    /// in milliseconds: what keeps a pointer crossing a list from answering every file it
    /// passes on its way (see `DEFAULT_SETTLING_DELAY_MS`).
    pub settling_delay_ms: u64,
    /// Whether the keyboard driving Explorer holds a parked pointer back rather than
    /// sharing the screen with it: with this on, the file under a pointer that has not
    /// been moved since a key press does not preview of its own — a key pressed onto an
    /// item with no preview to give reads exactly as one pressed onto an item that has a
    /// preview — until the pointer takes its turn back with a move or a wheel, or a
    /// folder change hands it over. It is on where the app starts; switched off, the
    /// pointer's own hover raises a preview whenever a file is under it, whatever the
    /// keyboard is doing, and a key pressed onto an item with no preview to give leaves
    /// that hover standing (see `explorer_hook`).
    pub prioritize_keyboard: bool,
    /// How often the app looks at the pointer's world while Explorer has focus, in
    /// milliseconds (see `DEFAULT_TICK_MS`).
    ///
    /// The one timing that is about the app rather than about a hover: it is the loop's
    /// own tick, so it sets how soon a move is answered, how soon the file under a
    /// parked pointer is read again, and — with them — what the app costs while a folder
    /// window is in front. Every look is a crossing into Explorer, which is why a tick
    /// of nothing is not offered and a very small one is clamped rather than honoured.
    /// What does not move with it: the keyboard's own probe, which keeps its rate (see
    /// `explorer_hook`), and the folder, display and state checks, which are
    /// amortizations of expensive enumerations with clocks of their own.
    pub tick_ms: u64,
    /// How long a hover's load may run before the waiting spinner is put up for it,
    /// in milliseconds. `0` puts it up with the load.
    ///
    /// The one spinner timing there is: every kind of preview is answered by it — a
    /// decode, a page Office is rendering, a browser that has to start — so what the
    /// number says is the one thing it means, how long a wait is given before it is
    /// shown as one.
    pub spinner_delay_ms: u64,
    /// How long the image inside a pinned window takes to swing back to its place once a zoom out has
    /// brought the picture within a notch of the fit, in milliseconds.
    pub pin_zoom_bounce_ms: u64,
    /// Whether the subtle bounce past center is enabled after the image moves home.
    pub pin_zoom_bounce_gate: bool,
    /// How fast the image snaps back to the correct position after bouncing, in milliseconds.
    pub pin_zoom_bounce_speed_ms: u64,
    /// How far the bounce drifts past the correct position, as a fraction of the pan offset.
    pub pin_zoom_bounce_power: f32,
    /// Vertical pixel alignment offset for the audio preview mark beside the filename.
    pub audio_mark_offset_y: f32,
    pub webp_playback_fps: u32,
    /// The top a pinned animation's FPS slider opens at: 1 frame a second at the bottom of
    /// it, the file's own pace where it is drawn, and this at the top (see `PinFps`).
    pub animated_fps_max: u32,
    /// Memory the decoded-image cache may hold, in megabytes. `0` switches the
    /// cache off, so every preview is decoded again.
    pub image_cache_mb: u32,
    /// What the caches that are not stacks of decoded frames may hold between hovers, in
    /// megabytes — the tray's `Performance → Memory → Others`.
    ///
    /// A parsed text document, an archive's listing and the one picture the image converter
    /// develops for a preview larger than the frame cache are three kinds of thing the frame budget
    /// beside it cannot see, and they are the three a sweep of a folder leaves behind. What is held
    /// is measured in bytes — the document's text and its line index, an entry's name, the PNG the
    /// engine wrote — and given back least recently used first until the whole of it fits, so the
    /// number the row offers is one a user can compare against Task Manager. `0` holds nothing
    /// between hovers, which is the same answer `image_cache_mb = 0` gives for frames.
    pub others_cache_mb: u32,
    /// The backdrop a picture is drawn over — and every other preview that is not a
    /// document: a PDF page, a painted text frame, a page Office rendered.
    pub image_background: TransparentBackground,
    /// Whether EXIF is applied to a picture and shown on its details card. On by default,
    /// because orientation is EXIF's and a picture stored sideways is drawn sideways
    /// without it (see `formats::metadata`).
    pub metadata_exif: bool,
    /// Whether IPTC is shown on the details card. It is editorial text, not a pixel.
    pub metadata_iptc: bool,
    /// Whether XMP is shown on the details card, and its orientation used where EXIF is off.
    pub metadata_xmp: bool,
    /// Whether a C2PA provenance box is noticed and shown.
    pub metadata_c2pa: bool,
    /// Whether the embedded ICC profile is applied to the picture's colours.
    pub metadata_icc: bool,
    /// Whether the camera maker's notes are summarized on the details card.
    pub metadata_maker_notes: bool,
    /// The backdrop the band beside a zoomed picture is filled with.
    ///
    /// A setting of its own for the reason the one above is not: what stands behind a
    /// picture nobody has touched is the file's own business — a photograph's transparency
    /// is the photograph's — while the band a hand has carried the picture off its window
    /// is the window's, the frame around a picture rather than a page behind one. It is
    /// read for that band and nothing else, so a hover and a pin at the size of its window
    /// are composited over the backdrop the file's kind asks for exactly as they always
    /// were (see `zoom_background` and `sanitize_zoom_background`).
    pub zoom_background: TransparentBackground,
    /// The backdrop a font specimen is drawn over.
    ///
    /// A setting of its own for the reason the one above is: a specimen is a page with text
    /// on it rather than a picture that carries transparency of its own, and what stands
    /// behind the glyphs is the page's business. The transparent one is the case with a rule
    /// of its own — there is no colour of text that reads over whatever the desktop happens
    /// to be — so the glyphs there are drawn light with a soft dark shadow behind them (see
    /// `webview_preview::font_page`).
    pub font_background: TransparentBackground,
    /// The backdrop a `.dds` texture is drawn over.
    ///
    /// A setting of its own for a reason of the format's rather than of the picture's: a
    /// texture's alpha channel is very often not alpha at all — a mask, a height, the
    /// roughness of a material, or a channel a tool never touched and left at zero — so a
    /// texture is the one kind of picture whose transparency says least about what is
    /// behind it, and the one kind a reader may want composited differently from a
    /// photograph (see `dds_image`). For the same reason the two backdrops that show what
    /// stands behind a preview are not offered for a texture at all — the menu lists the
    /// two that are a page, black and white — and a file that names one of the other two
    /// is read as the one this setting starts at (see `sanitize_dds_background`).
    pub dds_background: TransparentBackground,
    /// The backdrop a design document is drawn over.
    ///
    /// A setting of its own for the reason a texture's is: what a document is previewed
    /// from is the picture the file keeps of the whole thing — a merged image, or the
    /// flattened document a project container holds — and that picture is as often one a
    /// designer saved with its transparency as it is one to be looked at against a page,
    /// so what stands behind it is worth being a setting rather than a guess.
    pub design_background: TransparentBackground,
    /// The backdrop a page of HTML is drawn over.
    ///
    /// A setting of its own for the reason a specimen's is: a page is a page, and what is
    /// behind it is the page to read it against rather than a transparency to be shown
    /// through — the markup brings its own colours and a background behind it is only ever
    /// the page's. Three of the four backdrops are offered, all but the transparent one, so
    /// a file that names transparency — which is what a page's preview was held at before
    /// the kind had a setting of its own — is read as the one this setting starts at rather
    /// than kept as a value the menu beside it has no item for (see
    /// `sanitize_html_background`).
    pub html_background: TransparentBackground,
    /// The backdrop a vector drawing is drawn over.
    ///
    /// A setting of its own because a drawing is made for a page and says nothing about it
    /// — the records of a metafile are what was drawn and not the sheet under it, and an
    /// SVG document's own opacity is not a photograph's — so what stands behind the marks
    /// is this app's answer rather than the file's. For the document half of the kind the
    /// page is the engine's and this is the colour it is given; the checkerboard among the
    /// four is the page's own there, since a browser can be handed a colour and nothing
    /// else (see `webview_preview::frame_page`).
    pub vector_background: TransparentBackground,
    pub video_volume: u32,
    /// The volume a sound file is previewed at, as a percentage of what the file holds.
    ///
    /// A setting of its own rather than the video's above it, because the two are hovered for
    /// different things: a video's soundtrack is played while its picture is looked at, and a
    /// sound file is played instead of being drawn at all. Which of the two a file answers to
    /// is the kind the router gave it, so a video whose streams hold no picture answers to
    /// this one — the same answer the card beside it is drawn from.
    pub audio_volume: u32,
    /// Where in the file a sound starts playing — the same question the volume above it
    /// answers, and a setting of its own for the same reason: what a hover on a sound is
    /// worth depends on how much of it is heard, and a file being listened to again is
    /// usually wanted from where it was left rather than from the top (see `AudioSeek`).
    pub audio_seek: AudioSeek,
    /// The band a *pinned* sound's beat card follows, which the ripples drawn over it are
    /// gated behind: the top of the band in hertz — the bottom is fixed at `MIN_BEAT_HZ` —
    /// or `off` for a card whose ripples follow nothing (see `BeatHz`).
    pub beat_hz: BeatHz,
    /// Where in a file a *pinned* sound starts playing — the pin's own
    /// answer to the question the setting above it answers for a hover,
    /// and a setting of its own for the same reason: what a pin is
    /// started at is the pin's to decide, and a sound already playing
    /// where a hover left it is not moved by a change to either (see
    /// `AudioSeek`).
    pub pin_mode_audio_seek: AudioSeek,
    /// What a *pinned* sound does at the end of its file: stop there, go round, or step
    /// on to the next sound — the pin's own answer to what the end of a file is (see
    /// `PinEndOfFile`).
    pub pin_mode_audio_end_of_file: PinEndOfFile,
    /// What the *next* file of a pinned sound's walk is: a random sound of the folder
    /// rather than the one beside it, which is a question the pin's end of file and its
    /// own next key and button both ask (see `pin_walk`).
    pub pin_mode_audio_shuffle: bool,
    /// Whether a pinned sound's playlist band follows the file its walk stepped onto: on, a
    /// `Next`, a `Previous` and the file an end of file goes on to each put the band's camera on
    /// the row they landed on; off, the band is left where the hand left it and the file is only
    /// read off the card.
    pub pin_mode_audio_camera_follows: bool,
    /// Whether a sound taken up pinned comes up with its playlist band open — the
    /// `Audio → Pin Mode → Playlist → Always Open Playlist` row. Off, the band is the one the
    /// hand opened and left, carried from pin to pin (see `pin_playlist::toggle`).
    pub pin_mode_audio_playlist_always_open: bool,
    /// What a *pinned* film does at the end of it — the film's own answer to the same
    /// question (see `PinEndOfFile`).
    pub pin_mode_video_end_of_file: PinEndOfFile,
    /// The same shuffle for a pinned film's walk.
    pub pin_mode_video_shuffle: bool,
    /// The same shuffle for a pinned picture's walk: the folder's own order, or a random
    /// picture of the folder, which is what the pin's next key and button step on to.
    pub pin_mode_image_shuffle: bool,
    /// Whether a hovered film loops: on, it goes round; off, it stops at the end.
    pub video_loop: bool,
    /// Whether a hovered sound loops: on, it goes round; off, it stops at the end.
    pub audio_loop: bool,
    /// Whether a sound's loudness is measured and brought to one level before it is played —
    /// the one thing that asks a file to be as loud as the next rather than as loud as it was
    /// recorded.
    ///
    /// A setting of its own rather than a level among the ones above it, because it is a
    /// question about the file rather than about the hover: a level says how loud this app
    /// should be, and this says where a file's own loudness is counted from. It is off where the app
    /// starts, and on a machine without FFmpeg it does nothing at all — what measures the loudness
    /// and what applies the gain are both FFmpeg's (see `codecs::normalize_available`), which is
    /// also why the tray greys the row where FFmpeg is not installed.
    pub normalize_volume: bool,
    /// Whether a video's soundtrack is measured and brought to the same level before it is played,
    /// on the same terms as the sound above it and by the same measurement.
    ///
    /// It is a setting of its own rather than one shared with the sound's, because the two are
    /// hovered for different things: a sound file is the sound, and a film's soundtrack is heard
    /// beside a picture that was asked for. It is off where the app starts, the way the video's
    /// own level starts at silence — and like the sound's it does nothing without FFmpeg, which is
    /// why the tray greys the row where FFmpeg is not installed.
    pub normalize_video_volume: bool,
    /// Whether a sound previewed from the pinned window's own knob is previewed at that level next
    /// time as well, rather than at whatever `audio_volume` says.
    ///
    /// It is asked of the knob rather than of the menu, because that is where the level changes:
    /// with it on, letting go of the knob writes the level to the file, and the next hover plays
    /// at it (see `current_audio_volume`). With it off the knob is the pin's own — a window's level
    /// rather than the app's, which is why nothing at all is written when it moves.
    pub remember_audio_volume: bool,
    /// And the same question asked about a video's soundtrack, on its own switch for its own
    /// reasons: a film is looked at, and its level is more often a fault to get past than a
    /// preference to keep (see `remember_video_volume`).
    pub remember_video_volume: bool,
    /// How large a picture is drawn, as a share of its own size: `100%` is the size the
    /// file asks for, `50%` half of it, and `fit` the largest size the room the layout
    /// gives it allows.
    pub preview_scale: PreviewScale,
    /// How large a video is drawn, as a share of its own size — the same question, and the
    /// same answers, as the picture scale above it.
    ///
    /// A video is measured by a probe and drawn from its first frame, and what the layout
    /// places is that frame, so a share of it is a share of the size the file asks for the
    /// same way a picture's is. It is a setting of its own because the two are hovered for
    /// different reasons: a picture wants the detail it holds, while a video at a size
    /// large enough to read a frame is a window over the file rather than a photograph on
    /// a desk.
    pub video_scale: PreviewScale,
    /// How large a sound's card is drawn, as a share of the room the display
    /// has for it: the same question, and the same answers, as the document
    /// scales, because a card holds no bitmap of the file's own to take a
    /// share of — what it holds is the sound, a name, a seek bar and the facts
    /// about the file, laid out over the room the setting names, its height
    /// kept by the font it is set in. It is a setting of its own rather than
    /// the picture and video scales above it, which are shares of a size a file
    /// asks for and a sound asks for none, and it is the one scale a sound's
    /// card answers to.
    pub audio_scale: PreviewScale,
    /// How large an animated picture — a GIF, an animated WebP or an APNG — is drawn, as a
    /// share of its own size: the same question, and the same answers, as the picture scale
    /// above it.
    ///
    /// An animation is decoded into frames, and a frame is a bitmap like a picture's, so a
    /// share of it is a share of the size the file asks for the same way a picture's is —
    /// and the share is read for one whether it moves or not: a `.gif` holding a single
    /// frame is a still picture and keeps `preview_scale`, which is what this setting is
    /// asked apart from. It is a setting of its own because the two are hovered for
    /// different reasons: a picture is studied at the size it was written, while an
    /// animation at `50%` is half the pixels to decode and draw for every frame of it.
    pub animated_scale: PreviewScale,
    /// How large a PDF page — the `Ebook` kind — is drawn, as a share of the room the
    /// display has for it.
    ///
    /// A page is a vector, so what it is asked for is a size rather than a resample:
    /// the room the display has is free quality there, and a share of that room is what
    /// the setting names — `50%` is half the display, not half of the page. `Fit to
    /// Screen` is the whole of it, which is where the setting starts, and `100%` or
    /// more reads as that fit.
    ///
    /// It is a setting of its own rather than the vector scale beside it because the two
    /// documents are hovered for different reasons: a page is read at a glance and a
    /// drawing is looked at, so the size one wants is rarely the size the other wants.
    pub ebook_scale: PreviewScale,
    /// How large a page of the `Document` kind is shown, as a share of the room the
    /// display has — the same question, and the same answers, as the Ebook scale beside it.
    ///
    /// One setting covers both halves of the kind — the page an Office document's own
    /// application exports, and the page the render engine draws for a document no
    /// application here has — because it is one question asked of one shape of preview: how
    /// much of the display a page is given. See `effective_preview_scale`.
    ///
    /// The one source that is not a page is the bitmap a workbook is answered with
    /// where no page can be exported: it is only as good as the pixels it holds, so it
    /// follows the share as a share of its own size and is never enlarged.
    pub document_scale: PreviewScale,
    /// How large a font specimen is drawn, as a share of the room the display has — the same
    /// question, and the same answers, as the document scales above.
    ///
    /// What the share is applied to is the nominal specimen box `font_preview` measures a
    /// font at, because a font has no size of its own to be a percentage of: a file holds
    /// outlines, and `50%` is half the room the display would give the specimen at its
    /// largest.
    pub font_scale: PreviewScale,
    /// How large a design document is drawn, as a share of the room the display has for
    /// it — the same question, and the same answers, as the document scales above.
    ///
    /// It is a setting of its own rather than the picture scale beside them because
    /// what the share is applied to is a whole document rather than a photograph: a
    /// layered document is previewed from the picture its format keeps of the whole
    /// thing, at whatever size that picture is, so the size one wants is a share of the
    /// screen the way a page's is rather than a share of the file's own size.
    pub design_scale: PreviewScale,
    /// How large a model — the `3D` kind — is drawn, as a share of the room the display has
    /// for it: the same question, and the same answers, as the document scales above.
    ///
    /// It is a setting of its own rather than the picture scale beside them because a model
    /// is a scene and not a bitmap: there is no size of the file's own to take a percentage
    /// of, the picture an installed f3d draws of one being drawn at whatever box it is asked
    /// for, so the share is of the display the way a page's is — the box
    /// `f3d_render::model_box` measures, given the share of the room. See
    /// `effective_preview_scale`.
    pub model_scale: PreviewScale,
    /// How large a vector drawing is drawn, as a share of the room the display has for it —
    /// the same question, and the same answers, as the document scales above.
    ///
    /// A drawing is not a bitmap: an SVG document is drawn by the browser engine at
    /// whatever size it is told, and a metafile's records are played again at whatever size
    /// the preview is, so the room the display has is free quality rather than an
    /// enlargement — `50%` is half the display, not half of the file. It is a setting of
    /// its own because a drawing is asked for a share of the screen the way a page is,
    /// rather than for a share of a size the file asks for.
    pub vector_scale: PreviewScale,
    /// How large a page of text is measured for, as a share of the room the display has —
    /// the same question, and the same answers, as the document scales above.
    ///
    /// What the share is applied to is the room rather than a size the file asks for, because
    /// a page of text has no size of its own: it is measured at the font size the display
    /// gives it, and the answer to how large it is drawn is how much display it is allowed to
    /// be measured in. A page that takes less room than the share allows keeps the room it
    /// takes, so this is a ceiling on the measure rather than a zoom over it — and the whole
    /// of the display is where it starts, which is the room this kind was given before the
    /// setting existed.
    pub text_scale: PreviewScale,
    /// Which face of a collection a specimen is drawn from, as the menu numbers faces: `1`
    /// (the default) is the first face the file holds.
    ///
    /// A `.ttc` is several fonts in one file — a family's regular and bold, a typeface's
    /// several languages — which share their outlines and are found by offsets into them,
    /// and a page can be pointed at none of them but the first. So which face a preview is
    /// of is a choice rather than a property of the file, and this is that choice: the face
    /// is the one written out for the engine to draw, and a collection with fewer faces
    /// than the setting names is drawn from the last one it has. The specimen's heading
    /// says which face came out — `(2 of 4)` — so what was asked for and what was drawn
    /// cannot be mistaken for each other.
    pub ttc_face: u32,
    pub theme: TextTheme,
    /// The language the UI is written in: `system` (what a fresh installation starts at) for
    /// Windows' own UI language, or a locale code such as `ja-JP` for a language file — baked into
    /// the binary or dropped into the `lang` folder beside `config.ini`. A code no loaded file
    /// answers to reads as English while the value stays in the file, the way an unreadable
    /// theme's name does (see `lang`).
    pub language: String,
    pub markdown_mode: MarkdownMode,
    /// Whether a page of HTML is drawn by the browser engine instead of shown as its
    /// markup.
    ///
    /// A `.htm` and a `.html` are in the text lists, so what they are previewed by is the
    /// text preview: the markup, at a fixed font size, in a page of this app's own. This is
    /// what asks for the page rather than the markup — the engine that draws an SVG document
    /// draws the page in a window of its own, and the box it is given is the share of the
    /// display `document_scale` names, which is the document question and not the text one.
    ///
    /// It is a switch over two names and nothing else: `.xhtml` is a page of text, as is
    /// every other file the text lists claim, and a machine with no WebView2 runtime keeps
    /// the text preview whatever this says.
    pub render_html: bool,
    /// Whether pictures are previewed at all, ahead of the image list their names are
    /// entries of.
    ///
    /// It is the gate for the pictures this app decodes and for the ones an installed
    /// ImageMagick develops — the camera raw formats above all, which is `[magick]` — since
    /// both are pictures: what the engine hands back is a PNG, drawn at the picture scale,
    /// over the picture backdrop, held in the picture cache. Which of the two a file is, is
    /// the list its name is in rather than a switch of its own.
    pub image_preview_enabled: bool,
    /// Whether video previews may be shown at all.
    pub video_preview_enabled: bool,
    /// Whether sound files are previewed at all, ahead of the sound list their names are
    /// entries of, and of the card a preview of one is.
    ///
    /// It is the switch over both engines that play a file — the media engine Windows has and
    /// FFmpeg's player — since which of the two a file is, is the machine's answer rather than
    /// the user's, exactly as it is for the two halves of the video kind.
    pub audio_preview_enabled: bool,
    /// Whether text files are previewed at all, ahead of the extension list.
    pub text_preview_enabled: bool,
    /// Whether a PDF — the `Ebook` kind — is previewed at all.
    pub ebook_preview_enabled: bool,
    /// Whether archive contents are listed at all, ahead of the extension list.
    ///
    /// It is the gate for the archives this app reads and for the ones an installed PeaZip
    /// lists — the cabinet files, isos, disk images and installers that are `[peazip]` —
    /// since both are answered with the same page of contents. Which of the two a file is,
    /// is the list its name is in rather than a switch of its own.
    pub archive_preview_enabled: bool,
    /// Whether documents are previewed at all, ahead of the lists their names are entries of.
    ///
    /// It is the gate for both halves of the `Document` kind: the documents whose own
    /// application exports a page, and the ones an installed render engine draws — the word
    /// processors, spreadsheets, presentations and drawings of `[libre]`, CorelDRAW above
    /// all — since what either is previewed as is a page, drawn at the same share of the
    /// display. Which of the two draws it is a question about the machine rather than a
    /// switch; see `office_formats::page_engine`.
    pub document_preview_enabled: bool,
    /// Whether font files are previewed at all, ahead of the font list their names are
    /// entries of.
    pub font_preview_enabled: bool,
    /// Whether design documents and projects are previewed at all, ahead of the design
    /// list their names are entries of.
    pub design_preview_enabled: bool,
    /// Whether vector drawings are previewed at all, ahead of the vector list their names
    /// are entries of, and of the browser engine a document of that kind is drawn by.
    pub vector_preview_enabled: bool,
    /// Whether three-dimensional models are previewed at all, ahead of the model list their names
    /// are entries of, and of the f3d that is the only thing able to draw one.
    pub f3d_preview_enabled: bool,
    /// How much of what the engines drew is kept between hovers, in megabytes: the pages the
    /// render tier exported and the pages the engine beside it converted, kept as files under
    /// the temp folder and given up least recently used first. See
    /// `Performance → Disk Cache → Document` in the tray.
    pub document_cache_mb: u32,
    /// How much of what an image-developing engine developed is kept between hovers, in
    /// megabytes: the PNG the engine wrote for a file, kept as a page under the temp folder
    /// beside the documents' pages and given up least recently used first. See
    /// `Performance → Disk Cache → Image` in the tray.
    ///
    /// It is the one cache a developed picture has of its own: the frame it was drawn as is
    /// `image_cache_mb`, and a page of a *document* is `document_cache_mb` whatever it is drawn
    /// as — a slide's PNG and a workbook's picture included.
    pub image_disk_cache_mb: u32,
    /// How much of what a film's own subtitle tracks were copied into is kept between hovers, in
    /// megabytes: the small subtitle files this app's extraction wrote under the general folder,
    /// with the fonts that came out of the container dumped beside them, given up least recently
    /// used first. See `Performance → Disk Cache → General` in the tray.
    ///
    /// It is the one cache a hover's subtitles have, and it is what makes a hover a read of a few
    /// dozen kilobytes instead of a stream of the whole film: the filter that draws an embedded
    /// track opens the film and reads it to its first subtitle — measured at 14 904 ms and
    /// 1 423 MB read on a cold 1.4 GB MKV, against 492 ms and 41 MB for the same film drawn from
    /// its extracted `.ass` (see `subtitle_files`).
    pub general_disk_cache_mb: u32,
    /// Which engine draws an Office document's page, which is the tray's
    /// `Engine → Select Engine → Office` setting.
    pub office_engine: OfficeEngine,
    /// Which engine is asked when that one cannot read a document at all, which is the tray's
    /// `Engine → Office Engine → Fallback` setting. `Best` walks the engines this machine has
    /// in the app's own order; a named one asks that engine alone (see
    /// `office_formats::for_document`).
    pub office_fallback: OfficeFallback,
    /// Which engine plays a video, which is the tray's `Engine -> Select Engine -> Video`
    /// setting. `Best` is the machine's own answer and what the app starts at — the hybrid, which
    /// draws a small film here and hands a large one over where FFmpeg is installed — and the other
    /// three name an engine, or a rule between two, plainly. See `video_hw::resolve_video_engine`.
    pub video_engine: VideoEngine,
    /// The `mpv.exe` a launch runs, which is what the tray's `Engine → Video Engine → MPV` submenu picks
    /// between when this machine has more than one.
    ///
    /// It is the only setting that holds a path — every other one is a value of this app's own —
    /// and an empty one means the first install `codecs::mpv_installs` finds, which is what a
    /// machine with one mpv reads it as. A path that has gone is not fatal either: the first
    /// install is used instead and the submenu re-marks it (see `codecs::resolve_mpv`).
    pub mpv_path: String,
    /// The `ffplay.exe` beside which an FFmpeg launch's three programs are taken, which is what
    /// the tray's `Engine → Video Engine → FFmpeg` submenu picks: any of `ffmpeg.exe`,
    /// `ffplay.exe` or `ffprobe.exe` may be the picked file, and what is kept is the
    /// `ffplay.exe` in its folder, so the three programs are one install's (see
    /// `codecs::ffmpeg_installation_of`).
    ///
    /// Empty means the first installation `codecs::ffmpeg_installs` finds. A folder that has
    /// lost one of its three programs is not fatal either: that program falls back to the
    /// detected installation, and the submenu re-marks the path in use.
    pub ffmpeg_path: String,
    /// The `f3d.exe` a model is drawn by, which is empty until one is picked: the first
    /// installation `f3d_render::program` finds is then the one run — beside the app, on the
    /// `PATH`, or in the folder the Windows installer writes. A path that has gone is not fatal
    /// either; what is installed is used instead.
    pub f3d_path: String,
    /// The `soffice.exe` Office documents are converted by, which is empty until one is
    /// picked: the first installation found is then the one run — in either `Program Files`,
    /// or the portable copy beside `config.ini`. What is pointed at here is the program,
    /// whatever its install folder, so an installation outside those folders can still be
    /// the one asked, and a path that has gone is not fatal either; what is installed is
    /// used instead.
    pub libreoffice_path: String,
    /// The `docbuilder.exe` Office documents are converted by, which is empty until one is
    /// picked: the first installation `onlyoffice_render::program` finds is then the one run.
    /// What is pointed at here is the program, whatever its install folder, and a path that
    /// has gone is not fatal either; what is installed is used instead.
    pub onlyoffice_path: String,
    /// The `wordcraft-cli.exe` Office documents are converted by, which is empty until one is
    /// picked: the first installation `wordcraft_render::program` finds is then the one run.
    /// What is pointed at here is the program, whatever its install folder, and a path that
    /// has gone is not fatal either; what is installed is used instead.
    pub wordcraft_path: String,
    /// The `gridcraft-cli.exe` a workbook is converted by, which is empty until one is
    /// picked: the first installation `cli_office_render::program` finds is then the one run,
    /// and a path that has gone is not fatal either.
    pub gridcraft_path: String,
    /// The `deckcraft-cli.exe` a presentation is converted by, which is empty until one is
    /// picked: the first installation `cli_office_render::program` finds is then the one run,
    /// and a path that has gone is not fatal either.
    pub deckcraft_path: String,
    /// Whether an explicitly chosen engine that cannot play a given file falls through to the
    /// others, which is the `Fallback` switch at the top of the same submenu. It is read only
    /// where the choice names an engine rather than `Best`, since `Best` is a walk of the same
    /// list already.
    pub video_engine_fallback: bool,
    /// Whether a film's own subtitle tracks are probed for and copied out at
    /// all, which is the tray's `Preview Settings → Video → Subtitles` switch: off, so a
    /// hover is a read of the film's header and nothing else, and a film is
    /// played without subtitles rather than paid for on every launch (see
    /// `preview_window::subtitle_files` and `video_probe`).
    pub video_subtitles: bool,
    /// How long the mpv a film is played by is kept between films, which is the tray's
    /// `Engine → MPV TTL` setting.
    ///
    /// Stored and read back for that menu; nothing keeps mpv warm yet, so nothing reads it
    /// beyond the mark the menu puts on its item (see `EngineIdle`).
    pub video_engine_idle: EngineIdle,
    /// How long the f3d a model was hovered by is kept after that hover ends, which is the tray's
    /// `Engine → F3D TTL` setting.
    ///
    /// What it bounds is a viewer left running with the model's picture still in its host: f3d has
    /// no way to open another file, so a kept one is only ever the *same* model hovered again — and
    /// what a repeat hover costs without it is the launch, which is what the setting buys. The host
    /// and its thumbnail registration are kept with it, so the second hover is the same window shown
    /// again (see `hover_film_host`).
    pub f3d_idle: EngineIdle,
    /// How long an Office engine is kept after its last page, which is the tray's
    /// `Engine → Office Engine TTL` setting: one setting for both Office
    /// applications — Microsoft Office and LibreOffice — each a process this app
    /// holds between hovers, so this is what bounds them.
    pub office_engine_idle: EngineIdle,
    /// How long the WebView2 engine is kept after the last document it drew. Beginning
    /// one is a browser start, and pointing a warm one at another document is a few
    /// milliseconds, so what this buys is every hover after the first.
    pub webview_idle: EngineIdle,
    /// How long the WebView2 environment a pinned PDF is drawn by is kept after the last
    /// pin's viewer closes, which is the tray's `Engine → WebView2 PDF TTL` setting.
    ///
    /// Only the browser environment is kept — the controller and its window belong to the
    /// pin and close with it — so beginning another Full Mode pin skips the browser start
    /// while a kept environment is warm (see `pdf_viewer`).
    pub webview_pdf_idle: EngineIdle,
    /// How long the run may go without hover, preview or pin activity before an engine set to
    /// `Away` is let go, which is the tray's `Engine → AFK Timer` setting.
    ///
    /// It is the whole of what bounds such an engine: one is kept while activity is recent and
    /// let go once the last activity is this old, whatever its idle time says (see `app::afk`).
    pub afk_timer_seconds: u64,
    /// How long an external converter is given before its give-up bound ends it, in seconds:
    /// the one bound every converter reads — LibreOffice, the Office command-line engines,
    /// ImageMagick, PeaZip, Calibre and Microsoft Office's own worker (see
    /// `DEFAULT_ENGINE_GIVE_UP_SECS`). A `config.ini` setting only; the tray has no row for it.
    pub engine_give_up_seconds: u64,
    /// What one hover may decode or read for, in gigabytes.
    ///
    /// The one setting here that bounds a file rather than a cache: a reader is
    /// handed it before it allocates, so a file larger than the budget is answered
    /// with no preview instead of with memory the app may not get. The tray lists it
    /// as `Memory → Decode Budget`, above the room an animated picture's run of frames
    /// is given (see `animated_webp_budget_mb`).
    pub decode_budget_gb: f32,
    /// What one pinned picture's held run of frames may take, in megabytes.
    ///
    /// A picture that plays is read once, in the background, and every frame of it is kept so
    /// that a hand on its track is shown whatever frame it names at once (see `pin_index`). This
    /// is what bounds that run: the frames are held at the pin's own size while they fit, and at
    /// the largest size that does when they do not. It is `Memory → Animated Image` in the
    /// tray, and it is the one setting under that submenu that is about what is *kept*.
    pub animated_webp_budget_mb: u32,
    /// Whether the away timer reaches every cache this app keeps in RAM, which is the tray's
    /// `Performance → Memory → Respect Away Timer`.
    ///
    /// **It is the row that turns `Engine → Away Timer` from a rule about processes into a rule
    /// about memory.** An engine set to `Away` is a process let go once the run has gone that long
    /// without hover, preview or pin activity; with this on, the same moment is the one the decoded
    /// frames, the runs a pinned picture was walked into, and the caches under `Others` are given
    /// back in — because what they hold is memory for a hover nobody is there to make. Off, the
    /// timer bounds the engines alone, which is what the app did before the row existed (see
    /// `app::away_flush`).
    ///
    /// Nothing on screen is ever taken by it: a window of this app's that is up — pinned,
    /// minimized, put away as a bubble, or detached into a process of its own — is a picture its
    /// process keeps drawing, so that process flushes nothing and the flush it owed is made when
    /// the screen is empty and the user is still away.
    pub respect_away_timer: bool,
    /// Whether a video is decoded on the graphics card rather than on a core, which is the
    /// `Video` row under `Performance → Hardware Acceleration` in the tray.
    ///
    /// **It is mpv's switch and nobody else's**, which is what its own row says: what it reaches is
    /// mpv's `--hwdec`, whose safe list and software fallback are the player's own, and it is read
    /// where that player is launched rather than where the route is chosen. FFmpeg's player is never
    /// given a device, and a machine with no mpv reads this as off whatever the file holds (see
    /// `video_hw_accel_wanted`).
    pub video_hw_accel: bool,
    /// The curve a picture whose samples are light is brought into eight bits with — an
    /// EXR, a Radiance HDR, a float texture — as `hdr_tone_map` names it.
    pub hdr_tone_map: Curve,
    /// How many stops those pictures are shifted by before that curve, as `hdr_exposure`.
    pub hdr_exposure: f32,
    /// Font scale for text previews, as a percentage of the default size.
    pub text_font_scale_percent: u32,
    /// How far past the far edge of a text preview the pointer region reaches, in
    /// logical pixels at the display's DPI, so a hand that overshoots the edge on
    /// its way to the scrollbar does not take the preview down with it.
    pub text_scroll_far_edge_grace_pixels: f32,
    /// Whether files without any extension are previewed as text.
    pub text_show_extensionless: bool,
    /// Whether to refuse previewing secret and sensitive files.
    pub text_dont_preview_secrets: bool,
    /// Whether a pinned document's viewer takes the caret as it is revealed — `Preview Settings →
    /// Document → Pin Mode → Get Focused`, and it is about the *pin* rather than about the hover: a
    /// document is a window of Chromium's standing in the pin's band, and what decides whose the
    /// keyboard is is whether that window is one the user is meant to work in (see
    /// `DEFAULT_PDF_AUTOFOCUS`).
    ///
    /// **On, the document is worked in**: `engines::pdf_viewer` asks Chromium for the focus where it
    /// reveals a viewer and where it resumes one, so a notch over the page scrolls it and the arrows
    /// are its own. **Off, the pin keeps the keyboard**: the viewer never asks, the pin's key table
    /// is what the arrows reach, and a notch over the page is handed to the browser by the wheel
    /// seam rather than delivered to a window Windows has not put in front (see
    /// `pin_ask_keyboard_back`).
    ///
    /// It is read where a viewer is revealed rather than written into one, which is the rule a row
    /// moved under a pin that is up follows: the next reveal or resume is the first reader of it.
    pub pdf_autofocus: bool,
    /// Whether a pinned document is handed to Chromium's own viewer — `Preview Settings → Document → Pin
    /// Mode → Full Mode`, and it is about the *pin* rather than about the hover: a hovered document
    /// is the single page this app reads and draws itself, and the row decides whether pinning one
    /// asks a browser for a window of its own (see `DEFAULT_PDF_FULL_MODE`).
    ///
    /// **On, a pinned document is worked in**: `engines::pdf_viewer` stands a viewer in the pin's band
    /// at the take-up and at every box change after it, so the page scrolls, searches, selects and
    /// zooms as it does in a browser. **Off, a pinned document is what a hovered one is**: the same
    /// single page, drawn in the pin's band by this app, with the pin's own chrome and nothing of
    /// Chromium in the pin's path at all — no viewer asked for, and one that is up is let go of.
    ///
    /// Read where a document would be asked for and where one is let go of (see
    /// `the_bands_pdf_viewer_is_owed`), so a row moved under a pin that is up takes effect on the
    /// tick that follows it rather than at the next take-up.
    pub pdf_full_mode: bool,
    /// Whether a fresh document pin in a **solo pin mode** starts in `Full Mode` — `Preview
    /// Settings → Document → Pin Mode → Full Mode in Solo Pin Mode`, off where the app starts (see
    /// `DEFAULT_SOLO_PIN_MODE`). A solo pin mode is the gate combination where no hover can be
    /// raised and a pin can still be taken up by hand: `Pin Mode Only` with the pin gate on, or
    /// `Both Mode` with the hover gate off and the pin gate on. `Hover Preview + Promotion`
    /// answers no here even with its hover gate off, because it has no cold pin to take up
    /// (see `only_a_hand_invoked_pin_is_available`).
    ///
    /// **Off, the default and the new behaviour**, the pin key pressed in that run starts a
    /// document as the single page this app reads and draws itself — the same fast page a hover
    /// shows — rather than `Full Mode`'s Chromium viewer. **On, the previous behaviour**,
    /// `pdf_full_mode` decides it as it does in every other run. Like `pdf_full_mode`, it is
    /// read only where a fresh pin starts (see `pinned_document_starts_full`): no standing pin
    /// is moved by it, and a standing document pin's right-click menu still turns that pin over
    /// by itself.
    pub solo_pin_mode: bool,
    /// Global switch for custom preview presets: false bypasses every preset so built-in previewers handle all files.
    pub custom_preview_enabled: bool,
    /// Extensions this app never previews, as `excluded_extensions` in `config.ini`: a global
    /// deny list that outranks every kind's `extensions` list, every custom preview preset and
    /// the file's own content. A bare entry matches the last extension (or `.gitignore`-like
    /// dot name); an entry containing a dot matches the end of the whole file name, so `tar.gz`
    /// is one entry. Already normalized for lookup.
    pub excluded_extensions: Vec<String>,
    /// Extensions previewed as images, already normalized for lookup.
    /// The user's own previews: one external program per extension, written as
    /// `[custom:<name>]` sections beside the lists and read back the same way (see
    /// `custom_presets`). A preset outranks every list below — a name it claims is previewed by
    /// its program whatever the lists would have said about the name.
    pub custom_presets: Vec<crate::config::config::CustomPreset>,
    pub image_extensions: Vec<String>,
    /// The video names the media engine Windows has is asked to play, as `[video] extensions`
    /// in `config.ini`: the containers and streams the codecs Windows ships demux and decode,
    /// already normalized for lookup.
    ///
    /// A file of one of these names is played by the engine, in this app's own window, so its
    /// frames are this app's to draw — which is what a pinned window of one is resized,
    /// maximized and dragged by. Whether the machine in hand really decodes *this* file is asked
    /// of the engine itself, once per file, and a file it turns down is played by FFmpeg's
    /// player where one is installed. See `video_formats`.
    pub video_extensions: Vec<String>,
    /// The video names only FFmpeg's player reads, as `[ffmpeg] extensions` in `config.ini`:
    /// what the two engines' own coverage leaves to it, already normalized for lookup.
    ///
    /// The engine is never asked about a name in this list, and a machine with no FFmpeg shows
    /// nothing for one — moving a name up into `[video]` is the whole of asking the engine to
    /// play it instead. See `video_formats`.
    pub ffmpeg_extensions: Vec<String>,
    /// The names of the sounds this app plays, as `[audio] extensions` in `config.ini`: the
    /// formats the media engine Windows has decoders for and the ones only an installed FFmpeg
    /// reads, in one list, because which engine plays a file is the machine's answer rather
    /// than a setting. A user who wants their music left alone takes names out of it, or
    /// switches the kind off. See `audio_formats`.
    pub audio_extensions: Vec<String>,
    /// Extensions previewed as text, already normalized for lookup.
    pub text_extensions: Vec<String>,
    /// File names previewed as text — the ones with no extension to match, like
    /// `LICENSE` and `Makefile` — already normalized for lookup.
    pub text_names: Vec<String>,
    /// Extensions previewed as archives, already normalized for lookup.
    pub archive_extensions: Vec<String>,
    /// Extensions previewed as Office documents, already normalized for lookup.
    pub office_extensions: Vec<String>,
    /// Extensions previewed as fonts, already normalized for lookup.
    pub font_extensions: Vec<String>,
    /// Extensions previewed as design documents and projects, already normalized for
    /// lookup.
    pub design_extensions: Vec<String>,
    /// The names of the documents the render engine is asked about, as `[libre]
    /// extensions` in `config.ini`: the formats LibreOffice reads and this app has no
    /// reader of its own for. See `libre_formats`.
    pub libre_extensions: Vec<String>,
    /// The names of the pictures the ImageMagick engine is asked about, as `[magick]
    /// extensions` in `config.ini`: the formats ImageMagick reads and this app has no
    /// reader of its own for — the camera raw formats above all. See `magick_formats`.
    pub magick_extensions: Vec<String>,
    /// The names of the archives the PeaZip engine is asked about, as `[peazip] extensions` in
    /// `config.ini`: the formats its console archiver reads and this app has no reader of its own
    /// for — the cabinet files, isos, disk images and single-stream compressors. See
    /// `peazip_formats`.
    pub peazip_extensions: Vec<String>,
    /// The names of the books the Calibre engine is asked about, as `[calibre] extensions` in
    /// `config.ini`: the ebook formats its converter reads and this app has no reader of its own
    /// for — the Kindle and Mobipocket families, the open EPUB, the FictionBook, the scanned book
    /// and the containers of the dedicated readers. See `calibre_formats`.
    pub calibre_extensions: Vec<String>,
    /// The names of the pages this app draws itself, as `[ebook] extensions` in `config.ini`: the
    /// PDF's three spellings, which its own reader draws, and the three comic containers, whose
    /// first plate is a picture inside the box. See `ebook_formats`.
    ///
    /// It is the one list that holds two readers' worth of names, because a user asks one question
    /// of them — what is a book — rather than which reader is the right one: what the PDF reader is
    /// asked about is a name, and what the comic reader answers for is decided by the file.
    pub ebook_extensions: Vec<String>,
    /// Extensions previewed as vector drawings, already normalized for lookup.
    pub vector_extensions: Vec<String>,
    /// The model names an installed f3d is asked about, as `[f3d] extensions` in `config.ini`:
    /// every format that renderer opens that no list of this app's own has already claimed.
    pub f3d_extensions: Vec<String>,
}

impl Default for AppConfig {
    fn default() -> Self {
        Self {
            is_first_run: false,
            run_at_startup: true,
            run_as_administrator: DEFAULT_RUN_AS_ADMINISTRATOR,
            elevate_hand_offs: DEFAULT_ELEVATE_HAND_OFFS,
            check_for_updates: DEFAULT_CHECK_FOR_UPDATES,
            silent_auto_update: DEFAULT_SILENT_AUTO_UPDATE,
            update_check_hours: DEFAULT_UPDATE_CHECK_HOURS,
            hover_delay_ms: DEFAULT_HOVER_DELAY_MS,
            preview_enabled: true,
            preview_mode: DEFAULT_PREVIEW_MODE,
            browse_dialog_preview_enabled: DEFAULT_BROWSE_DIALOG_PREVIEW_ENABLED,
            everything_previews: DEFAULT_EVERYTHING_PREVIEWS,
            q_dir_previews: DEFAULT_Q_DIR_PREVIEWS,
            rustyfiles_previews: DEFAULT_RUSTYFILES_PREVIEWS,
            arke_previews: DEFAULT_ARKE_PREVIEWS,
            gpui_app_previews: DEFAULT_GPUI_APP_PREVIEWS,
            toggle_key: DEFAULT_TOGGLE_KEY.to_string(),
            toggle_key_target: DEFAULT_TOGGLE_KEY_TARGET,
            trigger_key: "alt".to_string(),
            trigger_key_mode: TriggerKeyMode::Disable,
            trigger_key_enabled: true,
            trigger_key_affect_pin_mode: DEFAULT_TRIGGER_KEY_AFFECT_PIN_MODE,
            pin_enabled: true,
            pin_always_on_top: DEFAULT_PIN_ALWAYS_ON_TOP,
            pin_always_on_top_affect_detached_window:
                DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW,
            pin_key: "mouse3,space".to_string(),
            pin_minimize_to: DEFAULT_PIN_MINIMIZE_TO,
            pin_out_of_focus: DEFAULT_PIN_OUT_OF_FOCUS,
            pin_out_of_focus_affect_always_on_top: DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP,
            pin_scaling_mode: DEFAULT_PIN_SCALING_MODE,
            pin_double_click_center: DEFAULT_PIN_DOUBLE_CLICK_CENTER,
            pin_double_click_reset_size: DEFAULT_PIN_DOUBLE_CLICK_RESET_SIZE,
            pin_pause_video: DEFAULT_PIN_PAUSE_VIDEO,
            pin_pause_audio: DEFAULT_PIN_PAUSE_AUDIO,
            pin_update_enabled: DEFAULT_PIN_UPDATE_ENABLED,
            pin_update_on_hover: DEFAULT_PIN_UPDATE_ON_HOVER,
            pin_update_move_to_top: DEFAULT_PIN_UPDATE_MOVE_TO_TOP,
            pin_nav_image: DEFAULT_PIN_NAV_IMAGE,
            pin_nav_video: DEFAULT_PIN_NAV_VIDEO,
            pin_nav_audio: DEFAULT_PIN_NAV_AUDIO,
            pin_nav_others: DEFAULT_PIN_NAV_OTHERS,
            pin_ctrl_right_click_menu: DEFAULT_PIN_CTRL_RIGHT_CLICK_MENU,
            pin_info_mode: DEFAULT_PIN_INFO_MODE,
            hover_info_mode: DEFAULT_HOVER_INFO_MODE,
            hover_chrome_bar: DEFAULT_HOVER_CHROME_BAR,
            hover_info_panel_position: DEFAULT_INFO_PANEL_POSITION,
            hover_info_panel_horizontal: DEFAULT_INFO_PANEL_HORIZONTAL,
            hover_info_panel_vertical: DEFAULT_INFO_PANEL_VERTICAL,
            hover_info_panel_persist_in_pin_mode: DEFAULT_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE,
            hover_chrome_transparency: DEFAULT_HOVER_CHROME_TRANSPARENCY,
            pin_shortcuts_mode: DEFAULT_PIN_SHORTCUTS_MODE,
            pin_shortcuts_global_mode: DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE,
            pin_shortcuts_explorer_only: DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY,
            pin_shortcuts_global_mode_affect_always_on_top:
                DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP,
            pin_shortcuts_prioritize: DEFAULT_PIN_SHORTCUTS_PRIORITIZE,
            pin_open_key: DEFAULT_PIN_OPEN_KEY.to_string(),
            follow_cursor: DEFAULT_FOLLOW_CURSOR,
            bypass_placement: DEFAULT_BYPASS_PLACEMENT,
            avoid_mode: DEFAULT_AVOID_MODE,
            same_file_rehover_delay_ms: DEFAULT_SAME_FILE_REHOVER_DELAY_MS,
            settling_delay_ms: DEFAULT_SETTLING_DELAY_MS,
            prioritize_keyboard: true,
            tick_ms: DEFAULT_TICK_MS,
            spinner_delay_ms: DEFAULT_SPINNER_DELAY_MS,
            pin_zoom_bounce_ms: DEFAULT_PIN_ZOOM_BOUNCE_MS,
            pin_zoom_bounce_gate: DEFAULT_PIN_ZOOM_BOUNCE_GATE,
            pin_zoom_bounce_speed_ms: DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS,
            pin_zoom_bounce_power: DEFAULT_PIN_ZOOM_BOUNCE_POWER,
            audio_mark_offset_y: DEFAULT_AUDIO_MARK_OFFSET_Y,
            webp_playback_fps: DEFAULT_WEBP_PLAYBACK_FPS,
            animated_fps_max: DEFAULT_ANIMATED_FPS_MAX,
            image_cache_mb: DEFAULT_IMAGE_CACHE_MB,
            others_cache_mb: DEFAULT_OTHERS_CACHE_MB,
            image_background: DEFAULT_IMAGE_BACKGROUND,
            metadata_exif: DEFAULT_METADATA_EXIF,
            metadata_iptc: DEFAULT_METADATA_IPTC,
            metadata_xmp: DEFAULT_METADATA_XMP,
            metadata_c2pa: DEFAULT_METADATA_C2PA,
            metadata_icc: DEFAULT_METADATA_ICC,
            metadata_maker_notes: DEFAULT_METADATA_MAKER_NOTES,
            zoom_background: DEFAULT_ZOOM_BACKGROUND,
            font_background: DEFAULT_FONT_BACKGROUND,
            dds_background: DEFAULT_DDS_BACKGROUND,
            design_background: DEFAULT_DESIGN_BACKGROUND,
            html_background: DEFAULT_HTML_BACKGROUND,
            vector_background: DEFAULT_VECTOR_BACKGROUND,
            video_volume: DEFAULT_VIDEO_VOLUME,
            audio_volume: DEFAULT_AUDIO_VOLUME,
            audio_seek: DEFAULT_AUDIO_SEEK,
            beat_hz: DEFAULT_BEAT_HZ,
            pin_mode_audio_seek: DEFAULT_PIN_MODE_AUDIO_SEEK,
            pin_mode_audio_end_of_file: DEFAULT_PIN_MODE_AUDIO_END_OF_FILE,
            pin_mode_audio_shuffle: DEFAULT_PIN_MODE_AUDIO_SHUFFLE,
            pin_mode_audio_camera_follows: DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS,
            pin_mode_audio_playlist_always_open: DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN,
            pin_mode_video_end_of_file: DEFAULT_PIN_MODE_VIDEO_END_OF_FILE,
            pin_mode_video_shuffle: DEFAULT_PIN_MODE_VIDEO_SHUFFLE,
            pin_mode_image_shuffle: DEFAULT_PIN_MODE_IMAGE_SHUFFLE,
            video_loop: DEFAULT_VIDEO_LOOP,
            audio_loop: DEFAULT_AUDIO_LOOP,
            normalize_volume: DEFAULT_NORMALIZE_VOLUME,
            normalize_video_volume: DEFAULT_NORMALIZE_VIDEO_VOLUME,
            remember_audio_volume: DEFAULT_REMEMBER_AUDIO_VOLUME,
            remember_video_volume: DEFAULT_REMEMBER_VIDEO_VOLUME,
            preview_scale: PreviewScale::Percent(DEFAULT_PREVIEW_SCALE_PERCENT),
            video_scale: PreviewScale::Percent(DEFAULT_VIDEO_SCALE_PERCENT),
            audio_scale: DEFAULT_AUDIO_SCALE,
            animated_scale: PreviewScale::Percent(DEFAULT_ANIMATED_SCALE_PERCENT),
            ebook_scale: DEFAULT_EBOOK_SCALE,
            document_scale: DEFAULT_DOCUMENT_SCALE,
            font_scale: DEFAULT_FONT_SCALE,
            design_scale: DEFAULT_DESIGN_SCALE,
            model_scale: DEFAULT_MODEL_SCALE,
            vector_scale: DEFAULT_VECTOR_SCALE,
            text_scale: DEFAULT_TEXT_SCALE,
            ttc_face: DEFAULT_TTC_FACE,
            theme: TextTheme::Light,
            language: DEFAULT_LANGUAGE.to_string(),
            markdown_mode: MarkdownMode::Rendered,
            render_html: DEFAULT_RENDER_HTML,
            image_preview_enabled: true,
            video_preview_enabled: true,
            audio_preview_enabled: true,
            text_preview_enabled: true,
            ebook_preview_enabled: true,
            archive_preview_enabled: true,
            document_preview_enabled: true,
            font_preview_enabled: true,
            design_preview_enabled: true,
            vector_preview_enabled: true,
            f3d_preview_enabled: true,
            document_cache_mb: DEFAULT_DOCUMENT_CACHE_MB,
            image_disk_cache_mb: DEFAULT_IMAGE_DISK_CACHE_MB,
            general_disk_cache_mb: DEFAULT_GENERAL_DISK_CACHE_MB,
            office_engine: DEFAULT_OFFICE_ENGINE,
            office_fallback: DEFAULT_OFFICE_FALLBACK,
            video_engine: DEFAULT_VIDEO_ENGINE,
            mpv_path: DEFAULT_MPV_PATH.to_string(),
            ffmpeg_path: DEFAULT_FFMPEG_PATH.to_string(),
            f3d_path: DEFAULT_F3D_PATH.to_string(),
            libreoffice_path: DEFAULT_LIBREOFFICE_PATH.to_string(),
            onlyoffice_path: DEFAULT_ONLYOFFICE_PATH.to_string(),
            wordcraft_path: DEFAULT_WORDCRAFT_PATH.to_string(),
            gridcraft_path: DEFAULT_GRID_CRAFT_PATH.to_string(),
            deckcraft_path: DEFAULT_DECK_CRAFT_PATH.to_string(),
            video_engine_fallback: DEFAULT_VIDEO_ENGINE_FALLBACK,
            video_subtitles: DEFAULT_VIDEO_SUBTITLES,
            video_engine_idle: EngineIdle::Away,
            f3d_idle: EngineIdle::Away,
            office_engine_idle: EngineIdle::Away,
            webview_idle: EngineIdle::Away,
            webview_pdf_idle: EngineIdle::Away,
            afk_timer_seconds: DEFAULT_AFK_TIMER_SECS,
            engine_give_up_seconds: DEFAULT_ENGINE_GIVE_UP_SECS,
            decode_budget_gb: DEFAULT_DECODE_BUDGET_GB,
            animated_webp_budget_mb: DEFAULT_ANIMATED_WEBP_BUDGET_MB,
            respect_away_timer: DEFAULT_RESPECT_AWAY_TIMER,
            video_hw_accel: DEFAULT_VIDEO_HW_ACCEL,
            hdr_tone_map: DEFAULT_HDR_TONE_MAP,
            hdr_exposure: DEFAULT_HDR_EXPOSURE,
            text_font_scale_percent: DEFAULT_TEXT_FONT_SCALE_PERCENT,
            text_scroll_far_edge_grace_pixels: DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS,
            text_show_extensionless: DEFAULT_TEXT_SHOW_EXTENSIONLESS,
            text_dont_preview_secrets: DEFAULT_TEXT_DONT_PREVIEW_SECRETS,
            pdf_autofocus: DEFAULT_PDF_AUTOFOCUS,
            pdf_full_mode: DEFAULT_PDF_FULL_MODE,
            solo_pin_mode: DEFAULT_SOLO_PIN_MODE,
            custom_preview_enabled: DEFAULT_CUSTOM_PREVIEW_ENABLED,
            excluded_extensions: Vec::new(),
            custom_presets: Vec::new(),
            image_extensions: Vec::new(),
            video_extensions: Vec::new(),
            ffmpeg_extensions: Vec::new(),
            audio_extensions: Vec::new(),
            text_extensions: Vec::new(),
            text_names: Vec::new(),
            archive_extensions: Vec::new(),
            office_extensions: Vec::new(),
            font_extensions: Vec::new(),
            design_extensions: Vec::new(),
            libre_extensions: Vec::new(),
            magick_extensions: Vec::new(),
            peazip_extensions: Vec::new(),
            calibre_extensions: Vec::new(),
            ebook_extensions: Vec::new(),
            vector_extensions: Vec::new(),
            f3d_extensions: Vec::new(),
        }
        .with_built_in_lists()
    }
}

impl AppConfig {
    /// Whether `path` is one the user excluded from every preview with
    /// `excluded_extensions`: the one answer every gate, list and engine asks before it
    /// decides a file has a preview.
    ///
    /// It is matched the way the archive list is — a bare extension against the file's last
    /// extension, and a dotted entry against the tail of the whole file name — so `zip`
    /// excludes `archive.zip` and `tar.gz` excludes `sources.tar.gz`.
    pub fn excludes(&self, path: &Path) -> bool {
        !self.excluded_extensions.is_empty()
            && crate::formats::archive_formats::claims_in(path, &self.excluded_extensions)
    }

    /// Which of `Pin Mode → Shortcuts`' three radio answers is in force: `Global Mode` when
    /// the mode or the older `pin_shortcuts_global_mode` switch says so, and the mode itself
    /// otherwise — `Explorer Only` or `In-Focus Only`. The menu and the press both read this
    /// one answer, so the bullet and the behaviour cannot disagree when a hand-edited file
    /// carries the keys inconsistently.
    pub fn pin_shortcuts_mode_in_force(&self) -> PinShortcutsMode {
        if self.pin_shortcuts_global_mode || self.pin_shortcuts_mode == PinShortcutsMode::Global {
            PinShortcutsMode::Global
        } else {
            self.pin_shortcuts_mode
        }
    }

    /// Whether a hover may be *raised*: the mode allows one and the toggle key's hover gate is on.
    ///
    /// An invocation answer, asked where a preview would be raised — never by the machinery
    /// behind one already up, which reads the gates as written (see `pin_enabled` in the
    /// preview window). The mode is the gate before the toggle gate: solo pin mode answers no
    /// here whatever the gate still holds for when the mode comes back.
    pub fn hover_gate_allows(&self) -> bool {
        self.preview_mode.allows_hover() && self.preview_enabled
    }

    /// Whether a pin may be taken up: the mode allows one and the toggle key's pin gate is on.
    /// In `HoverPromotion` this still answers yes for a hover on screen to promote — the mode's
    /// refusal there is of the cold press only (see `cold_pin_gate_allows`).
    pub fn pin_gate_allows(&self) -> bool {
        self.preview_mode.allows_pin() && self.pin_enabled
    }

    /// Whether a pin may be taken up with nothing on screen to promote: the mode allows a cold
    /// pin and the pin gate is on. `HoverPromotion` answers no here whatever the gates hold —
    /// a pin there is only ever a hover that was already alive.
    pub fn cold_pin_gate_allows(&self) -> bool {
        self.preview_mode.allows_cold_pin() && self.pin_enabled
    }

    /// Whether the gates leave a hand-invoked pin as the only preview this run can raise: no
    /// hover can be raised, and a cold pin can still be taken up.
    ///
    /// That is the solo pin mode `Document → Pin Mode → Full Mode in Solo Pin Mode` names — `Pin Mode Only`
    /// with the pin gate on, or `Both Mode` with the hover gate off and the pin gate on, in any
    /// toggle-key target. `Hover Preview + Promotion` answers no even with its hover gate off:
    /// it has no cold pin, so with hovers off nothing at all can be raised.
    pub fn only_a_hand_invoked_pin_is_available(&self) -> bool {
        !self.hover_gate_allows() && self.cold_pin_gate_allows()
    }

    /// Whether a document pin taken up now starts in `Full Mode`: the `Full Mode` row, except
    /// where the run is a solo pin mode (`only_a_hand_invoked_pin_is_available`) and `Solo Pin
    /// Mode` is off, which starts the pin as the single page this app draws itself.
    ///
    /// It is where a fresh pin's mode starts and nothing more: a pin already standing keeps its
    /// own mode, and a repin's ask (a standing pin's menu swap) is read ahead of this.
    pub fn pinned_document_starts_full(&self) -> bool {
        self.pdf_full_mode && (self.solo_pin_mode || !self.only_a_hand_invoked_pin_is_available())
    }

    /// What the toggle key turns on and off under the mode: the target as written in `Both`, and
    /// the one gate a solo mode stands under — the hover gate in `HoverOnly` and
    /// `HoverPromotion`, the pin gate in `PinOnly` (see `toggle_by_the_toggle_key`).
    pub fn toggle_key_target_in_effect(&self) -> ToggleKeyTarget {
        match self.preview_mode {
            PreviewMode::Both => self.toggle_key_target,
            PreviewMode::HoverOnly | PreviewMode::HoverPromotion => ToggleKeyTarget::HoverOnly,
            PreviewMode::PinOnly => ToggleKeyTarget::PinOnly,
        }
    }

    /// Whether the switch the toggle key throws is on right now: what the tray's **Enable Preview**
    /// row checks, so the row and the key are one switch in every mode and target. `Both` is one
    /// switch over the pair — on only while both gates are on. `toggle_by_the_toggle_key` throws
    /// this same switch (`!this`) and writes its value to the gate(s) the target names, so the
    /// checkmark and the action share this one rule.
    pub fn toggle_key_switch_is_on(&self) -> bool {
        match self.toggle_key_target_in_effect() {
            ToggleKeyTarget::Both => self.preview_enabled && self.pin_enabled,
            ToggleKeyTarget::HoverOnly => self.preview_enabled,
            ToggleKeyTarget::PinOnly => self.pin_enabled,
        }
    }

    /// Whether the pin gate is stranded: `Both` with the hover-only target leaves the pin gate
    /// off with no tray row of its own and no press of the toggle key that turns it, so no pin
    /// can ever be taken up until the mode or the target is chosen again.
    pub fn pin_gate_is_stranded(&self) -> bool {
        self.preview_mode == PreviewMode::Both
            && self.toggle_key_target == ToggleKeyTarget::HoverOnly
            && !self.pin_enabled
    }

    /// Put a stranded pin gate back on, leaving the hover gate and the target as they stand:
    /// true where the gate was restored.
    pub fn repair_stranded_pin_gate(&mut self) -> bool {
        if self.pin_gate_is_stranded() {
            self.pin_enabled = true;
            true
        } else {
            false
        }
    }

    /// This configuration with every extension list at what this build ships it with.
    ///
    /// The lists are not written out here one field each, which is what they used to be: what
    /// each one holds is a row of the table in `formats::lists`, and a kind added to the app is a
    /// row added to that. So the seventeen empty lists above are the only mention of them in this
    /// file, and it is this line that says what they are for.
    fn with_built_in_lists(mut self) -> Self {
        lists::reset_built_in(&mut self);
        self
    }
}
