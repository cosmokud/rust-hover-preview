//! Runtime configuration state: persisted `config.ini` settings, extension lists and
//! runtime-only flags. Fresh-install values come from `Default` (`super::defaults`,
//! `super::setting_types`).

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
    /// Runtime-only, never persisted: `config.ini` did not exist when loaded
    /// (`src/config/config/settings_io.rs`); carried across `reset_to_recommended`.
    pub is_first_run: bool,
    /// Whether a logon starts this app; a mirror of machine state (HKCU `Run` value or
    /// scheduled task; `src/app/startup.rs::machine`), not the authority. Default `true`.
    pub run_at_startup: bool,
    /// Whether a logon starts this app elevated (`System -> Run as Administrator`); default
    /// `false`.
    ///
    /// CONTRACT: the tray checkmark reads machine state — a highest-run-level scheduled task
    /// naming this copy, or the exe's compatibility-elevation mark (`app::startup::machine`).
    /// With `run_at_startup` on, `Run at Startup` registers that task instead of an HKCU `Run`
    /// value (a `Run` value can never elevate; `src/app/startup.rs`, `src/app/task.rs`). With
    /// `run_at_startup` off the choice is kept and nothing is written until logon start is on.
    pub run_as_administrator: bool,
    /// What an elevated run hands children: off launches through the Shell's unelevated token;
    /// on lets them inherit this process's elevated token (`System -> Elevate Hand-Offs
    /// (Warning)`). Default `false` (`DEFAULT_ELEVATE_HAND_OFFS`; `src/app/hand_off.rs`).
    pub elevate_hand_offs: bool,
    /// Whether the app checks GitHub for a newer release (`System -> Check for Updates`);
    /// default `true`. Start, every tray-menu open and `TIMER_CHECK` share one period
    /// (`update_check_hours`; `src/app/updates.rs::due_for_check`).
    pub check_for_updates: bool,
    /// Whether a found update installs without asking (`System -> Silent Auto-Update`); default
    /// `false`. Install runs only while `src/app/updates.rs::the_app_is_idle`; an update found
    /// over a pin, preview, menu or dialog stays owed (`AWAITING_INSTALL`) until idle.
    pub silent_auto_update: bool,
    /// Hours between update checks (`1..=168`, default `6`); one period shared by run start,
    /// tray-menu opens and `TIMER_CHECK`. Read per check (`src/app/updates.rs::check_interval`);
    /// clamped by `sanitize_update_check_hours`.
    pub update_check_hours: u64,
    /// Hover dwell before showing a preview; UNIT: milliseconds (default `0` = immediate).
    pub hover_delay_ms: u64,
    /// Hover gate standing after `preview_mode`: a hover is raised only when the mode allows
    /// hovers and this is on (`hover_gate_allows`). Flipped by the toggle key when the effective
    /// target is `Both` or `HoverOnly` (`toggle_key_target_in_effect`); the tray's `Enable
    /// Preview` checkmark reads `toggle_key_switch_is_on`. Default `true`.
    pub preview_enabled: bool,
    /// What this run may raise at all: `Both` (default), `HoverPromotion` (hovers + promotion-only
    /// pins), `HoverOnly`, or `PinOnly` (`PreviewMode`); both toggle gates stand after it.
    pub preview_mode: PreviewMode,
    /// Whether browse dialogs (Common Item Dialog) are previewed listings
    /// (`Preview Settings -> General -> Enable in Browse Dialogs`; default `true`).
    ///
    /// CONTRACT: class predicates stay dialog classes because hook callbacks may take no lock;
    /// the setting is published via `app::seam::BROWSE_DIALOG_PREVIEWS` and read in
    /// `src/app/seam.rs::a_listing_is_previewed`. Off, dialogs behave as before the feature.
    pub browse_dialog_preview_enabled: bool,
    /// Whether voidtools Everything result windows are previewed listings (`Preview Settings ->
    /// General -> Enable in Everything`; default `true`). Off,
    /// `src/app/seam.rs::a_listing_is_previewed` suppresses them via
    /// `app::seam::EVERYTHING_PREVIEWS`; class predicates stay lock-free
    /// (`src/shell/window_classes.rs::everything_class_matches`).
    pub everything_previews: bool,
    /// Whether Q-Dir panes are previewed listings (`Preview Settings -> General -> Enable in
    /// Q-Dir`; default `true`). Off, `src/app/seam.rs::a_listing_is_previewed` suppresses them via
    /// `app::seam::Q_DIR_PREVIEWS`; class predicate stays lock-free
    /// (`src/shell/window_classes.rs::q_dir_class_matches`).
    pub q_dir_previews: bool,
    /// Whether rustyfiles windows are previewed listings (`Preview Settings -> General -> Enable
    /// in rustyfiles`; default `true`). Match is GPUI class plus process image; off suppressed via
    /// `app::seam::RUSTYFILES_PREVIEWS` in `src/app/seam.rs::a_listing_is_previewed`.
    pub rustyfiles_previews: bool,
    /// Whether Arke windows are previewed listings (`Preview Settings -> General -> Enable in
    /// Arke`; default `true`). Off suppressed via `app::seam::ARKE_PREVIEWS`; class predicate
    /// stays lock-free (`src/shell/window_classes.rs::arke_class_matches`).
    pub arke_previews: bool,
    /// Whether other GPUI app windows (Zed and any `GPUI::Window`) are previewed (`Preview
    /// Settings -> General -> Enable in GPUI App`; default `false`). WHY off: the class is shared
    /// by all GPUI windows and generic rows often name no file path. Published as
    /// `app::seam::GPUI_APP_PREVIEWS`.
    pub gpui_app_previews: bool,
    /// Global toggle-key binding; default `f7` (`DEFAULT_TOGGLE_KEY`), same spellings as
    /// `pin_key`/`trigger_key`. Press flips the effective gate(s) and is never swallowed.
    pub toggle_key: String,
    /// Gate(s) the toggle key flips: `Both`, `HoverOnly` (default), or `PinOnly`
    /// (`ToggleKeyTarget`). Read only in `Both` mode; solo modes force the matching gate
    /// (`toggle_key_target_in_effect`).
    pub toggle_key_target: ToggleKeyTarget,
    /// Key or chord held to gate previews, by name; default `alt` (`DEFAULT_TRIGGER_KEY`), same
    /// binding spellings as `pin_key` (`src/shell/key_binding.rs`).
    pub trigger_key: String,
    /// What holding the trigger key does: `Disable` stops previews; `Enable` allows them
    /// (`TriggerKeyMode::allows_previews`; default `Disable`).
    pub trigger_key_mode: TriggerKeyMode,
    /// Whether the trigger key is watched; default `true`. Off binds nothing: previews behave as
    /// if no key were held whatever the mode says.
    pub trigger_key_enabled: bool,
    /// Whether the trigger key also reaches pins in `Disable` mode (default `false`).
    /// Off: while a pin is up (expanded or bubble) the hook ignores the trigger key, since a pin
    /// is the user's window. On: holding the key takes the pin down with the hovers. No effect in
    /// `Enable` mode (`Preview Mode -> Trigger Key`; `src/shell/explorer_hook/main_loop.rs`).
    pub trigger_key_affect_pin_mode: bool,
    /// Pin gate standing after `preview_mode`: the pin key is watched only when the mode allows a
    /// pin and this is on (`pin_gate_allows`); flipped by the toggle key only when its effective
    /// target is `Both` or `PinOnly`. Default `true`; no tray row of its own. INVARIANT: `Both`
    /// mode + `HoverOnly` target + this off strands the pin gate (`pin_gate_is_stranded`, repaired
    /// by `repair_stranded_pin_gate`).
    pub pin_enabled: bool,
    /// Whether a pin stays above other windows; default `true`. Off, it is an ordinary window in
    /// z-order and wears the app's taskbar button while up.
    pub pin_always_on_top: bool,
    /// Whether `Always on Top` also applies to detached windows (`Pin Mode -> Always on Top ->
    /// Shared Across Windows`; default `false`). Off, a detached window keeps the always-on-top
    /// answer it was detached with (`pin_always_on_top_for`).
    pub pin_always_on_top_affect_detached_window: bool,
    /// Key binding that pins the preview on screen; default `mouse3,space` (`DEFAULT_PIN_KEY`,
    /// `src/shell/key_binding.rs`). Same binding spellings as `trigger_key`/`toggle_key`.
    pub pin_key: String,
    /// Where the pin's minimize button puts it: round desktop bubble (`Bubble`, default) or the
    /// app's taskbar button (`Taskbar`) (`PinMinimizeTo`).
    pub pin_minimize_to: PinMinimizeTo,
    /// What a pin swap does with the size bound: `UntilResized` (default) carries the pin's
    /// current bound; `UseScalingSettings` drops it and recomputes from the scaling settings
    /// (`src/ui/preview_window/pin_swap.rs::pin_swap_space_for`).
    pub pin_scaling_mode: PinScalingMode,
    /// Whether a double-click on a pin centres it on its screen without resizing (default `true`).
    /// A centred window stays put (`src/ui/preview_window/pin_geometry.rs::centred_box`). When
    /// `pin_double_click_reset_size` is also on, that reset takes precedence and also centres.
    pub pin_double_click_center: bool,
    /// Whether that double-click also resets the pin to the size its kind's scaling setting asks
    /// for, in the middle of its screen (default `true`), instead of only centring. Read only when
    /// `pin_double_click_center` is on; off = centre alone. Reset goes through the pin loop as
    /// `PreviewMessage::PinBox` (`src/ui/preview_window/pin_geometry.rs::reset_pinned_size`).
    pub pin_double_click_reset_size: bool,
    /// Whether collapsing a pin to its bubble pauses a playing video and resumes at the same
    /// second when restored; default `true` (off keeps playing). See
    /// `src/ui/preview_window/pin_bubble.rs::bubble_playback_to_park`.
    pub pin_pause_video: bool,
    /// Same bubble pause/resume for a pinned sound (default `true`); a separate switch because a
    /// film and a sound want different quiet (`pin_pause_video`).
    pub pin_pause_audio: bool,
    /// Whether a pin follows the listing: a clicked or keyboard-selected file replaces the pin's
    /// file in place (`Pin Mode -> Update Preview`; default `true`). Off, the pin keeps its file
    /// until closed.
    ///
    /// WHY separate setting: a pin is a window to read or work in; swapping on every listing key
    /// would make it unreadable.
    pub pin_update_enabled: bool,
    /// Whether that following also includes pointer hover, not only click/key picks (default
    /// `false`). On: the pin shows whatever the pointer settles on (Quick Look style); off:
    /// crossing a listing leaves it alone (`pin_update_enabled`).
    pub pin_update_on_hover: bool,
    /// Whether an update also raises a non-always-on-top pin in front of what it was behind
    /// (temporarily topmost while the user stays at the listing, including on arrival) without
    /// taking the keyboard (`Move to Top`; default `true`). Always-on-top pins and bubbles are
    /// unaffected (`src/ui/preview_window/pin_lifecycle.rs::a_pin_may_hold_the_front`).
    pub pin_update_move_to_top: bool,
    /// Walk pool for a pin anchored on a picture: `Category` (default, pictures only) or `All`
    /// (`PinNavFileTypes`; `Pin Mode -> Navigation -> Image`).
    pub pin_nav_image: PinNavFileTypes,
    /// Walk pool for a pin anchored on a video: `Category` (default, videos only) or `All`
    /// (`DEFAULT_PIN_NAV_VIDEO`).
    pub pin_nav_video: PinNavFileTypes,
    /// Walk pool for a pin anchored on a sound: `Category` (default, sounds only) or `All`
    /// (`DEFAULT_PIN_NAV_AUDIO`).
    pub pin_nav_audio: PinNavFileTypes,
    /// Walk pool for a pin anchored on any other file: `All` (default, every previewable file) or
    /// `Category` (`DEFAULT_PIN_NAV_OTHERS`).
    pub pin_nav_others: PinNavFileTypes,
    /// Whether the pin's menu moves to `Ctrl`+right-click, leaving plain right-click to navigate
    /// (default `false`; `Pin Mode -> QoL`). Plain right-click navigates only on a body page;
    /// caption, sound card, text page and Chromium PDF viewer still open the menu
    /// (`src/ui/preview_window/pin_menu.rs::pin_right_click_answer`).
    pub pin_ctrl_right_click_menu: bool,
    /// How much a pin caption shows after the file name: `FilenameOnly`, `Standard` (default), or
    /// `Verbose` facts (`PinInfoMode`; `Information -> Verbosity -> Pin Mode`).
    pub pin_info_mode: PinInfoMode,
    /// How much a hover chrome bar/footer shows after the file name: `Standard` (default),
    /// `Verbose`, or `ExtremelyDetailed` (shown as `More Verbose`) (`HoverInfoMode`;
    /// `Information -> Verbosity -> Hover Preview`).
    pub hover_info_mode: HoverInfoMode,
    /// Hover chrome style: opaque `ChromeBar` above preview, translucent `ChromeBarTransparent`
    /// over it, `InfoPanel` beside/around it, or `None` (default) (`HoverChromeBar`;
    /// `Information -> Info Panel`).
    pub hover_chrome_bar: HoverChromeBar,
    /// Info-panel side relative to the preview: `Best` (default; layout picks most room), `Top`,
    /// `Bottom`, `Left`, or `Right` (`InfoPanelPosition`; `Information -> Info Panel -> Position`).
    pub hover_info_panel_position: InfoPanelPosition,
    /// Fact arrangement when the panel sits top/bottom: `SingleLine` (default) or one to five
    /// columns (`InfoPanelMode`; `DEFAULT_INFO_PANEL_HORIZONTAL`).
    pub hover_info_panel_horizontal: InfoPanelMode,
    /// Fact arrangement when the panel sits left/right: `OneColumn` (default) to `FiveColumns`
    /// (`InfoPanelMode::VERTICAL`; `DEFAULT_INFO_PANEL_VERTICAL`).
    pub hover_info_panel_vertical: InfoPanelMode,
    /// Whether the info panel persists beside a pinned preview and follows its updates (default
    /// `false`; `Information -> Info Panel -> Persist in Pin Mode`). GOTCHA: effective only when
    /// `hover_chrome_bar == HoverChromeBar::InfoPanel`
    /// (`src/ui/preview_window/pin_info.rs::current_pin_info_panel_mode`).
    pub hover_info_panel_persist_in_pin_mode: bool,
    /// Transparency of the translucent hover chrome bar; UNIT: percent `0` opaque..`100` gone
    /// (`sanitize_hover_chrome_transparency` clamps). Default `25`; hand-edited `config.ini` only.
    pub hover_chrome_transparency: u32,
    /// What a pin does when it loses focus or the user works elsewhere: `Nothing` (default) keeps
    /// it standing; `Close` closes on focus loss or first outside press (`PinOutOfFocus`). Detached
    /// pins are never closed (`src/ui/preview_window/pin_lifecycle.rs::a_pin_may_close_out_of_focus`).
    pub pin_out_of_focus: PinOutOfFocus,
    /// Whether `Close` also closes an `Always on Top` pin; default `false` leaves always-on-top
    /// pins standing (`Pin Mode -> Out of Focus -> Affect Always On Top`). Read only when
    /// `pin_out_of_focus == Close`.
    pub pin_out_of_focus_affect_always_on_top: bool,
    /// Reach of the pin shortcut beyond the focused pin: `Global` (anywhere), `ExplorerOnly`
    /// (Explorer or supported listing foreground), or `InFocusOnly` (default) (`PinShortcutsMode`;
    /// `Pin Mode -> Shortcuts`). Legacy booleans are kept in step by `set_pin_shortcuts_mode`;
    /// `pin_shortcuts_mode_in_force` ORs `pin_shortcuts_global_mode` in for hand edits.
    pub pin_shortcuts_mode: PinShortcutsMode,
    /// Legacy `Global Mode` switch (default `false`); `pin_shortcuts_mode_in_force` ORs it in, so
    /// `true` forces `Global` over `pin_shortcuts_mode`. Kept in step by `set_pin_shortcuts_mode`;
    /// seeds `pin_shortcuts_mode` when that key is absent (`src/config/config/ini_mapping.rs`).
    pub pin_shortcuts_global_mode: bool,
    /// Legacy `Explorer Only` switch (default `false`; `In-Focus Only` is the default mode). Only
    /// consulted when `pin_shortcuts_mode` is absent in `config.ini` to seed that field; runtime
    /// reach reads `pin_shortcuts_mode_in_force`, never this. Written in step by
    /// `set_pin_shortcuts_mode`.
    pub pin_shortcuts_explorer_only: bool,
    /// Whether any shortcut mode reaches an `Always on Top` pin that does not hold the keyboard
    /// (default `true`; `Pin Mode -> Shortcuts -> Affect Always On Top`). Detached pins are always
    /// immune (`src/ui/preview_window/pin_lifecycle.rs::global_mode_reaches_the_pin`).
    pub pin_shortcuts_global_mode_affect_always_on_top: bool,
    /// Whether the pin shortcut wins over a conflicting Space action of the file on screen (video
    /// pause, sound hold, Chromium document scroll); default `false` leaves the file's own
    /// shortcut in charge (`Pin Mode -> Shortcuts -> Prioritize Shortcuts`).
    pub pin_shortcuts_prioritize: bool,
    /// Key that opens a focused pin's file in its default app; default `enter`
    /// (`DEFAULT_PIN_OPEN_KEY`), same binding spellings as `pin_key`.
    pub pin_open_key: String,
    pub follow_cursor: bool,
    pub bypass_placement: bool,
    /// How far a preview stays clear of the item it is about (pointer item or keyboard focus):
    /// `Filename` (default) keeps the drawn name extent clear, not its whole column;
    /// `FilenameColumn` avoids the whole name column; `Details` avoids every item column; `Off`
    /// leaves placement modes alone (`AvoidMode`; `DEFAULT_AVOID_MODE`).
    pub avoid_mode: AvoidMode,
    /// Re-hover delay for a suppressed same-file preview; UNIT: milliseconds (default `200`).
    /// Effective wait is `max(hover_delay_ms, this)` (`src/shell/explorer_hook/main_loop.rs`;
    /// `DEFAULT_SAME_FILE_REHOVER_DELAY_MS`).
    pub same_file_rehover_delay_ms: u64,
    /// Pointer rest time required before a preview appears; UNIT: milliseconds (default `0`, no
    /// wait). Applies to pointer hovers only; keyboard previews are not gated
    /// (`src/shell/explorer_hook/main_loop.rs`; `DEFAULT_SETTLING_DELAY_MS`).
    pub settling_delay_ms: u64,
    /// Whether Explorer keyboard input holds back a parked pointer and owns the screen (default
    /// `true`). On: a file under a pointer not moved since a key press does not preview until the
    /// pointer moves, wheels, or a folder change hands control over. Off: pointer hover previews
    /// regardless of keyboard state, and a key on an item with no preview leaves that hover
    /// standing (`src/shell/explorer_hook/main_loop.rs`).
    pub prioritize_keyboard: bool,
    /// Explorer-focus hook loop tick; UNIT: milliseconds (default `15`; clamped `8..=1000` by
    /// `sanitize_tick_ms`). Bounds answer latency for moves and parked-pointer re-reads and the
    /// per-tick cost of crossing into Explorer. Keyboard focus probes keep their own interval;
    /// folder, display and state checks use separate amortization clocks
    /// (`src/shell/explorer_hook/main_loop.rs`).
    pub tick_ms: u64,
    /// Delay after a hover load starts before the waiting spinner shows; UNIT: milliseconds
    /// (`0` = show with the load; default `250`; clamped `<=10000` by `sanitize_spinner_delay_ms`).
    /// One timing for every preview kind (decode, Office render, browser start).
    pub spinner_delay_ms: u64,
    /// Phase-1 return swing of a pinned image brought within a zoom notch of fit; UNIT:
    /// milliseconds (`0` disables the bounce; default `100`; clamped `<=10000` by
    /// `sanitize_pin_zoom_bounce_ms`; `src/ui/preview_window/pin_zoom.rs::bounce_swing`).
    pub pin_zoom_bounce_ms: u64,
    /// Enables the phase-2 overshoot past centre after the image moves home; default `true`.
    /// Effective only with `pin_zoom_bounce_speed_ms > 0` and `pin_zoom_bounce_power > 0`.
    pub pin_zoom_bounce_gate: bool,
    /// Phase-2 overshoot duration after the image moves home; UNIT: milliseconds (`0` disables
    /// the overshoot; default `0`; clamped `<=5000` by `sanitize_pin_zoom_bounce_speed_ms`).
    /// Swing is `-power * sin(pi * t)` over this duration.
    pub pin_zoom_bounce_speed_ms: u64,
    /// Peak phase-2 overshoot as a fraction of the pan offset; UNIT: fraction `0.0..=1.0`
    /// (default `0.04`). GOTCHA: `sanitize_pin_zoom_bounce_power` reads values `> 1.0` as percent
    /// (`v / 100`), maps negative/non-finite to `0.0`, then clamps.
    pub pin_zoom_bounce_power: f32,
    /// Vertical alignment offset for the audio card's mark beside the filename; UNIT: physical px
    /// added raw to the mark centre, not DPI-scaled
    /// (`src/text/audio_preview/card.rs::AudioPreviewOptions`; default `0.0`; clamped
    /// `-100.0..=100.0` by `sanitize_audio_mark_offset_y`, non-finite -> default).
    pub audio_mark_offset_y: f32,
    /// Playback cap for animated WebP; UNIT: frames/s, `1..=90`, `0` -> default `90`
    /// (`sanitize_webp_playback_fps`; hand-edited `config.ini`, no tray row).
    pub webp_playback_fps: u32,
    /// Top of a pinned animation's FPS slider; the groove maps linearly `1..=animated_fps_max` fps
    /// and the thumb opens at the file's detected pace (`PinFps::detected`). Default `180`; clamped
    /// `1..=960` by `sanitize_animated_fps_max`; ceiling only, a slower file keeps its own pace.
    pub animated_fps_max: u32,
    /// Decoded-image cache budget; UNIT: megabytes (default `128`, clamped `<=16384` by
    /// `sanitize_image_cache_mb`). `0` disables caching (every preview re-decoded). A single frame
    /// larger than the whole budget is not cached at all
    /// (`src/ui/preview_window/image_cache.rs::image_cache_put_into`).
    pub image_cache_mb: u32,
    /// Budget for in-memory caches holding no decoded frames: parsed text documents, archive
    /// listings, and the one converted PNG too large for the frame cache; UNIT: megabytes (default
    /// `128`, clamped `<=16384`; `Performance -> Memory -> Others`). Measured in held bytes,
    /// evicted LRU until within budget; `0` holds nothing between hovers (same as
    /// `image_cache_mb = 0`). Read per hover via `others_cache_limit_bytes`
    /// (`src/config/config/defaults.rs`).
    pub others_cache_mb: u32,
    /// Backdrop for pictures and other self-drawn previews; also PDF/Ebook pages, text frames and
    /// Office document pages. Default `Checkerboard` (`formats::routing::backdrop_of`,
    /// `DEFAULT_IMAGE_BACKGROUND`).
    pub image_background: TransparentBackground,
    /// Whether EXIF is applied to pictures (orientation) and shown on the details card; default
    /// `true` — orientation lives in EXIF (`src/formats/metadata.rs`).
    pub metadata_exif: bool,
    /// Whether IPTC is shown on the details card; default `false`. Editorial text only, never pixels.
    pub metadata_iptc: bool,
    /// Whether XMP is shown on the details card and its orientation used when EXIF is off or
    /// absent; default `false` (`src/formats/metadata.rs::Metadata::orientation`).
    pub metadata_xmp: bool,
    /// Whether a C2PA provenance box is shown on the details card; default `false`.
    pub metadata_c2pa: bool,
    /// Whether an embedded ICC profile is applied to the picture's colours; default `false`.
    pub metadata_icc: bool,
    /// Whether camera maker notes are summarized on the details card; default `false`.
    pub metadata_maker_notes: bool,
    /// Backdrop for the band exposed when a zoomed pinned picture moves off its window.
    ///
    /// Read only for that band and only when the picture is opaque
    /// (`src/ui/preview_window/pin_model.rs::pinned_band_backdrop`); a transparent picture keeps
    /// its kind's backdrop. Menu offers black (default), white and checkerboard;
    /// `sanitize_zoom_background` maps hand-edited `transparent` -> black.
    pub zoom_background: TransparentBackground,
    /// Backdrop a font specimen page is drawn over; default `White`.
    /// `Transparent` has its own ink rule: light glyphs (`#f2f2f2`) with a dark text-shadow so
    /// text reads over any desktop (`src/engines/webview_preview/pages.rs::specimen_ink`).
    pub font_background: TransparentBackground,
    /// Backdrop a `.dds` texture is drawn over; default `White`.
    ///
    /// Texture alpha is often a mask, height or roughness rather than transparency, and DX10
    /// "opaque" textures are drawn as if every texel were. Menu offers only the two pages (black,
    /// white); `sanitize_dds_background` maps hand-edited `transparent`/`checkerboard` -> `White`
    /// (`src/readers/dds_image.rs`).
    pub dds_background: TransparentBackground,
    /// Backdrop a design document is drawn over; default `Checkerboard`.
    /// Design previews use the file's merged/flattened picture, whose transparency belongs to the
    /// document (not a texture's alpha).
    pub design_background: TransparentBackground,
    /// Backdrop a page of HTML is drawn over; default `White`.
    /// Menu offers black, white and checkerboard (no transparent: markup brings its own colours);
    /// hand-edited `transparent` maps to `White` via `sanitize_html_background`.
    pub html_background: TransparentBackground,
    /// Backdrop a vector drawing (SVG or metafile) is drawn over; default `Checkerboard`.
    /// For the engine-drawn SVG half the browser is given a colour only, so the page paints the
    /// checkerboard squares itself (`src/engines/webview_preview/pages.rs::frame_page`).
    pub vector_background: TransparentBackground,
    /// Video soundtrack volume; UNIT: percent `0..=100` (`sanitize_volume` clamps; menu values not
    /// required); default `0` (silent). Detached windows read their own remembered level instead
    /// (`app::detach::detached_volume`).
    pub video_volume: u32,
    /// Sound-file preview volume; UNIT: percent `0..=100` (`sanitize_volume`), default `10`.
    /// Separate from `video_volume` because a sound preview is the sound itself, not a picture's
    /// soundtrack; files the probe found to hold no picture route here too
    /// (`src/ui/preview_window/audio_engine.rs::current_audio_volume`). Detached windows read their
    /// own remembered level instead.
    pub audio_volume: u32,
    /// Where a hovered sound starts: `Remember` (default; per-file resume kept in memory and temp
    /// across runs), `Start`, `Middle`, or `Random` (`AudioSeek`). Read when playback starts, so a
    /// change applies from the next hover
    /// (`src/ui/preview_window/audio_engine.rs::current_audio_seek`).
    pub audio_seek: AudioSeek,
    /// Top of the beat band (Hz) a sound card's ripples follow (hovered and pinned alike,
    /// `src/ui/preview_window/audio_engine.rs::current_beat_hz`); bottom fixed at `MIN_BEAT_HZ`
    /// (20), top clamped `20..=16000`, default `Top(250)`, or `Off` (`BeatHz`).
    pub beat_hz: BeatHz,
    /// Where a pinned sound starts: its own answer to `audio_seek` (default `Start`,
    /// `DEFAULT_PIN_MODE_AUDIO_SEEK`). Read at player start; a sound already playing is not moved
    /// (`AudioSeek`).
    pub pin_mode_audio_seek: AudioSeek,
    /// Pinned sound behaviour at end of file: `Pause`, `Loop` (default), or `Continue` to the next
    /// file (`PinEndOfFile`).
    pub pin_mode_audio_end_of_file: PinEndOfFile,
    /// Whether a pinned sound's next file is random rather than the folder neighbour; default
    /// `false`. Asked by end-of-file `Continue` and the pin's next key/button
    /// (`src/ui/preview_window/pin_walk.rs`).
    pub pin_mode_audio_shuffle: bool,
    /// Whether a pinned sound's playlist band camera follows walk steps (`Next`, `Previous`,
    /// end-of-file `Continue`); default `true`. Hand/listing picks do not move it; off leaves the
    /// band where the hand left it (`src/ui/preview_window/pin_playlist.rs::the_camera_follows_a_seek`).
    pub pin_mode_audio_camera_follows: bool,
    /// Whether taking a sound up pinned opens its playlist band; default `false` (`Audio -> Pin
    /// Mode -> Playlist -> Always Open Playlist`). On: opens only when no band is already open and
    /// the pin shows a sound card; off: band state carries from the previous pin
    /// (`src/ui/preview_window/pin_playlist.rs::open_for_the_card`).
    pub pin_mode_audio_playlist_always_open: bool,
    /// Pinned film end-of-file behaviour: `Pause`, `Loop` (default), or `Continue`
    /// (`PinEndOfFile`).
    pub pin_mode_video_end_of_file: PinEndOfFile,
    /// Whether a pinned film's next file is random rather than the folder neighbour; default `false`.
    pub pin_mode_video_shuffle: bool,
    /// Whether a pinned picture's next file is random rather than folder order; default `false`.
    /// Pictures have no end-of-file step; only next key/button ask this.
    pub pin_mode_image_shuffle: bool,
    /// Whether a hovered film loops; default `true` (off stops at the end).
    pub video_loop: bool,
    /// Whether a hovered sound loops; default `true` (off stops at the end).
    pub audio_loop: bool,
    /// Whether a sound's loudness is measured and normalized to one level before playback
    /// (`Normalize (Expensive)`; default `false`).
    ///
    /// WHY separate from volume: volume is how loud this app plays; normalization is where the
    /// file's own loudness is counted from. Requires FFmpeg to measure and apply gain, so without
    /// it the setting is a no-op and the tray greys the row
    /// (`src/formats/codecs.rs::normalize_available`).
    pub normalize_volume: bool,
    /// Whether a video's soundtrack is normalized on the same terms as `normalize_volume` (default
    /// `false`; separate switch because films are watched for picture while sound files are the
    /// sound). No-op and greyed without FFmpeg.
    pub normalize_video_volume: bool,
    /// Whether releasing a pin's volume knob writes the level to `audio_volume` for later hovers
    /// and keeps it across pin file swaps; default `true`. Off: the knob is that pin window's level
    /// only and nothing is written. GOTCHA: detached windows never write settings; they keep a
    /// per-window remembered level
    /// (`src/ui/preview_window/pin_chrome_layout.rs::remember_pin_volume`).
    pub remember_audio_volume: bool,
    /// Same remembered-knob switch for a pinned video's soundtrack (default `true`);
    /// `src/ui/preview_window/pin_chrome_layout.rs::remember_pin_volume`.
    pub remember_video_volume: bool,
    /// Picture scale relative to the file's own size: `Percent` (default `100`), `fit` to the
    /// layout room, or reduced fit (`PreviewScale`; `sanitize_preview_scale_percent` clamps).
    pub preview_scale: PreviewScale,
    /// Video scale relative to its probed first-frame size, same answers as `preview_scale`;
    /// default `Percent(100)`. Separate setting because videos are sized as a watchable window
    /// rather than a picture studied at native size.
    pub video_scale: PreviewScale,
    /// Sound card scale as a share of display room (a card has no file bitmap to scale); default
    /// `Percent(10)`; `sanitize_audio_scale_percent` maps `0` -> default and clamps `1..=100`.
    /// Card height follows its font.
    pub audio_scale: PreviewScale,
    /// Animated picture scale relative to its decoded-frame size, same answers as `preview_scale`;
    /// default `Percent(100)`. Applies to every moving picture (`PictureNature::moves` in
    /// `src/formats/head.rs`: multi-frame GIF/APNG/WebP, HEIF/AVIF sequence, animated JXL, MNG);
    /// a still file uses `preview_scale`. GOTCHA: when `animated_scale == preview_scale` the
    /// animation probe is skipped (`src/ui/preview_window/preview_scale.rs::animated_scale_for`).
    pub animated_scale: PreviewScale,
    /// PDF (`Ebook`) page and comic plate scale as a share of display room; default `FitToScreen`.
    /// Both follow display room: `50%` halves the room (not the page/plate) and percentages
    /// `>= 100` behave as `FitToScreen` (`src/ui/preview_window/preview_scale.rs::fit_reduced`).
    /// Separate from `vector_scale` because pages and drawings are sized differently.
    pub ebook_scale: PreviewScale,
    /// Page scale for the `Document` kind (`PreviewType::Document`/`Libre`), as a share of
    /// the display room; default `FitToScreen`.
    /// CONTRACT: one setting covers both a page an Office application exported and a page a
    /// render engine converted (`scale_of_kind`). `Percent(<100)` -> `FitToScreenReduced(n)`,
    /// `Percent(>=100)` -> `FitToScreen`, an existing `FitToScreenReduced` is kept
    /// (`src/ui/preview_window/preview_scale.rs::fit_reduced`).
    /// GOTCHA: the workbook raster fallback (no page export) is not a page: it follows the
    /// share of its own pixels and is never enlarged past its own pixels unless a hand-edited
    /// percent > 100 does, capped by `scale_in_room` (`bitmap_at_display_scale`); a document with
    /// no page yet is placed at `Percent(100)` (spinner).
    pub document_scale: PreviewScale,
    /// Font-specimen scale as a share of the display room, same answers as the document
    /// scales; default `Percent(50)` (`DEFAULT_FONT_SCALE_PERCENT`); applied by
    /// `fit_reduced`.
    /// UNIT: share of the nominal 1500x1000 specimen box
    /// (`src/readers/font_preview/specimen.rs::SPECIMEN_WIDTH`) — a font holds outlines and no
    /// size of its own, so `50%` is half the room the specimen would take at its largest.
    pub font_scale: PreviewScale,
    /// Design-document scale as a share of the display room, same answers as the document
    /// scales; default `FitToScreen`; applied by `fit_reduced`.
    /// WHY separate from `preview_scale`: the input is a whole document — the
    /// merged/flattened picture the format keeps or the engine page
    /// (`src/ui/preview_window/load.rs::load_design_preview`) — so the share is of the display,
    /// not of the raster's own pixel size.
    pub design_scale: PreviewScale,
    /// 3D (`PreviewType::Models`) scale as a share of the display room; default
    /// `FitToScreen`; applied by `fit_reduced`.
    /// A scene has no own size: f3d draws it at whatever box it is given, so the share scales
    /// the nominal 1280x800 box (`src/formats/f3d_render.rs::model_box`) rather than a file
    /// size (`src/ui/preview_window/preview_scale.rs::scale_of_kind`).
    pub model_scale: PreviewScale,
    /// Vector-drawing scale (`PreviewType::Vector`: SVG page in WebView2, replayed metafile)
    /// as a share of the display room, same answers as the document scales; default
    /// `FitToScreen`.
    /// Both halves are redrawn at any box asked, so the share is of the room (free quality,
    /// never an enlargement of a bitmap); applied by `fit_reduced`.
    pub vector_scale: PreviewScale,
    /// Maximum measure room for a text page, as a share of the work area; default
    /// `FitToScreen`.
    /// CONTRACT: a ceiling on the room in which text is measured (rows/columns), not a zoom —
    /// a page that takes less keeps its own box, and shares `>= 100%` clamp to the whole work
    /// area (`src/ui/preview_window/dimensions.rs::text_box_room`).
    pub text_scale: PreviewScale,
    /// 1-based face index shown from a `.ttc` collection; default `1`, clamped `1..=10`
    /// (`sanitize_ttc_face`). Hand-edited `config.ini`, no tray row.
    /// A page cannot name a face inside a collection, so the chosen face is extracted to a
    /// font file for the engine
    /// (`src/readers/font_preview/specimen.rs::browser_source`).
    /// GOTCHA: `configured_face` only subtracts 1; clamping to the faces a collection holds is in
    /// `src/readers/font_preview/font_tables.rs::{collection_tables,collection_face}`. The specimen
    /// title shows `(<n> of <faces>)` only when `faces > 1`.
    pub ttc_face: u32,
    pub theme: TextTheme,
    /// UI language: `"system"` (default, `DEFAULT_LANGUAGE`; Windows UI language) or a locale
    /// code such as `ja-JP`; blank trims to `"system"` (`sanitize_language`).
    /// CONTRACT: a code no loaded locale matches displays English but stays in `config.ini`
    /// (`src/lang/mod.rs::resolve`; tray marks the language in force). Files load from baked
    /// `lang/<locale>.json` plus `<config folder>/lang/<locale>.json` (`AppConfig::lang_dir`).
    pub language: String,
    pub markdown_mode: MarkdownMode,
    /// Whether `.htm`/`.html` are drawn as pages by WebView2 instead of shown as markup
    /// (`Preview Settings -> Text -> Render HTML`); default `false` (`DEFAULT_RENDER_HTML`).
    /// Only those two names are affected (`src/formats/text_formats.rs::is_html_extension`);
    /// all other text-list names, `.xhtml` included, stay on the text preview, and a machine
    /// without WebView2 keeps the text preview regardless
    /// (`src/engines/webview_preview/api.rs::draws`).
    /// GOTCHA: when engine-drawn the page is sized from `document_scale`, not `text_scale`
    /// (`src/ui/preview_window/preview_scale.rs::scale_of_kind`).
    pub render_html: bool,
    /// Picture previews gate (`PreviewType::Images` and `PreviewType::Magick`;
    /// `Preview Types -> Image`); default `true`.
    /// One gate for pictures decoded here/through WIC and for ImageMagick-developed ones:
    /// `[magick]` names go straight to ImageMagick, `[image]` names try native readers first
    /// with ImageMagick behind them (`src/formats/routing.rs` reader chain). An ImageMagick
    /// result is a PNG frame drawn at the picture scale over `image_background`, cached in
    /// memory (`image_cache_mb`) and on disk (`image_disk_cache_mb`).
    pub image_preview_enabled: bool,
    /// Video previews gate (`PreviewType::Videos`; `Preview Types -> Video`); default `true`.
    pub video_preview_enabled: bool,
    /// Sound previews gate (`PreviewType::Audio`; `Preview Types -> Audio`); default `true`.
    /// Covers the sound card and both playback engines (Windows media engine, FFmpeg's
    /// player): one `[audio]` list, and which engine plays a file is the machine's answer
    /// (`src/formats/audio_formats.rs`, `src/readers/audio_track.rs`).
    pub audio_preview_enabled: bool,
    /// Text previews gate (`PreviewType::Text`; `Preview Types -> Text`); default `true`.
    /// Extra text-only gates: `text_show_extensionless` and `text_dont_preview_secrets`
    /// (`src/formats/routing.rs::named_as`).
    pub text_preview_enabled: bool,
    /// Book previews gate (`PreviewType::Ebook` for PDF/comic pages and
    /// `PreviewType::Calibre` for converted ebooks; `Preview Types -> Ebook`); default
    /// `true`.
    pub ebook_preview_enabled: bool,
    /// Archive-listing gate (`PreviewType::Archives` and `PreviewType::Peazip`;
    /// `Preview Types -> Archive`); default `true`.
    /// One gate for archives listed in-process and `[peazip]` names listed by installed
    /// PeaZip; both produce the same contents page.
    pub archive_preview_enabled: bool,
    /// Office/document previews gate (`PreviewType::Document` and `PreviewType::Libre`;
    /// `Preview Types -> Document`); default `true`.
    /// One gate for both page sources — an Office application's own export and a render
    /// engine's conversion — because both draw a page at `document_scale`; which source
    /// handles a file is decided per machine and format
    /// (`src/formats/office_formats.rs::page_engine`).
    pub document_preview_enabled: bool,
    /// Font-specimen previews gate (`PreviewType::Fonts`; `Preview Types -> Font`); default
    /// `true`.
    pub font_preview_enabled: bool,
    /// Design-document/project previews gate (`PreviewType::Design`; `Preview Types ->
    /// Design`); default `true`.
    pub design_preview_enabled: bool,
    /// Vector-drawing previews gate (`PreviewType::Vector`; `Preview Types -> Vector`);
    /// default `true`.
    pub vector_preview_enabled: bool,
    /// 3D-model previews gate (`PreviewType::Models`; `Preview Types -> 3D`); default `true`.
    /// An installed f3d is the only drawer; routing checks this gate in `claim_libre` (3D
    /// viewer exclusion) and `enabled_in` (`src/formats/routing.rs`).
    pub f3d_preview_enabled: bool,
    /// Disk budget (MB) for rendered document pages; default `256`
    /// (`DEFAULT_DOCUMENT_CACHE_MB`).
    /// Pages are PDF/PNG/BMP files under `%TEMP%\rust-hover-preview\document`, keyed by
    /// document, version and drawing engine; evicted least-recently-used first via an
    /// in-memory access index (`src/engines/document_cache.rs`). Tray:
    /// `Performance -> Disk Cache -> Document`.
    pub document_cache_mb: u32,
    /// Disk budget (MB) for ImageMagick-developed pictures; default `512`
    /// (`DEFAULT_IMAGE_DISK_CACHE_MB`). Holds the PNG each conversion wrote under
    /// `%TEMP%\rust-hover-preview\image` with the same LRU index as `document_cache_mb`
    /// (`src/engines/document_cache.rs::image_folder`). Tray: `Performance -> Disk Cache ->
    /// Image`.
    /// Distinct from `image_cache_mb` (decoded frames in RAM); document-pipeline PNGs
    /// (slides, workbook fallback) stay under `document_cache_mb`.
    pub image_disk_cache_mb: u32,
    /// Disk budget (MB) shared by extracted subtitle folders and cached audio-track info;
    /// default `128` (`DEFAULT_GENERAL_DISK_CACHE_MB`). Tray: `Performance -> Disk Cache ->
    /// General`.
    /// Holds `<key>/sub<i>.<ext>` + `<key>/fonts/` per film
    /// (`src/ui/preview_window/subtitle_files.rs`) and `audio-track-<hash>` files
    /// (`src/readers/audio_track/disk.rs`) under `%TEMP%\rust-hover-preview\general`, evicted
    /// oldest-written first (mtime;
    /// `src/ui/preview_window/subtitle_files.rs::trim_folder`); at `0` nothing is extracted and
    /// each sound is read again.
    /// WHY: an embedded-subtitle filter streams the whole film to reach the first subtitle
    /// (measured 14 904 ms / 1 423 MB on a cold 1.4 GB MKV vs 492 ms / 41 MB from the
    /// extracted `.ass`).
    pub general_disk_cache_mb: u32,
    /// Which engine renders Office documents (`Engine -> Office Engine`); default
    /// `MicrosoftOffice` (`DEFAULT_OFFICE_ENGINE`). Latched per preview via
    /// `office_engine_in_effect` (`src/config/config/engines_in_effect.rs`) so a tray change
    /// applies to the next document, not the one on screen.
    pub office_engine: OfficeEngine,
    /// Engine asked when `office_engine` cannot read a document at all
    /// (`Engine -> Office Engine -> Fallback`); default `Best` (`DEFAULT_OFFICE_FALLBACK`).
    /// `Best` walks installed engines in app order (Microsoft Office, LibreOffice, ONLYOFFICE,
    /// WordCraft, GridCraft, DeckCraft); a named `OfficeFallback` asks only that engine
    /// (ArtCraft = the trio member matching the document family). Not used when the front
    /// engine reads the file and then fails (`src/formats/office_formats.rs::for_document`).
    pub office_fallback: OfficeFallback,
    /// Which engine plays videos (`Engine -> Video Engine`); default `Best`
    /// (`DEFAULT_VIDEO_ENGINE`).
    /// `Best`: mpv when installed, else `Hybrid` when FFmpeg is present (media engine up to
    /// 3.2 MP, FFmpeg above and for unmeasured films), else `Native`;
    /// `Mpv`/`Native`/`Ffmpeg`/`Hybrid` name a single engine or the size rule
    /// (`src/ui/preview_window/video_hw.rs::resolve_video_engine`).
    pub video_engine: VideoEngine,
    /// Chosen `mpv.exe` (`Engine -> Video Engine -> MPV`); empty (default) means the first
    /// install `codecs::mpv_installs` finds.
    /// Path setting like `ffmpeg_path` and the `*office_path`/`f3d_path` fields: the chosen
    /// file is used while it still exists, otherwise the first install
    /// (`codecs::resolve_mpv`), and the menu re-marks the path actually in use.
    pub mpv_path: String,
    /// Chosen FFmpeg installation (`Engine -> Video Engine -> FFmpeg`); empty (default) means
    /// the first install `codecs::ffmpeg_installs` finds. Any of
    /// `ffmpeg.exe`/`ffplay.exe`/`ffprobe.exe` may be picked; what is stored is that folder's
    /// `ffplay.exe` when all three exist (`codecs::ffmpeg_installation_of`).
    /// GOTCHA: a folder missing one of the three is not fatal — that program falls back to a
    /// detected install (`codecs::ffmpeg_named_program`), and the menu re-marks the path in
    /// use.
    pub ffmpeg_path: String,
    /// Chosen `f3d.exe`; empty (default) means the detected install: beside the app or on
    /// `PATH`, else `%ProgramFiles%\f3d\bin\f3d.exe`
    /// (`src/formats/f3d_render.rs::program`). A chosen path that no longer exists falls back
    /// to the detected install.
    pub f3d_path: String,
    /// Chosen `soffice.exe`; empty (default) means the detected install: `Program Files` /
    /// `Program Files (x86)` LibreOffice, else a portable `libreoffice\program\soffice.exe`
    /// beside `config.ini` (`src/engines/libreoffice_render.rs::program_in`). Any
    /// `soffice.exe` may be chosen; a path that no longer exists falls back to detection.
    pub libreoffice_path: String,
    /// Chosen `docbuilder.exe` (ONLYOFFICE Document Builder); empty (default) means the
    /// detected install: portable `onlyoffice\` beside `config.ini`,
    /// `%LOCALAPPDATA%\Programs\ONLYOFFICE\DocumentBuilder`, `Program Files` roots, then
    /// `PATH` (`src/engines/cli_office_render.rs::program_in` with `OfficeEngine::OnlyOffice`).
    /// A stale path falls back to detection.
    pub onlyoffice_path: String,
    /// Chosen `wordcraft-cli.exe` (ArtCraft trio); empty (default) means the detected install:
    /// portable `wordcraft\` beside `config.ini`,
    /// `%LOCALAPPDATA%\Programs\ArtCraft\WordCraft`, `Program Files` roots, then `PATH`
    /// (`src/engines/cli_office_render.rs::program_in` with `OfficeEngine::WordCraft`). A
    /// stale path falls back to detection.
    pub wordcraft_path: String,
    /// Chosen `gridcraft-cli.exe` (ArtCraft trio, workbooks); empty (default) means the detected
    /// install: portable `gridcraft\` beside `config.ini`,
    /// `%LOCALAPPDATA%\Programs\ArtCraft\GridCraft`, `Program Files` roots, then `PATH`
    /// (`src/engines/cli_office_render.rs::program_in` with `OfficeEngine::GridCraft`). A
    /// stale path falls back to detection.
    pub gridcraft_path: String,
    /// Chosen `deckcraft-cli.exe` (ArtCraft trio, presentations); empty (default) means the
    /// detected install: portable `deckcraft\` beside `config.ini`,
    /// `%LOCALAPPDATA%\Programs\ArtCraft\DeckCraft`, `Program Files` roots, then `PATH`
    /// (`src/engines/cli_office_render.rs::program_in` with `OfficeEngine::DeckCraft`). A
    /// stale path falls back to detection.
    pub deckcraft_path: String,
    /// Whether a chosen video engine that cannot play a file falls through to the others
    /// (`Engine -> Video Engine -> Fallback`); default `true` (`DEFAULT_VIDEO_ENGINE_FALLBACK`).
    /// Read by `resolve_video_engine` only for a named engine: `Best` and `Hybrid` build their
    /// own candidate list. Explicit `Native`/`Ffmpeg` fall only to each other (never mpv);
    /// explicit `Mpv` falls to both others
    /// (`src/ui/preview_window/video_hw.rs::resolve_video_engine`).
    pub video_engine_fallback: bool,
    /// Whether a film's embedded subtitle tracks are probed and copied out for hover playback
    /// (`Preview Settings -> Video -> Subtitles`, labelled `Subtitles (MPV)` when mpv plays
    /// and `Subtitles (Expensive)` otherwise); default `false` (`DEFAULT_VIDEO_SUBTITLES`).
    /// Off: the video probe reads only geometry/stream facts and no `subtitles` filter is
    /// built. On: one FFmpeg pass copies tracks and attached fonts into
    /// `general_disk_cache_mb`; a film missing the copy plays without subtitles on that hover
    /// while the copy runs (`src/ui/preview_window/subtitle_files.rs`,
    /// `src/ui/preview_window/video_probe.rs`).
    pub video_subtitles: bool,
    /// TTL of the resident mpv hover player (`Engine -> MPV TTL`); default
    /// `EngineIdle::Away`.
    /// CONTRACT: `Away` keeps it while the run is active and the player's own idle is under
    /// `afk_timer_seconds`; `Seconds(n)` drops it after `n` s idle; `Indefinite` never drops
    /// it; `Seconds(0)` drops it when the hover ends. A resident showing a hover or taken
    /// over by a pin is never reaped (`src/ui/preview_window/mpv_resident.rs::the_ttl`,
    /// `src/app/afk.rs::engine_is_idle`).
    pub video_engine_idle: EngineIdle,
    /// TTL of the warm f3d model viewer (`Engine -> F3D TTL`); default `EngineIdle::Away`.
    /// Bounds the viewer together with its hover-film host and thumbnail registration: f3d
    /// cannot open a second file, so a kept viewer serves only the same model hovered again
    /// (saves the 200-400 ms launch). Evaluated on the preview tick
    /// (`src/ui/preview_window/hover_film_host.rs::tick_the_warm_model`).
    pub f3d_idle: EngineIdle,
    /// TTL of kept Office engines (`Engine -> Office Engine TTL`); default
    /// `EngineIdle::Away`.
    /// One setting for both kept processes: Microsoft Office
    /// (`src/engines/office_render/engines.rs::engine_idle`) and LibreOffice
    /// (`src/engines/libreoffice_render.rs::kept_idle`); `Seconds(0)` starts a fresh engine
    /// per document.
    pub office_engine_idle: EngineIdle,
    /// TTL of the warm WebView2 engine (`Engine -> WebView2 TTL`); default `EngineIdle::Away`.
    /// The one engine draws SVG documents, font specimens and HTML pages (`render_html`), so
    /// a warm process saves a browser start on the next draw
    /// (`src/engines/webview_preview/engine.rs`). Does not cover the pinned-PDF environment
    /// (`webview_pdf_idle`).
    pub webview_idle: EngineIdle,
    /// TTL of the WebView2 environment kept for pinned Full Mode PDFs
    /// (`Engine -> WebView2 PDF TTL`); default `EngineIdle::Away`.
    /// Only the browser environment outlives the last pin closing; each viewer controller and
    /// its window belongs to its pin and closes with it (`src/engines/pdf_viewer.rs`).
    pub webview_pdf_idle: EngineIdle,
    /// Away Timer (`Engine -> Away Timer`); UNIT: seconds, default `60`
    /// (`DEFAULT_AFK_TIMER_SECS`), clamped `0..=86400` (`sanitize_afk_timer_secs`).
    /// CONTRACT: `EngineIdle::Away` engines expire on either clock
    /// (`src/app/afk.rs::engine_is_idle`) — the run has had no hover/preview/pin activity for
    /// this long, OR one engine's own idle reaches this long (per-engine cap). Also bounds
    /// `respect_away_timer` flushes.
    pub afk_timer_seconds: u64,
    /// Give-up bound for every external converter; UNIT: seconds, default `60`
    /// (`DEFAULT_ENGINE_GIVE_UP_SECS`), clamped `1..=3600`
    /// (`sanitize_engine_give_up_secs`).
    /// One bound for LibreOffice, the CLI Office engines, Microsoft Office's worker,
    /// ImageMagick, PeaZip and Calibre (`crate::config::config::engine_give_up`).
    /// Hand-edited `config.ini` only, no tray row.
    pub engine_give_up_seconds: u64,
    /// Per-hover decode/read budget; UNIT: gigabytes, default `1.0`
    /// (`DEFAULT_DECODE_BUDGET_GB`); `<= 0` or non-finite -> default, else clamped
    /// `0.25..=64` (`sanitize_decode_budget_gb`). Tray: `Performance -> Memory -> Decode
    /// Budget`.
    /// Bounds one file, not a cache: readers check it before allocating/reading
    /// (`decode_budget_bytes`), and an oversized file yields no preview.
    pub decode_budget_gb: f32,
    /// RAM budget (MB) for a pinned animation's held frame run; default `512`
    /// (`DEFAULT_ANIMATED_WEBP_BUDGET_MB`), `0` -> default, else clamped `64..=8192`
    /// (`sanitize_animated_webp_budget_mb`). Tray: `Performance -> Memory -> Animated Image`.
    /// Shared between the player's own run and the background index
    /// (`src/ui/preview_window/pin_index.rs::index_room`): frames are held at the pin's size
    /// when the whole run fits, else at the largest size that does (min proxy width 96),
    /// capped at `max_frames` frames.
    pub animated_webp_budget_mb: u32,
    /// Whether the away timer also flushes RAM caches (`Performance -> Memory -> Respect Away
    /// Timer`); default `true` (`DEFAULT_RESPECT_AWAY_TIMER`).
    /// When the away timer fires, gives back decoded frames, pinned-picture frame runs,
    /// metadata memos and `Others` caches, then trims the working set
    /// (`src/app/away_flush.rs::flush_the_caches`). Off: the timer bounds engines only.
    /// INVARIANT: a process with any window on screen flushes nothing; the owed flush stays
    /// latched and runs on the first tick with no window up while the user is still away.
    pub respect_away_timer: bool,
    /// Whether mpv decodes video on the GPU (`Performance -> Hardware Acceleration (MPV
    /// Only)`); default `true` (`DEFAULT_VIDEO_HW_ACCEL`).
    /// Only mpv's `--hwdec=auto`; FFmpeg's player is never given `-hwaccel`, and without
    /// `mpv.exe` the answer is off regardless of the stored value
    /// (`src/ui/preview_window/video_hw.rs::video_hw_accel_wanted`). Read at player launch.
    pub video_hw_accel: bool,
    /// Tone-mapping curve for float/light-sample pictures (EXR, Radiance HDR, float textures);
    /// `Curve` in `src/readers/tone_map.rs`, default `Reinhard` (`DEFAULT_HDR_TONE_MAP`);
    /// hand-edited `config.ini`.
    /// UNIT: enum — `Off` (bare clamp), `Srgb` (transfer only), `Reinhard` (`x/(1+x)` +
    /// transfer), `Aces` (filmic).
    pub hdr_tone_map: Curve,
    /// Exposure shift applied before `hdr_tone_map`; UNIT: stops (`linear * 2^exposure`),
    /// default `0.0` (`DEFAULT_HDR_EXPOSURE`), clamped `-10.0..=10.0`, non-finite -> default
    /// (`sanitize_hdr_exposure`); hand-edited `config.ini`.
    pub hdr_exposure: f32,
    /// Font size for text and archive previews; UNIT: percent of the default text size,
    /// default `125` (`DEFAULT_TEXT_FONT_SCALE_PERCENT`), `0` -> default, else clamped
    /// `1..=1000` (`sanitize_text_font_scale_percent`). Tray: `Preview Settings -> Text ->
    /// Font Size`.
    pub text_font_scale_percent: u32,
    /// Pointer-region overshoot allowed past a text preview's far edge; UNIT: logical pixels at
    /// 96 DPI, scaled by display DPI (`src/ui/preview_window/pointer.rs::far_edge_grace`),
    /// default `40.0` (`DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS`), clamped `0.0..=1000.0`,
    /// non-finite -> default (`sanitize_text_scroll_far_edge_grace_pixels`); hand-edited
    /// `config.ini`.
    /// WHY: a hand moving toward the scrollbar can overshoot the edge without dismissing the
    /// preview.
    pub text_scroll_far_edge_grace_pixels: f32,
    /// Whether extensionless files are previewed as text (`Preview Settings -> Text -> Preview
    /// All Extensionless`); default `false` (`DEFAULT_TEXT_SHOW_EXTENSIONLESS`). Checked by
    /// `named_as`/`claim_text` for `PreviewType::Text`; `text_dont_preview_secrets` still
    /// applies.
    pub text_show_extensionless: bool,
    /// Whether secret/sensitive file names are refused the text preview (`Preview Settings ->
    /// Text -> Don't Preview Secret Files`); default `true`
    /// (`DEFAULT_TEXT_DONT_PREVIEW_SECRETS`). Gates only `PreviewType::Text`
    /// (`src/formats/routing.rs::named_as` via `src/formats/secret_files.rs::is_secret_file`).
    pub text_dont_preview_secrets: bool,
    /// Whether a pinned document's Chromium viewer takes the keyboard on reveal/resume
    /// (`Preview Settings -> Document -> Pin Mode -> Get Focused`); default `true`
    /// (`DEFAULT_PDF_AUTOFOCUS`).
    /// On: `src/engines/pdf_viewer.rs::Host::take_the_caret` asks Chromium for focus so wheel
    /// and keys go to the page. Off: the pin keeps the keyboard; the wheel is posted to the
    /// browser, and `pin_ask_keyboard_back` (`src/ui/preview_window/pin_chrome_layout.rs`)
    /// may take focus for the pin's key table.
    /// Read live at each reveal/resume (`src/engines/pdf_viewer.rs::pdf_autofocus`), never
    /// stored into the viewer.
    pub pdf_autofocus: bool,
    /// Whether a fresh document pin starts in Full Mode (Chromium PDF viewer standing in the
    /// pin's band) instead of as the single page a hover draws (`Preview Settings -> Document
    /// -> Pin Mode -> Full Mode`); default `true` (`DEFAULT_PDF_FULL_MODE`).
    /// CONTRACT: read at a fresh pin's take-up through `pinned_document_starts_full` and when
    /// a pin ends; it is NOT a live switch over a standing pin. A standing pin's own menu
    /// flips `the_pinned_document_is_full` (`PIN_DOCUMENT_FULL` in
    /// `src/ui/preview_window/pin_lifecycle.rs`), which `the_bands_pdf_viewer_is_owed` reads.
    pub pdf_full_mode: bool,
    /// Whether a fresh document pin in a solo pin mode starts in Full Mode (`Preview Settings
    /// -> Document -> Pin Mode -> Full Mode in Solo Pin Mode`); default `false`
    /// (`DEFAULT_SOLO_PIN_MODE`). A solo pin mode is
    /// `only_a_hand_invoked_pin_is_available()`: no hover can be raised, a cold pin can.
    /// Off: a fresh document pin starts as the fast single page this app draws. On:
    /// `pdf_full_mode` decides as in any other run. `HoverPromotion` never qualifies (no cold
    /// pin).
    /// CONTRACT: consulted only at a fresh pin's start (`pinned_document_starts_full`) and at a
    /// pin's end; never turns over a standing pin (its own menu does that).
    pub solo_pin_mode: bool,
    /// Master switch for custom preview presets (`Custom Preview -> Enable`); default `true`
    /// (`DEFAULT_CUSTOM_PREVIEW_ENABLED`). When false `preset_for` returns `None` for every
    /// preset (presets stay saved); `excluded_extensions` also outranks presets
    /// (`src/config/config/custom_presets.rs::preset_for`).
    pub custom_preview_enabled: bool,
    /// Global exclusion list (`[settings] excluded_extensions`; hand-edited, no tray row):
    /// normalized for lookup. A dotted entry (`tar.gz`) matches the end of the lowercase whole
    /// file name; a bare entry matches the last extension (`lookup_extension`, dotfiles such
    /// as `.gitignore` included).
    /// INVARIANT: outranks every kind list, every custom preset and the file's own content
    /// (`routing::named_as`/`claims`, `src/formats/content_type/probe.rs`, `preset_for`); read
    /// through `AppConfig::excludes`.
    pub excluded_extensions: Vec<String>,
    /// User-defined previews: one external program per preset plus its claimed extensions;
    /// persisted as `[custom:<name>]` sections with `[settings] custom_preset_order` giving
    /// precedence (`src/config/config/custom_presets.rs`, replaced wholesale by `read_all`).
    /// An enabled, usable preset claims its extensions ahead of every built-in list, gated
    /// first by `custom_preview_enabled` and `excludes` (`preset_for`); the program's own
    /// window is previewed (`src/ui/preview_window/custom_preview.rs`).
    pub custom_presets: Vec<crate::config::config::CustomPreset>,
    /// Extensions previewed as images, already normalized for lookup.
    pub image_extensions: Vec<String>,
    /// `[video] extensions`: names asked of the Windows media engine, normalized for lookup.
    /// Played in this app's own window (so pins of one resize/maximize). Whether the machine
    /// actually decodes a file is asked once per file version
    /// (`src/readers/video_player/playback.rs::plays`); a declined file falls to the next
    /// engine in `resolve_video_engine`. See `src/formats/video_formats.rs`.
    pub video_extensions: Vec<String>,
    /// `[ffmpeg] extensions`: names only FFmpeg's player handles, normalized for lookup.
    /// The media engine is never asked about a name held only here
    /// (`src/ui/preview_window/video_hw.rs::named_for_the_media_engine` requires `[video]`); on
    /// a machine with neither FFmpeg's player nor mpv such a name shows nothing. Moving it
    /// into `[video]` hands it to the media engine. See `src/formats/video_formats.rs`.
    pub ffmpeg_extensions: Vec<String>,
    /// `[audio] extensions`: names treated as sound cards, normalized for lookup; a container
    /// from another list that probes as sound-with-no-picture is also claimed as `Audio`
    /// (`src/formats/audio_formats.rs`). One list for both players (Windows media engine,
    /// FFmpeg's player); which one handles a file is a machine answer
    /// (`src/readers/audio_track.rs`).
    pub audio_extensions: Vec<String>,
    /// `[text] extensions`: extension names previewed as text, normalized for lookup (admits
    /// `#`; `Entries::Hashed` in `src/formats/lists/list_store.rs::TEXT`).
    pub text_extensions: Vec<String>,
    /// `[text] names`: whole file names without an extension previewed as text (`LICENSE`,
    /// `Makefile`, dotfiles such as `.gitignore`), normalized for lookup
    /// (`src/formats/lists/list_store.rs::NAMES`).
    pub text_names: Vec<String>,
    /// `[archive] extensions`: archive formats listed in-process, normalized for lookup;
    /// dotted entries such as `tar.gz` match the whole-name suffix
    /// (`src/formats/archive_formats.rs`).
    pub archive_extensions: Vec<String>,
    /// `[office] extensions`: names claimed by the `Document` kind (Office page export),
    /// normalized for lookup.
    pub office_extensions: Vec<String>,
    /// `[font] extensions`: font formats previewed as WebView2 specimens, normalized for
    /// lookup.
    pub font_extensions: Vec<String>,
    /// `[design] extensions`: design documents/projects previewed from their kept/merged
    /// picture, normalized for lookup.
    pub design_extensions: Vec<String>,
    /// `[libre] extensions`: document formats handed to the render engine (LibreOffice or the
    /// chosen Office engine), normalized for lookup; deliberately excludes names other kinds
    /// read (`src/formats/libre_formats.rs`).
    pub libre_extensions: Vec<String>,
    /// `[magick] extensions`: picture formats only ImageMagick opens, normalized for lookup
    /// (`src/formats/magick_formats.rs`).
    /// GOTCHA: camera raws, `cur`, `rle` and other WIC-decodable names are NOT here — they
    /// belong to `[image]`, with ImageMagick as fallback behind the native readers
    /// (`src/formats/routing.rs` reader chain).
    pub magick_extensions: Vec<String>,
    /// `[peazip] extensions`: archive formats an installed PeaZip lists, normalized for lookup
    /// (`src/formats/peazip_formats.rs`): containers the in-process reader lacks — cab/chm,
    /// isos, disk images, installers and single-stream compressors.
    pub peazip_extensions: Vec<String>,
    /// `[calibre] extensions`: ebook formats an installed Calibre converts to PDF, normalized
    /// for lookup (`src/formats/calibre_formats.rs`): Kindle/Mobipocket families, EPUB, FB2,
    /// DjVu, LIT, LRF/TCR/PML/SNB, HTMLZ.
    pub calibre_extensions: Vec<String>,
    /// `[ebook] extensions`: names the `Ebook` kind draws itself, normalized for lookup
    /// (`src/formats/ebook_formats.rs`): three PDF spellings (`pdf`, `pdfa`, `epdf`) read by
    /// `pdf_preview`, and three comic containers (`cbc`, `cbr`, `cbz`) whose first plate is
    /// shown.
    /// One list for both readers because "is a book" is one question; extension/content
    /// decides which reader (`src/readers/pdf_preview.rs::is_pdf_file_in_of`).
    pub ebook_extensions: Vec<String>,
    /// `[vector] extensions`: SVG and metafile drawings, normalized for lookup.
    pub vector_extensions: Vec<String>,
    /// `[f3d] extensions`: model/scene formats asked of an installed f3d, normalized for lookup
    /// (`src/formats/lists/built_ins.rs::DEFAULT_F3D_EXTENSIONS`). Every entry is unclaimed by
    /// any other list except `dxf` (also in `[libre]`, settled by content via
    /// `model_formats::dxf`).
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
    /// Whether `path` is excluded from all previews by `excluded_extensions`; delegates to
    /// `claims_in` (`src/formats/archive_formats.rs`), so a bare entry matches the last
    /// extension and a dotted entry matches the whole-name tail.
    /// INVARIANT: consulted by routing (`named_as`/`claims`), content probing, preset matching
    /// and engine checks before any preview is granted.
    pub fn excludes(&self, path: &Path) -> bool {
        !self.excluded_extensions.is_empty()
            && crate::formats::archive_formats::claims_in(path, &self.excluded_extensions)
    }

    /// Effective `Pin Mode -> Shortcuts` mode: `Global` when `pin_shortcuts_mode` is `Global`
    /// OR legacy `pin_shortcuts_global_mode` is true; otherwise `pin_shortcuts_mode`
    /// (`ExplorerOnly` / `InFocusOnly`).
    /// GOTCHA: legacy `pin_shortcuts_global_mode = true` forces `Global` over a hand-edited
    /// `pin_shortcuts_mode`. Read by both the tray menu and the pin press so the bullet and
    /// behavior agree (`src/shell/tray/menus.rs`,
    /// `src/ui/preview_window/pin_lifecycle.rs::pin_shortcuts_mode`).
    pub fn pin_shortcuts_mode_in_force(&self) -> PinShortcutsMode {
        if self.pin_shortcuts_global_mode || self.pin_shortcuts_mode == PinShortcutsMode::Global {
            PinShortcutsMode::Global
        } else {
            self.pin_shortcuts_mode
        }
    }

    /// Whether a hover may be raised: `preview_mode.allows_hover() && preview_enabled`.
    /// INVARIANT: this is the invocation gate, asked only where a preview would be raised;
    /// code serving an already-open preview reads raw `preview_enabled`/`pin_enabled`
    /// (`src/ui/preview_window/pin_lifecycle.rs::pin_enabled`). In `PinOnly` the mode alone
    /// refuses; in `Both`/`HoverOnly`/`HoverPromotion` only `preview_enabled` can.
    pub fn hover_gate_allows(&self) -> bool {
        self.preview_mode.allows_hover() && self.preview_enabled
    }

    /// Whether a pin may be taken up: `preview_mode.allows_pin() && pin_enabled`. In
    /// `HoverPromotion` this is still true for promoting a live hover; the mode refuses only
    /// cold presses there (`cold_pin_gate_allows`).
    pub fn pin_gate_allows(&self) -> bool {
        self.preview_mode.allows_pin() && self.pin_enabled
    }

    /// Whether a pin may be raised with no hover on screen:
    /// `preview_mode.allows_cold_pin() && pin_enabled`. Always false in `HoverPromotion` (no
    /// cold pin); `Both`/`PinOnly` follow `pin_enabled`.
    pub fn cold_pin_gate_allows(&self) -> bool {
        self.preview_mode.allows_cold_pin() && self.pin_enabled
    }

    /// Whether a hand-invoked pin is the only preview this run can raise:
    /// `!hover_gate_allows() && cold_pin_gate_allows()`.
    /// True for `PinOnly` with `pin_enabled`, or `Both` with `preview_enabled == false` and
    /// `pin_enabled` (any toggle-key target); false for `HoverOnly` and `HoverPromotion`
    /// whatever the gates. This is the solo pin mode `solo_pin_mode` and
    /// `pinned_document_starts_full` mean.
    pub fn only_a_hand_invoked_pin_is_available(&self) -> bool {
        !self.hover_gate_allows() && self.cold_pin_gate_allows()
    }

    /// Whether a fresh document pin starts in Full Mode: `pdf_full_mode && (solo_pin_mode ||
    /// !only_a_hand_invoked_pin_is_available())`.
    /// CONTRACT: start mode for a new pin only; a standing pin keeps its own
    /// (`PIN_DOCUMENT_FULL`), and a repin's explicit ask (`PIN_FULL_MODE_NEXT`) is taken
    /// before this (`src/ui/preview_window/pin_lifecycle.rs`).
    pub fn pinned_document_starts_full(&self) -> bool {
        self.pdf_full_mode && (self.solo_pin_mode || !self.only_a_hand_invoked_pin_is_available())
    }

    /// Which gate(s) the toggle key flips: `toggle_key_target` in `Both`; forced to
    /// `HoverOnly` in `HoverOnly`/`HoverPromotion` and to `PinOnly` in `PinOnly`
    /// (`src/shell/tray/commands/toggles.rs::toggle_by_the_toggle_key`).
    pub fn toggle_key_target_in_effect(&self) -> ToggleKeyTarget {
        match self.preview_mode {
            PreviewMode::Both => self.toggle_key_target,
            PreviewMode::HoverOnly | PreviewMode::HoverPromotion => ToggleKeyTarget::HoverOnly,
            PreviewMode::PinOnly => ToggleKeyTarget::PinOnly,
        }
    }

    /// State the tray's `Enable Preview` row shows and the toggle key flips: `Both` target =
    /// `preview_enabled && pin_enabled`; `HoverOnly` target = `preview_enabled`; `PinOnly`
    /// target = `pin_enabled`.
    /// INVARIANT: the checkmark and `toggle_by_the_toggle_key` (`turn_on =
    /// !toggle_key_switch_is_on()`) share this rule, so they cannot drift.
    pub fn toggle_key_switch_is_on(&self) -> bool {
        match self.toggle_key_target_in_effect() {
            ToggleKeyTarget::Both => self.preview_enabled && self.pin_enabled,
            ToggleKeyTarget::HoverOnly => self.preview_enabled,
            ToggleKeyTarget::PinOnly => self.pin_enabled,
        }
    }

    /// Whether the pin gate is stranded: `preview_mode == Both`, `toggle_key_target ==
    /// HoverOnly`, `pin_enabled == false`. In that combination neither the toggle key nor the
    /// `Enable Preview` row can turn `pin_enabled` on, and no tray row names it, so no pin
    /// can ever be raised.
    /// INVARIANT: repaired at load/reload (`src/config/config/settings_io.rs`) and when the
    /// hover-only target is chosen
    /// (`src/shell/tray/commands/setters.rs::set_toggle_key_target`).
    pub fn pin_gate_is_stranded(&self) -> bool {
        self.preview_mode == PreviewMode::Both
            && self.toggle_key_target == ToggleKeyTarget::HoverOnly
            && !self.pin_enabled
    }

    /// If `pin_gate_is_stranded()`, sets `pin_enabled = true` (leaving `preview_enabled` and
    /// the target untouched) and returns `true`; otherwise returns `false`.
    pub fn repair_stranded_pin_gate(&mut self) -> bool {
        if self.pin_gate_is_stranded() {
            self.pin_enabled = true;
            true
        } else {
            false
        }
    }

    /// Replaces every extension-list field with this build's built-in entries via
    /// `formats::lists::reset_built_in` (`src/formats/lists/list_store.rs`), which walks the
    /// `LISTS` row table; called on `Default` so the empty list fields above stay inert
    /// instead of duplicating built-in data in the literal.
    fn with_built_in_lists(mut self) -> Self {
        lists::reset_built_in(&mut self);
        self
    }
}
