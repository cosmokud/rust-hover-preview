//! Explorer hook loop session state: STA COM apartment RAII guard, generation-cached config snapshot,
//! and the pure `HookSession` state machine for hover/keyboard/folder-gate/scroll/drag state.

use super::*;
use crate::config::config::AppConfig;

/// RAII guard for the Explorer hook thread's STA COM apartment
/// (`CoInitializeEx(COINIT_APARTMENTTHREADED)`, see `main_loop.rs::run_explorer_hook`).
///
/// INVARIANT: must be dropped on the thread that called `init_sta` — COM apartments are thread-affine
/// and this type is plain data, so moving it across threads is not statically prevented.
/// Drop calls `CoUninitialize` only when initialization succeeded (`S_OK` 0 or `S_FALSE` 1, which
/// still owns one apartment reference); failure HRESULTs (`hr < 0`, e.g. `RPC_E_CHANGED_MODE`) must
/// not be balanced.
pub(super) struct ComGuard {
    initialized: bool,
}

impl ComGuard {
    /// Whether an `hr` from `CoInitializeEx` succeeded (non-negative) and owns a reference to release.
    pub(super) fn should_uninitialize(hr: i32) -> bool {
        hr >= 0
    }

    /// Initialize the calling thread's STA apartment and latch whether `Drop` must uninitialize it.
    pub(super) fn init_sta() -> Self {
        let hr = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) };
        Self {
            initialized: Self::should_uninitialize(hr.0),
        }
    }
}

impl Drop for ComGuard {
    fn drop(&mut self) {
        if self.initialized {
            unsafe {
                CoUninitialize();
            }
        }
    }
}

/// Copyable config fields consumed by the Explorer hook loop, with the pin-update flags forwarded to
/// `PinUpdateWatch` (`pin_watch.rs`).
///
/// CONTRACT: `hover_gate_allows` and `pin_gate_allows` are `AppConfig::hover_gate_allows` and
/// `AppConfig::pin_gate_allows` evaluated once when the snapshot is taken, not re-derived in the
/// loop, so the hook reads the same mode/toggle-gate rule as the viewer. A standing pin's own
/// machinery reads the config gates live (`src/ui/preview_window/pin_lifecycle.rs`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) struct HookConfigSnapshot {
    pub(super) hover_gate_allows: bool,
    pub(super) hover_delay_ms: u64,
    pub(super) trigger_key_mode: TriggerKeyMode,
    pub(super) same_file_rehover_delay_ms: u64,
    pub(super) settling_delay_ms: u64,
    pub(super) prioritize_keyboard: bool,
    pub(super) trigger_key_enabled: bool,
    pub(super) trigger_key_affect_pin_mode: bool,
    pub(super) tick_ms: u64,
    pub(super) pin_gate_allows: bool,
    pub(super) pin_update_enabled: bool,
    pub(super) pin_update_on_hover: bool,
}

impl HookConfigSnapshot {
    pub(super) fn from_config(c: &AppConfig) -> Self {
        Self {
            hover_gate_allows: c.hover_gate_allows(),
            hover_delay_ms: c.hover_delay_ms,
            trigger_key_mode: c.trigger_key_mode,
            same_file_rehover_delay_ms: c.same_file_rehover_delay_ms,
            settling_delay_ms: c.settling_delay_ms,
            prioritize_keyboard: c.prioritize_keyboard,
            trigger_key_enabled: c.trigger_key_enabled,
            trigger_key_affect_pin_mode: c.trigger_key_affect_pin_mode,
            tick_ms: c.tick_ms,
            pin_gate_allows: c.pin_gate_allows(),
            pin_update_enabled: c.pin_update_enabled,
            pin_update_on_hover: c.pin_update_on_hover,
        }
    }
}

/// Publish the six listing preview switches from `c` into `app::seam`'s lock-free
/// `RunFact<AtomicBool>` facts (low-level hooks read those atomics, never `CONFIG`): browse dialogs,
/// Everything, Q-Dir, rustyfiles, Arke, GPUI apps.
fn publish_listing_switches(c: &AppConfig) {
    crate::app::seam::publish_browse_dialog_previews(c.browse_dialog_preview_enabled);
    crate::app::seam::publish_everything_previews(c.everything_previews);
    crate::app::seam::publish_q_dir_previews(c.q_dir_previews);
    crate::app::seam::publish_rustyfiles_previews(c.rustyfiles_previews);
    crate::app::seam::publish_arke_previews(c.arke_previews);
    crate::app::seam::publish_gpui_app_previews(c.gpui_app_previews);
}

/// `(preset, exe_resolves)` for every `enabled && is_usable()` preset; empty when
/// `custom_preview_enabled` is off. `exe_resolves` is `CustomPreset::exe_path` resolved through
/// `custom_preview_resolved_exe` (`custom_preview::resolved`). Built once per `config_generation()`
/// change so steady-state ticks stay lock- and I/O-free.
fn cache_custom_presets(
    cfg: &crate::config::config::AppConfig,
) -> Vec<(crate::config::config::CustomPreset, bool)> {
    if !cfg.custom_preview_enabled {
        return Vec::new();
    }
    cfg.custom_presets
        .iter()
        .filter(|preset| preset.enabled && preset.is_usable())
        .map(|preset| {
            let exe_resolves = preset
                .exe_path()
                .and_then(crate::ui::preview_window::custom_preview_resolved_exe)
                .is_some();
            (preset.clone(), exe_resolves)
        })
        .collect()
}

/// Generation-cached `HookConfigSnapshot` plus preset/exclusion caches: steady-state ticks take no
/// locks and do no I/O; everything refreshes and listing switches are republished only when
/// `app::seam::config_generation()` advances.
pub(super) struct CachedHookConfig {
    generation: u64,
    snapshot: HookConfigSnapshot,
    custom_preview_enabled: bool,
    custom_presets: Vec<(crate::config::config::CustomPreset, bool)>,
    /// User's global exclusion list (`excluded_extensions`), cached beside the presets: a path it
    /// matches gets no custom preview (same rule as `AppConfig::excludes` via
    /// `archive_formats::claims_in`).
    excluded_extensions: Vec<String>,
}

impl CachedHookConfig {
    /// Build the initial cache from `config::snapshot()`, publish the listing switches, and record
    /// the current `config_generation()`.
    pub(super) fn capture_initial() -> Self {
        let generation = crate::app::seam::config_generation();
        let cfg = crate::config::snapshot();
        publish_listing_switches(&cfg);
        let custom_presets = cache_custom_presets(&cfg);
        Self {
            generation,
            snapshot: HookConfigSnapshot::from_config(&cfg),
            custom_preview_enabled: cfg.custom_preview_enabled,
            custom_presets,
            excluded_extensions: cfg.excluded_extensions,
        }
    }

    /// Current snapshot; refreshes every cached field and republishes listing switches when
    /// `app::seam::config_generation()` has advanced since the last capture.
    pub(super) fn current(&mut self) -> HookConfigSnapshot {
        let generation = crate::app::seam::config_generation();
        if generation != self.generation {
            let cfg = crate::config::snapshot();
            publish_listing_switches(&cfg);
            self.snapshot = HookConfigSnapshot::from_config(&cfg);
            self.custom_preview_enabled = cfg.custom_preview_enabled;
            self.custom_presets = cache_custom_presets(&cfg);
            self.excluded_extensions = cfg.excluded_extensions;
            self.generation = generation;
        }
        self.snapshot
    }

    /// Whether `path` routes to a custom preview preset, mirroring
    /// `src/ui/preview_window/custom_preview.rs::show` (`the_preset_that_draws`) without locking
    /// `CONFIG`.
    ///
    /// CONTRACT: `true` only when `custom_preview_enabled`, `path` is not excluded
    /// (`archive_formats::claims_in`), and the first cached preset claiming `path` (pre-filtered
    /// `enabled && is_usable`) has `exe_resolves`. A claiming preset whose executable does not
    /// resolve answers `false` (no fall-through to later presets), leaving missing-`.exe` files to the
    /// built-in preview.
    pub(super) fn is_custom_preview(&self, path: &Path) -> bool {
        self.custom_preview_enabled
            && !crate::formats::archive_formats::claims_in(path, &self.excluded_extensions)
            && self
                .custom_presets
                .iter()
                .find(|(preset, _)| preset.claims(path))
                .is_some_and(|(_, exe_resolves)| *exe_resolves)
    }
}

/// Pure owned state machine for `run_explorer_hook` (`main_loop.rs`): hover, keyboard focus,
/// folder-gate, scroll, and engine-page-drag state.
///
/// INVARIANT: transition methods clear all dependent fields atomically so stale state cannot survive
/// a reset; tests below assert `hover_item_box`, `scroll_since_move`, and `engine_page_drag` are
/// always cleared by the resets.
pub(super) struct HookSession {
    pub(super) last_file: Option<PathBuf>,
    pub(super) hover_item_box: Option<(i32, i32, i32, i32)>,
    pub(super) suppressed: SuppressedHover,
    pub(super) pointer_pause: KeyboardPointerPause,
    pub(super) hover_start: Option<Instant>,
    pub(super) last_cursor_pos: POINT,

    pub(super) keyboard_file: Option<PathBuf>,
    pub(super) last_focused_key: Option<FocusedItemKey>,
    pub(super) last_focused_frame: Option<isize>,
    pub(super) is_keyboard_hover: bool,
    pub(super) suppress_preview_until_cursor_leaves_preview: bool,
    pub(super) stationary_search_miss_started_at: Option<Instant>,
    pub(super) video_hover_guard_until: Option<Instant>,

    pub(super) last_cursor_location: Option<HoverLocation>,
    pub(super) hover_resolver_hints: HoverResolverHints,
    pub(super) suspend_preview_until_user_input: bool,
    pub(super) allow_keyboard_preview_on_first_observation: bool,
    pub(super) folder_change_time: Option<Instant>,
    pub(super) suspended_initial_focus: Option<FocusedItemKey>,
    pub(super) folder_change_user_initiated: bool,
    pub(super) keyboard_navigation_press_seq: u64,
    pub(super) keyboard_press_seq_at_suspend: u64,
    pub(super) keyboard_screen_owner: bool,

    pub(super) last_folder_probe: Instant,
    pub(super) last_hover_probe: Instant,
    pub(super) last_keyboard_focus_probe: Instant,
    pub(super) last_user_input_at: Option<Instant>,
    pub(super) last_keyboard_navigation_input_at: Option<Instant>,
    pub(super) last_navigation_trigger_at: Option<Instant>,
    pub(super) stationary_hover_probe_done: bool,
    pub(super) engine_page_drag: bool,

    pub(super) consumed_wheel_ticks: u64,
    pub(super) scroll_since_move: bool,

    pub(super) last_state_check: Instant,
    pub(super) current_state: ExplorerState,
    pub(super) explorer_probe_backoff_until: Option<Instant>,

    pub(super) custom_preview_blocked_file: Option<PathBuf>,
    pub(super) custom_preview_dismissed_pos: Option<(i32, i32)>,
    pub(super) custom_missing_file_streak: u8,
    pub(super) last_custom_guard_check: Option<Instant>,
    pub(super) last_orphan_custom_hide: Option<Instant>,
    pub(super) was_custom_preview_active: bool,
}

impl HookSession {
    pub(super) fn new(now: Instant, wheel_ticks: u64, initial_state: ExplorerState) -> Self {
        Self {
            last_file: None,
            hover_item_box: None,
            suppressed: SuppressedHover::default(),
            pointer_pause: KeyboardPointerPause::default(),
            hover_start: None,
            last_cursor_pos: POINT::default(),
            keyboard_file: None,
            last_focused_key: None,
            last_focused_frame: None,
            is_keyboard_hover: false,
            suppress_preview_until_cursor_leaves_preview: false,
            stationary_search_miss_started_at: None,
            video_hover_guard_until: None,
            last_cursor_location: None,
            hover_resolver_hints: HoverResolverHints::default(),
            suspend_preview_until_user_input: false,
            allow_keyboard_preview_on_first_observation: false,
            folder_change_time: None,
            suspended_initial_focus: None,
            folder_change_user_initiated: false,
            keyboard_navigation_press_seq: 0,
            keyboard_press_seq_at_suspend: 0,
            keyboard_screen_owner: false,
            last_folder_probe: now,
            last_hover_probe: now,
            last_keyboard_focus_probe: now,
            last_user_input_at: None,
            last_keyboard_navigation_input_at: None,
            last_navigation_trigger_at: None,
            stationary_hover_probe_done: false,
            engine_page_drag: false,
            consumed_wheel_ticks: wheel_ticks,
            scroll_since_move: false,
            last_state_check: now,
            current_state: initial_state,
            explorer_probe_backoff_until: None,
            custom_preview_blocked_file: None,
            custom_preview_dismissed_pos: None,
            custom_missing_file_streak: 0,
            last_custom_guard_check: None,
            last_orphan_custom_hide: None,
            was_custom_preview_active: false,
        }
    }

    pub(super) fn is_keyboard_hover(&self) -> bool {
        self.is_keyboard_hover
    }

    /// Latch `path` and `cursor_pos` after a custom preview is dismissed by cursor-hit or focus loss,
    /// so it cannot enter a spawn-close-respawn loop while the pointer stays on the file or spot (see
    /// `is_custom_preview_blocked`).
    pub(super) fn block_custom_preview(&mut self, path: PathBuf, cursor_pos: (i32, i32)) {
        self.custom_preview_blocked_file = Some(path);
        self.custom_preview_dismissed_pos = Some(cursor_pos);
    }

    /// Whether a custom preview of `path` is blocked: `false` unless `is_custom`; `true` if `path`
    /// equals `custom_preview_blocked_file` (`same_path`) or the cursor is within `move_threshold` on
    /// both axes (`<=`, Chebyshev distance) of `custom_preview_dismissed_pos`.
    pub(super) fn is_custom_preview_blocked(
        &self,
        path: &Path,
        is_custom: bool,
        cursor_pos: (i32, i32),
        move_threshold: i32,
    ) -> bool {
        if !is_custom {
            return false;
        }
        if self
            .custom_preview_blocked_file
            .as_deref()
            .is_some_and(|blocked| same_path(blocked, path))
        {
            return true;
        }
        self.custom_preview_dismissed_pos.is_some_and(|pos| {
            (cursor_pos.0 - pos.0).abs() <= move_threshold
                && (cursor_pos.1 - pos.1).abs() <= move_threshold
        })
    }

    /// Advance the custom-preview block latches:
    /// - clears `custom_preview_dismissed_pos` once either cursor axis moved by `> move_threshold`;
    /// - clears `custom_preview_blocked_file` ONLY when `!custom_still_active` AND either
    ///   `probed_file == Some(other)` with `!same_path(blocked, other)`, or `probed_file == None`,
    ///   `over_explorer` is `true` (pointer over a previewable listing, not a still-closing `.exe`
    ///   window), and `custom_preview_dismissed_pos == None`.
    pub(super) fn update_custom_preview_block(
        &mut self,
        probed_file: Option<&Path>,
        cursor_pos: (i32, i32),
        move_threshold: i32,
        custom_still_active: bool,
        over_explorer: bool,
    ) {
        if let Some(pos) = self.custom_preview_dismissed_pos {
            if (cursor_pos.0 - pos.0).abs() > move_threshold
                || (cursor_pos.1 - pos.1).abs() > move_threshold
            {
                self.custom_preview_dismissed_pos = None;
            }
        }
        if !custom_still_active {
            if let Some(blocked) = self.custom_preview_blocked_file.as_deref() {
                let should_clear = match probed_file {
                    Some(probed) => !same_path(blocked, probed),
                    None => over_explorer && self.custom_preview_dismissed_pos.is_none(),
                };
                if should_clear {
                    self.custom_preview_blocked_file = None;
                }
            }
        }
    }

    /// Clear every custom-preview guard field: block file and position latches, missing-file streak,
    /// and last guard check.
    pub(super) fn clear_custom_preview_guard(&mut self) {
        self.custom_preview_blocked_file = None;
        self.custom_preview_dismissed_pos = None;
        self.custom_missing_file_streak = 0;
        self.last_custom_guard_check = None;
    }

    pub(super) fn has_active_preview(&self) -> bool {
        self.last_file.is_some() || self.keyboard_file.is_some() || self.is_keyboard_hover
    }

    pub(super) fn clear_engine_page_drag(&mut self) {
        self.engine_page_drag = false;
    }

    /// Clear mouse-hover fields: `last_file`, `hover_item_box`, `video_hover_guard_until`, and the
    /// custom-preview guard progress (`custom_missing_file_streak`, `last_custom_guard_check`).
    pub(super) fn clear_mouse_hover(&mut self) {
        self.last_file = None;
        self.hover_item_box = None;
        self.video_hover_guard_until = None;
        self.custom_missing_file_streak = 0;
        self.last_custom_guard_check = None;
    }

    /// Clear keyboard-hover fields: `keyboard_file`, `is_keyboard_hover`, `video_hover_guard_until`.
    pub(super) fn clear_keyboard_hover(&mut self) {
        self.keyboard_file = None;
        self.is_keyboard_hover = false;
        self.video_hover_guard_until = None;
    }

    /// Clear active mouse + keyboard hover state and hover timing (`stationary_search_miss_started_at`,
    /// `hover_start`, `pointer_pause`) without touching folder-gate fields.
    pub(super) fn reset_hover(&mut self) {
        self.clear_mouse_hover();
        self.clear_keyboard_hover();
        self.stationary_search_miss_started_at = None;
        self.hover_start = None;
        self.pointer_pause.clear();
    }

    /// Atomic reset on Explorer restart (`clear_focus_baseline = true`, `EXPLORER_RESTART_BACKOFF_MS`)
    /// or display change (`false`, `DISPLAY_CHANGE_BACKOFF_MS`) from `main_loop.rs`.
    /// Sets `explorer_probe_backoff_until = now + backoff_ms`, suspends previews until user input, and
    /// clears hover, focus baseline (conditionally), folder gate, hints, drag/scroll, and custom guard.
    pub(super) fn reset_for_env_change(
        &mut self,
        now: Instant,
        backoff_ms: u64,
        clear_focus_baseline: bool,
    ) {
        self.reset_hover();
        if clear_focus_baseline {
            self.last_focused_key = None;
            self.last_focused_frame = None;
        }
        self.suppressed.clear();
        self.stationary_hover_probe_done = false;
        self.suspend_preview_until_user_input = true;
        self.allow_keyboard_preview_on_first_observation = false;
        self.folder_change_user_initiated = false;
        self.folder_change_time = Some(now);
        self.suspended_initial_focus = None;
        self.keyboard_press_seq_at_suspend = self.keyboard_navigation_press_seq;
        self.keyboard_screen_owner = false;
        self.hover_resolver_hints = HoverResolverHints::default();
        self.last_cursor_location = None;
        self.scroll_since_move = false;
        self.engine_page_drag = false;
        self.clear_custom_preview_guard();
        self.explorer_probe_backoff_until = Some(now + Duration::from_millis(backoff_ms));
    }

    /// Atomic reset while previews are held back (disabled or trigger-key blocked).
    /// CONTRACT: returns `true` only if `last_file` or `keyboard_file` was set (a preview may be
    /// showing); the caller decides whether to hide (`a_hold_back_hide_is_taken`), and the reset runs
    /// every time so its side effects are spent even when the hide is dropped.
    pub(super) fn reset_for_hold_back(&mut self) -> bool {
        let should_hide = self.last_file.is_some() || self.keyboard_file.is_some();
        if should_hide {
            self.suppressed.clear();
            self.pointer_pause.clear();
            self.stationary_search_miss_started_at = None;
            self.hover_start = None;
        }
        self.clear_mouse_hover();
        self.clear_keyboard_hover();
        self.last_focused_key = None;
        self.last_focused_frame = None;
        self.keyboard_screen_owner = false;
        self.suspend_preview_until_user_input = false;
        self.allow_keyboard_preview_on_first_observation = false;
        self.folder_change_user_initiated = false;
        self.last_cursor_location = None;
        self.hover_resolver_hints = HoverResolverHints::default();
        self.folder_change_time = None;
        self.suspended_initial_focus = None;
        self.scroll_since_move = false;
        self.engine_page_drag = false;
        self.clear_custom_preview_guard();
        self.last_orphan_custom_hide = None;
        should_hide
    }

    /// Atomic reset when a pin closes (`take_pin_resumed` in `main_loop.rs`) and hovers resume.
    /// `handed_off` (pin handed off to its own process): updates `last_cursor_pos` when `cursor_pos` is
    /// given, sets `suspend_preview_until_user_input = true`, and clears `folder_change_time`.
    /// Always clears hover, focus baseline, suppression, folder-gate flags, scroll/drag, and custom
    /// guard.
    pub(super) fn reset_for_pin_resume(&mut self, handed_off: bool, cursor_pos: Option<POINT>) {
        self.reset_hover();
        self.last_focused_key = None;
        self.last_focused_frame = None;
        self.suppressed.clear();
        self.suspend_preview_until_user_input = false;
        self.keyboard_screen_owner = false;
        self.scroll_since_move = false;
        self.engine_page_drag = false;
        self.clear_custom_preview_guard();
        self.last_orphan_custom_hide = None;

        if handed_off {
            if let Some(pos) = cursor_pos {
                self.last_cursor_pos = pos;
            }
            self.suspend_preview_until_user_input = true;
            self.folder_change_time = None;
        }
    }

    /// Atomic reset when the listing is unavailable or unfocused (no hover reachable).
    /// Always clears `scroll_since_move`, `engine_page_drag`, and `hover_item_box`; on an active preview
    /// (`last_file` or `keyboard_file`) also resets hover, focus baseline, and `keyboard_screen_owner`.
    /// CONTRACT: returns `true` if a preview was showing and must be hidden.
    /// GOTCHA: deliberately preserves the custom-preview block latch (see test
    /// `custom_preview_anti_loop_latch_blocks_and_clears_strictly_on_custom_files`).
    pub(super) fn reset_for_focus_loss(&mut self) -> bool {
        self.scroll_since_move = false;
        self.engine_page_drag = false;
        self.hover_item_box = None;

        let should_hide = self.last_file.is_some() || self.keyboard_file.is_some();
        if should_hide {
            self.reset_hover();
            self.last_focused_key = None;
            self.last_focused_frame = None;
            self.keyboard_screen_owner = false;
        }
        should_hide
    }

    /// Atomic reset when the folder probe sees a new location and the hovered file is gone
    /// (`main_loop.rs`). Suspends previews until user input, records `user_navigation` in
    /// `folder_change_user_initiated`, re-baselines the keyboard press count, and clears
    /// hover/suppression/pause/guard.
    /// CONTRACT: returns `true` if `has_active_preview()` (mouse or keyboard hover), so the caller
    /// hides.
    pub(super) fn reset_for_folder_change(&mut self, now: Instant, user_navigation: bool) -> bool {
        let should_hide = self.has_active_preview();
        self.suspend_preview_until_user_input = true;
        self.allow_keyboard_preview_on_first_observation = false;
        self.folder_change_user_initiated = user_navigation;
        self.folder_change_time = Some(now);
        self.suspended_initial_focus = None;
        self.keyboard_press_seq_at_suspend = self.keyboard_navigation_press_seq;

        self.clear_mouse_hover();
        self.clear_keyboard_hover();
        self.suppressed.clear();
        self.pointer_pause.clear();
        self.stationary_search_miss_started_at = None;
        self.scroll_since_move = false;
        self.clear_custom_preview_guard();
        should_hide
    }

    /// Atomic reset for history navigation (`Backspace`, `Alt`+arrows, mouse back/forward) in
    /// `main_loop.rs`. Suspends previews until user input, stamps `last_navigation_trigger_at` and
    /// `folder_change_time`, resets the cursor baseline to `cursor_pos`, and clears hover/focus
    /// baseline/suppression/drag/guard.
    /// CONTRACT: returns `true` if `has_active_preview()`, so the caller hides.
    pub(super) fn reset_for_history_nav(&mut self, now: Instant, cursor_pos: POINT) -> bool {
        let should_hide = self.has_active_preview();
        self.reset_hover();
        self.suppressed.clear();
        self.last_focused_key = None;
        self.last_focused_frame = None;
        self.suspend_preview_until_user_input = true;
        self.allow_keyboard_preview_on_first_observation = false;
        self.folder_change_user_initiated = false;
        self.last_navigation_trigger_at = Some(now);
        self.folder_change_time = Some(now);
        self.suspended_initial_focus = None;
        self.keyboard_press_seq_at_suspend = self.keyboard_navigation_press_seq;
        self.keyboard_screen_owner = false;
        self.last_cursor_pos = cursor_pos;
        self.stationary_hover_probe_done = false;
        self.scroll_since_move = false;
        self.engine_page_drag = false;
        self.clear_custom_preview_guard();
        should_hide
    }

    /// Atomic reset for an Enter/activation key press.
    /// Suppresses `last_file` (else `keyboard_file`) via `suppressed`, resets hover and focus baseline.
    /// CONTRACT: returns `true` if `has_active_preview()`, so the caller hides.
    pub(super) fn reset_for_activation_key(&mut self) -> bool {
        let should_hide = self.has_active_preview();
        match self
            .last_file
            .clone()
            .or_else(|| self.keyboard_file.clone())
        {
            Some(file) => self.suppressed.suppress(file),
            None => self.suppressed.clear(),
        }
        self.reset_hover();
        self.last_focused_key = None;
        self.last_focused_frame = None;
        should_hide
    }

    /// Reset when the cursor touches a non-holding preview window: sets
    /// `suppress_preview_until_cursor_leaves_preview`, suppresses `last_file` (not `keyboard_file`),
    /// clears hover state, and restarts `hover_start = now`.
    pub(super) fn reset_for_preview_hover_dismiss(&mut self, now: Instant) {
        self.suppress_preview_until_cursor_leaves_preview = true;
        if let Some(file) = self.last_file.clone() {
            self.suppressed.suppress(file);
        }
        self.clear_mouse_hover();
        self.clear_keyboard_hover();
        self.stationary_search_miss_started_at = None;
        self.stationary_hover_probe_done = false;
        self.hover_start = Some(now);
    }

    /// Dismiss mouse hover and suppress its file (scroll-driven miss or search-view miss); clears
    /// `suppressed` when no mouse hover file was set, and restarts `hover_start` when `restart_hover_at`
    /// is `Some`.
    pub(super) fn dismiss_mouse_hover_with_suppress(&mut self, restart_hover_at: Option<Instant>) {
        match self.last_file.clone() {
            Some(file) => self.suppressed.suppress(file),
            None => self.suppressed.clear(),
        }
        self.clear_mouse_hover();
        self.stationary_search_miss_started_at = None;
        if let Some(at) = restart_hover_at {
            self.hover_start = Some(at);
        }
    }

    /// Dismiss active mouse hover when keyboard navigation takes over: clears mouse hover,
    /// `suppressed`, `hover_start`, and the custom-preview guard; leaves keyboard-hover and folder-gate
    /// fields alone.
    pub(super) fn dismiss_mouse_hover_for_keyboard(&mut self) {
        self.clear_mouse_hover();
        self.suppressed.clear();
        self.hover_start = None;
        self.clear_custom_preview_guard();
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn dirty_session(now: Instant) -> HookSession {
        let mut s = HookSession::new(now, 10, ExplorerState::ActiveFocus);
        s.last_file = Some(PathBuf::from("a.png"));
        s.hover_item_box = Some((10, 20, 100, 40));
        s.suppressed.suppress(PathBuf::from("b.png"));
        s.pointer_pause.watch_for_box();
        s.hover_start = Some(now);
        s.keyboard_file = Some(PathBuf::from("c.png"));
        s.last_focused_key = Some(FocusedItemKey::new(
            "c.png".to_string(),
            &RECT {
                left: 1,
                top: 2,
                right: 3,
                bottom: 4,
            },
        ));
        s.last_focused_frame = Some(42);
        s.is_keyboard_hover = true;
        s.stationary_search_miss_started_at = Some(now);
        s.video_hover_guard_until = Some(now + Duration::from_millis(350));
        s.last_cursor_location = Some(HoverLocation {
            folder: Some("folder".to_string()),
            search_root: None,
            location_url: None,
            view_hwnd: Some(1),
        });
        s.keyboard_screen_owner = true;
        s.stationary_hover_probe_done = true;
        s.scroll_since_move = true;
        s.engine_page_drag = true;
        s
    }

    #[test]
    fn com_guard_uninitializes_only_on_success_hresults() {
        assert!(ComGuard::should_uninitialize(0), "S_OK must uninitialize");
        assert!(
            ComGuard::should_uninitialize(1),
            "S_FALSE must uninitialize"
        );
        assert!(
            !ComGuard::should_uninitialize(0x8001_0106u32 as i32),
            "RPC_E_CHANGED_MODE must NOT uninitialize"
        );
        assert!(
            !ComGuard::should_uninitialize(0x8007_000Eu32 as i32),
            "E_OUTOFMEMORY must NOT uninitialize"
        );
    }

    #[test]
    fn reset_for_env_change_clears_stale_hover_box_scroll_and_drag() {
        let now = Instant::now();
        let mut s = dirty_session(now);
        s.reset_for_env_change(now, 500, true);

        assert!(s.last_file.is_none());
        assert!(s.hover_item_box.is_none());
        assert!(s.keyboard_file.is_none());
        assert!(!s.is_keyboard_hover);
        assert!(s.last_focused_key.is_none());
        assert!(s.last_focused_frame.is_none());
        assert!(!s.scroll_since_move);
        assert!(!s.engine_page_drag);
        assert!(s.suspend_preview_until_user_input);
        assert!(s.explorer_probe_backoff_until.is_some());
        assert!(s.last_cursor_location.is_none());

        // Display change (`clear_focus_baseline = false`) keeps `last_focused_key` and still clears
        // all three stale leaks (`hover_item_box`, `scroll_since_move`, `engine_page_drag`).
        let mut d = dirty_session(now);
        d.reset_for_env_change(now, 500, false);
        assert!(d.hover_item_box.is_none());
        assert!(!d.scroll_since_move);
        assert!(!d.engine_page_drag);
        assert!(d.last_focused_key.is_some());
    }

    #[test]
    fn reset_for_hold_back_clears_hover_box_scroll_and_drag() {
        let now = Instant::now();
        let mut s = dirty_session(now);
        assert!(s.reset_for_hold_back());

        assert!(s.last_file.is_none());
        assert!(s.hover_item_box.is_none());
        assert!(s.keyboard_file.is_none());
        assert!(!s.scroll_since_move);
        assert!(!s.engine_page_drag);
        assert!(!s.suspend_preview_until_user_input);
        assert!(
            !s.reset_for_hold_back(),
            "the one-shot is spent by the reset, so a hide dropped for an owed cold pin is not replayed"
        );
    }

    #[test]
    fn reset_for_pin_resume_clears_hover_box_scroll_and_drag() {
        let now = Instant::now();
        let mut s = dirty_session(now);
        s.reset_for_pin_resume(true, Some(POINT { x: 77, y: 88 }));

        assert!(s.last_file.is_none());
        assert!(s.hover_item_box.is_none());
        assert!(s.keyboard_file.is_none());
        assert!(!s.scroll_since_move);
        assert!(!s.engine_page_drag);
        assert!(s.suspend_preview_until_user_input);
        assert_eq!(s.last_cursor_pos.x, 77);
        assert_eq!(s.last_cursor_pos.y, 88);
    }

    #[test]
    fn reset_for_focus_loss_always_clears_hover_box_scroll_and_drag() {
        let now = Instant::now();
        // Active preview: returns true and clears hover, box, scroll, drag.
        let mut s = dirty_session(now);
        assert!(s.reset_for_focus_loss());
        assert!(s.last_file.is_none());
        assert!(s.hover_item_box.is_none());
        assert!(!s.scroll_since_move);
        assert!(!s.engine_page_drag);

        // No active preview (returns false) still clears stale box, scroll, drag.
        let mut idle = HookSession::new(now, 0, ExplorerState::HiddenByForeground);
        idle.hover_item_box = Some((1, 2, 3, 4));
        idle.scroll_since_move = true;
        idle.engine_page_drag = true;
        assert!(!idle.reset_for_focus_loss());
        assert!(idle.hover_item_box.is_none());
        assert!(!idle.scroll_since_move);
        assert!(!idle.engine_page_drag);
    }

    #[test]
    fn reset_for_folder_change_and_history_nav_clear_hover_box_and_scroll() {
        let now = Instant::now();
        let mut s = dirty_session(now);
        assert!(s.reset_for_folder_change(now, true));
        assert!(s.hover_item_box.is_none());
        assert!(!s.scroll_since_move);
        assert!(s.folder_change_user_initiated);
        assert!(s.suspend_preview_until_user_input);

        let mut h = dirty_session(now);
        assert!(h.reset_for_history_nav(now, POINT { x: 5, y: 6 }));
        assert!(h.hover_item_box.is_none());
        assert!(!h.scroll_since_move);
        assert!(!h.engine_page_drag);
        assert_eq!(h.last_cursor_pos.x, 5);
    }

    #[test]
    fn clear_mouse_hover_and_dismiss_variants_always_clear_hover_item_box() {
        let now = Instant::now();
        let mut s = dirty_session(now);
        s.clear_mouse_hover();
        assert!(s.last_file.is_none());
        assert!(s.hover_item_box.is_none());

        let mut s2 = dirty_session(now);
        assert!(s2.reset_for_activation_key());
        assert!(s2.hover_item_box.is_none());

        let mut s3 = dirty_session(now);
        s3.reset_for_preview_hover_dismiss(now);
        assert!(s3.hover_item_box.is_none());
        assert!(s3.suppress_preview_until_cursor_leaves_preview);

        let mut s4 = dirty_session(now);
        s4.dismiss_mouse_hover_with_suppress(Some(now));
        assert!(s4.hover_item_box.is_none());
    }

    #[test]
    fn cached_hook_config_refreshes_when_generation_advances() {
        // Restores the three settings (and keeps the isolated config folder alive) on drop, even on
        // panic: `CONFIG` is shared by every test in this binary and a leaked row was read as another
        // test's own.
        struct TheRowsPutBack {
            hover_delay_ms: u64,
            pin_update_enabled: bool,
            pin_update_on_hover: bool,
            _folder: crate::config::config::ConfigFolderOfItsOwn,
        }
        impl Drop for TheRowsPutBack {
            fn drop(&mut self) {
                let (hover_delay_ms, pin_update_enabled, pin_update_on_hover) = (
                    self.hover_delay_ms,
                    self.pin_update_enabled,
                    self.pin_update_on_hover,
                );
                crate::config::commit_config(|cfg| {
                    cfg.hover_delay_ms = hover_delay_ms;
                    cfg.pin_update_enabled = pin_update_enabled;
                    cfg.pin_update_on_hover = pin_update_on_hover;
                });
            }
        }

        let folder = crate::config::config::ConfigFolderOfItsOwn::take();
        let initial = crate::config::snapshot();
        let _put_back = TheRowsPutBack {
            hover_delay_ms: initial.hover_delay_ms,
            pin_update_enabled: initial.pin_update_enabled,
            pin_update_on_hover: initial.pin_update_on_hover,
            _folder: folder,
        };

        let mut cached = CachedHookConfig::capture_initial();
        let initial_delay = cached.current().hover_delay_ms;

        let new_delay = if initial_delay == 123 { 456 } else { 123 };
        crate::config::commit_config(|cfg| {
            cfg.hover_delay_ms = new_delay;
            cfg.pin_update_enabled = false;
            cfg.pin_update_on_hover = true;
        });

        let updated = cached.current();
        assert_eq!(updated.hover_delay_ms, new_delay);
        assert!(!updated.pin_update_enabled);
        assert!(updated.pin_update_on_hover);
    }

    /// Exhaustively checks that `HookConfigSnapshot::from_config` copies the same two invocation gates
    /// the viewer reads (`AppConfig::hover_gate_allows`, `AppConfig::pin_gate_allows`) across every
    /// `PreviewMode` x `ToggleKeyTarget` x `preview_enabled` x `pin_enabled` combination, so the hook
    /// cannot drift from the viewer's rules.
    #[test]
    fn the_hook_snapshot_gates_match_the_app_config_predicates() {
        use crate::config::config::{PreviewMode, ToggleKeyTarget};

        for preview_mode in [
            PreviewMode::Both,
            PreviewMode::HoverOnly,
            PreviewMode::HoverPromotion,
            PreviewMode::PinOnly,
        ] {
            for toggle_key_target in [
                ToggleKeyTarget::HoverOnly,
                ToggleKeyTarget::Both,
                ToggleKeyTarget::PinOnly,
            ] {
                for preview_enabled in [false, true] {
                    for pin_enabled in [false, true] {
                        let config = AppConfig {
                            preview_mode,
                            toggle_key_target,
                            preview_enabled,
                            pin_enabled,
                            ..Default::default()
                        };
                        let snapshot = HookConfigSnapshot::from_config(&config);
                        assert_eq!(
                            snapshot.hover_gate_allows,
                            config.hover_gate_allows(),
                            "hover gate for {preview_mode:?}/{toggle_key_target:?} \
                             preview_enabled={preview_enabled} pin_enabled={pin_enabled}"
                        );
                        assert_eq!(
                            snapshot.pin_gate_allows,
                            config.pin_gate_allows(),
                            "pin gate for {preview_mode:?}/{toggle_key_target:?} \
                             preview_enabled={preview_enabled} pin_enabled={pin_enabled}"
                        );
                    }
                }
            }
        }
    }

    #[test]
    fn custom_preview_anti_loop_latch_blocks_and_clears_strictly_on_custom_files() {
        let now = Instant::now();
        let mut s = HookSession::new(now, 0, ExplorerState::ActiveFocus);
        let custom_file = PathBuf::from(r"C:\work\sample.custom");
        let custom_file_upper = PathBuf::from(r"C:\WORK\SAMPLE.CUSTOM");
        let other_custom = PathBuf::from(r"C:\work\other.custom");
        let builtin_file = PathBuf::from(r"C:\work\photo.png");

        // Block the custom file at cursor position (200, 300).
        s.block_custom_preview(custom_file.clone(), (200, 300));
        assert!(s.is_custom_preview_blocked(&custom_file, true, (200, 300), 5));
        assert!(s.is_custom_preview_blocked(&custom_file_upper, true, (200, 300), 5));

        // Non-custom previews are never blocked, even at the exact dismissed position.
        assert!(!s.is_custom_preview_blocked(&builtin_file, false, (200, 300), 5));
        assert!(!s.is_custom_preview_blocked(&custom_file, false, (200, 300), 5));

        // Jitter within move_threshold also blocks another custom file at dismissed_pos.
        assert!(s.is_custom_preview_blocked(&other_custom, true, (203, 297), 5));

        // Moving > move_threshold clears dismissed_pos (other_custom allowed) but keeps blocked_file.
        s.update_custom_preview_block(Some(&custom_file), (220, 300), 5, true, true);
        assert!(s.custom_preview_dismissed_pos.is_none());
        assert!(s.is_custom_preview_blocked(&custom_file, true, (220, 300), 5));
        assert!(!s.is_custom_preview_blocked(&other_custom, true, (220, 300), 5));

        // custom_still_active == true keeps blocked_file latched even with probed_file None or
        // other_custom.
        s.update_custom_preview_block(None, (220, 300), 5, true, true);
        assert!(s.is_custom_preview_blocked(&custom_file, true, (220, 300), 5));
        s.update_custom_preview_block(Some(&other_custom), (220, 300), 5, true, true);
        assert!(s.is_custom_preview_blocked(&custom_file, true, (220, 300), 5));

        // Still on the same custom file with !custom_still_active keeps blocked_file latched.
        s.update_custom_preview_block(Some(&custom_file_upper), (220, 300), 5, false, true);
        assert!(s.is_custom_preview_blocked(&custom_file, true, (220, 300), 5));

        // Closing-window race: !custom_still_active with probed_file == None over a closing .exe window
        // (over_explorer == false) must not clear blocked_file.
        s.block_custom_preview(custom_file.clone(), (200, 300));
        s.update_custom_preview_block(None, (200, 300), 5, false, false);
        assert!(s.is_custom_preview_blocked(&custom_file, true, (200, 300), 5));

        // over_explorer == true but still within move_threshold of dismissed_pos keeps blocked_file
        // latched.
        s.update_custom_preview_block(None, (202, 300), 5, false, true);
        assert!(s.is_custom_preview_blocked(&custom_file, true, (202, 300), 5));

        // Moving > move_threshold over a closing .exe (over_explorer == false) clears dismissed_pos
        // but keeps blocked_file until Explorer space is reached.
        s.update_custom_preview_block(None, (220, 300), 5, false, false);
        assert!(s.custom_preview_dismissed_pos.is_none());
        assert!(s.is_custom_preview_blocked(&custom_file, true, (220, 300), 5));

        // Clears once !custom_still_active, over_explorer == true, probed_file == None, and
        // dismissed_pos == None.
        s.update_custom_preview_block(None, (220, 300), 5, false, true);
        assert!(!s.is_custom_preview_blocked(&custom_file, true, (220, 300), 5));

        // Focus loss preserves the custom block latch across focus steal and regain.
        s.last_file = Some(custom_file.clone());
        s.block_custom_preview(custom_file.clone(), (150, 150));
        assert!(s.reset_for_focus_loss());
        assert!(s.is_custom_preview_blocked(&custom_file, true, (150, 150), 5));

        // Pin resume clears the custom guard.
        s.reset_for_pin_resume(false, None);
        assert!(!s.is_custom_preview_blocked(&custom_file, true, (150, 150), 5));
    }

    #[test]
    fn cached_hook_config_ignores_presets_whose_exe_is_missing_on_disk() {
        use crate::config::config::CustomPreset;

        struct RestoreCustomPresets {
            enabled: bool,
            presets: Vec<CustomPreset>,
            _folder: crate::config::config::ConfigFolderOfItsOwn,
        }
        impl Drop for RestoreCustomPresets {
            fn drop(&mut self) {
                let enabled = self.enabled;
                let presets = self.presets.clone();
                crate::config::commit_config(|cfg| {
                    cfg.custom_preview_enabled = enabled;
                    cfg.custom_presets = presets;
                });
            }
        }

        let folder = crate::config::config::ConfigFolderOfItsOwn::take();
        let initial = crate::config::snapshot();
        let _restore = RestoreCustomPresets {
            enabled: initial.custom_preview_enabled,
            presets: initial.custom_presets,
            _folder: folder,
        };

        let mut missing_exe = CustomPreset::named("MissingExe");
        missing_exe.exe = r"C:\no-such-dir-rhp-test\missing_viewer.exe".into();
        missing_exe.extensions = vec!["png".into()];
        missing_exe.enabled = true;

        let mut missing_shadowed_by_real = CustomPreset::named("ShadowedPngReal");
        missing_shadowed_by_real.exe = "cmd.exe".into();
        missing_shadowed_by_real.extensions = vec!["png".into()];
        missing_shadowed_by_real.enabled = true;

        let mut real_exe = CustomPreset::named("RealExe");
        real_exe.exe = "cmd.exe".into();
        real_exe.extensions = vec!["xyzcustom".into()];
        real_exe.enabled = true;

        crate::config::commit_config(|cfg| {
            cfg.custom_preview_enabled = true;
            cfg.custom_presets = vec![missing_exe, missing_shadowed_by_real, real_exe];
        });

        let mut cached = CachedHookConfig::capture_initial();
        let png = PathBuf::from(r"C:\work\photo.png");
        let custom = PathBuf::from(r"C:\work\model.xyzcustom");

        // `missing_exe` claims `.png` first, mirroring `custom_preview::show()`: its `resolved()`
        // returns `None`, so the file falls back to the built-in preview and must not read as a custom
        // preview.
        assert!(!cached.is_custom_preview(&png));
        // `cmd.exe` resolves on PATH -> treated as custom preview.
        assert!(cached.is_custom_preview(&custom));

        // Global exclusion list outranks a claiming preset.
        crate::config::commit_config(|cfg| {
            cfg.excluded_extensions = vec!["xyzcustom".into()];
        });
        let _ = cached.current();
        assert!(
            !cached.is_custom_preview(&custom),
            "an excluded extension has no custom preview whatever a preset claims"
        );
        crate::config::commit_config(|cfg| {
            cfg.excluded_extensions.clear();
        });
        let _ = cached.current();
        assert!(cached.is_custom_preview(&custom));

        // Fixing the `.png` preset executable advances config_generation and updates cached result.
        crate::config::commit_config(|cfg| {
            cfg.custom_presets[0].exe = "cmd.exe".into();
        });
        let _ = cached.current();
        assert!(cached.is_custom_preview(&png));
    }

    /// The hover gate checks `excluded_extensions` before every kind list and before the file's own
    /// bytes (`probe_trace::is_media_file_with_facts`): a `.zip` carried by the `[archive]` list is
    /// previewable normally and stops being so once `excluded_extensions` names it.
    #[test]
    fn a_name_the_exclusion_list_holds_is_not_previewable_by_the_hook() {
        let folder = crate::config::config::ConfigFolderOfItsOwn::take();
        let initial = crate::config::snapshot();
        let dir =
            std::env::temp_dir().join(format!("rhp-hook-exclusion-test-{}", std::process::id()));
        let _ = std::fs::create_dir_all(&dir);
        let zip = dir.join("archive.zip");
        std::fs::write(&zip, b"PK\x03\x04").expect("a zip name");

        crate::config::commit_config(|cfg| {
            cfg.archive_preview_enabled = true;
            cfg.excluded_extensions.clear();
        });
        assert!(
            super::super::probe_trace::is_media_file(&zip),
            "the archive list previews a .zip normally"
        );

        crate::config::commit_config(|cfg| {
            cfg.excluded_extensions = vec!["zip".into()];
        });
        assert!(
            !super::super::probe_trace::is_media_file(&zip),
            "the exclusion list outranks the archive list at the hook gate"
        );

        crate::config::commit_config(|cfg| {
            cfg.excluded_extensions = initial.excluded_extensions;
            cfg.archive_preview_enabled = initial.archive_preview_enabled;
        });
        drop(folder);
        let _ = std::fs::remove_dir_all(&dir);
    }
}
