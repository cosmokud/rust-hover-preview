//! Custom previews: one external program per file extension, written as `[custom:<name>]` sections
//! of `config.ini` plus `custom_preset_order` in `[settings]`.
//!
//! CONTRACT: a preset's claim outranks every built-in list (`[archive]`, `[magick]`, ...), gated
//! first by `custom_preview_enabled` and `AppConfig::excludes` (`preset_for`); routing additionally
//! requires the program to resolve (`src/formats/routing.rs::custom_preset_that_draws`).
//!
//! `configparser` lowercases section names on parse (see `section_of`); the typed-case name lives
//! in the section's `name` key. Written shape example (`write_all` emits every preset field):
//!
//! ```ini
//! [custom:stress test]
//! name=Stress Test
//! enabled=true
//! exe=C:\Program Files\Viewer\viewer.exe
//! extensions=rmc, rmp
//! window_mode=normal
//! scaling=fit
//! volume=35
//! ```
//!
//! WHY the `custom:` prefix: other sections are `[settings]` and the sixteen list sections
//! (`src/formats/lists/list_store.rs::LISTS`); presets are user-named programs (up to
//! `MAX_PRESETS`), so the prefix keeps them apart in a shared file.
//!
//! A preset is not a renderer: this app decodes nothing a preset claims; the program is started
//! with the file and its own window is previewed (`src/ui/preview_window/custom_preview.rs::show`).
//! Pinning promotes that program rather than pinning a picture
//! (`src/ui/preview_window/custom_preview.rs::open_fully`, `CustomPromotionTechnique`).
//! `scaling`/`window_mode`/`capture_technique`/`placement`/`sibling_windows`/`picture_window`/
//! `child_scope`/`broker_fallback`/`promotion_technique`/`volume_enabled`/`volume` configure the
//! preview per preset (see field docs); legacy `background=` keys are ignored.

use std::path::Path;

use configparser::ini::Ini;

use crate::formats::lists::sanitize_extension_list;

use super::app_config::AppConfig;
use super::defaults::{
    sanitize_preview_scale_percent, sanitize_volume, CONFIG_SECTION, DEFAULT_AUDIO_VOLUME,
};
use super::setting_types::PreviewScale;

/// Section prefix for every preset: `[custom:<lowercased name>]` (see `section_of`).
pub const SECTION_PREFIX: &str = "custom:";

/// Max presets kept by `read_all`/`write_all` and allowed by the settings window's `Add`
/// (`src/ui/custom_preview_settings.rs::add_preset`).
pub const MAX_PRESETS: usize = 100;

/// Max preset-name length in Unicode scalar values (`sanitize_name` truncates with `.take`);
/// the section name and tab label are built from it.
pub const MAX_NAME_CHARS: usize = 48;

/// `[settings]` key holding the window's preset order: comma-separated names, top-first.
///
/// ORDER: `preset_for` gives an extension to the first matching preset, so this key preserves
/// precedence. `configparser::ini::Ini` stores sections/keys in a `HashMap` (order lost, and
/// `read_all` sorts section names alphabetically), so section order alone cannot carry it; a file
/// read back without this key would hand `.jpg` to the wrong preset. Written by `write_all` even
/// when empty.
pub(crate) const PRESET_ORDER_KEY: &str = "custom_preset_order";

/// Frame handling for a custom preview's target window.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CustomWindowMode {
    /// Leave target chrome/styles intact; capture full window rect.
    #[default]
    Normal,
    /// Strip frame chrome (`src/ui/preview_window/custom_preview.rs::strip_the_frame`) and capture
    /// client area only.
    Borderless,
}

impl CustomWindowMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Normal => "normal",
            Self::Borderless => "borderless",
        }
    }

    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "normal" => Some(Self::Normal),
            "borderless" => Some(Self::Borderless),
            _ => None,
        }
    }
}

/// Capture/display technique for a custom preview's target window.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CustomCaptureTechnique {
    /// On-monitor `WS_EX_LAYERED` + `LWA_ALPHA = 1` + DWM thumbnail; falls back when the window
    /// rejects layered alpha (`src/ui/preview_window/custom_preview.rs::make_source_invisible`
    /// returns false).
    InvisibleLayered,
    /// On-monitor behind opaque `host` at `HWND_BOTTOM` + DWM thumbnail.
    BehindHost,
    /// Parked off-screen + DWM thumbnail.
    OffScreen,
    /// Target window placed directly at the preview rect (`HWND_TOPMOST`, click-through, no host
    /// or thumbnail); `PreCloakTracker::new` disables pre-cloaking for it.
    DirectWindow,
    /// Staged at `STAGE_COORD` (`-10_000`, `-10_000`) until settled, then revealed on-monitor.
    OffscreenStaged,
    /// In-process `WH_CBT` + `WH_CALLWNDPROC` hook with `DWMWA_CLOAK` + synchronous rect lock;
    /// default. Falls back to `InvisibleLayered` when no hook session can be created
    /// (`src/ui/preview_window/custom_preview.rs::run_it`).
    #[default]
    InProcessHook,
}

impl CustomCaptureTechnique {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::InvisibleLayered => "invisible_layered",
            Self::BehindHost => "behind_host",
            Self::OffScreen => "off_screen",
            Self::DirectWindow => "direct_window",
            Self::OffscreenStaged => "offscreen_staged",
            Self::InProcessHook => "in_process_hook",
        }
    }

    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "invisible_layered" | "invisible-layered" => Some(Self::InvisibleLayered),
            "behind_host" | "behind-host" => Some(Self::BehindHost),
            "off_screen" | "off-screen" | "offscreen" => Some(Self::OffScreen),
            "direct_window" | "direct-window" => Some(Self::DirectWindow),
            "offscreen_staged" | "offscreen-staged" | "off_screen_staged" | "off-screen-staged" => {
                Some(Self::OffscreenStaged)
            }
            "in_process_hook" | "in-process-hook" | "inprocess_hook" | "inprocess-hook" => {
                Some(Self::InProcessHook)
            }
            _ => None,
        }
    }
}

/// Pin/open promotion for the previewed program:
/// `src/ui/preview_window/custom_preview.rs::open_fully` -> `dispatch_open_fully`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CustomPromotionTechnique {
    /// Detach the live preview window in place (`try_detach_active_preview`); falls back to ending
    /// the preview and spawning a fresh detached process when cold.
    #[default]
    DirectPromotion,
    /// Clear the hover, hide the host, end the preview, then spawn a fresh detached process
    /// (`spawn_detached_normal`).
    OpenAsNewProcess,
}

impl CustomPromotionTechnique {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::DirectPromotion => "direct_promotion",
            Self::OpenAsNewProcess => "open_as_new_process",
        }
    }

    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "direct_promotion" | "direct-promotion" => Some(Self::DirectPromotion),
            "open_as_new_process" | "open-as-new-process" => Some(Self::OpenAsNewProcess),
            _ => None,
        }
    }
}

/// How far past the launched pid the process-tree walk may go for a custom preview.
///
/// WHY opt-in per preset: the walk finds windows of processes this app never launched (a launcher
/// and the window it puts up, a viewer and its renderer, an installer stub and the program it
/// starts), but the same owned pid set lets the preview hide and, on teardown, end those
/// processes. Default is `Disabled`.
///
/// CONTRACT: the walk is bounded by `THE_LOOKUPS = 8` process lookups in
/// `src/ui/preview_window/custom_preview.rs::process_tree_to`; these are the three shapes it is
/// asked in. `Disabled` still allows `broker_fallback` to adopt a brokered pid (separate flag).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CustomChildScope {
    /// Launched pid only: no tree walk, no job PIDs (`discovery_job_pids` returns empty), no DLL
    /// pre-attach into children (`JobChildPreHook::new`); `broker_fallback` is independent.
    #[default]
    Disabled,
    /// Launched pid plus processes it started directly (`CustomChildDepth::OneLevel`).
    Children,
    /// Launched pid plus descendants up to the 8-lookup bound (`CustomChildDepth::WholeTree`).
    ChildrenAndGrandchildren,
}

impl CustomChildScope {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Disabled => "disabled",
            Self::Children => "children",
            Self::ChildrenAndGrandchildren => "children_and_grandchildren",
        }
    }

    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "disabled" | "off" | "none" => Some(Self::Disabled),
            "children" | "child" | "direct" => Some(Self::Children),
            "children_and_grandchildren"
            | "children-and-grandchildren"
            | "grandchildren"
            | "all"
            | "tree" => Some(Self::ChildrenAndGrandchildren),
            _ => None,
        }
    }

    /// `children_of` levels walked past the launched pid: none, one, or the bounded whole tree.
    pub fn depth(self) -> CustomChildDepth {
        match self {
            Self::Disabled => CustomChildDepth::LaunchedOnly,
            Self::Children => CustomChildDepth::OneLevel,
            Self::ChildrenAndGrandchildren => CustomChildDepth::WholeTree,
        }
    }
}

/// Walk depth passed to `src/ui/preview_window/custom_preview.rs::process_tree_to`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CustomChildDepth {
    /// Launched pid only (empty vector for pid 0).
    LaunchedOnly,
    /// `launch.pid` plus pids it started directly.
    OneLevel,
    /// `launch.pid` plus every descendant found within the 8-lookup bound.
    WholeTree,
}

/// Which window is the picture when the program has more than one candidate.
///
/// Distinct from [`CustomSiblingWindows`]: sibling suppression acts on the *other* windows
/// (splash, About box); this chooses the winner itself. A wrong pick surfaces as an empty or
/// frozen preview.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CustomPictureWindow {
    /// `select_best_candidate` order only: best `CandidateRank` (tier, then visible, then area).
    /// Behaviour of every preset before this row existed.
    Largest,
    /// Among candidates in the largest's tier and visibility class with area at least
    /// [`COMPARABLE_AREA_PERCENT`]% of the largest's, chooses the latest first-seen
    /// (`Sightings::seen_at`; later candidate wins a tie).
    ///
    /// ORDER: a visible winner is returned immediately; a hidden winner (including a lone hidden
    /// candidate) returns `None` until `Sightings::has_settled`
    /// (`NEWEST_HIDDEN_SETTLE` = 350 ms since the last new candidate) so the program's last
    /// window can still arrive. See `src/ui/preview_window/custom_preview.rs::select_the_picture`.
    ///
    /// WHY default: MPV Player's `mpv.exe` built with `win32-smtc` creates a top-level `mpv-smtc`
    /// helper (titled `mpv smtc`) before the film window, and `STARTF_USESIZE` gives it the preview
    /// box. At 1976x1112 vs the film's 1936x1119 it has the same tier and visibility and 1.4 % more
    /// area, so `Largest` picked the helper (a white, frozen rectangle). The settle lets the newer
    /// film win. Measured cases: VLC's three windows resolve to the same window under both modes.
    #[default]
    NewestComparable,
}

impl CustomPictureWindow {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Largest => "largest",
            Self::NewestComparable => "newest_comparable",
        }
    }

    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "largest" | "biggest" | "area" => Some(Self::Largest),
            "newest_comparable" | "newest-comparable" | "newest" | "latest" => {
                Some(Self::NewestComparable)
            }
            _ => None,
        }
    }

    /// True for `NewestComparable`; checked by
    /// `src/ui/preview_window/custom_preview.rs::select_the_picture`.
    pub fn prefers_the_newest(self) -> bool {
        self == Self::NewestComparable
    }
}

/// Minimum area of a comparable candidate, as a percent of the largest area in the same
/// tier+visibility class (`select_the_picture`: `area >= biggest * 60 / 100`).
///
/// UNIT: percent of the largest candidate's area. WHY 60: keeps different size classes (toasts,
/// splashes, tooltips are a few percent of the box) from competing on creation order while still
/// treating same-class windows as candidates. Measured MPV helper/film pair: 98.6 % (1976x1112
/// vs 1936x1119).
pub const COMPARABLE_AREA_PERCENT: i64 = 60;

/// What a custom preview does with the program's other windows (splash, About box, second
/// document) while one window is the picture.
///
/// Independent of process discovery ([`CustomChildScope`]): suppresses other windows of the
/// preview's owned PIDs; does not walk or adopt processes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CustomSiblingWindows {
    /// No cloaking and no hiding; other windows are left alone.
    Disabled,
    /// `DWMWA_CLOAK` on candidates before the winner is known so nothing composites during
    /// discovery; nothing is hidden. GOTCHA: `PreCloakTracker::new` disables pre-cloak for
    /// `DirectWindow` even when this is set
    /// (`src/ui/preview_window/custom_preview.rs::PreCloakTracker::new`).
    Cloak,
    /// Cloak during discovery, then suppress companions once the winner is adopted
    /// (`suppress_companion_window`): visible windows not owned by the kept window are `SW_HIDE`d;
    /// a `#32770` dialog owned by the kept window gets `WM_CLOSE` (hiding it would leave the owner
    /// `WS_DISABLED`); owned non-dialog windows are left alone.
    #[default]
    CloakAndHide,
}

impl CustomSiblingWindows {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Disabled => "disabled",
            Self::Cloak => "cloak",
            Self::CloakAndHide => "cloak_and_hide",
        }
    }

    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "disabled" | "off" | "none" => Some(Self::Disabled),
            "cloak" | "cloak_only" | "cloak-only" => Some(Self::Cloak),
            "cloak_and_hide" | "cloak-and-hide" | "hide" | "on" => Some(Self::CloakAndHide),
            _ => None,
        }
    }

    /// Whether candidates are cloaked before the winner is known (`PreCloakTracker::new` disables
    /// it for `DirectWindow`).
    pub fn cloaks(self) -> bool {
        self != Self::Disabled
    }

    /// Whether other visible windows are hidden once the winner is adopted.
    pub fn hides(self) -> bool {
        self == Self::CloakAndHide
    }
}

/// Placement strategy for a custom preview's target window relative to `Tray -> Placement`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CustomPlacement {
    /// Trust the program to honour the `Tray -> Placement` target coordinates; struct default
    /// (the machine default for new presets is `default_on_this_machine`).
    #[default]
    FollowTray,
    /// Enforce `Tray -> Placement` in-process across initial show, size constraints and drift
    /// (`enforces_placement` true; no hook DLL).
    Forced,
    /// Enforce `Tray -> Placement` through injected `custom_preview_hook.dll` (locks creation and
    /// tracking rects; dynamic attach fallback via
    /// `src/ui/preview_window/custom_preview.rs::attach_dynamic_hook_session`). Requires the DLL;
    /// `placement_selectable` rejects it when missing.
    Hook,
}

impl CustomPlacement {
    /// Default `placement` for a new or unspecified preset on this machine.
    ///
    /// CONTRACT: `Hook` when `crate::paths::hook_dll()` finds the DLL, else `FollowTray`. Without
    /// the DLL the row shows `Tray -> Placement + Hook (.dll is missing)` and cannot be selected
    /// (`src/ui/custom_preview_settings.rs::placement_selectable`).
    ///
    /// Applies to `Add` (`add_preset`) and to presets read with a missing OR unrecognized
    /// `placement` key (`read_all`); an explicit valid value such as `placement=tray` is kept.
    pub fn default_on_this_machine() -> Self {
        if crate::paths::hook_dll().is_some() {
            Self::Hook
        } else {
            Self::FollowTray
        }
    }

    pub fn as_str(self) -> &'static str {
        match self {
            Self::FollowTray => "tray",
            Self::Forced => "tray_forced",
            Self::Hook => "tray_hook",
        }
    }

    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "tray" | "follow_tray" | "follow-tray" => Some(Self::FollowTray),
            "tray_forced" | "tray-forced" | "forced" => Some(Self::Forced),
            "tray_hook" | "tray-hook" | "hook" => Some(Self::Hook),
            _ => None,
        }
    }
}

/// Preview size for a custom preview: follow `Tray -> Scaling` for the hovered file's kind, or a
/// per-preset override.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CustomScaling {
    /// `resolve_scale` -> `tray_scale_for(path)`.
    #[default]
    FollowTray,
    /// Explicit scale normalized by `src/ui/preview_window/preview_scale.rs::fit_reduced`:
    /// `Percent(< 100)`/`FitToScreenReduced` become a share of available room; `Percent(>= 100)`
    /// and `FitToScreen` become `FitToScreen`.
    Override(PreviewScale),
}

impl CustomScaling {
    pub fn as_str(self) -> String {
        match self {
            Self::FollowTray => "tray".to_string(),
            Self::Override(scale) => scale.as_str(),
        }
    }

    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "tray" | "follow tray" | "follow_tray" | "follow-tray" | "default" | "auto" => {
                Some(Self::FollowTray)
            }
            _ => PreviewScale::from_str(value).map(Self::Override),
        }
    }

    pub fn sanitized(self) -> Self {
        match self {
            Self::FollowTray => Self::FollowTray,
            Self::Override(scale) => Self::Override(match scale {
                PreviewScale::FitToScreen => PreviewScale::FitToScreen,
                PreviewScale::FitToScreenReduced(percent) => {
                    PreviewScale::FitToScreenReduced(sanitize_preview_scale_percent(percent))
                }
                PreviewScale::Percent(percent) => {
                    PreviewScale::Percent(sanitize_preview_scale_percent(percent))
                }
            }),
        }
    }
}

/// How the hovered file's path is spelled in `arguments` and the appended file argument.
///
/// WHY per-preset: programs disagree — `mpv` takes a path or URL, `ffplay` a path, and a player
/// handed a verbatim-derived `file://?/E%3A/…` refuses to open the stream. `{file}` uses this
/// method's spelling; `{path}` is always the plain Windows path and `{url}` always a `file://` URL,
/// so one command line may carry both.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CustomPathMethod {
    /// `E:\Videos\a b.mkv` — plain Windows path (verbatim prefix stripped); default.
    #[default]
    Plain,
    /// `file:///E:/Videos/a%20b.mkv` (`file://server/share/a.mkv` for a share); escapes only space,
    /// `#`, `?`, `%` (`src/paths.rs::file_url`).
    FileUrl,
    /// `E:/Videos/a b.mkv` — separators turned round, nothing escaped; for tools that read `/` but
    /// treat `\` as an escape.
    ForwardSlashes,
    /// `E:\VIDEO~1\A~1.MKV` — 8.3 short name; for programs that split on spaces or choke on
    /// Unicode. Falls back to `Plain` when `src/paths.rs::short_path` returns `None` (missing
    /// path, 8.3 disabled, API failure, or short name equals plain).
    ShortPath,
    /// `file:///E:/Videos/a b.mkv` — same URL with nothing escaped, for programs that pass `%20`
    /// through to the filesystem literally (`src/paths.rs::file_url_literal`).
    FileUrlLiteral,
}

impl CustomPathMethod {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Plain => "plain",
            Self::FileUrl => "file_url",
            Self::ForwardSlashes => "forward_slashes",
            Self::ShortPath => "short_path",
            Self::FileUrlLiteral => "file_url_literal",
        }
    }

    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "plain" | "path" | "windows" | "native" | "" => Some(Self::Plain),
            "file_url" | "file-url" | "url" | "file_uri" | "uri" => Some(Self::FileUrl),
            "forward_slashes" | "forward-slashes" | "slashes" | "unix" => {
                Some(Self::ForwardSlashes)
            }
            "short_path" | "short-path" | "short" | "8.3" | "dos" => Some(Self::ShortPath),
            "file_url_literal" | "file-url-literal" | "url_literal" | "file_url_raw" => {
                Some(Self::FileUrlLiteral)
            }
            _ => None,
        }
    }

    /// Spells `path` per this method; value of `{file}` and appended when `arguments` has no
    /// placeholder.
    ///
    /// CONTRACT: every method strips the Shell's `\\?\` verbatim prefix via `plain_path`;
    /// `ShortPath`/`FileUrl`/`FileUrlLiteral` fall back to `plain_path` on `None`. WHY: a verbatim
    /// path is not a name programs resolve — VLC reconstructed `file://?/E%3A/…` and refused it.
    pub fn spell(self, path: &Path) -> String {
        match self {
            Self::Plain => crate::paths::plain_path(path),
            Self::ForwardSlashes => crate::paths::forward_slashes(path),
            Self::ShortPath => {
                crate::paths::short_path(path).unwrap_or_else(|| crate::paths::plain_path(path))
            }
            Self::FileUrl => {
                crate::paths::file_url(path).unwrap_or_else(|| crate::paths::plain_path(path))
            }
            Self::FileUrlLiteral => crate::paths::file_url_literal(path)
                .unwrap_or_else(|| crate::paths::plain_path(path)),
        }
    }
}

/// Expanded spellings for the three placeholders: `{file}`, `{path}`, `{url}`.
///
/// WHY braces, not `%s`/`%1`/`$F`: `%s` is a printf field to some programs and a substitution of
/// its own to another (`vlc`'s `%` expansion precludes `%S`), `%1` is a file association
/// parameter, and `$F`/`%f` belong to editors/scripts; this app's own command line carries no
/// braces.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PathSpellings {
    /// `{file}` — spelled per the preset's `Path Method` (`CustomPathMethod::spell`).
    pub file: String,
    /// `{path}` — plain Windows path with verbatim prefix stripped, regardless of method.
    pub path: String,
    /// `{url}` — `file://` URL regardless of method; falls back to plain path when not absolute.
    pub url: String,
}

impl PathSpellings {
    /// Builds the three spellings for one hovered path.
    /// CONTRACT: `url` falls back to `path` when `file_url` returns `None` (non-absolute path).
    pub fn of(path: &Path, method: CustomPathMethod) -> Self {
        Self {
            file: method.spell(path),
            path: crate::paths::plain_path(path),
            url: crate::paths::file_url(path).unwrap_or_else(|| crate::paths::plain_path(path)),
        }
    }

    /// Returns the placeholder's own spelling when `token` is exactly one of the three.
    fn of_token(token: &str) -> Option<&str> {
        match token {
            "{file}" => Some("{file}"),
            "{path}" => Some("{path}"),
            "{url}" => Some("{url}"),
            _ => None,
        }
    }

    fn stand_in(&self, token: &str) -> &str {
        match token {
            "{path}" => &self.path,
            "{url}" => &self.url,
            _ => &self.file,
        }
    }
}

/// Expands every known placeholder in `token` left-to-right in a single pass; returns the result
/// and whether any placeholder was substituted.
///
/// WHY single pass: substituted text is never rescanned, so a file named `{url}.mkv` stays
/// literal. Unknown `{...}` braces are copied verbatim and scanning continues after them; an
/// unmatched `{` stops the scan and the remainder is copied as-is.
fn expand_placeholders(token: &str, spellings: &PathSpellings) -> (String, bool) {
    let mut out = String::with_capacity(token.len());
    let mut rest = token;
    let mut substituted = false;
    while let Some(open) = rest.find('{') {
        let Some(close) = rest[open..].find('}').map(|close| open + close) else {
            break;
        };
        let candidate = &rest[open..=close];
        let Some(known) = PathSpellings::of_token(candidate) else {
            // Unknown brace: copy verbatim and keep scanning so a later known placeholder still expands.
            out.push_str(&rest[..=close]);
            rest = &rest[close + 1..];
            continue;
        };
        out.push_str(&rest[..open]);
        out.push_str(spellings.stand_in(known));
        substituted = true;
        rest = &rest[close + 1..];
    }
    out.push_str(rest);
    (out, substituted)
}

/// One custom preview: the program, the extensions it claims, and the per-preset settings.
///
/// Plain value with no lock: `AppConfig::custom_presets` holds the list; readers clone the preset
/// they found (`src/formats/routing.rs::custom_preset_that_draws`,
/// `src/shell/explorer_hook/hook_session.rs::cache_custom_presets`) so preview workers never hold
/// the configuration lock while a program starts.
#[derive(Debug, Clone, PartialEq)]
pub struct CustomPreset {
    /// Display name; `section_of` lowercases it for the section name.
    pub name: String,
    /// Skipped by `preset_for` when false.
    pub enabled: bool,
    /// Program path/command as typed or browsed; blank means nothing to run (`exe_path` ->
    /// `None`). `sanitize_program_input` strips CR/LF and wrapping quotes on read/save.
    pub exe: String,
    /// Command-line arguments: placeholders `{file}`/`{path}`/`{url}` expand per token and the
    /// file is appended when none appears (`build_launch_args_with`); CR/LF stripped on read/save.
    pub arguments: String,
    /// Spelling for `{file}` and the appended path only; `{path}`/`{url}` ignore it.
    pub path_method: CustomPathMethod,
    /// Bare lowercased extensions, no dot, sanitized by `sanitize_extension_list` (ASCII alnum
    /// plus `+`/`-`/`_`, deduped).
    pub extensions: Vec<String>,
    /// `Normal` keeps target chrome; `Borderless` strips it and captures client area only.
    pub window_mode: CustomWindowMode,
    /// Default `InProcessHook`.
    pub capture_technique: CustomCaptureTechnique,
    /// Tree-walk depth for discovery and teardown; default `Disabled`.
    pub child_scope: CustomChildScope,
    /// Allow adopt-by-image-name/install-dir fallback once the launched tree shows nothing
    /// (`broker_fallback_allowed`: after launcher exit or `BROKER_FALLBACK_GRACE`, or immediately
    /// for `WindowsApps` packaged brokers); independent of `child_scope`.
    pub broker_fallback: bool,
    /// Suppression of the program's other windows; default `CloakAndHide`.
    pub sibling_windows: CustomSiblingWindows,
    /// Winner selection among candidate windows; default `NewestComparable`.
    pub picture_window: CustomPictureWindow,
    /// Pin/open promotion; default `DirectPromotion`.
    pub promotion_technique: CustomPromotionTechnique,
    /// Struct default `FollowTray`; `read_all` and the window's `Add` seed
    /// `default_on_this_machine()` instead.
    pub placement: CustomPlacement,
    /// Preview sizing; default `FollowTray`.
    pub scaling: CustomScaling,
    /// When true, apply `volume` to the previewed processes via WASAPI
    /// (`src/ui/preview_window/audio_session.rs::apply_custom_preview_volume`); false leaves the
    /// app/Windows Volume Mixer in control.
    pub volume_enabled: bool,
    /// UNIT: percent, `0..=100` (`sanitize_volume` clamps to `MAX_VOLUME`); default
    /// `DEFAULT_AUDIO_VOLUME` (10); applied only when `volume_enabled`.
    pub volume: u32,
}

impl Default for CustomPreset {
    fn default() -> Self {
        Self {
            name: String::new(),
            enabled: true,
            exe: String::new(),
            arguments: String::new(),
            path_method: CustomPathMethod::default(),
            extensions: Vec::new(),
            window_mode: CustomWindowMode::default(),
            capture_technique: CustomCaptureTechnique::default(),
            child_scope: CustomChildScope::default(),
            broker_fallback: false,
            sibling_windows: CustomSiblingWindows::default(),
            picture_window: CustomPictureWindow::default(),
            promotion_technique: CustomPromotionTechnique::default(),
            placement: CustomPlacement::default(),
            scaling: CustomScaling::default(),
            volume_enabled: false,
            volume: DEFAULT_AUDIO_VOLUME,
        }
    }
}

impl CustomPreset {
    /// New preset with this sanitized name (`sanitize_name`, empty on failure) and defaults; the
    /// window's `Add` calls this then overwrites `placement` with
    /// `CustomPlacement::default_on_this_machine` (`src/ui/custom_preview_settings.rs::add_preset`).
    pub fn named(name: &str) -> Self {
        Self {
            name: sanitize_name(name).unwrap_or_default(),
            ..Self::default()
        }
    }

    /// Lowercased section name this preset is written under (`section_of`).
    pub fn section(&self) -> String {
        section_of(&self.name)
    }

    /// Comma-space joined extensions for the window's input (`jpg, png, gif`); inverse of
    /// `set_extensions_text`.
    pub fn extensions_text(&self) -> String {
        self.extensions.join(", ")
    }

    /// Trimmed `exe`, or `None` when blank. Does not check existence; routing resolves the path
    /// through `src/formats/routing.rs::resolve_a_custom_presets_program`.
    pub fn exe_path(&self) -> Option<&str> {
        let exe = self.exe.trim();
        (!exe.is_empty()).then_some(exe)
    }

    /// Non-empty `name` + `exe_path` + at least one extension; `preset_for` requires this so a
    /// half-filled preset stays in the window but claims nothing.
    pub fn is_usable(&self) -> bool {
        self.exe_path().is_some() && !self.extensions.is_empty() && !self.name.is_empty()
    }

    /// True when the file's extension (alone, ASCII-lowercased) is in `extensions`.
    ///
    /// CONTRACT: `art.PSD` matches `psd`; `art.psd.bak` (extension `bak`) and extensionless names
    /// do not; file contents are never read.
    pub fn claims(&self, path: &Path) -> bool {
        let Some(extension) = path.extension().and_then(|extension| extension.to_str()) else {
            return false;
        };
        let extension = extension.to_ascii_lowercase();
        self.extensions.contains(&extension)
    }

    /// Replaces `extensions` with `sanitize_extension_list(text)` (commas, leading dots, case and
    /// invalid entries handled by the list sanitiser).
    pub fn set_extensions_text(&mut self, text: &str) {
        self.extensions = sanitize_extension_list(text);
    }

    /// Returns the preset bounded for storage/preview, or `None` when `sanitize_name` rejects the
    /// name (`write_all` skips it).
    ///
    /// Applies `sanitize_name`, `sanitize_exe`, `sanitize_arguments`,
    /// `sanitize_extension_list` (on the joined list), `CustomScaling::sanitized` and
    /// `sanitize_volume`; enum fields and `broker_fallback`/`volume_enabled` pass through as-is.
    pub fn sanitized(mut self) -> Option<Self> {
        self.name = sanitize_name(&self.name)?;
        self.exe = sanitize_exe(&self.exe);
        self.arguments = sanitize_arguments(&self.arguments);
        self.extensions = sanitize_extension_list(&self.extensions.join(","));
        self.scaling = self.scaling.sanitized();
        self.volume = sanitize_volume(self.volume);
        Some(self)
    }
}

/// Section name for `name`: `custom:` + lowercased name.
///
/// WHY lowercase: `configparser` 1.0 lowercases every section/key on parse and in `set`, so a
/// mixed-case section would never read back under its own name. The typed-case name is stored in
/// the section's `name` key (`write_all`/`read_all`) for the window and for saves.
pub fn section_of(name: &str) -> String {
    format!("{SECTION_PREFIX}{}", name.to_lowercase())
}

/// Filters a preset name to Unicode alphanumerics, spaces, `-`, `_`, `.`; keeps at most
/// [`MAX_NAME_CHARS`] chars, then trims whitespace and leading/trailing dots.
///
/// CONTRACT: `None` when nothing remains (empty or only dots/spaces); the settings window refuses
/// an empty name rather than writing an empty section.
pub fn sanitize_name(raw: &str) -> Option<String> {
    let cleaned: String = raw
        .trim()
        .chars()
        .filter(|character| {
            character.is_alphanumeric() || matches!(character, ' ' | '-' | '_' | '.')
        })
        .take(MAX_NAME_CHARS)
        .collect();
    let cleaned = cleaned.trim().trim_matches('.').trim().to_string();
    (!cleaned.is_empty()).then_some(cleaned)
}

/// Program-path sanitiser for one `key=value` line: delegates to `sanitize_program_input` (drops
/// CR/LF, trims, trims wrapping `"`).
fn sanitize_exe(raw: &str) -> String {
    sanitize_program_input(raw)
}

/// Normalizes a pasted program path: Explorer's `Copy as path` (Ctrl+Shift+C) wraps it in `"`, so
/// `"C:\Program Files\Viewer\viewer.exe"` becomes the bare path; CR/LF from multi-line copies are
/// removed, then whitespace and wrapping quotes are trimmed.
pub fn sanitize_program_input(raw: &str) -> String {
    raw.replace(['\r', '\n'], "")
        .trim()
        .trim_matches('"')
        .trim()
        .to_string()
}

/// Drops `\r`/`\n` from the Arguments field, preserving spaces, quotes, flags, `=` and `%`.
pub fn sanitize_arguments(raw: &str) -> String {
    raw.replace(['\r', '\n'], "")
}

/// Percent-escapes `arguments` for `configparser` 1.0; inverse of `decode_ini_arguments`.
///
/// CONTRACT: `%` -> `%25`, `#` -> `%23`, `;` -> `%3B`, `[` -> `%5B`, `]` -> `%5D`; all else
/// verbatim. WHY: `configparser`'s default comment symbols `;`/`#` truncate the value on parse; an
/// unescaped `[` makes `parse` see a section header (or error without `]`) because
/// `trimmed.find('[')` runs before `=`; escaping `%` first keeps decoding one-pass and unambiguous.
pub(crate) fn encode_ini_arguments(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len());
    for ch in raw.chars() {
        match ch {
            '%' => out.push_str("%25"),
            '#' => out.push_str("%23"),
            ';' => out.push_str("%3B"),
            '[' => out.push_str("%5B"),
            ']' => out.push_str("%5D"),
            other => out.push(other),
        }
    }
    out
}

/// Inverse of [`encode_ini_arguments`]: decodes `%25`, `%23`, `%3B`, `%5B`, `%5D` in one pass;
/// any other `%` (e.g. hand-edited `100%`) is left literal.
pub(crate) fn decode_ini_arguments(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len());
    let mut rest = raw;
    while let Some(ch) = rest.chars().next() {
        if let Some((decoded, tail)) = rest
            .strip_prefix("%25")
            .map(|t| ('%', t))
            .or_else(|| rest.strip_prefix("%23").map(|t| ('#', t)))
            .or_else(|| rest.strip_prefix("%3B").map(|t| (';', t)))
            .or_else(|| rest.strip_prefix("%5B").map(|t| ('[', t)))
            .or_else(|| rest.strip_prefix("%5D").map(|t| (']', t)))
        {
            out.push(decoded);
            rest = tail;
        } else {
            out.push(ch);
            rest = &rest[ch.len_utf8()..];
        }
    }
    out
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum ArgQuote {
    None,
    Double,
    Single,
}

/// True when `s` is one span wrapped in a matching outer pair of `"` or `'` (len >= 2) that
/// closes only at the last byte.
///
/// For `"`, counts backslashes per `CommandLineToArgvW`: an even run leaves the following `"`
/// unescaped (so it must be the last byte), an odd run escapes it. For `'`, any interior `'`
/// disqualifies (no escapes inside `'`).
fn is_single_outer_quoted_span(s: &str) -> bool {
    let bytes = s.as_bytes();
    if bytes.len() < 2 {
        return false;
    }
    let outer = bytes[0];
    if (outer != b'"' && outer != b'\'') || bytes[bytes.len() - 1] != outer {
        return false;
    }
    if outer == b'\'' {
        return !bytes[1..bytes.len() - 1].contains(&b'\'');
    }

    let mut i = 1usize;
    while i < bytes.len() {
        if bytes[i] == b'\\' {
            let mut slashes = 0usize;
            while i < bytes.len() && bytes[i] == b'\\' {
                slashes += 1;
                i += 1;
            }
            if i < bytes.len() && bytes[i] == b'"' {
                if slashes.is_multiple_of(2) {
                    return i == bytes.len() - 1;
                }
                i += 1;
            }
        } else if bytes[i] == b'"' {
            return i == bytes.len() - 1;
        } else {
            i += 1;
        }
    }
    false
}

/// Splits an `Arguments` string into argv tokens.
///
/// Grammar: Windows `CommandLineToArgvW` backslash-before-quote rules for `"`, plus `'...'`
/// grouping only outside double quotes (backslashes literal inside `'`); an unclosed quote runs to
/// end of input; whitespace separates tokens only outside quotes.
///
/// Unwraps one outer quoted span (`"--fullscreen --silent"`) only when its inner tokens look like
/// an argument list (`looks_like_a_run_of_flags`: >= 2 tokens, first starts with a placeholder or
/// is a flag); a quoted value (path, URL, `"--title=My Video"`) stays one argument.
///
/// WHY the narrow unwrap: an earlier rule unwrapped on any `-`-led word inside the span, which
/// split a quoted VLC file URL whose path contained ` - ` into multiple media-file arguments and
/// played none.
pub fn parse_arguments(raw: &str) -> Vec<String> {
    let trimmed = raw.trim();
    if is_single_outer_quoted_span(trimmed) {
        let raw_tokens = parse_arguments_raw(trimmed);
        if raw_tokens.len() == 1 {
            let inner_tokens = parse_arguments_raw(&raw_tokens[0]);
            if looks_like_a_run_of_flags(&inner_tokens) {
                return inner_tokens;
            }
        }
    }
    parse_arguments_raw(trimmed)
}

/// True when inner tokens of a quoted span look like an argument list: >= 2 tokens and the first
/// starts with `{file}`/`{path}`/`{url}` or is a flag (`is_a_flag`).
/// CONTRACT: a span whose first token is a value (path, file name, URL) stays one argument.
fn looks_like_a_run_of_flags(tokens: &[String]) -> bool {
    let Some(first) = tokens.first() else {
        return false;
    };
    tokens.len() >= 2
        && (first.starts_with("{file}")
            || first.starts_with("{path}")
            || first.starts_with("{url}")
            || is_a_flag(first))
}

/// True for a flag token: `-`- or `/`-led, rest non-empty with none of `/`, `\`, `:` and no `=`
/// anywhere (so `--k=v` is a single argument and `E:/…`/`/mnt/x` are not flags).
fn is_a_flag(token: &str) -> bool {
    if token.contains('=') {
        return false;
    }
    let Some(rest) = token.strip_prefix('-').or_else(|| token.strip_prefix('/')) else {
        return false;
    };
    !rest.is_empty() && !rest.contains(['/', '\\', ':'])
}

/// Tokenizer for `parse_arguments`: `"` toggles quoting, `'` toggles only outside `"`, and
/// backslashes are literal unless followed by `"`: a run of n before `"` becomes n/2 backslashes
/// and, when n is even, a quote toggle (odd n emits a literal `"`). An unclosed quote extends to
/// end; `""` yields an empty token.
fn parse_arguments_raw(raw: &str) -> Vec<String> {
    let mut args = Vec::new();
    let mut current = String::new();
    let mut in_token = false;
    let mut quote = ArgQuote::None;
    let mut chars = raw.chars().peekable();

    while let Some(ch) = chars.next() {
        if quote == ArgQuote::Single {
            if ch == '\'' {
                quote = ArgQuote::None;
            } else {
                current.push(ch);
            }
            continue;
        }

        if ch == '\\' {
            in_token = true;
            let mut slashes = 1usize;
            while chars.peek() == Some(&'\\') {
                chars.next();
                slashes += 1;
            }
            if chars.peek() == Some(&'"') {
                chars.next();
                for _ in 0..(slashes / 2) {
                    current.push('\\');
                }
                if slashes % 2 == 1 {
                    current.push('"');
                } else {
                    quote = match quote {
                        ArgQuote::None => ArgQuote::Double,
                        ArgQuote::Double => ArgQuote::None,
                        ArgQuote::Single => ArgQuote::Single,
                    };
                }
            } else {
                for _ in 0..slashes {
                    current.push('\\');
                }
            }
        } else if ch == '"' {
            in_token = true;
            quote = match quote {
                ArgQuote::None => ArgQuote::Double,
                ArgQuote::Double => ArgQuote::None,
                ArgQuote::Single => ArgQuote::Single,
            };
        } else if ch == '\'' && quote == ArgQuote::None {
            in_token = true;
            quote = ArgQuote::Single;
        } else if quote == ArgQuote::None && matches!(ch, ' ' | '\t' | '\r' | '\n') {
            if in_token {
                args.push(std::mem::take(&mut current));
                in_token = false;
            }
        } else {
            in_token = true;
            current.push(ch);
        }
    }

    if in_token {
        args.push(current);
    }
    args
}

/// Builds argv (excluding argv[0]) for launching a custom preview with `arguments` and
/// `file_path`, using the default plain `Path Method`.
///
/// CONTRACT: `{file}` (method spelling), `{path}` (plain Windows path) and `{url}` (`file://`
/// URL) expand in any token, any number of times, including inside a value (`--input={file}`);
/// when no placeholder appears the method-spelled file is appended last (empty `arguments` yields
/// `[file]`). NOTE: app code calls `build_launch_args_with`; tests use this as the plain-method
/// reference.
#[cfg_attr(not(test), allow(dead_code))] // Test-only plain-method reference; app callers use `build_launch_args_with` (`src/ui/preview_window/custom_preview.rs`).
pub fn build_launch_args(arguments: &str, file_path: &Path) -> Vec<String> {
    build_launch_args_with(arguments, file_path, CustomPathMethod::default())
}

/// `build_launch_args` with an explicit `Path Method`: expands placeholders per parsed token in
/// one pass and appends `spellings.file` only when no token carried a placeholder.
pub fn build_launch_args_with(
    arguments: &str,
    file_path: &Path,
    method: CustomPathMethod,
) -> Vec<String> {
    let spellings = PathSpellings::of(file_path, method);
    let mut args = parse_arguments(arguments);
    let mut substituted = false;
    for arg in &mut args {
        let (expanded, carried) = expand_placeholders(arg, &spellings);
        *arg = expanded;
        substituted |= carried;
    }
    if !substituted {
        args.push(spellings.file);
    }
    args
}

/// Parses a config bool: true/1/yes/on, false/0/no/off (trimmed, ASCII-case-insensitive); `None`
/// on anything else so callers keep their default.
fn parse_enabled(value: &str) -> Option<bool> {
    match value.trim().to_ascii_lowercase().as_str() {
        "true" | "1" | "yes" | "on" => Some(true),
        "false" | "0" | "no" | "off" => Some(false),
        _ => None,
    }
}

/// Writes every valid preset as its own `[custom:<lowercased name>]` section plus the
/// `custom_preset_order` key in `[settings]`.
///
/// CONTRACT: iterates `custom_presets` in window order, takes at most `MAX_PRESETS`, skips
/// presets `sanitized()` rejects (invalid/empty name). `arguments` is percent-escaped via
/// `encode_ini_arguments`. The order key lists every `sanitize_name`-accepted preset name in list
/// order (even when empty) because `Ini` is a `HashMap` and section order is not preserved.
pub fn write_all(config: &AppConfig, ini: &mut Ini) {
    for preset in config.custom_presets.iter().take(MAX_PRESETS) {
        let Some(preset) = preset.clone().sanitized() else {
            continue;
        };
        let section = preset.section();
        ini.set(&section, "name", Some(preset.name.clone()));
        ini.set(
            &section,
            "enabled",
            Some(if preset.enabled { "true" } else { "false" }.to_string()),
        );
        ini.set(&section, "exe", Some(preset.exe.clone()));
        ini.set(
            &section,
            "arguments",
            Some(encode_ini_arguments(&preset.arguments)),
        );
        ini.set(
            &section,
            "path_method",
            Some(preset.path_method.as_str().to_string()),
        );
        ini.set(&section, "extensions", Some(preset.extensions_text()));
        ini.set(
            &section,
            "window_mode",
            Some(preset.window_mode.as_str().to_string()),
        );
        ini.set(
            &section,
            "capture_technique",
            Some(preset.capture_technique.as_str().to_string()),
        );
        ini.set(
            &section,
            "child_scope",
            Some(preset.child_scope.as_str().to_string()),
        );
        ini.set(
            &section,
            "broker_fallback",
            Some(
                if preset.broker_fallback {
                    "true"
                } else {
                    "false"
                }
                .to_string(),
            ),
        );
        ini.set(
            &section,
            "sibling_windows",
            Some(preset.sibling_windows.as_str().to_string()),
        );
        ini.set(
            &section,
            "picture_window",
            Some(preset.picture_window.as_str().to_string()),
        );
        ini.set(
            &section,
            "promotion_technique",
            Some(preset.promotion_technique.as_str().to_string()),
        );
        ini.set(
            &section,
            "placement",
            Some(preset.placement.as_str().to_string()),
        );
        ini.set(&section, "scaling", Some(preset.scaling.as_str()));
        ini.set(
            &section,
            "volume_enabled",
            Some(
                if preset.volume_enabled {
                    "true"
                } else {
                    "false"
                }
                .to_string(),
            ),
        );
        ini.set(&section, "volume", Some(preset.volume.to_string()));
    }

    // ORDER: `[settings] custom_preset_order` names top-first, matching preset_for precedence.
    // Ini sections live in a HashMap and `read_all` sorts section names alphabetically, so file
    // order cannot carry precedence; written even when empty so written files always have it.
    let names: Vec<String> = config
        .custom_presets
        .iter()
        .filter_map(|preset| sanitize_name(&preset.name))
        .collect();
    ini.set(CONFIG_SECTION, PRESET_ORDER_KEY, Some(names.join(", ")));
}

/// Reads every `[custom:<name>]` section into `config.custom_presets`, replacing the old list.
///
/// CONTRACT: sections are sorted by name and accepted presets are capped at `MAX_PRESETS`; a
/// section whose `name` key and section suffix both sanitize to nothing, or whose name duplicates
/// an earlier one (ASCII-case-insensitive), is skipped. The `name` key preserves typed case; a
/// missing/invalid `name` falls back to the lowercased section suffix (`section_of`). Unknown or
/// missing keys keep defaults; `placement` is pre-seeded from
/// `CustomPlacement::default_on_this_machine()`, so an absent or unrecognized `placement` gets the
/// machine default, not `FollowTray`. Legacy `background=` keys are ignored.
///
/// ORDER: if `[settings] custom_preset_order` exists, presets are stably sorted by position in
/// that comma-separated list (case-insensitive); presets it does not name keep the section-sorted
/// alphabetical order at the end.
pub fn read_all(ini: &Ini, config: &mut AppConfig) {
    let mut presets: Vec<CustomPreset> = Vec::new();

    let mut sections: Vec<&String> = ini
        .get_map_ref()
        .keys()
        .filter(|section| section.starts_with(SECTION_PREFIX))
        .collect();
    sections.sort_unstable();

    for section in sections {
        if presets.len() >= MAX_PRESETS {
            break;
        }
        // Typed-case name: configparser lowercases sections on parse, so the `name` key is the
        // only place the original case survives (see `section_of`).
        let named = ini
            .get(section, "name")
            .and_then(|name| sanitize_name(&name))
            .or_else(|| sanitize_name(section.trim_start_matches(SECTION_PREFIX)));
        let Some(name) = named else {
            continue;
        };
        if presets
            .iter()
            .any(|held| held.name.eq_ignore_ascii_case(&name))
        {
            continue;
        }

        let mut preset = CustomPreset::named(&name);
        preset.placement = CustomPlacement::default_on_this_machine();
        if let Some(enabled) = ini.get(section, "enabled") {
            if let Some(val) = parse_enabled(&enabled) {
                preset.enabled = val;
            }
        }
        if let Some(exe) = ini.get(section, "exe") {
            preset.exe = sanitize_exe(&exe);
        }
        if let Some(arguments) = ini.get(section, "arguments") {
            preset.arguments = sanitize_arguments(&decode_ini_arguments(&arguments));
        }
        if let Some(method) = ini.get(section, "path_method") {
            if let Some(parsed) = CustomPathMethod::from_str(&method) {
                preset.path_method = parsed;
            }
        }
        if let Some(extensions) = ini.get(section, "extensions") {
            preset.set_extensions_text(&extensions);
        }
        if let Some(window_mode) = ini.get(section, "window_mode") {
            if let Some(mode) = CustomWindowMode::from_str(&window_mode) {
                preset.window_mode = mode;
            }
        }
        if let Some(technique) = ini.get(section, "capture_technique") {
            if let Some(parsed) = CustomCaptureTechnique::from_str(&technique) {
                preset.capture_technique = parsed;
            }
        }
        if let Some(scope) = ini.get(section, "child_scope") {
            if let Some(parsed) = CustomChildScope::from_str(&scope) {
                preset.child_scope = parsed;
            }
        }
        if let Some(enabled) = ini.get(section, "broker_fallback") {
            if let Some(parsed) = parse_enabled(&enabled) {
                preset.broker_fallback = parsed;
            }
        }
        if let Some(siblings) = ini.get(section, "sibling_windows") {
            if let Some(parsed) = CustomSiblingWindows::from_str(&siblings) {
                preset.sibling_windows = parsed;
            }
        }
        if let Some(picture) = ini.get(section, "picture_window") {
            if let Some(parsed) = CustomPictureWindow::from_str(&picture) {
                preset.picture_window = parsed;
            }
        }
        if let Some(technique) = ini.get(section, "promotion_technique") {
            if let Some(parsed) = CustomPromotionTechnique::from_str(&technique) {
                preset.promotion_technique = parsed;
            }
        }
        if let Some(placement) = ini.get(section, "placement") {
            if let Some(parsed) = CustomPlacement::from_str(&placement) {
                preset.placement = parsed;
            }
        }
        if let Some(scaling) = ini.get(section, "scaling") {
            if let Some(scale) = CustomScaling::from_str(&scaling) {
                preset.scaling = scale;
            }
        }
        // Legacy `background=` keys in existing config.ini files are ignored (never written/read).
        if let Some(ve) = ini.get(section, "volume_enabled") {
            if let Some(val) = parse_enabled(&ve) {
                preset.volume_enabled = val;
            }
        }
        if let Some(volume) = ini.get(section, "volume") {
            if let Ok(volume) = volume.trim().parse::<u32>() {
                preset.volume = sanitize_volume(volume);
            }
        }
        presets.push(preset);
    }

    // ORDER: `custom_preset_order` restores window precedence; a name the order lists but the
    // file does not hold is ignored, and a preset it does not name (hand-written) stays at the
    // end in section-sorted order (stable sort).
    if let Some(order) = ini.get(CONFIG_SECTION, PRESET_ORDER_KEY) {
        let names: Vec<String> = order.split(',').filter_map(sanitize_name).collect();
        presets.sort_by_key(|preset| {
            names
                .iter()
                .position(|name| name.eq_ignore_ascii_case(&preset.name))
                .unwrap_or(usize::MAX)
        });
    }

    config.custom_presets = presets;
}

/// Returns the first preset claiming `path` in window order (top preset wins shared extensions).
///
/// CONTRACT: `None` when `custom_preview_enabled` is false or `AppConfig::excludes(path)` matches
/// (global exclusions outrank presets); else the first preset where `enabled && is_usable() &&
/// claims(path)`. Plain read of `&AppConfig` with no lock, safe from the hook callback
/// (`src/formats/routing.rs::custom_preset_for`); program resolution is a separate check in
/// `src/formats/routing.rs::custom_preset_that_draws`.
pub fn preset_for<'a>(config: &'a AppConfig, path: &Path) -> Option<&'a CustomPreset> {
    if !config.custom_preview_enabled || config.excludes(path) {
        return None;
    }
    config
        .custom_presets
        .iter()
        .find(|preset| preset.enabled && preset.is_usable() && preset.claims(path))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn config_with(presets: Vec<CustomPreset>) -> AppConfig {
        AppConfig {
            custom_presets: presets,
            ..AppConfig::default()
        }
    }

    #[test]
    fn a_name_is_reduced_to_what_a_section_and_a_tab_may_hold() {
        assert_eq!(sanitize_name("  Stress Test  "), Some("Stress Test".into()));
        assert_eq!(sanitize_name("a[b]c"), Some("abc".into()));
        assert_eq!(sanitize_name("   "), None);
        assert_eq!(sanitize_name("..."), None);
        assert_eq!(
            sanitize_name(&"x".repeat(80)).unwrap().chars().count(),
            MAX_NAME_CHARS
        );
    }

    #[test]
    fn extensions_are_read_through_the_list_sanitiser() {
        let mut preset = CustomPreset::named("Videos");
        preset.set_extensions_text(" jpg, .PNG, , gif, not an extension!, jpg ");
        assert_eq!(preset.extensions, vec!["jpg", "png", "gif"]);
        assert_eq!(preset.extensions_text(), "jpg, png, gif");
    }

    #[test]
    fn a_preset_claims_the_extension_it_names_and_nothing_else() {
        let mut preset = CustomPreset::named("Art");
        preset.set_extensions_text("psd");
        assert!(preset.claims(Path::new("C:/work/art.PSD")));
        assert!(!preset.claims(Path::new("C:/work/art.psd.bak")));
        assert!(!preset.claims(Path::new("C:/work/psd")));
    }

    #[test]
    fn the_top_preset_wins_an_extension_two_of_them_name() {
        let mut paint = CustomPreset::named("Painted");
        paint.exe = "C:/Windows/System32/mspaint.exe".into();
        paint.set_extensions_text("jpg, png");

        let mut art = CustomPreset::named("Art");
        art.exe = "C:/Art/Art.exe".into();
        art.set_extensions_text("jpg, psd");

        let config = config_with(vec![paint, art]);
        assert_eq!(
            preset_for(&config, Path::new("holiday.JPG")).map(|p| p.name.as_str()),
            Some("Painted")
        );
        assert_eq!(
            preset_for(&config, Path::new("art.psd")).map(|p| p.name.as_str()),
            Some("Art")
        );
    }

    #[test]
    fn the_window_order_is_written_and_read_back() {
        let mut first = CustomPreset::named("Painted");
        first.exe = "C:/mspaint.exe".into();
        first.set_extensions_text("jpg");
        let mut second = CustomPreset::named("Art");
        second.exe = "C:/Art.exe".into();
        second.set_extensions_text("jpg");

        // "Art" sorts before "Painted" alphabetically (read_all sorts sections);
        // `custom_preset_order` is what restores Painted-first.
        let config = config_with(vec![first, second]);
        let mut ini = Ini::new();
        write_all(&config, &mut ini);

        let mut read = AppConfig::default();
        read_all(&ini, &mut read);
        assert_eq!(
            read.custom_presets
                .iter()
                .map(|preset| preset.name.as_str())
                .collect::<Vec<_>>(),
            vec!["Painted", "Art"]
        );
        assert_eq!(
            preset_for(&read, Path::new("holiday.jpg")).map(|p| p.name.as_str()),
            Some("Painted")
        );
    }

    #[test]
    fn a_half_filled_preset_claims_nothing() {
        let mut preset = CustomPreset::named("Empty");
        preset.set_extensions_text("psd");
        assert!(!preset.is_usable());
        preset.exe = "C:/tools/art.exe".into();
        assert!(preset.is_usable());

        let config = config_with(vec![preset]);
        assert!(preset_for(&config, Path::new("art.psd")).is_some());
        assert!(preset_for(&config, Path::new("art.png")).is_none());
    }

    #[test]
    fn a_copied_as_path_program_loses_its_quotes() {
        assert_eq!(
            sanitize_program_input("\"C:\\Program Files\\IrfanView\\i_view64.exe\""),
            "C:\\Program Files\\IrfanView\\i_view64.exe"
        );
        assert_eq!(
            sanitize_program_input("  \"C:\\tools\\art.exe\"\r\n"),
            "C:\\tools\\art.exe"
        );
        assert_eq!(sanitize_program_input("  "), "");
    }

    #[test]
    fn the_file_writes_a_section_per_preset_and_reads_it_back() {
        let mut preset = CustomPreset::named("Stress Test");
        preset.enabled = false;
        preset.exe = "\"tools/Stress.exe\"".into();
        preset.set_extensions_text("rmc, rmp");
        preset.window_mode = CustomWindowMode::Borderless;
        preset.scaling = CustomScaling::Override(PreviewScale::FitToScreenReduced(40));
        preset.volume = 35;

        let config = config_with(vec![preset.clone()]);
        let mut ini = Ini::new();
        write_all(&config, &mut ini);

        assert_eq!(
            ini.get("custom:stress test", "name").as_deref(),
            Some("Stress Test")
        );
        assert_eq!(
            ini.get("custom:stress test", "enabled").as_deref(),
            Some("false")
        );
        assert_eq!(
            ini.get("custom:stress test", "exe").as_deref(),
            Some("tools/Stress.exe")
        );
        assert_eq!(
            ini.get("custom:stress test", "extensions").as_deref(),
            Some("rmc, rmp")
        );
        assert_eq!(
            ini.get("custom:stress test", "window_mode").as_deref(),
            Some("borderless")
        );
        assert_eq!(
            ini.get("custom:stress test", "scaling").as_deref(),
            Some("screen 40")
        );
        assert!(ini.get("custom:stress test", "background").is_none());

        let mut read = AppConfig::default();
        read_all(&ini, &mut read);
        assert_eq!(read.custom_presets.len(), 1);
        assert_eq!(read.custom_presets[0].name, "Stress Test");
        assert!(!read.custom_presets[0].enabled);
        assert_eq!(read.custom_presets[0].extensions, vec!["rmc", "rmp"]);
        assert_eq!(
            read.custom_presets[0].window_mode,
            CustomWindowMode::Borderless
        );
        assert_eq!(
            read.custom_presets[0].scaling,
            CustomScaling::Override(PreviewScale::FitToScreenReduced(40))
        );
        assert_eq!(read.custom_presets[0].volume, 35);
    }

    #[test]
    fn enabled_defaults_true_skips_disabled_and_ignores_legacy_background() {
        let mut ini = Ini::new();
        ini.set("custom:legacy", "name", Some("Legacy".into()));
        ini.set("custom:legacy", "exe", Some("viewer.exe".into()));
        ini.set("custom:legacy", "extensions", Some("psd".into()));
        ini.set("custom:legacy", "background", Some("black".into()));

        let mut cfg = AppConfig::default();
        read_all(&ini, &mut cfg);
        assert_eq!(cfg.custom_presets.len(), 1);
        assert!(cfg.custom_presets[0].enabled);

        let mut off = CustomPreset::named("First");
        off.enabled = false;
        off.exe = "first.exe".into();
        off.set_extensions_text("psd");

        let mut on = CustomPreset::named("Second");
        on.enabled = true;
        on.exe = "second.exe".into();
        on.set_extensions_text("psd");

        let cfg = config_with(vec![off.clone(), on]);
        assert_eq!(
            preset_for(&cfg, Path::new("art.psd")).map(|p| p.name.as_str()),
            Some("Second")
        );

        let cfg_only_off = config_with(vec![off]);
        assert!(preset_for(&cfg_only_off, Path::new("art.psd")).is_none());
    }

    #[test]
    fn volume_enabled_defaults_false_and_round_trips() {
        assert!(!CustomPreset::default().volume_enabled);
        assert!(!CustomPreset::named("Fresh").volume_enabled);

        // Missing key in existing config.ini defaults to false.
        let mut ini = Ini::new();
        ini.set("custom:legacy", "name", Some("Legacy".into()));
        ini.set("custom:legacy", "exe", Some("viewer.exe".into()));
        ini.set("custom:legacy", "extensions", Some("mp4".into()));
        ini.set("custom:legacy", "volume", Some("40".into()));
        let mut cfg = AppConfig::default();
        read_all(&ini, &mut cfg);
        assert!(!cfg.custom_presets[0].volume_enabled);
        assert_eq!(cfg.custom_presets[0].volume, 40);

        // Explicit true and false round-trip through write_all / read_all.
        let mut on = CustomPreset::named("Loud");
        on.exe = "player.exe".into();
        on.set_extensions_text("mp4");
        on.volume_enabled = true;
        on.volume = 65;

        let mut off = CustomPreset::named("Default");
        off.exe = "viewer.exe".into();
        off.set_extensions_text("mkv");
        off.volume_enabled = false;
        off.volume = 25;

        let mut out = Ini::new();
        write_all(&config_with(vec![on, off]), &mut out);
        assert_eq!(
            out.get("custom:loud", "volume_enabled").as_deref(),
            Some("true")
        );
        assert_eq!(
            out.get("custom:default", "volume_enabled").as_deref(),
            Some("false")
        );

        let mut read = AppConfig::default();
        read_all(&out, &mut read);
        assert_eq!(read.custom_presets.len(), 2);
        assert!(read.custom_presets[0].volume_enabled);
        assert_eq!(read.custom_presets[0].volume, 65);
        assert!(!read.custom_presets[1].volume_enabled);
        assert_eq!(read.custom_presets[1].volume, 25);
    }

    #[test]
    fn follow_tray_and_normal_window_mode_are_defaults_and_backward_compatible() {
        let mut preset = CustomPreset::named("Viewer");
        preset.exe = "viewer.exe".into();
        preset.set_extensions_text("png");
        assert_eq!(preset.window_mode, CustomWindowMode::Normal);
        assert_eq!(preset.scaling, CustomScaling::FollowTray);

        let config = config_with(vec![preset]);
        let mut ini = Ini::new();
        write_all(&config, &mut ini);
        assert_eq!(
            ini.get("custom:viewer", "window_mode").as_deref(),
            Some("normal")
        );
        assert_eq!(ini.get("custom:viewer", "scaling").as_deref(), Some("tray"));

        let mut read = AppConfig::default();
        read_all(&ini, &mut read);
        assert_eq!(read.custom_presets[0].window_mode, CustomWindowMode::Normal);
        assert_eq!(read.custom_presets[0].scaling, CustomScaling::FollowTray);

        // Legacy ini without `window_mode` and with `scaling=fit` loads as Normal +
        // Override(FitToScreen).
        let mut legacy = Ini::new();
        legacy.set("custom:old", "name", Some("Old".into()));
        legacy.set("custom:old", "exe", Some("old.exe".into()));
        legacy.set("custom:old", "extensions", Some("jpg".into()));
        legacy.set("custom:old", "scaling", Some("fit".into()));
        let mut read_legacy = AppConfig::default();
        read_all(&legacy, &mut read_legacy);
        assert_eq!(
            read_legacy.custom_presets[0].window_mode,
            CustomWindowMode::Normal
        );
        assert_eq!(
            read_legacy.custom_presets[0].scaling,
            CustomScaling::Override(PreviewScale::FitToScreen)
        );
    }

    #[test]
    fn a_file_that_names_nothing_readable_leaves_a_fresh_preset() {
        let mut ini = Ini::new();
        ini.set("custom:Loose", "volume", Some("900".into()));
        ini.set("custom:Loose", "scaling", Some("enormous".into()));
        ini.set("custom:Loose", "window_mode", Some("unknown".into()));
        ini.set("custom:", "exe", Some("x.exe".into()));

        let mut config = AppConfig::default();
        read_all(&ini, &mut config);

        assert_eq!(config.custom_presets.len(), 1);
        // A section with no `name` key is read by the name the parser gives it, which is the
        // lowercased one (see `section_of`).
        assert_eq!(config.custom_presets[0].name, "loose");
        assert_eq!(config.custom_presets[0].volume, 100);
        assert_eq!(
            config.custom_presets[0].window_mode,
            CustomWindowMode::Normal
        );
        assert_eq!(config.custom_presets[0].scaling, CustomScaling::FollowTray);
        assert!(!config.custom_presets[0].is_usable());
    }

    #[test]
    fn capture_technique_round_trips_and_defaults_to_in_process_hook() {
        assert_eq!(
            CustomCaptureTechnique::default(),
            CustomCaptureTechnique::InProcessHook
        );
        assert_eq!(
            CustomPreset::named("Fresh").capture_technique,
            CustomCaptureTechnique::InProcessHook
        );
        let cases = [
            (CustomCaptureTechnique::InProcessHook, "in_process_hook"),
            (
                CustomCaptureTechnique::InvisibleLayered,
                "invisible_layered",
            ),
            (CustomCaptureTechnique::BehindHost, "behind_host"),
            (CustomCaptureTechnique::OffScreen, "off_screen"),
            (CustomCaptureTechnique::DirectWindow, "direct_window"),
            (CustomCaptureTechnique::OffscreenStaged, "offscreen_staged"),
        ];
        for (tech, expected_str) in cases {
            let mut preset = CustomPreset::named("TechTest");
            preset.exe = "viewer.exe".into();
            preset.set_extensions_text("png");
            preset.capture_technique = tech;

            let cfg = config_with(vec![preset]);
            let mut ini = Ini::new();
            write_all(&cfg, &mut ini);
            assert_eq!(
                ini.get("custom:techtest", "capture_technique").as_deref(),
                Some(expected_str)
            );

            let mut read = AppConfig::default();
            read_all(&ini, &mut read);
            assert_eq!(read.custom_presets[0].capture_technique, tech);
        }

        // Missing or unknown value falls back to InProcessHook.
        let mut legacy = Ini::new();
        legacy.set("custom:missing", "name", Some("Missing".into()));
        legacy.set("custom:missing", "exe", Some("a.exe".into()));
        legacy.set("custom:missing", "extensions", Some("png".into()));
        legacy.set("custom:unknown", "name", Some("Unknown".into()));
        legacy.set("custom:unknown", "exe", Some("b.exe".into()));
        legacy.set("custom:unknown", "extensions", Some("png".into()));
        legacy.set("custom:unknown", "capture_technique", Some("bogus".into()));

        let mut read = AppConfig::default();
        read_all(&legacy, &mut read);
        assert_eq!(read.custom_presets.len(), 2);
        for p in &read.custom_presets {
            assert_eq!(p.capture_technique, CustomCaptureTechnique::InProcessHook);
        }
    }

    #[test]
    fn child_scope_round_trips_and_defaults_to_disabled() {
        // Off unless asked for: a walk that can hide, and end, a process the user never named is
        // not a default.
        assert_eq!(CustomChildScope::default(), CustomChildScope::Disabled);
        assert_eq!(
            CustomPreset::named("Fresh").child_scope,
            CustomChildScope::Disabled
        );
        let cases = [
            (CustomChildScope::Disabled, "disabled"),
            (CustomChildScope::Children, "children"),
            (
                CustomChildScope::ChildrenAndGrandchildren,
                "children_and_grandchildren",
            ),
        ];
        for (scope, expected_str) in cases {
            let mut preset = CustomPreset::named("ScopeTest");
            preset.exe = "viewer.exe".into();
            preset.set_extensions_text("png");
            preset.child_scope = scope;

            let cfg = config_with(vec![preset]);
            let mut ini = Ini::new();
            write_all(&cfg, &mut ini);
            assert_eq!(
                ini.get("custom:scopetest", "child_scope").as_deref(),
                Some(expected_str)
            );

            let mut read = AppConfig::default();
            read_all(&ini, &mut read);
            assert_eq!(read.custom_presets[0].child_scope, scope);
        }

        // Missing or unknown value falls back to Disabled, which is what every config.ini written
        // before this key existed holds.
        let mut legacy = Ini::new();
        legacy.set("custom:missing", "name", Some("Missing".into()));
        legacy.set("custom:missing", "exe", Some("a.exe".into()));
        legacy.set("custom:missing", "extensions", Some("png".into()));
        legacy.set("custom:unknown", "name", Some("Unknown".into()));
        legacy.set("custom:unknown", "exe", Some("b.exe".into()));
        legacy.set("custom:unknown", "extensions", Some("png".into()));
        legacy.set("custom:unknown", "child_scope", Some("bogus".into()));

        let mut read = AppConfig::default();
        read_all(&legacy, &mut read);
        assert_eq!(read.custom_presets.len(), 2);
        for p in &read.custom_presets {
            assert_eq!(p.child_scope, CustomChildScope::Disabled);
        }

        // A new preset from the window's `Add` starts where an unasked preset starts.
        assert_eq!(
            CustomPreset::named("Fresh").child_scope,
            CustomChildScope::Disabled
        );

        // The scope is the walk, in the terms discovery asks it in.
        assert_eq!(
            CustomChildScope::Disabled.depth(),
            CustomChildDepth::LaunchedOnly
        );
        assert_eq!(
            CustomChildScope::Children.depth(),
            CustomChildDepth::OneLevel
        );
        assert_eq!(
            CustomChildScope::ChildrenAndGrandchildren.depth(),
            CustomChildDepth::WholeTree
        );
    }

    #[test]
    fn broker_fallback_defaults_to_off_and_round_trips() {
        assert!(!CustomPreset::named("Fresh").broker_fallback);
        for want in [true, false] {
            let mut preset = CustomPreset::named("BrokerTest");
            preset.exe = "viewer.exe".into();
            preset.set_extensions_text("png");
            preset.broker_fallback = want;

            let cfg = config_with(vec![preset]);
            let mut ini = Ini::new();
            write_all(&cfg, &mut ini);
            assert_eq!(
                ini.get("custom:brokertest", "broker_fallback").as_deref(),
                Some(if want { "true" } else { "false" })
            );

            let mut read = AppConfig::default();
            read_all(&ini, &mut read);
            assert_eq!(read.custom_presets[0].broker_fallback, want);
        }

        let mut legacy = Ini::new();
        legacy.set("custom:missing", "name", Some("Missing".into()));
        legacy.set("custom:missing", "exe", Some("a.exe".into()));
        legacy.set("custom:missing", "extensions", Some("png".into()));
        legacy.set("custom:junk", "name", Some("Junk".into()));
        legacy.set("custom:junk", "exe", Some("b.exe".into()));
        legacy.set("custom:junk", "extensions", Some("png".into()));
        legacy.set("custom:junk", "broker_fallback", Some("perhaps".into()));

        let mut read = AppConfig::default();
        read_all(&legacy, &mut read);
        assert_eq!(read.custom_presets.len(), 2);
        for p in &read.custom_presets {
            assert!(!p.broker_fallback);
        }
    }

    #[test]
    fn sibling_windows_round_trips_and_defaults_to_cloak_and_hide() {
        // Today's behaviour is the default, so a file written before this key existed previews
        // exactly as it did.
        assert_eq!(
            CustomSiblingWindows::default(),
            CustomSiblingWindows::CloakAndHide
        );
        assert_eq!(
            CustomPreset::named("Fresh").sibling_windows,
            CustomSiblingWindows::CloakAndHide
        );
        let cases = [
            (CustomSiblingWindows::Disabled, "disabled"),
            (CustomSiblingWindows::Cloak, "cloak"),
            (CustomSiblingWindows::CloakAndHide, "cloak_and_hide"),
        ];
        for (siblings, expected_str) in cases {
            let mut preset = CustomPreset::named("SiblingTest");
            preset.exe = "viewer.exe".into();
            preset.set_extensions_text("png");
            preset.sibling_windows = siblings;

            let cfg = config_with(vec![preset]);
            let mut ini = Ini::new();
            write_all(&cfg, &mut ini);
            assert_eq!(
                ini.get("custom:siblingtest", "sibling_windows").as_deref(),
                Some(expected_str)
            );

            let mut read = AppConfig::default();
            read_all(&ini, &mut read);
            assert_eq!(read.custom_presets[0].sibling_windows, siblings);
        }

        assert!(!CustomSiblingWindows::Disabled.cloaks());
        assert!(!CustomSiblingWindows::Disabled.hides());
        assert!(CustomSiblingWindows::Cloak.cloaks());
        assert!(!CustomSiblingWindows::Cloak.hides());
        assert!(CustomSiblingWindows::CloakAndHide.cloaks());
        assert!(CustomSiblingWindows::CloakAndHide.hides());

        let mut legacy = Ini::new();
        legacy.set("custom:missing", "name", Some("Missing".into()));
        legacy.set("custom:missing", "exe", Some("a.exe".into()));
        legacy.set("custom:missing", "extensions", Some("png".into()));
        legacy.set("custom:junk", "name", Some("Junk".into()));
        legacy.set("custom:junk", "exe", Some("b.exe".into()));
        legacy.set("custom:junk", "extensions", Some("png".into()));
        legacy.set("custom:junk", "sibling_windows", Some("bogus".into()));

        let mut read = AppConfig::default();
        read_all(&legacy, &mut read);
        assert_eq!(read.custom_presets.len(), 2);
        for p in &read.custom_presets {
            assert_eq!(p.sibling_windows, CustomSiblingWindows::CloakAndHide);
        }
    }

    #[test]
    fn picture_window_round_trips_and_defaults_to_newest_comparable() {
        // NewestComparable default: a visible winner is adopted at once; a hidden/unseen winner
        // (even alone) waits for the settle (`Sightings::has_settled`), see
        // `src/ui/preview_window/custom_preview.rs::select_the_picture`.
        assert_eq!(
            CustomPictureWindow::default(),
            CustomPictureWindow::NewestComparable
        );
        assert_eq!(
            CustomPreset::named("Fresh").picture_window,
            CustomPictureWindow::NewestComparable
        );
        assert!(!CustomPictureWindow::Largest.prefers_the_newest());
        assert!(CustomPictureWindow::NewestComparable.prefers_the_newest());

        let cases = [
            (CustomPictureWindow::Largest, "largest"),
            (CustomPictureWindow::NewestComparable, "newest_comparable"),
        ];
        for (picture, expected_str) in cases {
            let mut preset = CustomPreset::named("PictureTest");
            preset.exe = "player.exe".into();
            preset.set_extensions_text("mkv");
            preset.picture_window = picture;

            let cfg = config_with(vec![preset]);
            let mut ini = Ini::new();
            write_all(&cfg, &mut ini);
            assert_eq!(
                ini.get("custom:picturetest", "picture_window").as_deref(),
                Some(expected_str)
            );

            let mut read = AppConfig::default();
            read_all(&ini, &mut read);
            assert_eq!(read.custom_presets[0].picture_window, picture);
        }

        // A key this build does not know, and a section that never had one, both read as the
        // default rather than as a guess.
        let mut legacy = Ini::new();
        legacy.set("custom:missing", "name", Some("Missing".into()));
        legacy.set("custom:missing", "exe", Some("a.exe".into()));
        legacy.set("custom:missing", "extensions", Some("mkv".into()));
        legacy.set("custom:junk", "name", Some("Junk".into()));
        legacy.set("custom:junk", "exe", Some("b.exe".into()));
        legacy.set("custom:junk", "extensions", Some("mkv".into()));
        legacy.set("custom:junk", "picture_window", Some("bogus".into()));

        let mut read = AppConfig::default();
        read_all(&legacy, &mut read);
        assert_eq!(read.custom_presets.len(), 2);
        for p in &read.custom_presets {
            assert_eq!(p.picture_window, CustomPictureWindow::NewestComparable);
        }
    }

    #[test]
    fn promotion_technique_round_trips_and_defaults_to_direct_promotion() {
        assert_eq!(
            CustomPromotionTechnique::default(),
            CustomPromotionTechnique::DirectPromotion
        );
        assert_eq!(
            CustomPreset::named("Fresh").promotion_technique,
            CustomPromotionTechnique::DirectPromotion
        );
        let cases = [
            (
                CustomPromotionTechnique::DirectPromotion,
                "direct_promotion",
            ),
            (
                CustomPromotionTechnique::OpenAsNewProcess,
                "open_as_new_process",
            ),
        ];
        for (tech, expected_str) in cases {
            let mut preset = CustomPreset::named("PromoTest");
            preset.exe = "viewer.exe".into();
            preset.set_extensions_text("png");
            preset.promotion_technique = tech;

            let cfg = config_with(vec![preset]);
            let mut ini = Ini::new();
            write_all(&cfg, &mut ini);
            assert_eq!(
                ini.get("custom:promotest", "promotion_technique")
                    .as_deref(),
                Some(expected_str)
            );

            let mut read = AppConfig::default();
            read_all(&ini, &mut read);
            assert_eq!(read.custom_presets[0].promotion_technique, tech);
        }

        // Missing or unknown value falls back to DirectPromotion.
        let mut legacy = Ini::new();
        legacy.set("custom:missing", "name", Some("Missing".into()));
        legacy.set("custom:missing", "exe", Some("a.exe".into()));
        legacy.set("custom:missing", "extensions", Some("png".into()));
        legacy.set("custom:unknown", "name", Some("Unknown".into()));
        legacy.set("custom:unknown", "exe", Some("b.exe".into()));
        legacy.set("custom:unknown", "extensions", Some("png".into()));
        legacy.set(
            "custom:unknown",
            "promotion_technique",
            Some("bogus".into()),
        );

        let mut read = AppConfig::default();
        read_all(&legacy, &mut read);
        assert_eq!(read.custom_presets.len(), 2);
        for p in &read.custom_presets {
            assert_eq!(
                p.promotion_technique,
                CustomPromotionTechnique::DirectPromotion
            );
        }
    }

    #[test]
    fn placement_round_trips_and_defaults_to_the_machines_own_placement() {
        // Struct default is FollowTray on every machine; `default_on_this_machine()` is seeded
        // by `read_all`/`add_preset` and reads the disk for the hook DLL.
        assert_eq!(CustomPlacement::default(), CustomPlacement::FollowTray);
        assert_eq!(
            CustomPreset::named("Fresh").placement,
            CustomPlacement::FollowTray
        );
        let expected_default = CustomPlacement::default_on_this_machine();
        assert_eq!(
            expected_default,
            if crate::paths::hook_dll().is_some() {
                CustomPlacement::Hook
            } else {
                CustomPlacement::FollowTray
            },
            "the hook where the DLL is there to hold the window, the plain placement where it is not"
        );
        let cases = [
            (CustomPlacement::FollowTray, "tray"),
            (CustomPlacement::Forced, "tray_forced"),
            (CustomPlacement::Hook, "tray_hook"),
        ];
        for (placement, expected_str) in cases {
            let mut preset = CustomPreset::named("PlaceTest");
            preset.exe = "viewer.exe".into();
            preset.set_extensions_text("png");
            preset.placement = placement;

            let cfg = config_with(vec![preset]);
            let mut ini = Ini::new();
            write_all(&cfg, &mut ini);
            assert_eq!(
                ini.get("custom:placetest", "placement").as_deref(),
                Some(expected_str)
            );

            let mut read = AppConfig::default();
            read_all(&ini, &mut read);
            assert_eq!(read.custom_presets[0].placement, placement);
        }

        // Missing `placement` -> machine default; explicit `tray` stays FollowTray; unknown value
        // falls back to the same machine default as a missing key.
        let mut legacy = Ini::new();
        legacy.set("custom:missing", "name", Some("Missing".into()));
        legacy.set("custom:missing", "exe", Some("a.exe".into()));
        legacy.set("custom:missing", "extensions", Some("png".into()));
        legacy.set("custom:chosen", "name", Some("Chosen".into()));
        legacy.set("custom:chosen", "exe", Some("c.exe".into()));
        legacy.set("custom:chosen", "extensions", Some("png".into()));
        legacy.set("custom:chosen", "placement", Some("tray".into()));
        legacy.set("custom:unknown", "name", Some("Unknown".into()));
        legacy.set("custom:unknown", "exe", Some("b.exe".into()));
        legacy.set("custom:unknown", "extensions", Some("png".into()));
        legacy.set("custom:unknown", "placement", Some("bogus".into()));

        let mut read = AppConfig::default();
        read_all(&legacy, &mut read);
        assert_eq!(read.custom_presets.len(), 3);
        let by_name = |name: &str| {
            read.custom_presets
                .iter()
                .find(|p| p.name == name)
                .map(|p| p.placement)
                .expect("the preset was read")
        };
        assert_eq!(by_name("Missing"), expected_default);
        assert_eq!(by_name("Unknown"), expected_default);
        assert_eq!(
            by_name("Chosen"),
            CustomPlacement::FollowTray,
            "a preset whose file names the plain placement keeps it"
        );
    }

    #[test]
    fn master_toggle_off_bypasses_all_presets_and_routing() {
        let preset = CustomPreset {
            name: "Viewer".into(),
            exe: "cmd.exe".into(),
            extensions: vec!["png".into()],
            ..CustomPreset::default()
        };
        let mut cfg = config_with(vec![preset]);
        let path = Path::new("photo.png");

        assert!(preset_for(&cfg, path).is_some());
        assert!(crate::formats::routing::is_custom_preview(path, &cfg));

        cfg.custom_preview_enabled = false;
        assert!(preset_for(&cfg, path).is_none());
        assert!(!crate::formats::routing::is_custom_preview(path, &cfg));
        assert!(crate::formats::routing::custom_preset_for(path, &cfg).is_none());
    }

    #[test]
    fn parse_arguments_handles_quotes_escapes_backslashes_and_edge_cases() {
        assert_eq!(parse_arguments(""), Vec::<String>::new());
        assert_eq!(parse_arguments("   \t \r\n "), Vec::<String>::new());
        assert_eq!(
            parse_arguments("--fullscreen --silent"),
            vec!["--fullscreen", "--silent"]
        );
        assert_eq!(parse_arguments("--key=value"), vec!["--key=value"]);
        assert_eq!(
            parse_arguments(r#"--title="hello world""#),
            vec!["--title=hello world"]
        );
        assert_eq!(
            parse_arguments("--title='single quoted' 'has \"double\" inside'"),
            vec!["--title=single quoted", "has \"double\" inside"]
        );
        assert_eq!(
            parse_arguments(r#""it's fine" "\"escaped\"""#),
            vec!["it's fine", "\"escaped\""]
        );
        assert_eq!(
            parse_arguments(r#"--dir=sub\dir\file "trailing\dir\\""#),
            vec![r"--dir=sub\dir\file", r"trailing\dir\"]
        );
        assert_eq!(parse_arguments(r#"a"b c"d"#), vec!["ab cd"]);
        assert_eq!(parse_arguments(r#""""#), vec![""]);
        assert_eq!(
            parse_arguments(r#"--title="unterminated quote"#),
            vec!["--title=unterminated quote"]
        );
        assert_eq!(
            parse_arguments("--title='unterminated single"),
            vec!["--title=unterminated single"]
        );
        assert_eq!(
            sanitize_arguments("  --flag=1 \r\n --second=\"a b\" "),
            "  --flag=1  --second=\"a b\" "
        );
    }

    #[test]
    fn parse_arguments_unwraps_accidental_outer_quotes_only_for_arg_lists() {
        assert_eq!(
            parse_arguments(r#""-fullscreen -borderless""#),
            vec!["-fullscreen", "-borderless"]
        );
        assert_eq!(
            parse_arguments(r#""--fullscreen --silent""#),
            vec!["--fullscreen", "--silent"]
        );
        assert_eq!(
            parse_arguments("'--fullscreen --silent'"),
            vec!["--fullscreen", "--silent"]
        );
        assert_eq!(
            parse_arguments(r#""-fullscreen --path \"dir/sub/app.exe\"""#),
            vec!["-fullscreen", "--path", "dir/sub/app.exe"]
        );
        assert_eq!(
            parse_arguments(r#"--path "dir/sub/app.exe""#),
            vec!["--path", "dir/sub/app.exe"]
        );
        assert_eq!(
            parse_arguments(r#""--path" "dir/sub/app.exe""#),
            vec!["--path", "dir/sub/app.exe"]
        );
        assert_eq!(
            parse_arguments(r#""--title=My Video""#),
            vec!["--title=My Video"]
        );
        assert_eq!(
            parse_arguments(r#""my single file.txt""#),
            vec!["my single file.txt"]
        );
        assert_eq!(
            parse_arguments(r#""{file} --fullscreen""#),
            vec!["{file}", "--fullscreen"]
        );
    }

    /// A quoted path is one argument whatever its name holds: the old unwrap fired on any
    /// `-`-led word inside the span, so a quoted VLC file URL containing ` - ` split into several
    /// media-file arguments and played none.
    #[test]
    fn a_quoted_path_is_never_read_as_a_run_of_flags() {
        let real =
            r#""file:///E:/Videos/2026 - 02 - Batch/Sample Show/Sample Show - 82 (1080p).mkv""#;
        assert_eq!(
            parse_arguments(real),
            vec![r"file:///E:/Videos/2026 - 02 - Batch/Sample Show/Sample Show - 82 (1080p).mkv"]
        );

        // A plain path with a space is one argument too, as is a name opening with a dash.
        assert_eq!(
            parse_arguments(r#""E:\Videos\2026 - 02 - Batch\Sample Show\82.mkv""#),
            vec![r"E:\Videos\2026 - 02 - Batch\Sample Show\82.mkv"]
        );
        assert_eq!(
            parse_arguments(r#""- a name that opens with a dash.mkv""#),
            vec!["- a name that opens with a dash.mkv"]
        );
        // A drive letter is not a flag: `E:/…` is neither `-`- nor `/`-led.
        assert_eq!(
            parse_arguments(r#""E:/Videos/a b.mkv""#),
            vec!["E:/Videos/a b.mkv"]
        );

        // What the unwrap is for still unwraps: a pasted run of flags, and a placeholder first.
        assert_eq!(
            parse_arguments(r#""--fullscreen --silent""#),
            vec!["--fullscreen", "--silent"]
        );
        assert_eq!(
            parse_arguments(r#""{file} --fullscreen""#),
            vec!["{file}", "--fullscreen"]
        );
        assert_eq!(
            parse_arguments(r#""{url} --network-caching=1000""#),
            vec!["{url}", "--network-caching=1000"]
        );
        // One word, however it reads, is one word.
        assert_eq!(
            parse_arguments(r#""--title=My Video""#),
            vec!["--title=My Video"]
        );
    }

    #[test]
    fn build_launch_args_handles_file_placeholder_and_default_trailing_path() {
        let sample = Path::new(r"samples\my video.mp4");
        assert_eq!(build_launch_args("", sample), vec![r"samples\my video.mp4"]);
        assert_eq!(
            build_launch_args("--fullscreen --silent", sample),
            vec!["--fullscreen", "--silent", r"samples\my video.mp4"]
        );
        assert_eq!(
            build_launch_args("{file} --loop", sample),
            vec![r"samples\my video.mp4", "--loop"]
        );
        assert_eq!(
            build_launch_args("--input={file} --silent", sample),
            vec![r"--input=samples\my video.mp4", "--silent"]
        );
        assert_eq!(
            build_launch_args("--first={file} --second={file}", sample),
            vec![
                r"--first=samples\my video.mp4",
                r"--second=samples\my video.mp4"
            ]
        );
    }

    /// Every `CustomPathMethod::spell` strips the Shell's `\\?\` verbatim prefix: without it VLC
    /// reconstructed `file://?/E%3A/…` and refused to open the MRL.
    #[test]
    fn no_method_hands_a_program_the_shells_verbatim_prefix() {
        let verbatim = Path::new(r"\\?\E:\Videos\82.mkv");
        for method in [
            CustomPathMethod::Plain,
            CustomPathMethod::FileUrl,
            CustomPathMethod::ForwardSlashes,
            CustomPathMethod::ShortPath,
            CustomPathMethod::FileUrlLiteral,
        ] {
            let spelled = method.spell(verbatim);
            assert!(
                !spelled.starts_with(r"\\?\"),
                "{method:?} handed over {spelled}"
            );
        }
        assert_eq!(CustomPathMethod::Plain.spell(verbatim), r"E:\Videos\82.mkv");
        assert_eq!(
            CustomPathMethod::ForwardSlashes.spell(verbatim),
            "E:/Videos/82.mkv"
        );
        assert_eq!(
            CustomPathMethod::FileUrl.spell(verbatim),
            "file:///E:/Videos/82.mkv"
        );
        // And the verbatim form of a share is the share, not a `file:///?` anything.
        assert_eq!(
            CustomPathMethod::FileUrl.spell(Path::new(r"\\?\UNC\server\share\a.mkv")),
            "file://server/share/a.mkv"
        );
    }

    /// Quoted `{file}` in `Arguments` stays one argument and still arrives verbatim-stripped.
    #[test]
    fn a_quoted_path_reaches_the_program_as_one_argument() {
        let file = Path::new(r"\\?\E:\Videos\2026 - 02 - Batch\Sample Show\82.mkv");
        assert_eq!(
            build_launch_args_with(r#""{file}""#, file, CustomPathMethod::Plain),
            vec![r"E:\Videos\2026 - 02 - Batch\Sample Show\82.mkv"]
        );

        // A pasted flag run still unwraps, and the file is still appended.
        assert_eq!(
            build_launch_args_with(r#""--fullscreen --silent""#, file, CustomPathMethod::Plain),
            vec![
                "--fullscreen",
                "--silent",
                r"E:\Videos\2026 - 02 - Batch\Sample Show\82.mkv"
            ]
        );
    }

    #[test]
    fn path_method_spells_the_file_and_the_two_fixed_words_do_not_move() {
        let file = Path::new(r"E:\Videos\a b.mkv");

        // A method is what `{file}` and the appended file read, and what a preset with no
        // `arguments` gets.
        assert_eq!(
            build_launch_args_with("", file, CustomPathMethod::FileUrl),
            vec!["file:///E:/Videos/a%20b.mkv"]
        );
        assert_eq!(
            build_launch_args_with("{file}", file, CustomPathMethod::FileUrl),
            vec!["file:///E:/Videos/a%20b.mkv"]
        );
        assert_eq!(
            build_launch_args_with("--input={file}", file, CustomPathMethod::ForwardSlashes),
            vec!["--input=E:/Videos/a b.mkv"]
        );

        // `{path}` and `{url}` ignore the row's method, so one command line may carry both.
        assert_eq!(
            build_launch_args_with("--a={path} --b={url}", file, CustomPathMethod::ShortPath),
            vec![r"--a=E:\Videos\a b.mkv", "--b=file:///E:/Videos/a%20b.mkv"]
        );

        // A placeholder may be repeated in one token.
        assert_eq!(
            build_launch_args_with("--pair={url}:{url}", file, CustomPathMethod::Plain),
            vec!["--pair=file:///E:/Videos/a%20b.mkv:file:///E:/Videos/a%20b.mkv"]
        );

        // An unknown brace is kept verbatim and does not stop the scan; a later `{file}` still expands.
        assert_eq!(
            build_launch_args_with("--x={nope} --y={file}", file, CustomPathMethod::Plain),
            vec![r"--x={nope}", r"--y=E:\Videos\a b.mkv"]
        );

        // A file whose own name holds a placeholder is not substituted again: expansion is one pass.
        let named = Path::new(r"E:\Videos\{url}.mkv");
        assert_eq!(
            build_launch_args_with("{file}", named, CustomPathMethod::Plain),
            vec![r"E:\Videos\{url}.mkv"]
        );
    }

    #[test]
    fn path_method_round_trips_and_an_unknown_one_reads_as_plain() {
        assert_eq!(CustomPathMethod::default(), CustomPathMethod::Plain);
        assert_eq!(
            CustomPreset::named("Fresh").path_method,
            CustomPathMethod::Plain
        );

        for method in [
            CustomPathMethod::Plain,
            CustomPathMethod::FileUrl,
            CustomPathMethod::ForwardSlashes,
            CustomPathMethod::ShortPath,
            CustomPathMethod::FileUrlLiteral,
        ] {
            let mut preset = CustomPreset::named("Paths");
            preset.exe = "vlc.exe".into();
            preset.set_extensions_text("mkv");
            preset.path_method = method;

            let cfg = config_with(vec![preset]);
            let mut ini = Ini::new();
            write_all(&cfg, &mut ini);
            assert_eq!(
                ini.get("custom:paths", "path_method").as_deref(),
                Some(method.as_str())
            );

            let mut read = AppConfig::default();
            read_all(&ini, &mut read);
            assert_eq!(read.custom_presets[0].path_method, method);
        }

        // A preset written before the key existed, and one naming something this build does not
        // know, are both the plain path: that is what every preset did before the row was there.
        let mut legacy = Ini::new();
        legacy.set("custom:old", "name", Some("Old".into()));
        legacy.set("custom:old", "exe", Some("a.exe".into()));
        legacy.set("custom:old", "extensions", Some("png".into()));
        legacy.set("custom:bogus", "name", Some("Bogus".into()));
        legacy.set("custom:bogus", "exe", Some("b.exe".into()));
        legacy.set("custom:bogus", "extensions", Some("png".into()));
        legacy.set("custom:bogus", "path_method", Some("quantum".into()));
        let mut read = AppConfig::default();
        read_all(&legacy, &mut read);
        assert_eq!(read.custom_presets.len(), 2);
        for preset in &read.custom_presets {
            assert_eq!(preset.path_method, CustomPathMethod::Plain);
        }
    }

    #[test]
    fn arguments_ini_write_serialize_load_round_trips_special_chars_and_defaults_empty() {
        assert_eq!(CustomPreset::default().arguments, "");

        let tricky = [
            "--fullscreen --silent",
            r#"--title="a=b c""#,
            "--background-color=#111111",
            "--vf=lavfi=[scale=1280:-1]",
            "--opts=a=1;b=2",
            "100%",
            "--literal=%23 --combo=%25#;[ ]",
        ];

        for &args in &tricky {
            let mut preset = CustomPreset::named("ArgsTest");
            preset.exe = "viewer.exe".into();
            preset.arguments = args.into();
            preset.set_extensions_text("mp4");

            let cfg = config_with(vec![preset]);
            let mut written = Ini::new();
            write_all(&cfg, &mut written);

            let serialized = written.writes();
            if args == "--fullscreen --silent" {
                assert!(
                    serialized.contains("arguments=--fullscreen --silent"),
                    "normal args must remain human-readable in INI:\n{serialized}"
                );
            }

            let mut loaded = Ini::new();
            loaded
                .read(serialized)
                .expect("serialized INI with escaped arguments must parse cleanly");

            let mut read = AppConfig::default();
            read_all(&loaded, &mut read);
            assert_eq!(read.custom_presets.len(), 1);
            assert_eq!(
                read.custom_presets[0].arguments, args,
                "failed round-trip for `{args}`"
            );
        }

        // Hand-edited literal `%` (e.g. `100%`) without `%25` encoding still reads cleanly,
        // and missing `arguments` key defaults to empty string `""`.
        let raw_ini = "\
[custom:hand]
name=Hand
exe=viewer.exe
extensions=png
arguments=--zoom=100% --silent

[custom:legacy]
name=Legacy
exe=old.exe
extensions=bmp
";
        let mut parsed = Ini::new();
        parsed
            .read(raw_ini.to_string())
            .expect("hand INI must parse");
        let mut read = AppConfig::default();
        read_all(&parsed, &mut read);
        assert_eq!(read.custom_presets.len(), 2);
        let hand = read
            .custom_presets
            .iter()
            .find(|p| p.name == "Hand")
            .expect("Hand preset");
        let legacy = read
            .custom_presets
            .iter()
            .find(|p| p.name == "Legacy")
            .expect("Legacy preset");
        assert_eq!(hand.arguments, "--zoom=100% --silent");
        assert_eq!(legacy.arguments, "");
    }
}
