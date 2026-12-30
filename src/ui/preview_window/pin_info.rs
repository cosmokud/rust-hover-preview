//! Facts a caption, hover chrome bar or `Info Panel` says after the file's name.
//!
//! Captured once — pins at take-up/swap (`capture_pin_info_for_panel`), hovers at hover start
//! (`capture_hover_info`) — and formatted on every paint from the mode the setting names now.
//! INVARIANT: paint formatting (`detail_in`, `hover_facts`) does no I/O, probe or metadata read; a
//! pin caption repaints on every press and film frame. Capture may read directory metadata
//! (`std::fs::metadata`; `src/ui/preview_window/image_cache.rs::file_version` in cache keys) and
//! `metadata::compact_facts` (LRU cache, reads the file on miss) for verbose/extended facts;
//! `refresh_pin_info` captures newly owed facts off the paint after a settings change.
//!
//! Stored answers: size/modified from `HoverFacts::probe` where present; resolution from `held_box`
//! or `cached_video_geometry` (ImageMagick persisted page header for `Magick`); duration/stream
//! facts from cached video probe. Verbose adds aspect ratio and modified date for any kind with
//! them, plus codec/fps/bitrate (`VerboseGroup::Video`) or pixel format/EXIF (`VerboseGroup::Picture`).
//! Hover chrome and the `Info Panel` use `HoverInfoMode`; `ExtremelyDetailed` (`More Verbose`) adds
//! created/accessed dates and enabled `extended` metadata rows.

use super::*;
use crate::config::config::{HoverInfoMode, PinInfoMode, PreviewType, DEFAULT_PIN_INFO_MODE};
use crate::formats::head;
use crate::formats::metadata;

/// Verbose facts a file can carry: none, a film's stream facts (codec, frame rate), or a
/// picture's pixel format and EXIF summary (`verbose_group`/`hover_verbose_group`).
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
enum VerboseGroup {
    #[default]
    None,
    Video,
    Picture,
}

/// Facts stored for one file, formatted into a caption or hover chrome on paint.
#[derive(Clone, Default)]
pub(super) struct PinInfo {
    /// The `Preview Types` category the file belongs to, as a `kind.*` key (`kind_key`).
    kind: Option<&'static str>,
    /// File size in bytes.
    size: Option<u64>,
    /// Shape in pixels `(width, height)`: film frame from `cached_video_geometry`; picture/
    /// design/vector/SVG box from `held_box` (`MeasureScope::File`; `Magick` falls back to
    /// `imagemagick_render::dimensions`); hover path also reads document/ebook/font boxes.
    resolution: Option<(u32, u32)>,
    /// UNIT: seconds. Film length from cached video geometry (`video_duration`).
    duration: Option<f64>,
    modified: Option<SystemTime>,
    /// Created/accessed times; emitted only under `HoverInfoMode::ExtremelyDetailed`.
    created: Option<SystemTime>,
    accessed: Option<SystemTime>,
    /// Verbose fact group (`VerboseGroup`).
    group: VerboseGroup,
    video_codec: Option<String>,
    video_fps: Option<f64>,
    pixel_format: Option<String>,
    exif: Option<String>,
    /// Rows only under `HoverInfoMode::ExtremelyDetailed` (`More Verbose`), after the dates; each
    /// `"{kind} {name}: {value}"` from `capture_extended`.
    extended: Vec<String>,
    /// Whether `capture_verbose` has run (even if it found nothing); stops retries.
    verbose_done: bool,
    /// Whether `capture_extended` has run; stops retries.
    extended_done: bool,
}

/// Test-only wrapper over `capture_pin_info_for_panel` with `panel: None` (`allow(dead_code)`
/// outside tests).
#[cfg_attr(not(test), allow(dead_code))]
pub(super) fn capture_pin_info(
    path: &Path,
    hover: Option<&HoverFacts>,
    kind: Option<MediaType>,
    verbose: bool,
) -> PinInfo {
    capture_pin_info_for_panel(path, hover, kind, verbose, None)
}

/// Facts for a file about to be shown in a pin (take-up or swap). `hover` is the file's
/// `HoverFacts` where the caller has it; `verbose` is `verbose_mode_wanted()` (caption mode);
/// `panel` is `current_pin_info_panel_mode()` (persistent `Info Panel` verbosity).
///
/// CONTRACT: verbose facts are captured when `verbose` or `panel != Standard`; extended rows only
/// when `panel == ExtremelyDetailed`, so the panel's paint never opens the file or reads caches. A
/// fresh `std::fs::metadata(path)` always runs here for created/accessed and fallbacks.
pub(super) fn capture_pin_info_for_panel(
    path: &Path,
    hover: Option<&HoverFacts>,
    kind: Option<MediaType>,
    verbose: bool,
    panel: Option<HoverInfoMode>,
) -> PinInfo {
    let facts = hover.and_then(|hover| hover.probe.facts());
    let directory = std::fs::metadata(path).ok();
    let size = facts
        .map(head::Facts::len)
        .or_else(|| directory.as_ref().map(std::fs::Metadata::len));
    let modified = facts.and_then(|facts| facts.key().stamp().1).or_else(|| {
        directory
            .as_ref()
            .and_then(|metadata| metadata.modified().ok())
    });

    let mut info = PinInfo {
        kind: kind.and_then(|kind| kind.kind()).map(kind_key),
        size,
        resolution: resolution_of(path, kind),
        duration: match kind {
            Some(MediaType::Video | MediaType::NativeVideo) => video_duration(path),
            _ => None,
        },
        modified,
        created: directory
            .as_ref()
            .and_then(|metadata| metadata.created().ok()),
        accessed: directory
            .as_ref()
            .and_then(|metadata| metadata.accessed().ok()),
        group: verbose_group(kind),
        ..PinInfo::default()
    };

    if verbose || panel.is_some_and(|mode| mode != HoverInfoMode::Standard) {
        info.capture_verbose(path);
    }
    if panel == Some(HoverInfoMode::ExtremelyDetailed) {
        info.capture_extended(path);
    }

    info
}

/// Facts for a hover's chrome bar or `Info Panel`, captured when the hover begins (from
/// `hover_chrome::prepare`). `kind` comes from `hover.routed_kind()`; `mode` selects what is read
/// now rather than on paint: `mode != Standard` captures verbose facts (`capture_verbose`),
/// `ExtremelyDetailed` also captures extended rows (`capture_extended`).
///
/// `std::fs::metadata(path)` runs only when `hover.probe.facts()` is absent or `mode` is
/// `ExtremelyDetailed` (created/accessed and fallbacks); otherwise the facts' entry read supplies
/// size and modified time.
pub(super) fn capture_hover_info(path: &Path, hover: &HoverFacts, mode: HoverInfoMode) -> PinInfo {
    let kind = hover.routed_kind();
    let facts = hover.probe.facts();
    let directory = (facts.is_none() || mode == HoverInfoMode::ExtremelyDetailed)
        .then(|| std::fs::metadata(path).ok())
        .flatten();
    let size = facts
        .map(head::Facts::len)
        .or_else(|| directory.as_ref().map(std::fs::Metadata::len));
    let modified = facts.and_then(|facts| facts.key().stamp().1).or_else(|| {
        directory
            .as_ref()
            .and_then(|metadata| metadata.modified().ok())
    });
    let mut info = PinInfo {
        kind: kind.map(kind_key),
        size,
        resolution: resolution_of_hover(path, kind),
        duration: match kind {
            Some(PreviewType::Videos) => video_duration(path),
            _ => None,
        },
        modified,
        created: directory
            .as_ref()
            .and_then(|metadata| metadata.created().ok()),
        accessed: directory
            .as_ref()
            .and_then(|metadata| metadata.accessed().ok()),
        group: hover_verbose_group(kind),
        ..PinInfo::default()
    };

    if mode != HoverInfoMode::Standard {
        info.capture_verbose(path);
    }
    if mode == HoverInfoMode::ExtremelyDetailed {
        info.capture_extended(path);
    }
    info
}

/// Current `pin_info_mode`; poisoned `CONFIG` falls back to `DEFAULT_PIN_INFO_MODE` (`Standard`).
pub(super) fn current_pin_info_mode() -> PinInfoMode {
    CONFIG
        .lock()
        .map(|config| config.pin_info_mode)
        .unwrap_or(DEFAULT_PIN_INFO_MODE)
}

/// Whether the pin caption mode asks for verbose facts at capture (`PinInfoMode::Verbose`).
pub(super) fn verbose_mode_wanted() -> bool {
    current_pin_info_mode() == PinInfoMode::Verbose
}

/// Verbosity (`HoverInfoMode`) of the persistent `Info Panel` in Pin Mode, or `None` when none is
/// drawn: requires `hover_info_panel_persist_in_pin_mode && hover_chrome_bar.is_info_panel()`
/// (poisoned `CONFIG` -> `None`).
pub(super) fn current_pin_info_panel_mode() -> Option<HoverInfoMode> {
    let config = CONFIG.lock().ok()?;
    (config.hover_info_panel_persist_in_pin_mode && config.hover_chrome_bar.is_info_panel())
        .then_some(config.hover_info_mode)
}

/// `kind.*` lang key for a `PreviewType`, matching the tray's `Preview Types` submenu labels;
/// used for the caption's leading fact.
fn kind_key(kind: PreviewType) -> &'static str {
    match kind {
        PreviewType::Images | PreviewType::Magick => "kind.image",
        PreviewType::Videos => "kind.video",
        PreviewType::Audio => "kind.audio",
        PreviewType::Text => "kind.text",
        PreviewType::Ebook | PreviewType::Calibre => "kind.ebook",
        PreviewType::Archives | PreviewType::Peazip => "kind.archive",
        PreviewType::Document | PreviewType::Libre => "kind.document",
        PreviewType::Vector => "kind.vector",
        PreviewType::Fonts => "kind.font",
        PreviewType::Design => "kind.design",
        PreviewType::Models => "kind.3d",
    }
}

/// Pin path `MediaType` -> verbose group (bitmaps/animations plus `Magick`/`Design` are Picture).
fn verbose_group(kind: Option<MediaType>) -> VerboseGroup {
    match kind {
        Some(MediaType::Video | MediaType::NativeVideo) => VerboseGroup::Video,
        Some(
            MediaType::StaticImage
            | MediaType::Dds
            | MediaType::AnimatedGif
            | MediaType::AnimatedApng
            | MediaType::AnimatedWebP
            | MediaType::AnimatedHeif
            | MediaType::AnimatedJxl
            | MediaType::Magick
            | MediaType::Design,
        ) => VerboseGroup::Picture,
        _ => VerboseGroup::None,
    }
}

/// Hover path `PreviewType` -> verbose group (`Images`/`Design` are Picture; `Magick` is not).
fn hover_verbose_group(kind: Option<PreviewType>) -> VerboseGroup {
    match kind {
        Some(PreviewType::Videos) => VerboseGroup::Video,
        Some(PreviewType::Images | PreviewType::Design) => VerboseGroup::Picture,
        _ => VerboseGroup::None,
    }
}

/// Shape in pixels from caches only (never starts a measure/probe): film frame from
/// `cached_video_geometry`; picture/design/vector/SVG box from `held_box` (`MeasureScope::File`),
/// with `Magick` falling back to `imagemagick_render::dimensions` (persisted page header).
fn resolution_of(path: &Path, kind: Option<MediaType>) -> Option<(u32, u32)> {
    let kind = kind?;
    match kind {
        MediaType::Video | MediaType::NativeVideo => match cached_video_geometry(path) {
            Some(ProbedGeometry::Measured(geometry)) => {
                Some((geometry.frame_width, geometry.frame_height))
            }
            _ => None,
        },
        MediaType::StaticImage
        | MediaType::Dds
        | MediaType::AnimatedGif
        | MediaType::AnimatedApng
        | MediaType::AnimatedWebP
        | MediaType::AnimatedHeif
        | MediaType::AnimatedJxl
        | MediaType::Magick
        | MediaType::Design
        | MediaType::Vector
        | MediaType::EngineSvg => {
            let version = file_version(path);
            held_box(path, &version, &MeasureScope::File)
                .flatten()
                .or_else(|| {
                    (kind == MediaType::Magick)
                        .then(|| crate::engines::imagemagick_render::dimensions(path))
                        .flatten()
                })
        }
        _ => None,
    }
}

/// Hover counterpart of `resolution_of` keyed by router `PreviewType`: `Videos` from cached
/// geometry; `Images`/`Magick`/`Design`/`Vector`/`Fonts`/`Document`/`Ebook`/`Calibre` from `held_box`.
fn resolution_of_hover(path: &Path, kind: Option<PreviewType>) -> Option<(u32, u32)> {
    let kind = kind?;
    match kind {
        PreviewType::Videos => match cached_video_geometry(path) {
            Some(ProbedGeometry::Measured(geometry)) => {
                Some((geometry.frame_width, geometry.frame_height))
            }
            _ => None,
        },
        PreviewType::Images
        | PreviewType::Magick
        | PreviewType::Design
        | PreviewType::Vector
        | PreviewType::Fonts
        | PreviewType::Document
        | PreviewType::Ebook
        | PreviewType::Calibre => {
            let version = file_version(path);
            held_box(path, &version, &MeasureScope::File)
                .flatten()
                .or_else(|| {
                    matches!(kind, PreviewType::Images | PreviewType::Magick)
                        .then(|| crate::engines::imagemagick_render::dimensions(path))
                        .flatten()
                })
        }
        _ => None,
    }
}

impl PinInfo {
    /// Capture verbose facts once (`verbose_done` set unconditionally, so misses are not retried):
    /// `Video` reads codec/fps from `cached_video_stream_facts`; `Picture` reads pixel format and
    /// EXIF from `metadata::compact_facts` (may read the file on cache miss).
    fn capture_verbose(&mut self, path: &Path) {
        if self.verbose_done {
            return;
        }
        self.verbose_done = true;

        match self.group {
            VerboseGroup::Video => {
                if let Some(facts) = cached_video_stream_facts(path) {
                    self.video_codec = facts.codec;
                    self.video_fps = facts.fps;
                }
            }
            VerboseGroup::Picture => {
                let facts = metadata::compact_facts(path);
                self.pixel_format = facts.pixel_format;
                self.exif = facts.exif;
            }
            VerboseGroup::None => {}
        }
    }

    /// Capture `More Verbose` rows once (`extended_done` set unconditionally): `compact_facts`
    /// `extended` rows filtered by enabled family, formatted `"{kind} {name}: {value}"`.
    fn capture_extended(&mut self, path: &Path) {
        if self.extended_done {
            return;
        }
        self.extended_done = true;
        let settings = metadata::Settings::current();
        let facts = metadata::compact_facts(path);
        self.extended = facts
            .extended
            .into_iter()
            .filter(|(kind, _, _)| kind.enabled(&settings))
            .map(|(kind, name, value)| format!("{} {name}: {value}", kind.label()))
            .collect();
    }

    /// Whether verbose facts are owed: not yet captured and `group != VerboseGroup::None`.
    pub(super) fn owes_verbose(&self) -> bool {
        !self.verbose_done && self.group != VerboseGroup::None
    }

    /// Whether the `More Verbose` metadata rows are still owed (`!extended_done`).
    pub(super) fn owes_extended(&self) -> bool {
        !self.extended_done
    }

    /// Capture what the persistent `Info Panel` needs for `mode`: verbose unless `Standard`,
    /// extended only for `ExtremelyDetailed`; once per fact kind.
    pub(super) fn capture_for_panel(&mut self, path: &Path, mode: HoverInfoMode) {
        if mode != HoverInfoMode::Standard {
            self.capture_verbose(path);
        }
        if mode == HoverInfoMode::ExtremelyDetailed {
            self.capture_extended(path);
        }
    }

    /// Caption text after the file name under `mode`, joined with `" · "`: kind, size, duration,
    /// resolution; under `Verbose` also aspect, codec, fps, bitrate, pixel format, EXIF, modified
    /// date. `FilenameOnly` returns `""`.
    pub(super) fn detail_in(&self, mode: PinInfoMode) -> String {
        if mode == PinInfoMode::FilenameOnly {
            return String::new();
        }

        let mut parts: Vec<String> = Vec::new();
        if let Some(key) = self.kind {
            parts.push(crate::lang::translate(crate::lang::checked(key)));
        }
        if let Some(size) = self.size {
            parts.push(metadata::human_bytes(size));
        }
        if let Some(seconds) = self.duration {
            parts.push(clock_label(seconds));
        }
        if let Some((width, height)) = self.resolution {
            parts.push(format!("{width} × {height}"));
        }

        if mode == PinInfoMode::Verbose {
            if let Some(aspect) = self.aspect_ratio() {
                parts.push(aspect);
            }
            if let Some(codec) = &self.video_codec {
                parts.push(codec.clone());
            }
            if let Some(fps) = self.video_fps {
                parts.push(fps_label(fps));
            }
            if let (Some(size), Some(seconds)) = (self.size, self.duration) {
                if let Some(rate) = bitrate_label(size, seconds) {
                    parts.push(rate);
                }
            }
            if let Some(format) = &self.pixel_format {
                parts.push(format.clone());
            }
            if let Some(exif) = &self.exif {
                parts.push(exif.clone());
            }
            if let Some(modified) = self.modified {
                let date = metadata::human_date(modified);
                if !date.is_empty() {
                    parts.push(date);
                }
            }
        }

        parts.join(" · ")
    }

    /// Facts for the hover chrome bar under `mode`, one per entry (`detail_in_hover` joins them
    /// with `" · "`): `Standard` = kind, size, duration, resolution; `Verbose` adds aspect, codec,
    /// fps, bitrate, pixel format, EXIF, modified; `ExtremelyDetailed` adds created/accessed and rows.
    pub(super) fn detail_items_hover(&self, mode: HoverInfoMode) -> Vec<String> {
        self.hover_facts(mode, false)
    }

    /// Facts for the persistent `Info Panel` under `mode`: `detail_items_hover` with each main
    /// fact prefixed `"{label}: "` (e.g. `Kind: Image`); `extended` rows keep their own form.
    pub(super) fn detail_items_info_panel(&self, mode: HoverInfoMode) -> Vec<String> {
        self.hover_facts(mode, true)
    }

    /// `(items, detail)` for the persistent `Info Panel`: `items = detail_items_info_panel(mode)`,
    /// `detail = items.join(" · ")` — used by the single-line form and `Copy Details`, complete
    /// regardless of width clipping (`src/ui/preview_window/pin_info_panel.rs::details_for`).
    pub(super) fn info_panel_facts_in(&self, mode: HoverInfoMode) -> (Vec<String>, String) {
        let items = self.detail_items_info_panel(mode);
        let detail = items.join(" · ");
        (items, detail)
    }

    fn hover_facts(&self, mode: HoverInfoMode, captions: bool) -> Vec<String> {
        let mut parts: Vec<String> = Vec::new();
        let mut push = |label: Option<String>, value: String| match (captions, label) {
            (true, Some(label)) => parts.push(format!("{label}: {value}")),
            _ => parts.push(value),
        };

        if let Some(key) = self.kind {
            push(
                Some(crate::lang::tr!("tray.info_panel.kind")),
                crate::lang::translate(crate::lang::checked(key)),
            );
        }
        if let Some(size) = self.size {
            push(
                Some(crate::lang::tr!("tray.info_panel.size")),
                metadata::human_bytes(size),
            );
        }
        if let Some(seconds) = self.duration {
            push(
                Some(crate::lang::tr!("tray.info_panel.duration")),
                clock_label(seconds),
            );
        }
        if let Some((width, height)) = self.resolution {
            push(
                Some(crate::lang::tr!("tray.info_panel.resolution")),
                format!("{width} × {height}"),
            );
        }

        if mode == HoverInfoMode::Standard {
            return parts;
        }

        if let Some(aspect) = self.aspect_ratio() {
            push(
                Some(crate::lang::tr!("tray.info_panel.aspect_ratio")),
                aspect,
            );
        }
        if let Some(codec) = &self.video_codec {
            push(
                Some(crate::lang::tr!("tray.info_panel.codec")),
                codec.clone(),
            );
        }
        if let Some(fps) = self.video_fps {
            push(
                Some(crate::lang::tr!("tray.info_panel.frame_rate")),
                fps_label(fps),
            );
        }
        if let (Some(size), Some(seconds)) = (self.size, self.duration) {
            if let Some(rate) = bitrate_label(size, seconds) {
                push(Some(crate::lang::tr!("tray.info_panel.bitrate")), rate);
            }
        }
        if let Some(format) = &self.pixel_format {
            push(
                Some(crate::lang::tr!("tray.info_panel.pixel_format")),
                format.clone(),
            );
        }
        if let Some(exif) = &self.exif {
            push(Some(crate::lang::tr!("tray.info_panel.exif")), exif.clone());
        }
        if let Some(modified) = self.modified {
            let date = metadata::human_date(modified);
            if !date.is_empty() {
                push(Some(crate::lang::tr!("tray.info_panel.modified")), date);
            }
        }

        if mode == HoverInfoMode::Verbose {
            return parts;
        }

        for (label, time) in [
            (crate::lang::tr!("tray.info_panel.created"), self.created),
            (crate::lang::tr!("tray.info_panel.accessed"), self.accessed),
        ] {
            if let Some(time) = time {
                let date = metadata::human_date(time);
                if !date.is_empty() {
                    if captions {
                        parts.push(format!("{label}: {date}"));
                    } else {
                        parts.push(format!("{label} {date}"));
                    }
                }
            }
        }
        parts.extend(self.extended.iter().cloned());
        parts
    }

    /// Hover chrome bar text after the file name under `mode`: `detail_items_hover(mode)` joined
    /// with `" · "` (`hover_chrome::prepare` for `ChromeBar`/`ChromeBarTransparent`).
    pub(super) fn detail_in_hover(&self, mode: HoverInfoMode) -> String {
        self.detail_items_hover(mode).join(" · ")
    }

    /// Reduced aspect ratio from `resolution`: `"{w}:{h}"` when both reduced terms are `<= 32`,
    /// else `"{:.2}:1"` (e.g. `2.37:1`). `None` when resolution is missing or a side is zero.
    fn aspect_ratio(&self) -> Option<String> {
        let (width, height) = self.resolution?;
        if width == 0 || height == 0 {
            return None;
        }
        let divisor = greatest_common_divisor(width, height);
        let (wide, tall) = (width / divisor, height / divisor);
        if wide <= 32 && tall <= 32 {
            Some(format!("{wide}:{tall}"))
        } else {
            Some(format!("{:.2}:1", width as f64 / height as f64))
        }
    }
}

fn greatest_common_divisor(mut a: u32, mut b: u32) -> u32 {
    while b != 0 {
        let rest = a % b;
        a = b;
        b = rest;
    }
    a.max(1)
}

/// Duration in seconds rounded to nearest as `m:ss`, or `h:mm:ss` past an hour; negatives clamp
/// to 0.
fn clock_label(seconds: f64) -> String {
    let total = seconds.max(0.0).round() as u64;
    let (hours, minutes, seconds) = (total / 3600, (total % 3600) / 60, total % 60);
    if hours > 0 {
        format!("{hours}:{minutes:02}:{seconds:02}")
    } else {
        format!("{minutes}:{seconds:02}")
    }
}

/// Frame rate as `"{round} fps"` when within 0.005 of a whole number, else `"{:.2} fps"`.
fn fps_label(fps: f64) -> String {
    let rounded = fps.round();
    if (fps - rounded).abs() < 0.005 {
        format!("{rounded:.0} fps")
    } else {
        format!("{fps:.2} fps")
    }
}

/// Average bitrate from `size` (bytes) and `seconds`: `"{:.1} Mbps"` at `>= 1e6` bits/s,
/// `"{:.0} kbps"` at `>= 1e3`, else `None` (also `None` for non-finite or `<= 0` seconds).
fn bitrate_label(size: u64, seconds: f64) -> Option<String> {
    if !(seconds.is_finite() && seconds > 0.0) {
        return None;
    }
    let bits = size as f64 * 8.0 / seconds;
    if bits >= 1_000_000.0 {
        Some(format!("{:.1} Mbps", bits / 1_000_000.0))
    } else if bits >= 1_000.0 {
        Some(format!("{:.0} kbps", bits / 1_000.0))
    } else {
        None
    }
}

/// Capture newly owed facts for the standing pin after a settings change (called from the
/// `PreviewMessage::Refresh` handler on the preview loop, off the paint): caption verbose facts
/// when `current_pin_info_mode()` is `Verbose`, and panel facts per `current_pin_info_panel_mode()`
/// (`Verbose` -> verbose; `ExtremelyDetailed` -> verbose and extended).
///
/// ORDER: clones `(path, info)` under `pin_state()`, drops the lock, captures outside it (capture
/// may lock caches/`CONFIG` or read files), then re-locks and writes back only if `pin.path` still
/// matches — a swap during capture wins. Returns without work when no owed fact matches.
pub(super) fn refresh_pin_info() {
    let caption_verbose = current_pin_info_mode() == PinInfoMode::Verbose;
    let panel_mode = current_pin_info_panel_mode();
    if !caption_verbose && panel_mode.is_none() {
        return;
    }

    let Some((path, mut info)) = pin_state().and_then(|pinned| {
        let pin = pinned.pin()?;
        let caption_owes = caption_verbose && pin.info.owes_verbose();
        let panel_owes = panel_mode.is_some_and(|mode| match mode {
            HoverInfoMode::Standard => false,
            HoverInfoMode::Verbose => pin.info.owes_verbose(),
            HoverInfoMode::ExtremelyDetailed => pin.info.owes_verbose() || pin.info.owes_extended(),
        });
        (caption_owes || panel_owes).then(|| (pin.path.clone(), pin.info.clone()))
    }) else {
        return;
    };

    if caption_verbose {
        info.capture_verbose(&path);
    }
    if let Some(mode) = panel_mode {
        info.capture_for_panel(&path, mode);
    }

    if let Some(mut pinned) = pin_state() {
        if let Some(pin) = pinned.pin_mut() {
            if pin.path == path {
                pin.info = info;
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn info() -> PinInfo {
        PinInfo {
            kind: Some("kind.image"),
            size: Some(13_002_342),
            resolution: Some((4032, 3024)),
            duration: None,
            modified: None,
            group: VerboseGroup::Picture,
            ..PinInfo::default()
        }
    }

    #[test]
    fn filename_only_says_nothing_and_standard_says_the_kind_size_and_shape() {
        let info = info();
        assert_eq!(info.detail_in(PinInfoMode::FilenameOnly), "");
        assert_eq!(
            info.detail_in(PinInfoMode::Standard),
            "Image · 12.4 MB · 4032 × 3024"
        );
    }

    #[test]
    fn a_film_says_its_length_and_verbose_adds_its_aspect_codec_pace_and_rate() {
        let film = PinInfo {
            kind: Some("kind.video"),
            size: Some(1_500_000_000),
            resolution: Some((1920, 1080)),
            duration: Some(6127.0),
            modified: None,
            group: VerboseGroup::Video,
            video_codec: Some("H.264".to_string()),
            video_fps: Some(23.976),
            verbose_done: true,
            ..PinInfo::default()
        };
        assert_eq!(
            film.detail_in(PinInfoMode::Standard),
            "Video · 1.4 GB · 1:42:07 · 1920 × 1080"
        );
        assert_eq!(
            film.detail_in(PinInfoMode::Verbose),
            "Video · 1.4 GB · 1:42:07 · 1920 × 1080 · 16:9 · H.264 · 23.98 fps · 2.0 Mbps"
        );
    }

    #[test]
    fn verbose_puts_the_date_last_and_only_where_a_picture_has_the_facts() {
        let modified = std::time::UNIX_EPOCH + std::time::Duration::from_secs(1_741_392_000);
        let picture = PinInfo {
            modified: Some(modified),
            pixel_format: Some("8-bit RGBA".to_string()),
            exif: Some("Canon EOS R5 · 85.0 mm · f/1.8 · 1/250 · ISO 400".to_string()),
            ..info()
        };
        let detail = picture.detail_in(PinInfoMode::Verbose);
        assert_eq!(
            detail,
            "Image · 12.4 MB · 4032 × 3024 · 4:3 · 8-bit RGBA · Canon EOS R5 · 85.0 mm · f/1.8 · 1/250 · ISO 400 · 2025-03-08"
        );
        assert!(detail.ends_with("2025-03-08"));
    }

    #[test]
    fn an_aspect_ratio_is_reduced_where_it_stays_readable_and_decimal_where_it_does_not() {
        let ratio = |width, height| {
            PinInfo {
                resolution: Some((width, height)),
                ..PinInfo::default()
            }
            .aspect_ratio()
        };
        assert_eq!(ratio(1920, 1080).as_deref(), Some("16:9"));
        assert_eq!(ratio(4032, 3024).as_deref(), Some("4:3"));
        assert_eq!(ratio(2560, 1080).as_deref(), Some("2.37:1"));
        assert_eq!(ratio(1366, 768).as_deref(), Some("1.78:1"));
    }

    #[test]
    fn hover_verbosity_levels_extend_the_caption_line() {
        let info = PinInfo {
            kind: Some("kind.image"),
            size: Some(2048),
            resolution: Some((16, 9)),
            modified: Some(std::time::UNIX_EPOCH + std::time::Duration::from_secs(86_400)),
            created: Some(std::time::UNIX_EPOCH + std::time::Duration::from_secs(1_728_000_000)),
            accessed: Some(std::time::UNIX_EPOCH + std::time::Duration::from_secs(1_728_086_400)),
            group: VerboseGroup::Picture,
            pixel_format: Some("8-bit RGBA".to_string()),
            exif: Some("Camera ISO 100".to_string()),
            extended: vec!["EXIF Lens: 50mm".to_string()],
            ..PinInfo::default()
        };

        let standard = info.detail_in_hover(HoverInfoMode::Standard);
        assert!(
            standard.starts_with("Image · 2.0 KB · 16 × 9"),
            "{standard}"
        );
        assert!(!standard.contains("8-bit"));

        let verbose = info.detail_in_hover(HoverInfoMode::Verbose);
        assert!(verbose.contains("16:9"), "{verbose}");
        assert!(verbose.contains("8-bit RGBA"), "{verbose}");
        assert!(verbose.contains("Camera ISO 100"), "{verbose}");
        assert!(verbose.contains("1970-01-02"), "{verbose}");

        let extreme = info.detail_in_hover(HoverInfoMode::ExtremelyDetailed);
        assert!(extreme.contains("Created 2024-10-04"), "{extreme}");
        assert!(extreme.contains("Accessed 2024-10-05"), "{extreme}");
        assert!(extreme.contains("EXIF Lens: 50mm"), "{extreme}");
    }

    #[test]
    fn info_panel_facts_carry_captions_where_the_chrome_bar_keeps_the_bare_values() {
        let info = PinInfo {
            kind: Some("kind.image"),
            size: Some(6_000_000),
            resolution: Some((1920, 1080)),
            ..info()
        };
        let size = metadata::human_bytes(6_000_000);
        assert_eq!(
            info.detail_items_info_panel(HoverInfoMode::Standard),
            vec![
                "Kind: Image".to_string(),
                format!("Size: {size}"),
                "Resolution: 1920 × 1080".to_string(),
            ]
        );
        assert_eq!(
            info.detail_items_hover(HoverInfoMode::Standard),
            vec!["Image".to_string(), size.clone(), "1920 × 1080".to_string()],
            "the chrome bar keeps the bare values"
        );
        let (items, detail) = info.info_panel_facts_in(HoverInfoMode::Standard);
        assert_eq!(items, info.detail_items_info_panel(HoverInfoMode::Standard));
        assert_eq!(
            detail,
            format!("Kind: Image · Size: {size} · Resolution: 1920 × 1080"),
            "the panel's Copy Details text joins the same facts the panel lists"
        );

        let film = PinInfo {
            kind: Some("kind.video"),
            size: Some(1_500_000_000),
            resolution: Some((1920, 1080)),
            duration: Some(6127.0),
            group: VerboseGroup::Video,
            video_codec: Some("H.264".to_string()),
            video_fps: Some(23.976),
            verbose_done: true,
            ..PinInfo::default()
        };
        let verbose = film.detail_items_info_panel(HoverInfoMode::Verbose);
        assert_eq!(
            film.info_panel_facts_in(HoverInfoMode::Verbose).1,
            verbose.join(" · "),
            "the whole verbose set is in the panel's Copy Details text"
        );
        for expected in [
            "Kind: Video",
            "Size: 1.4 GB",
            "Duration: 1:42:07",
            "Resolution: 1920 × 1080",
            "Aspect Ratio: 16:9",
            "Codec: H.264",
            "Frame Rate: 23.98 fps",
            "Bitrate: 2.0 Mbps",
        ] {
            assert!(
                verbose.iter().any(|item| item == expected),
                "expected `{expected}` in {verbose:?}"
            );
        }

        let modified = std::time::UNIX_EPOCH + std::time::Duration::from_secs(1_741_392_000);
        let extreme = PinInfo {
            kind: Some("kind.image"),
            size: Some(2048),
            resolution: Some((16, 9)),
            modified: Some(modified),
            created: Some(std::time::UNIX_EPOCH + std::time::Duration::from_secs(1_728_000_000)),
            accessed: Some(std::time::UNIX_EPOCH + std::time::Duration::from_secs(1_728_086_400)),
            group: VerboseGroup::Picture,
            pixel_format: Some("8-bit RGBA".to_string()),
            exif: Some("Camera ISO 100".to_string()),
            extended: vec!["EXIF Lens: 50mm".to_string()],
            ..PinInfo::default()
        };
        let detailed = extreme.detail_items_info_panel(HoverInfoMode::ExtremelyDetailed);
        for expected in [
            "Kind: Image",
            "Size: 2.0 KB",
            "Resolution: 16 × 9",
            "Aspect Ratio: 16:9",
            "Pixel Format: 8-bit RGBA",
            "EXIF: Camera ISO 100",
            "Modified: 2025-03-08",
            "Created: 2024-10-04",
            "Accessed: 2024-10-05",
            "EXIF Lens: 50mm",
        ] {
            assert!(
                detailed.iter().any(|item| item == expected),
                "expected `{expected}` in {detailed:?}"
            );
        }
    }

    #[test]
    fn a_pace_and_a_bit_rate_are_spelled_the_way_a_person_reads_them() {
        assert_eq!(fps_label(30.0), "30 fps");
        assert_eq!(fps_label(23.976), "23.98 fps");
        assert_eq!(
            bitrate_label(1_500_000_000, 6127.0).as_deref(),
            Some("2.0 Mbps")
        );
        assert_eq!(bitrate_label(1_500_000, 30.0).as_deref(), Some("400 kbps"));
        assert_eq!(bitrate_label(1_500_000_000, 0.0), None);
    }
}

#[cfg(test)]
mod capture_tests {
    use super::*;

    fn a_png_of(bytes: usize) -> Vec<u8> {
        let mut png = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
        png.extend_from_slice(&[0, 0, 0, 13]);
        png.extend_from_slice(b"IHDR");
        png.extend_from_slice(&[0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0]);
        png.resize(bytes.max(png.len()), 0);
        png
    }

    #[test]
    fn a_captured_picture_says_its_kind_and_size_and_its_verbose_facts_its_format() {
        let folder = std::env::temp_dir().join("rhp-pin-info-capture");
        let _ = std::fs::create_dir_all(&folder);
        let path = folder.join("sample.png");
        let bytes = a_png_of(2048);
        std::fs::write(&path, &bytes).expect("a written fixture");

        let info = capture_pin_info(&path, None, Some(MediaType::StaticImage), true);
        assert_eq!(
            info.detail_in(PinInfoMode::FilenameOnly),
            "",
            "the facts are given up whole in `Filename Only`"
        );
        assert_eq!(info.detail_in(PinInfoMode::Standard), "Image · 2.0 KB");
        let verbose = info.detail_in(PinInfoMode::Verbose);
        assert!(
            verbose.starts_with("Image · 2.0 KB · 8-bit RGBA"),
            "the verbose set names the picture's format: {verbose}"
        );

        // The standard set captured first and the verbose facts asked for later (the setting
        // moving under a pin already up) read the same facts.
        let mut lazy = capture_pin_info(&path, None, Some(MediaType::StaticImage), false);
        assert!(!lazy.detail_in(PinInfoMode::Verbose).contains("8-bit"));
        assert!(lazy.owes_verbose());
        lazy.capture_verbose(&path);
        assert!(!lazy.owes_verbose());
        assert_eq!(lazy.detail_in(PinInfoMode::Verbose), verbose);

        // The persistent Pin Mode Info Panel reads its facts at the hover verbosity: a verbose
        // panel captures the verbose facts even when the pin caption stays standard, and a later
        // refresh reads them for a pin captured before the panel was turned on.
        let for_panel = capture_pin_info_for_panel(
            &path,
            None,
            Some(MediaType::StaticImage),
            false,
            Some(HoverInfoMode::Verbose),
        );
        assert!(for_panel
            .detail_items_info_panel(HoverInfoMode::Verbose)
            .iter()
            .any(|item| item == "Pixel Format: 8-bit RGBA"));
        let mut lazy_panel =
            capture_pin_info_for_panel(&path, None, Some(MediaType::StaticImage), false, None);
        assert!(lazy_panel.owes_verbose());
        lazy_panel.capture_for_panel(&path, HoverInfoMode::Verbose);
        assert!(lazy_panel
            .detail_items_info_panel(HoverInfoMode::Verbose)
            .iter()
            .any(|item| item == "Pixel Format: 8-bit RGBA"));

        let _ = std::fs::remove_file(&path);
        let _ = std::fs::remove_dir(&folder);
    }
}
