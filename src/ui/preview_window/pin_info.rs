//! The facts a pinned window's caption says after the file's name.
//!
//! They are gathered **once**, when the file is taken up or swapped in, and formatted on the paint
//! of the strip from the mode the setting names now: a caption repaints with every press and every
//! frame of a film, and nothing on that road may open a file, run a probe or ask the volume for a
//! directory entry. What is kept here is the answers themselves — the size and date the hover's
//! own directory-entry read already gave, the shape the layout already measured, the length and
//! stream facts the video probe already read — and the verbose facts are the one part that may
//! cost a read of its own, taken off the paint when the mode first asks for them
//! (`capture_verbose` and `refresh_pin_info`).
//!
//! What the verbose mode adds is only ever what the file itself states and only for the kinds it
//! applies to: a film is named by its codec, pace and bit rate, a picture by its bit depth and
//! pixel format and the camera's EXIF line, and a file of any other kind stops at the facts the
//! standard mode says, plus its aspect ratio and the date it was written.

use super::*;
use crate::config::config::{HoverInfoMode, PinInfoMode, PreviewType, DEFAULT_PIN_INFO_MODE};
use crate::formats::head;
use crate::formats::metadata;

/// How a pin's caption may grow past the standard set of facts: nothing more, a film's stream
/// facts, or a picture's bit depth and EXIF line.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
enum VerboseGroup {
    #[default]
    None,
    Video,
    Picture,
}

/// What a pin knows about the file on screen, as the caption's facts are formatted from.
#[derive(Clone, Default)]
pub(super) struct PinInfo {
    /// The `Preview Types` category the file belongs to, as a `kind.*` key.
    kind: Option<&'static str>,
    size: Option<u64>,
    /// The file's own shape in pixels: a picture's oriented size, a film's frame, a document's or
    /// drawing's declared extent where the layout already measured one.
    resolution: Option<(u32, u32)>,
    /// A film's length in seconds, where its probe read one.
    duration: Option<f64>,
    modified: Option<SystemTime>,
    /// The file's creation and last-access times, shown only by the hover's extremely
    /// detailed verbosity.
    created: Option<SystemTime>,
    accessed: Option<SystemTime>,
    /// What kind of verbose facts this file can carry (see `VerboseGroup`).
    group: VerboseGroup,
    video_codec: Option<String>,
    video_fps: Option<f64>,
    pixel_format: Option<String>,
    exif: Option<String>,
    /// The metadata rows the hover's `More Verbose` verbosity lists after the verbose facts.
    extended: Vec<String>,
    /// Whether the verbose facts have been read for this pin (or found not to be there).
    verbose_done: bool,
    /// Whether the `More Verbose` metadata rows have been read for this pin.
    extended_done: bool,
}

/// The facts for a file about to be shown in a pin: `hover` is the hover facts the file was
/// resolved with where a caller has them, `kind` the media the pin is showing it as, and `verbose`
/// whether the mode in force asks for the verbose facts now.
#[cfg_attr(not(test), allow(dead_code))]
pub(super) fn capture_pin_info(
    path: &Path,
    hover: Option<&HoverFacts>,
    kind: Option<MediaType>,
    verbose: bool,
) -> PinInfo {
    capture_pin_info_for_panel(path, hover, kind, verbose, None)
}

/// The facts for a file about to be shown in a pin, also preparing what a persistent `Info Panel`
/// asks for under `panel`: the hover verbosity's verbose facts and the `More Verbose` metadata
/// rows are read here when either is asked for, so the panel never opens the file on its paint.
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

/// The facts for a hovered file's chrome bar, captured when the hover begins against the
/// verbosity the configuration names (see `HoverInfoMode`). `hover` is the hover's own facts;
/// `mode` decides which extra facts (verbose stream/metadata and the extended rows) are read now
/// rather than on the paint of the bar.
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

/// The mode the setting names now, read once for a paint or a capture.
pub(super) fn current_pin_info_mode() -> PinInfoMode {
    CONFIG
        .lock()
        .map(|config| config.pin_info_mode)
        .unwrap_or(DEFAULT_PIN_INFO_MODE)
}

/// Whether the mode in force asks for the verbose facts at capture.
pub(super) fn verbose_mode_wanted() -> bool {
    current_pin_info_mode() == PinInfoMode::Verbose
}

/// The hover `Info Panel` verbosity that the persistent panel in Pin Mode shows, or `None` when
/// no panel is to be drawn there.
pub(super) fn current_pin_info_panel_mode() -> Option<HoverInfoMode> {
    let config = CONFIG.lock().ok()?;
    (config.hover_info_panel_persist_in_pin_mode && config.hover_chrome_bar.is_info_panel())
        .then_some(config.hover_info_mode)
}

/// The `kind.*` key the tray's `Preview Types` submenu names a category by, which is what a
/// caption's leading fact says the file is.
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

fn hover_verbose_group(kind: Option<PreviewType>) -> VerboseGroup {
    match kind {
        Some(PreviewType::Videos) => VerboseGroup::Video,
        Some(PreviewType::Images | PreviewType::Design) => VerboseGroup::Picture,
        _ => VerboseGroup::None,
    }
}

/// The file's own shape in pixels, from where the layout already measured it or the video probe
/// already answered it — never by measuring here.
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

/// The same answer for a hover preview, whose kind is the router's `PreviewType` rather than
/// the `MediaType` a pin holds.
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
    /// Read the verbose facts for the file at `path`, once: a film's codec and pace from the probe
    /// beside the geometry, a picture's pixel format and EXIF line from the compact facts the
    /// metadata read keeps. Called at capture where the verbose mode is already in force, and by
    /// `refresh_pin_info` where the mode moves to verbose under a pin already up.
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

    /// Read the metadata rows the hover's `More Verbose` verbosity says after the verbose
    /// facts, for the families the configuration has enabled.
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

    /// Whether the verbose facts for this pin have not been read yet, and the path and kind are
    /// what they would be read from.
    pub(super) fn owes_verbose(&self) -> bool {
        !self.verbose_done && self.group != VerboseGroup::None
    }

    /// Whether the `More Verbose` metadata rows have not been read yet.
    pub(super) fn owes_extended(&self) -> bool {
        !self.extended_done
    }

    /// Read what the persisted `Info Panel` needs for `mode`, once per kind of fact.
    pub(super) fn capture_for_panel(&mut self, path: &Path, mode: HoverInfoMode) {
        if mode != HoverInfoMode::Standard {
            self.capture_verbose(path);
        }
        if mode == HoverInfoMode::ExtremelyDetailed {
            self.capture_extended(path);
        }
    }

    /// What the caption says after the file's name under `mode`, in the order a person reads it:
    /// what the file is, how large it is, a film's length, its own shape, and — in verbose mode
    /// only — its aspect ratio, what its stream is in, a picture's samples, the camera's EXIF line
    /// and the date the file was written, always last.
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

    /// The individual facts the hover chrome bar says after the file's name under `mode`
    /// (see `HoverInfoMode`): the standard facts, the verbose facts, or those plus the file's
    /// creation and access dates and the metadata rows of every enabled family.
    ///
    /// One fact per entry, which is what lets the single line and the chrome bar join the same
    /// entries with ` · `.
    pub(super) fn detail_items_hover(&self, mode: HoverInfoMode) -> Vec<String> {
        self.hover_facts(mode, false)
    }

    /// The individual facts the `Info Panel` says after the file's name under `mode`, each
    /// captioned with what it is: `Kind: Image`, `Size: 6.0 MB`, `Resolution: 1920 × 1080`.
    /// The captions belong to the panel alone; the chrome bar keeps the bare values.
    pub(super) fn detail_items_info_panel(&self, mode: HoverInfoMode) -> Vec<String> {
        self.hover_facts(mode, true)
    }

    /// The persistent `Info Panel`'s captioned facts under `mode` and the one-line details string
    /// they join into: the panel's single-line form and its `Copy Details` command both write
    /// this same string, and it is the whole of the file's facts whatever the panel's width clips.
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

    /// What the hover chrome bar or single-line footer says after the file's name under `mode`
    /// (see `HoverInfoMode`): the facts of `detail_items_hover` joined with ` · `.
    pub(super) fn detail_in_hover(&self, mode: HoverInfoMode) -> String {
        self.detail_items_hover(mode).join(" · ")
    }

    /// The picture's or film's shape as a ratio a person reads: `16:9`, `4:3`, and the decimal
    /// spelling where the reduced terms are too large to be useful — `2.37:1` for an ultrawide.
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

/// How long a film plays, in the caption's own clock: `9:22`, and `1:02:03` past an hour.
fn clock_label(seconds: f64) -> String {
    let total = seconds.max(0.0).round() as u64;
    let (hours, minutes, seconds) = (total / 3600, (total % 3600) / 60, total % 60);
    if hours > 0 {
        format!("{hours}:{minutes:02}:{seconds:02}")
    } else {
        format!("{minutes}:{seconds:02}")
    }
}

/// A pace as a person reads it: a whole number of frames where the rate is one, and two decimals
/// where it is not — `30 fps`, `23.98 fps`.
fn fps_label(fps: f64) -> String {
    let rounded = fps.round();
    if (fps - rounded).abs() < 0.005 {
        format!("{rounded:.0} fps")
    } else {
        format!("{fps:.2} fps")
    }
}

/// The average bit rate the file's own size and length name: `8.2 Mbps`, or kilobits where the
/// whole file is under a megabit a second. A file whose length is unknown has no rate to state.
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

/// Read the verbose facts for the pin on screen where its mode now asks for them and they have
/// not been read: called on the loop when a configuration change lands, off the paint of the
/// strip, so a caption whose mode was just moved to `Verbose` says the verbose facts on its next
/// repaint rather than only after its file is shown again.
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
