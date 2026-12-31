//! Preview data shapes shared by the preview window: `MediaType` (gate/road classification),
//! `ImageFrame` and streaming-animation state, pinned text-page/find-bar state, probed video and
//! subtitle geometry, and animation pacing helpers.

use super::*;

/// Retained-frames budget for one animation, UNIT: bytes.
/// Default `MediaData::retained_room()` for non-pinned (hover) runs; pinned animations instead use
/// `animated_webp_budget_bytes() - pin_index::held_bytes()` (`media_data.rs::retained_room`).
/// Startup fills and JXL whole-file decode over this -> `None` -> still path (`animated.rs`); HEIF
/// uses its own `heif_sequence::RETAINED_BYTES`; streaming GIF/APNG/WebP runs over their room
/// release played frames behind the playhead and replay on wrap (`release_played_frames`).
pub(super) const ANIMATION_RETAINED_BYTES: usize = 128 * 1024 * 1024;
/// Max frames a streaming animation decoder (GIF/APNG/WebP) may keep queued ahead of playback
/// before blocking, UNIT: frames (`animated.rs::await_frame_queue_room`).
pub(super) const ANIMATION_QUEUE_FRAMES: usize = 6;
/// Played frames held behind the playhead that trigger a release, UNIT: bytes. Non-starved path
/// only: a starved playhead releases regardless of this threshold. Releasing in blocks keeps the
/// sliding window from moving per frame (`media_data.rs::release_played_frames`).
pub(super) const ANIMATION_RELEASE_BYTES: usize = 16 * 1024 * 1024;
/// Frame-delay floor for animations, UNIT: ms (16 = ~60 fps). A zero hold (authored 0 or zero
/// timebase) would advance one frame per message-pump iteration and spin the render loop on an
/// unchanging picture. INVARIANT: kept in sync with `src/formats/animation_frames.rs::FRAME_DELAY_FLOOR_MS`
/// (16, not compile-linked).
pub(super) const MIN_ANIMATION_FRAME_DELAY_MS: u32 = 16;
/// Frames the streaming startup fill decodes before the preview opens.
///
/// Two: the first frame is what the preview opens on, and a larger startup buffer delays first
/// paint. `animated.rs` pins this value with a compile-time assert because the three streaming
/// startup fills assume EOF leaves at most one frame (see their `reached_end` handling); raise it
/// there first. Handover only decides when the preview opens, not how much plays: the decoder
/// keeps filling the queue ahead of playback.
pub(super) const ANIMATION_STARTUP_FRAMES: usize = 2;
/// UNIT: ms. Cap on the streaming spinner overlay: shown only while streaming, at most one frame
/// held, and within this elapsed time since `loading_start`
/// (`media_data.rs::should_draw_streaming_overlay`).
pub(super) const STREAMING_SPINNER_MAX_MS: u64 = 1500;
pub(crate) use crate::app::seam::PreviewMessage;

/// Kind of loaded preview media; drives gate mapping (`kind`), drawing road (`is_engine`,
/// `draws_in_a_window_of_its_own`, `is_painted`, `is_native_video`), bubble art/mark and relayout rules.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum MediaType {
    StaticImage,
    /// A `.dds` texture: still picture decoded by this app and drawn by this window like any other.
    /// Own kind only for its backdrop: DDS alpha is often a mask, height or unfilled channel rather
    /// than transparency, so it is drawn over `dds_background` (tray `Background` submenu), not
    /// `image_background` (`src/readers/dds_image.rs`, `DEFAULT_DDS_BACKGROUND`).
    Dds,
    /// SVG document, or an engine-drawn HTML page (`html_is_engine_drawn`), drawn by WebView2 in a
    /// window of its own. This side holds no frame: the loader returns the kind with an empty
    /// `frames` (`media_data.rs::engine_svg_media`), and the install path hands the hover over to
    /// the engine. Own kind rather than `StaticImage` because the engine composites the page over
    /// its own backdrop (`vector_background` / `html_background` in the tray `Background` submenu).
    EngineSvg,
    /// Font specimen drawn by WebView2 in a window of its own; same no-frame shape as `EngineSvg`
    /// (`media_data.rs::engine_font_media`). Coverage-checked specimen lines and TTC face selection
    /// come from `src/readers/font_preview.rs`; backdrop is `font_background` (a page of its own).
    EngineFont,
    AnimatedGif,
    AnimatedApng,
    AnimatedWebP,
    /// AVIF/HEIF image sequence decoded whole through Media Foundation (`IMFSourceReader`) into a
    /// frame list (`src/readers/heif_sequence.rs`); no streaming queue. Bounded by
    /// `heif_sequence::RETAINED_BYTES` (64 MiB) and `MAX_FRAMES`; failure -> still path.
    AnimatedHeif,
    /// Animated JPEG XL decoded whole by `jxl-oxide` (`src/readers/jxl_image.rs::Animation`); no queue,
    /// bounded by `ANIMATION_RETAINED_BYTES` (over budget -> still path).
    AnimatedJxl,
    /// Video played by an external player (`mpv` or `ffplay`): the player's own window is the
    /// preview while up. Assigned for `VideoRoute::{Mpv, Ffplay}` (`load.rs::load_video_thumbnail`).
    Video,
    /// Video decoded by the Windows media engine and drawn into this window's own surface
    /// (`VideoRoute::MediaEngine`; chosen by engine choice/size rule, not only when FFmpeg is
    /// absent — see `video_hw.rs::resolve_video_engine`, `src/readers/video_player.rs`). Separate
    /// from `Video` because `render_layered_preview_at` draws this kind's frames while `Video`'s
    /// picture is the player's window.
    NativeVideo,
    /// A sound: card painted into this window's frame like an archive page
    /// (`src/text/audio_preview.rs`), audio played by the Windows media engine or `ffplay`
    /// (`src/readers/audio_track.rs`). Nothing of the player is drawn; own kind because the card is
    /// a painted frame with a live clock/bar, not a video without frames.
    Audio,
    /// A PDF page: page-one raster drawn by this app in Preview Mode, Chromium's viewer in a Full
    /// Mode pin (`pin_lifecycle.rs::the_pinned_document_is_full`). Shares the `Ebook` gate; not
    /// wheel-zoomable (see `is_zoomable_picture`).
    Pdf,
    Text,
    Archive,
    /// Archive listed by an installed PeaZip (cab, iso, disk image, Linux package, single-stream
    /// `.gz`/`.zst`), drawn as the same listing page as an in-app archive
    /// (`load.rs::load_archive_preview`). Own kind for routing/rendering
    /// (`Content::Kind(PreviewType::Peazip)`), NOT for a separate gate: `PreviewType::Peazip`
    /// shares `archive_preview_enabled` with `Archives` (no own tray row; see
    /// `src/config/config/setting_types.rs::PreviewType::enabled_in`, `src/formats/peazip_formats.rs`,
    /// `src/engines/peazip_render.rs`).
    Peazip,
    Office,
    /// Design document previewed from the format's merged/flattened picture (PSD merged image, or
    /// the flattened document a project container holds beside its layers), drawn into this
    /// window's frame. Own gate (`design_preview_enabled`) and backdrop (`design_background`), so
    /// it cannot share `StaticImage` (see `load.rs::load_design_preview`).
    Design,
    /// Vector drawing: Windows metafiles (EMF/WMF) and an EPS file's embedded preview
    /// (`src/readers/eps_image.rs`), drawn into this window's frame (SVG arrives as `EngineSvg`).
    /// Metafile records replay at the target box (sharp at any size); an EPS TIFF preview is
    /// resampled like a picture (`load.rs::load_vector_preview`). Own gate (`vector_preview_enabled`)
    /// and backdrop (`vector_background`).
    Vector,
    /// Document drawn by an installed LibreOffice renderer (CorelDRAW above all, plus formats with
    /// no in-app reader): comes back as a page rendered at whatever box is asked. Engine half of
    /// `Document`, shares `document_preview_enabled`; see `src/formats/libre_formats.rs`,
    /// `src/engines/libreoffice_render.rs`.
    Libre,
    /// Picture developed by an installed ImageMagick (camera raw and other formats no in-app reader
    /// decodes): output PNG is drawn like any other picture, with picture backdrop/scale. Engine
    /// half of `Images`, shares `image_preview_enabled`; see `src/formats/magick_formats.rs`,
    /// `src/engines/imagemagick_render.rs`.
    Magick,
    /// Book converted by an installed Calibre (Kindle/Mobipocket, EPUB, FB2, scanned books, etc.)
    /// into a PDF, drawn as a PDF page at the book's display share and cached in
    /// `src/engines/document_cache.rs`. Own kind rather than `Pdf` because the conversion
    /// road/cache differs, NOT for a separate gate: it is the engine half of `Ebook` and shares
    /// `ebook_preview_enabled` (no own tray row; see `src/formats/calibre_formats.rs`,
    /// `src/engines/calibre_render.rs`).
    Calibre,
    /// First plate of a comic container (`.cbz`, `.cbr`, `.cbc`): decoded like a picture, then drawn
    /// like a page at the book's display share by this window (no engine wait). Shares the `Ebook`
    /// gate with `Pdf`/`Calibre`; see `src/formats/ebook_formats.rs`, `src/readers/comic_preview.rs`.
    Comic,
    /// Model drawn by an installed f3d (mesh, CAD exchange, point cloud, scientific dataset). The
    /// picture is always f3d's window — in place for a hover, through a host thumbnail for a pin
    /// (`src/ui/preview_window/f3d_player.rs`); this app draws only the box behind it. Own kind and
    /// own gate (`f3d_preview_enabled`, `PreviewType::Models`).
    Model,
    /// A file the pin was shown and its player could not draw: the cross
    /// `pin_chrome::paint_failure_mark` paints (`pin_walk.rs::unplayable_media`). Own kind, not
    /// `StaticImage`, because: `pin_media_is_alive` reads it as present (a held frame nothing
    /// external can take away); it must stay distinct from a never-previewable file (whose pin
    /// keeps its previous media); and keying on `StaticImage` would subject the cross to image
    /// gates, animation handling and image-cache keys.
    Unplayable,
    Loading,
}

impl MediaType {
    /// Preview gate (`PreviewType`) this media maps to; `None` for `Loading`/`Unplayable` (no
    /// gate). Engine halves (`Peazip`, `Libre`, `Magick`, `Calibre`) map to their own `PreviewType`
    /// variants, which share their base kind's gate (`src/config/config/setting_types.rs::PreviewType::enabled_in`).
    pub(super) fn kind(&self) -> Option<PreviewType> {
        match self {
            Self::StaticImage
            | Self::AnimatedGif
            | Self::AnimatedApng
            | Self::AnimatedWebP
            | Self::AnimatedHeif
            | Self::AnimatedJxl => Some(PreviewType::Images),
            // DDS is in the image list and uses the Images gate.
            Self::Dds => Some(PreviewType::Images),
            Self::EngineSvg => Some(PreviewType::Vector),
            Self::EngineFont => Some(PreviewType::Fonts),
            Self::Video | Self::NativeVideo => Some(PreviewType::Videos),
            // Own gate: Audio (`PreviewType::Audio`), not Videos.
            Self::Audio => Some(PreviewType::Audio),
            Self::Text => Some(PreviewType::Text),
            Self::Pdf => Some(PreviewType::Ebook),
            Self::Archive => Some(PreviewType::Archives),
            // Gated with Archives: `PreviewType::Peazip` shares `archive_preview_enabled`.
            Self::Peazip => Some(PreviewType::Peazip),
            Self::Office => Some(PreviewType::Document),
            // Own gate `Design` (`design_preview_enabled`): merged picture, but a switch apart from Images.
            Self::Design => Some(PreviewType::Design),
            // Engine half of Document: `Libre` shares `document_preview_enabled`.
            Self::Libre => Some(PreviewType::Libre),
            // Engine half of Images: `Magick` shares `image_preview_enabled`.
            Self::Magick => Some(PreviewType::Magick),
            // Engine half of Ebook: `Calibre` shares `ebook_preview_enabled`.
            Self::Calibre => Some(PreviewType::Calibre),
            // Comic page read in-app (no engine): shares the Ebook gate with `Pdf`.
            Self::Comic => Some(PreviewType::Ebook),
            Self::Vector => Some(PreviewType::Vector),
            // Own gate `Models` (`f3d_preview_enabled`); nothing else opens a model.
            Self::Model => Some(PreviewType::Models),
            // No gate: the failure cross is this app's own state, not a gated preview kind; a
            // standing pin must not vanish when the user switches a kind off.
            Self::Unplayable => None,
            Self::Loading => None,
        }
    }

    /// Whether this is the spinner standing in for a preview not yet loaded (`MediaType::Loading`).
    pub(super) fn is_loading(&self) -> bool {
        matches!(self, Self::Loading)
    }

    /// Whether the engine draws this rather than this app holding a frame: `EngineSvg` (SVG or
    /// engine-drawn HTML) or `EngineFont` (specimen). Preview/paint/raise callers ask this before
    /// reaching for a frame or a page window, e.g. `src/ui/preview_window/event_loop.rs`,
    /// `src/ui/preview_window/paint.rs::render_layered_preview_at`,
    /// `src/ui/preview_window/pin_chrome_layout.rs`, `src/ui/preview_window/pin_install.rs`,
    /// `src/ui/preview_window/pin_lifecycle.rs::the_pins_page_is_on_the_screen`,
    /// `src/ui/preview_window/pin_taskbar_mirror.rs`, and
    /// `MediaType::draws_in_a_window_of_its_own` in this file.
    pub(super) fn is_engine(&self) -> bool {
        matches!(self, Self::EngineSvg | Self::EngineFont)
    }

    /// Whether the Windows media engine decodes this video and this window draws its frames
    /// (`VideoRoute::MediaEngine`, `src/readers/video_player.rs`); the tick asks this before pulling
    /// a frame (`src/ui/preview_window/tick.rs`).
    pub(super) fn is_native_video(&self) -> bool {
        matches!(self, Self::NativeVideo)
    }

    /// Whether the picture filling the band is another window's (a player's, f3d's or the engine's)
    /// rather than a frame this app draws in the band.
    ///
    /// XREF: `src/ui/preview_window/pin_taskbar_mirror.rs::mirror_source` (the only production
    /// caller) uses it to choose the mirror-source HWND: engine `document` window vs `player` window.
    ///
    /// `Video`: the player's window over the preview, UNLESS the pin stands in a window of its own
    /// (`pin_lifecycle.rs::pin_is_its_own_window`) AND the live route (`video_hw.rs::video_route`)
    /// is `Mpv` or `Ffplay` — then the film is shown through the pin's film host
    /// (`pin_film_host.rs::the_film_is_shown_in_a_host`), not a desktop window. Route is read live
    /// because an engine-row change under a standing pin is not re-taken up.
    /// `Model`: always true (f3d's window: in-place hover or host thumbnail; `f3d_player.rs`).
    /// Engine kinds (`is_engine`): true. Everything else: false.
    pub(super) fn draws_in_a_window_of_its_own(&self, path: &Path) -> bool {
        match self {
            Self::Video => {
                !(pin_is_its_own_window()
                    && matches!(video_route(path), VideoRoute::Mpv | VideoRoute::Ffplay))
            }
            // Model: f3d window on every road (hover in place, pin via host thumbnail).
            Self::Model => true,
            // SVG/HTML/font specimen: WebView2 window.
            _ => self.is_engine(),
        }
    }

    /// Whether this kind plays frame by frame: GIF, APNG, WebP, HEIF/AVIF, animated JXL.
    /// GIF/APNG/WebP stream via `StreamedFrames` (decoder thread + bounded queue); HEIF and JXL
    /// decode whole into `MediaData::frames`. Relayout asks this: a decode restarts at frame 0, so
    /// re-decoding over a playing animation restarts it (see `relayout_pinned_media`,
    /// `PinRelayoutRoad::Zoom`).
    pub(super) fn is_animation(&self) -> bool {
        matches!(
            self,
            Self::AnimatedGif
                | Self::AnimatedApng
                | Self::AnimatedWebP
                | Self::AnimatedHeif
                | Self::AnimatedJxl
        )
    }

    /// Whether this is a sound (`MediaType::Audio`): its painted card is the one painted preview
    /// whose frame keeps changing while on screen — clock and bar are repainted from the running
    /// player (`src/ui/preview_window/media_data.rs::refresh_audio_card`).
    pub(super) fn is_audio(&self) -> bool {
        matches!(self, Self::Audio)
    }

    /// Whether the rendered frame bakes in theme colours/fonts (`Text | Archive | Peazip | Audio`),
    /// so a theme/Refresh switch must rebuild it from the show record rather than recomposite
    /// shared pixels (`media_data.rs::current_media_is_painted`, `event_loop.rs` Refresh arm).
    pub(super) fn is_painted(&self) -> bool {
        matches!(
            self,
            Self::Text | Self::Archive | Self::Peazip | Self::Audio
        )
    }

    /// Whether the kind's held frame is a picture a collapsed pin's round bubble can show (cut to a
    /// circle, `pin_bubble.rs::bubble_art`). `Text`, `Archive`, `Peazip` and `Audio` are text
    /// layouts that read as a grey smear at bubble size, so they show `bubble_mark` instead.
    /// `Unplayable` is included so a failed file's cross shows as the picture.
    pub(super) fn has_bubble_picture(&self) -> bool {
        matches!(
            self,
            Self::StaticImage
                | Self::AnimatedGif
                | Self::AnimatedApng
                | Self::AnimatedWebP
                | Self::AnimatedHeif
                | Self::AnimatedJxl
                | Self::Dds
                | Self::Design
                | Self::Vector
                | Self::Magick
                | Self::Pdf
                | Self::Comic
                | Self::Office
                | Self::Libre
                | Self::Calibre
                // Cross is a frame like any other: the bubble shows the failure, not a generic mark.
                | Self::Unplayable
        )
    }

    /// Whether a pinned window of this kind gets a `PinZoom` view (`pin_install.rs` take-up) and
    /// can be wheel-zoomed.
    ///
    /// Covers still pictures, `Dds`, the five animation kinds, `Design`, `Vector`, `Magick`, and the
    /// rasterized page kinds `Comic`, `Office`, `Libre`, `Calibre`. A zoom past the held frame's box
    /// re-rasterizes at the picture's size (`PinRelayoutRoad::Zoom`, `box_is_covered`) — except an
    /// animation, which never re-decodes on zoom and is stretched into the zoomed box instead
    /// (`pin_install.rs::relayout_pinned_media`).
    ///
    /// `Pdf` is deliberately excluded: in Full Mode the pinned band is Chromium's viewer
    /// (`src/engines/pdf_viewer.rs`), whose wheel does its own scroll/Ctrl-zoom, and a Preview Mode
    /// PDF pin keeps the single page-one raster; either way `pin.zoom` stays `None`, so
    /// `PIN_ZOOM_REGION` never covers a PDF band and notches over a viewer are posted to Chromium
    /// (`src/shell/wheel_input.rs::wheel_hook_proc`; `ARCHITECTURE.md` "The two PDF roads").
    /// `Video`/`NativeVideo` are excluded too: films follow their box through the host/player
    /// (`relayout_pinned_media`), so there is no zoom view. Layout kinds (text, archives, audio
    /// card, engine pages, models) are not pictures.
    pub(super) fn is_zoomable_picture(&self) -> bool {
        matches!(
            self,
            Self::StaticImage
                | Self::Dds
                | Self::AnimatedGif
                | Self::AnimatedApng
                | Self::AnimatedWebP
                | Self::AnimatedHeif
                | Self::AnimatedJxl
                | Self::Design
                | Self::Vector
                | Self::Magick
                | Self::Comic
                | Self::Office
                | Self::Libre
                | Self::Calibre
        )
    }

    /// Mark a bubble shows when no art is drawn (and, for Play/Pause, over art too; see
    /// `src/text/pin_chrome/bubble.rs::BubbleMark`). `playing` is read per paint
    /// (`pin_bubble.rs::bubble_is_playing`): `Video`/`NativeVideo`/`Audio` -> Play/Pause;
    /// `Text`/`Archive`/`Peazip` -> Page; others -> Picture.
    pub(super) fn bubble_mark(&self, playing: bool) -> pin_chrome::BubbleMark {
        match self {
            Self::Video | Self::NativeVideo | Self::Audio => {
                if playing {
                    pin_chrome::BubbleMark::Play
                } else {
                    pin_chrome::BubbleMark::Pause
                }
            }
            Self::Text | Self::Archive | Self::Peazip => pin_chrome::BubbleMark::Page,
            _ => pin_chrome::BubbleMark::Picture,
        }
    }
}

/// One decoded frame. `UNIT`/`CONTRACT`: `pixels` is straight-alpha (non-premultiplied) BGRA,
/// top-down, `width * height * 4` bytes; `compose_preview_row` premultiplies into the band
/// (`src/ui/preview_window/pixels.rs`).
#[derive(Clone)]
pub(super) struct ImageFrame {
    pub(super) pixels: Vec<u8>,
    pub(super) width: u32,
    pub(super) height: u32,
    pub(super) delay_ms: u32, // UNIT: ms hold before next frame (animations); 0 for stills.
    /// 0-based index of this frame in its file: the place a playing picture's playhead lives in.
    /// Frames in hand can omit released frames or start part-way through the file, so list index
    /// != file index (`release_played_frames`, `MediaData::current_frame_of_file`,
    /// `keep_animation_place`). Always `0` for non-playing kinds (picture, page, card, thumb).
    pub(super) file_index: usize,
    /// True iff every pixel has alpha 255, allowing a repaint to copy the frame instead of
    /// blending per pixel (`compose_preview_pixels_into`; display-sized video/animation savings).
    ///
    /// CONTRACT: computed at frame creation (`ImageFrame::new`/`set_pixels`); `false` is always
    /// safe, `true` must be proven. The only producer forcing `true` without a scan is the native
    /// video path, which writes alpha 255 for every pixel
    /// (`media_data.rs::take_native_video_frame`, `video_player::copy_locked`/`copy_row_opaque`).
    pub(super) opaque: bool,
}

impl ImageFrame {
    /// Build a frame from `pixels`, computing `opaque` in one scan here (off the paint thread) so
    /// repaints never re-scan (see `ImageFrame::opaque`).
    pub(super) fn new(pixels: Vec<u8>, width: u32, height: u32, delay_ms: u32) -> Self {
        let opaque = pixels_are_opaque(&pixels);

        Self {
            pixels,
            width,
            height,
            delay_ms,
            file_index: 0,
            opaque,
        }
    }

    /// Replace `pixels` and recompute `opaque`.
    pub(super) fn set_pixels(&mut self, pixels: Vec<u8>) {
        self.opaque = pixels_are_opaque(&pixels);
        self.pixels = pixels;
    }
}

/// Whether every 4-byte pixel has alpha 255 (trailing <4 bytes ignored); the `opaque` test for
/// `ImageFrame`. Full scan: call at frame creation, never per repaint.
pub(super) fn pixels_are_opaque(pixels: &[u8]) -> bool {
    pixels
        .as_chunks::<4>()
        .0
        .iter()
        .all(|pixel| pixel[3] == 255)
}

/// Shared state of a streaming animation decoder (GIF/APNG/WebP; `src/ui/preview_window/animated.rs`):
/// the decoder appends to `queue`, the player drains it.
/// INVARIANT: the decoder's end-of-pass decision and `MediaData::release_played_frames` both
/// settle under this one mutex, so a release cannot pass a pass end; otherwise the player could
/// hold the last frame of an animation whose decoder is already gone. A pass ending with nothing
/// given back sets `decoded` (run holds the whole file, loops from memory); a pass ending after
/// frames were given back (`released`, sticky) replays from frame 0.
pub(super) struct StreamedFrames {
    pub(super) queue: VecDeque<ImageFrame>,
    /// Sticky: the player gave back played frames (`release_played_frames`); playback then follows
    /// the decoder's replay queue instead of looping from memory.
    pub(super) released: bool,
    /// True once a pass ended with nothing given back and the run holds the whole file, so it can
    /// loop from memory. INVARIANT: nothing is released after this (or after `finished`); a dropped
    /// frame could never be decoded again (`release_played_frames` early return).
    pub(super) decoded: bool,
    /// True once the decoder thread has exited (EOF pass, cancel, error or caught panic; set by
    /// `animated.rs::FrameStreamFinished` drop guard); waiting players stop waiting for frames
    /// (`MediaData::stream_has_finished`). Distinct from `decoded` and `all_frames_loaded`: a
    /// cancelled head pass can leave only the file's tail, which has no index-0 frame to wrap to
    /// (`MediaData::frame_of_file_start`).
    pub(super) finished: bool,
    /// Total frame count once a non-cancelled pass reached the file's end; `None` until then and
    /// for cancelled/failed passes (their count would be a fragment's). Read by
    /// `MediaData::known_frame_count` so a run already holding every place can wrap before the
    /// head pass finishes sharpening it (`has_all_file_frames`).
    pub(super) total_frames: Option<usize>,
}

/// Mutable page state of a pinned text preview (`load.rs::painted_text_media`, created only when
/// `options.full_mode`): scroll position, selection/caret, find bar and hit-test geometry. A
/// full-mode page keeps one even when it fits its box (selection needs a home); without full mode
/// there is no state — nothing scrolls or selects and the hover dismisses like any other kind.
pub(super) struct TextPreviewState {
    pub(super) path: PathBuf,
    pub(super) options: TextPreviewOptions,
    pub(super) dpi: u32,
    /// Full pixel height of the display this page was drawn for; glyph size is a share of this
    /// height, not of `dpi`, and re-layout keeps it (`TextMetrics::for_screen_height`).
    pub(super) screen_height: u32,
    pub(super) width: u32,
    pub(super) height: u32,
    /// First document line shown, and how many lines the frame holds.
    pub(super) first_line: usize,
    pub(super) visible_lines: usize,
    /// Document lines the preview can reach; the range the scrollbar maps and drags in.
    pub(super) scrollable_lines: usize,
    /// Scrollbar geometry painted into the frame, kept for drag hit-testing
    /// (`src/ui/preview_window/pointer.rs::text_scroll_drag_target`).
    pub(super) scrollbar: Option<text_preview::ScrollBar>,
    /// Whether the pointer is dragging the scrollbar thumb
    /// (`src/ui/preview_window/pointer.rs::is_text_scroll_dragging`).
    pub(super) dragging: bool,
    /// Painted rows (`text_preview::FrameLine`); each carries `source` = `(document line, char
    /// offset)` for the row's start, mapping a frame point back to a document place
    /// (`text_preview::position_in`, `word_in`, `line_in`).
    pub(super) lines: Vec<text_preview::FrameLine>,
    /// Page selection in document coordinates, and whether a drag is extending it.
    pub(super) selection: Option<text_preview::Selection>,
    pub(super) selecting: bool,
    /// Whether the page has keyboard focus: only then is the caret drawn and are caret keys
    /// answered. Starts `false`; a press in the page body sets it (`begin_text_selection`), a
    /// press on the pin caption clears it (`text_caret::unfocus_page`); nothing else touches it,
    /// and focus loss keeps caret/selection (`text_caret::page_has_focus`).
    pub(super) focused: bool,
    /// Caret position, or `None` until a key or press places one (a fresh page draws no caret).
    /// `caret_goal` is the column a vertical move aims at: `Some` only across a run of vertical
    /// moves, dropped (`None`) by any non-vertical move (`text_preview::moved`,
    /// `text_preview::Motion::is_vertical`).
    pub(super) caret: Option<text_preview::Place>,
    pub(super) caret_goal: Option<usize>,
    /// Caret blink phase; solid after any move/press/selection, and only a phase flip requests a
    /// repaint (`text_find_field::CaretBlink`, `text_caret::the_caret_turned`).
    pub(super) caret_blink: text_find_field::CaretBlink,
    /// Caret moves queued by the window procedure in arrival order for the tick
    /// (`text_caret::settle`): a window procedure may not read or paint the document.
    pub(super) pending_caret: Vec<text_caret::CaretMove>,
    /// Word taken by a double press while its drag runs: the drag grows by whole runs
    /// (`text_preview::extend_word_selection`) while set, by characters otherwise
    /// (`begin_text_selection`).
    pub(super) word_drag: Option<text_preview::Selection>,
    /// `(time, point, count)` of the last press on the page: press 1 = caret at point, 2 = word
    /// under it, 3+ = whole line; a press outside double-click time/box restarts at 1
    /// (`begin_text_selection`).
    pub(super) click_run: Option<(Instant, (i32, i32), u8)>,
    /// Last pointer point, in frame coordinates, while a selection drag runs; a drag carried past
    /// the box edges scrolls and extends toward the edge
    /// (`src/ui/preview_window/pointer.rs::text_drag_step`).
    pub(super) drag_pointer: Option<(i32, i32)>,
    /// Find bar state over the page (`FindState`, `text_find.rs`).
    pub(super) find: FindState,
}

/// State of a pinned page's find bar: open flag, query field, switches, matches and edits queued
/// for the tick (`src/ui/preview_window/text_find.rs`).
///
/// The query outlives the bar (`Close` keeps it; reopening comes back at it), except `Esc` on a
/// non-empty query empties it first and a second `Esc` closes. Matches do not outlive the bar:
/// close clears `matches`/`current`, and reopening queues `SearchAgain` (`text_find::settle`).
#[derive(Default)]
pub(super) struct FindState {
    /// Whether the bar is up and owns the keyboard (the keyboard hook stands down while it is).
    pub(super) open: bool,
    /// Query field: text, caret, selection and undo/redo (`text_find_field::Field`).
    pub(super) field: text_find_field::Field,
    /// Whether the search is case-sensitive; defaults `false`, persists across close/reopen.
    pub(super) case_sensitive: bool,
    /// Whether the search matches whole words only; defaults `false`, persists across close/reopen.
    pub(super) whole_word: bool,
    /// Every match of the query in document order; `current` indexes into `matches` and is `None`
    /// when the query is empty or matches nothing.
    pub(super) matches: Vec<text_preview::Selection>,
    pub(super) current: Option<usize>,
    /// `FindEdit`s queued in arrival order by the window procedure/press for the tick to apply
    /// (`text_find::settle`): a window procedure may not style the document; the keyboard hook
    /// stands down while the bar is open so keys arrive as `WM_KEYDOWN`/`WM_CHAR`.
    pub(super) pending: Vec<FindEdit>,
    /// Card control under the pointer and the one a press is holding (drawn lit/pressed;
    /// `text_find::hover`, `text_find::press`).
    pub(super) hovered: Option<pin_chrome::FindBarPart>,
    pub(super) pressed: Option<pin_chrome::FindBarPart>,
    /// Repeat owed by a held chevron, or `None` (`Hold`).
    pub(super) hold: Option<Hold>,
    /// Whether a press in the field is being dragged (pointer stays captured until release;
    /// `text_find::drag`).
    pub(super) dragging: bool,
    /// `(time, point, count)` of the last press in the field; count >= 2 takes the word under the
    /// pointer (`text_find::press`; a one-line field has no line step).
    pub(super) click_run: Option<(Instant, (i32, i32), u8)>,
    /// Field caret blink phase (`CaretBlink`).
    pub(super) blink: text_find_field::CaretBlink,
    /// Last focused surface; decides which selection `Ctrl`+`C` copies (`FindFocus`,
    /// `text_find::copy_target`).
    pub(super) focused: FindFocus,
    /// Index into the run's query history being shown (`None` while showing the typed draft), and
    /// the draft saved before stepping back (`↑`/`↓`; `text_find::step_the_history`).
    pub(super) history_at: Option<usize>,
    pub(super) history_draft: Option<String>,
}

/// Which of a pinned page's two surfaces with a find bar was focused last.
///
/// Focus follows the hand: opening the bar and `Ctrl`+`F` focus the query (`Field`); a press in
/// the page body focuses the page (`Page`, `begin_text_selection`). Decides which selection
/// `Ctrl`+`C` copies (`text_find::copy_target`): page selection then click in query -> query;
/// typed query then click in page -> page.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
pub(super) enum FindFocus {
    /// The bar's query (default).
    #[default]
    Field,
    /// The page under the bar.
    Page,
}

/// A find-bar step chevron held down: step direction (`delta`, ±1) and when the next repeat step
/// is due. The initial press already queued one step (`FindEdit::Step`); `due` fires first after
/// `HOLD_DELAY_MS` (350 ms), then every `HOLD_REPEAT_MS` (90 ms) (`text_find::take_the_press`,
/// `text_find::step_the_hold`; cleared by `text_find::release`, and by `text_find::take_settled`'s
/// `Close` and empty-query `ClearOrClose` arms).
pub(super) struct Hold {
    pub(super) delta: i32,
    pub(super) due: Instant,
}

/// One find-bar edit queued in arrival order (`FindState::pending`), applied by `text_find::settle`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum FindEdit {
    /// Character typed at the caret, replacing the selection.
    Typed(char),
    /// Delete selection, or character before caret.
    Backspace,
    /// Delete selection, or character after caret.
    DeleteForward,
    /// Delete selection, or word before caret.
    DeleteWordLeft,
    /// Delete selection, or word after caret.
    DeleteWordRight,
    /// Move caret; `true` extends selection instead of collapsing it.
    Move(text_find_field::Motion, bool),
    /// Select the whole query (`Ctrl`+`A`; `Ctrl`+`F` calls `Field::select_all` directly —
    /// `text_find::open_text_find`).
    SelectAll,
    /// Copy focused surface's selection (`Ctrl`+`C`; falls back to the other surface when the
    /// focused one has none — `text_find::copy_target`).
    Copy,
    /// Cut the query selection to the clipboard (`Ctrl`+`X`).
    Cut,
    /// Paste clipboard at caret, sanitized to one line (`Ctrl`+`V`,
    /// `text_find_field::sanitize_pasted`).
    Paste,
    /// Undo last field edit (`Ctrl`+`Z`).
    Undo,
    /// Redo (`Ctrl`+`Y`, `Ctrl`+`Shift`+`Z`).
    Redo,
    /// Step matches by `delta` (+1/-1), wrapping at both ends; also commits the query to history.
    Step(i32),
    /// Step query history: `-1` = older query from the run's history, `1` = forward toward the
    /// saved draft (`↑`/`↓`; `text_find::step_the_history`).
    History(i32),
    /// Flip `case_sensitive` and re-run the search.
    ToggleCase,
    /// Flip `whole_word` and re-run the search.
    ToggleWholeWord,
    /// Re-run the search for the bar's current query from `first_line` (`Ctrl`+`F` / reopen).
    SearchAgain,
    /// `Esc`: non-empty query -> commit to history and clear; empty query -> close the bar.
    ClearOrClose,
    /// Close the bar with the page unchanged (cross button); keeps the query, does not clear it.
    Close,
}

impl FindState {
    /// Matches + current index to draw as highlights, or `None` when the bar is down or has no
    /// matches (`text_preview::FindHighlights`; owned clone so the page lock can be released before
    /// layout).
    pub(super) fn highlights(&self) -> Option<text_preview::FindHighlights> {
        (self.open && !self.matches.is_empty()).then(|| text_preview::FindHighlights {
            matches: self.matches.clone(),
            current: self.current,
        })
    }
}

impl TextPreviewState {
    pub(super) fn max_first_line(&self) -> usize {
        self.scrollable_lines.saturating_sub(self.visible_lines)
    }

    /// Line reached by scrolling `lines` from `first_line`, clamped to the document.
    pub(super) fn scrolled_by(&self, lines: i64) -> usize {
        (self.first_line as i64 + lines).clamp(0, self.max_first_line() as i64) as usize
    }

    /// Line to scroll to so `caret` is visible, or `None` if it already is.
    ///
    /// The page scrolls only to keep the caret visible, with a lead of
    /// `2.min(visible_lines.saturating_sub(1))` lines — the `FIND_LEAD_LINES` lead
    /// `src/ui/preview_window/text_selection.rs::show_found_in_text_preview` gives a match — so a
    /// caret on the bottom row still shows what follows.
    pub(super) fn scroll_to_show(&self, caret: text_preview::Place) -> Option<usize> {
        let lead = 2usize.min(self.visible_lines.saturating_sub(1));
        let line = caret.0;

        if line < self.first_line {
            return Some(line.saturating_sub(lead).min(self.max_first_line()));
        }

        // Last row the frame shows; a caret past it is off-screen.
        let last = self.first_line + self.visible_lines.saturating_sub(1);
        if line > last {
            let wanted = line + lead + 1 - self.visible_lines;
            return Some(wanted.min(self.max_first_line()));
        }

        None
    }

    pub(super) fn can_scroll(&self) -> bool {
        self.max_first_line() > 0
    }
}

/// Crop rectangle inside the raw frame, in raw frame pixels (`VideoGeometry::crop`; see
/// `video_probe::parse_cropdetect_line`).
#[derive(Clone, Copy)]
pub(super) struct VideoCrop {
    pub(super) width: u32,
    pub(super) height: u32,
    pub(super) x: u32,
    pub(super) y: u32,
}

/// A film's probed geometry and subtitle state, cached per file version (`media_data.rs::ProbedGeometry`,
/// `video_probe.rs::cached_video_geometry`). Not `Copy` because `sidecar`/`derived` hold paths, so
/// cache reads clone (see `video_probe`).
#[derive(Clone)]
pub(super) struct VideoGeometry {
    /// Displayed preview shape (pixel aspect applied by `video_player::displayed_shape`): the crop
    /// shape when cropdetect settled on one, else the whole frame.
    pub(super) width: u32,
    pub(super) height: u32,
    /// Raw frame size the shape and crop were read from; the engine's crop rectangle is normalized
    /// over this (`src/readers/video_player/playback.rs::Crop::frame_width`).
    pub(super) frame_width: u32,
    pub(super) frame_height: u32,
    /// Crop rectangle in raw frame pixels; `None` when cropdetect settled on none
    /// (`video_probe::best_valid_crop`).
    pub(super) crop: Option<VideoCrop>,
    /// Duration in seconds from the probe (`ffprobe` format duration on the FFmpeg route,
    /// `video_player::header` on engine/mpv routes); `None` when unmeasured. A pinned mpv film with
    /// `None` asks the player once (`pin_playback.rs::settle_pin_duration`).
    pub(super) duration: Option<f64>,
    /// Subtitle stream count + player-default stream index (`SubtitleStreams`; read via
    /// `dimensions.rs::video_subtitles`). Zeroed by the probe when the Subtitles switch is off.
    pub(super) subtitles: SubtitleStreams,
    /// Sidecar subtitle file found beside the film (`.srt`/`.ass`/`.ssa`), read once on the probe
    /// thread (`video_launch.rs::sidecar_for`) because it reads the film's folder; held here so
    /// launches never touch the directory. `subtitle_filter` names it with no `si=`: the whole file
    /// is one subtitle stream. `None` when subtitles are off, on native/mpv routes, or none found.
    pub(super) sidecar: Option<PathBuf>,
    /// Extracted subtitle copies + dumped container fonts when `subtitle_files::resolve` found a
    /// finished folder; `None` before first extraction, when subtitles are off, or on native/mpv
    /// routes (`video_probe.rs::probe_video_geometry`). A hover drawing a derived file opens a
    /// small file instead of streaming the film: measured 492 ms vs 14 904 ms cold on a 1.4 GB film
    /// (`src/ui/preview_window/subtitle_files.rs` module doc; `video_launch.rs::subtitle_filter`).
    pub(super) derived: Option<DerivedSubtitles>,
    /// Codec name per subtitle stream, by subtitle-relative index; half of the extraction command
    /// (`subtitle_files.rs::extraction_args`) carried on the geometry so the launch needs no second
    /// header read (`subtitle_files.rs::request_extraction`).
    pub(super) subtitle_codecs: Vec<String>,
    /// Codec name per container attachment in container stream order (`-dump_attachment:t:<n>`
    /// index); only `ttf`/`otf` are dumped as fonts (`subtitle_files.rs::extraction_args`).
    pub(super) attachment_codecs: Vec<String>,
    /// True once the one extraction pass failed; `request_extraction` then never re-asks for this
    /// file version, so the film plays without subtitles and is never streamed for its embedded
    /// track (`subtitle_files.rs::finish`, `video_launch.rs::subtitle_filter`).
    pub(super) subtitle_extraction_failed: bool,
}

/// Extracted subtitle track copies for one film plus its dumped container fonts
/// (`src/ui/preview_window/subtitle_files.rs`).
#[derive(Clone, Default)]
pub(super) struct DerivedSubtitles {
    /// Per subtitle-relative index: copied file path, or `None` when that codec has no small form.
    pub(super) tracks: Vec<Option<PathBuf>>,
    /// Folder holding dumped container fonts; `Some` only when at least one file was dumped.
    pub(super) fonts: Option<PathBuf>,
}

impl DerivedSubtitles {
    /// Copied file for subtitle-relative `index`, or `None` when that track was not copied.
    pub(super) fn track(&self, index: usize) -> Option<&Path> {
        self.tracks.get(index).and_then(|track| track.as_deref())
    }
}

/// A film's subtitle streams counted 0-based among subtitle streams only, independent of the
/// container's stream numbers (`src/ui/preview_window/video_probe.rs::parse_subtitle_streams`).
///
/// `count`: what a next-track press wraps within (0 or 1 stream -> press is a no-op).
/// `first`: player's default subtitle stream (first marked default, else 0), recorded so a
/// relaunch passes it back rather than letting the player re-decide.
/// Default `count: 0, first: 0`: "header unread" and "no subtitles" answer identically here;
/// reading the tracks is a separate question (`dimensions.rs::video_subtitles`).
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
pub(super) struct SubtitleStreams {
    pub(super) count: usize,
    pub(super) first: usize,
}

impl SubtitleStreams {
    /// Subtitle-relative track a relaunch is given when the user has not chosen: `Some(first)`
    /// when `count > 0`, else `None` (never name a track for a file with none).
    pub(super) fn chosen(&self) -> Option<usize> {
        (self.count > 0).then_some(self.first)
    }
}

/// Path of a hover message (`Show`/`ShowKeyboard`); `None` for every other message, including `Pin`.
pub(super) fn show_path(show: &PreviewMessage) -> Option<&PathBuf> {
    match show {
        PreviewMessage::Show(path, ..) | PreviewMessage::ShowKeyboard(path, ..) => Some(path),
        _ => None,
    }
}

/// Path of `PreviewMessage::Pin`, if this is a pin request. CONTRACT: `show_path` returns `None`
/// for a `Pin`; pin-request matches must use this (`event_loop.rs` owed-press match).
pub(super) fn pin_request_path(request: &PreviewMessage) -> Option<&PathBuf> {
    match request {
        PreviewMessage::Pin { path, .. } => Some(path),
        _ => None,
    }
}

/// A hover about to be replayed, re-anchored to the current pointer position.
///
/// Only `Show` is re-anchored: a mouse hover's point is where the hand is now, while the
/// original point was sampled at the top of the Explorer hook's tick — before the shell walk
/// (`get_file_under_cursor`) and the `Avoid` look (`avoid_box_under_cursor`) — so layout (which
/// keeps the box clear of the point) needs the current cursor. On replay the old point can also
/// resolve a display that is gone; the current point picks the display the preview belongs on now.
/// `ShowKeyboard` carries the item's own place and is returned unchanged.
/// Called for every mouse hover the loop takes up, not only replays
/// (`event_loop.rs::run_preview_window`).
pub(super) fn replay_where_the_pointer_is(show: Option<PreviewMessage>) -> Option<PreviewMessage> {
    match (show, cursor_position()) {
        (Some(PreviewMessage::Show(path, _, _, avoid)), Some(cursor)) => {
            Some(PreviewMessage::Show(path, cursor.x, cursor.y, avoid))
        }
        (show, _) => show,
    }
}

/// Whether the loop may act on a message given whether a preview is pinned; hover `Show`/
/// `ShowKeyboard` are refused while pinned, all other messages pass.
///
/// CONTRACT: hovers are refused at three doors: `src/ui/preview_window/requests.rs::show_preview`
/// and `show_preview_keyboard` (the hook's senders) return early while pinned, and this gate in
/// `event_loop.rs::run_preview_window` also drops hovers replayed from the hover record
/// (`hover_session.rs::current_show`) — a box measured, video probed, page drawn, tray setting
/// changed or in-flight hover can re-enter as a hover for a pinned file and would otherwise stop
/// the pin's media and put a hover where the pin is. Pin-owned messages (take-up, box, hide) pass.
pub(super) fn hover_is_shown(message: &PreviewMessage, pinned: bool) -> bool {
    !pinned
        || !matches!(
            message,
            PreviewMessage::Show(..) | PreviewMessage::ShowKeyboard(..)
        )
}

/// Test-only helper: whether `path` previews as text (`HoverFacts::read(path).is_text()`).
#[cfg(test)]
pub(super) fn is_text_preview(path: &Path) -> bool {
    HoverFacts::read(path).is_text()
}

/// Whether `path`'s preview is painted into its given box rather than scaled within it
/// (`HoverFacts::is_painted_page`; used by the `Show` arm of `event_loop.rs::run_preview_window`).
pub(super) fn page_is_painted(path: &Path) -> bool {
    HoverFacts::read(path).is_painted_page()
}

/// Playback pacing of a picture that plays: the file's own pace (from its frame timeline) and the
/// pace a hand asked for at the pin's FPS control. Until `wanted` is `Some`, the file plays at
/// `detected`, which the FPS control also opens at.
#[derive(Clone, Copy, Default)]
pub(super) struct AnimationPlayback {
    /// File's own pace in frames/second from `animation_frames::timeline(path).rate()`, UNIT: fps;
    /// `0.0` when the timeline was not walked (non-walked family/over budget), meaning no pace to
    /// scale against (`delay_scale` -> 1.0).
    pub(super) detected: f64,
    /// Pace asked for at the FPS control, UNIT: fps; `None` = play at `detected`.
    pub(super) wanted: Option<u32>,
}

impl AnimationPlayback {
    /// Load a picture's own pace from `path`'s frame timeline; `wanted` starts `None`.
    pub(super) fn detected(path: &Path) -> Self {
        Self {
            detected: crate::formats::animation_frames::timeline(path)
                .map(|timeline| timeline.rate())
                .unwrap_or(0.0),
            wanted: None,
        }
    }

    /// Delay multiplier vs the file's own pace: `detected / wanted` (>1 when the requested pace is
    /// slower). CONTRACT: `1.0` when `wanted` is `None` or `detected <= 0.0`. Scaling every delay
    /// by one factor preserves per-frame pacing relationships rather than flattening them.
    pub(super) fn delay_scale(&self) -> f64 {
        let Some(wanted) = self.wanted else {
            return 1.0;
        };
        if self.detected <= 0.0 {
            return 1.0;
        }

        self.detected / f64::from(wanted.max(1))
    }
}

/// Frame hold in ms for one frame of a playing picture, from `source_delay_ms` (UNIT: ms).
///
/// `AnimatedWebP` first clamps `source_delay_ms` up to the config floor
/// `max(1000 / current_webp_playback_fps(), 1)` (`src/ui/preview_window/engine_render.rs`). Then
/// `delay_scale()` scales it; if scale == 1.0 the clamped delay is returned. With a requested pace the result is floored
/// at `min(1000 / wanted, source_delay_ms)`: never shorter than one frame at the requested pace
/// (the FPS control overrides the WebP config floor), yet a frame authored shorter than that is
/// not stretched past its own delay.
pub(super) fn effective_frame_delay_ms(
    media_type: &MediaType,
    source_delay_ms: u32,
    playback: AnimationPlayback,
) -> u32 {
    let source_delay_ms = match media_type {
        MediaType::AnimatedWebP => {
            let fps = current_webp_playback_fps();
            let min_delay_ms = (1000 / fps).max(1);
            source_delay_ms.max(min_delay_ms)
        }
        _ => source_delay_ms,
    };
    let scale = playback.delay_scale();
    if scale == 1.0 {
        return source_delay_ms;
    }

    let scaled = (f64::from(source_delay_ms) * scale).round() as u32;
    // Floor = one frame at the requested pace, capped at the (possibly WebP-clamped) source delay
    // so a short authored frame is not stretched; the wanted pace overrides the WebP config floor.
    let floor = match playback.wanted {
        Some(fps) => 1000 / fps.max(1),
        None => 0,
    };

    scaled.max(floor.min(source_delay_ms))
}
