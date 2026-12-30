//! Frame timelines for animated pictures: per-frame start offsets and durations walked from
//! GIF/APNG/animated WebP container blocks, with no pixel decoded.
//!
//! CONTRACT: `timeline(path)` answers `None` for non-container families, files over
//! `read_within_budget` (`decode_budget_bytes()`), containers whose walk yields zero delays,
//! and files truncated mid-block. Delays come only from GIF graphic control extensions,
//! APNG `fcTL` chunks and animated WebP `ANMF` headers. Answers (including `None`) are cached
//! in `TIMELINES` keyed by path + mtime + len (`TimelineKey`), so a bar repainted every frame
//! costs one read per file version.
//!
//! ORDER: `begins_a_walked_container` reads at most `CONTAINER_HEAD` (12) bytes before
//! `read_timeline` pays the whole-file read; only GIF/WebP/PNG-family heads pass, so films,
//! documents and JPEG/BMP stills never read the file. Still PNG/WebP pass the family check,
//! read whole, and answer `None` via an empty delay list.
//! XREF: `src/formats/head.rs::{gif_is_animated, png_is_animated, webp_is_animated}` walk the
//! same blocks for animatedness without decoding pixels; `src/readers/webp_image.rs::read`
//! uses the same 12-byte RIFF/WEBP head probe.

use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex};
use std::time::SystemTime;

use once_cell::sync::Lazy;

use crate::config::config::read_within_budget;

/// Floor under each frame delay in `FrameTimeline::new`, equal to the decoders' floor
/// (`src/ui/preview_window/media_types.rs::MIN_ANIMATION_FRAME_DELAY_MS` = 16).
/// WHY: a declared 0 ms delay would otherwise play the whole animation between two repaints.
/// INVARIANT: keep in sync with `MIN_ANIMATION_FRAME_DELAY_MS` (not compile-linked).
const FRAME_DELAY_FLOOR_MS: u32 = 16;

/// Capacity of `TIMELINES` (`BoundedCache` LRU); bounds timelines held while dragging a
/// pointer across a folder of animations. Not the heads' figure: `HEADS_MAX_ENTRIES` is 512
/// (`src/formats/head.rs`).
const TIMELINES_MAX_ENTRIES: usize = 256;

/// One playing picture's frame run: starts in ms and per-frame delays.
pub(crate) struct FrameTimeline {
    /// Frame start offsets in ms from frame 0; last entry is total duration.
    /// INVARIANT: length == `delays_ms.len() + 1`, strictly increasing by >= `FRAME_DELAY_FLOOR_MS`.
    starts_ms: Vec<u64>,
    /// Raw delays as walked, in ms (not floored); only its length is read (`frames`).
    delays_ms: Vec<u32>,
}

impl FrameTimeline {
    /// Test constructor: timeline from raw delays, no container walk (see `FrameTimeline::new`).
    #[cfg(test)]
    pub(crate) fn of_delays(delays_ms: &[u32]) -> Self {
        Self::new(delays_ms.to_vec())
    }

    /// Build a timeline from raw `delays_ms` (milliseconds).
    /// INVARIANT: `starts_ms` floors every delay at `FRAME_DELAY_FLOOR_MS`; `delays_ms` is
    /// stored raw and only supplies `frames()`.
    fn new(delays_ms: Vec<u32>) -> Self {
        let mut starts_ms = Vec::with_capacity(delays_ms.len() + 1);
        let mut at = 0u64;
        starts_ms.push(0);
        for delay in &delays_ms {
            at = at.saturating_add(u64::from((*delay).max(FRAME_DELAY_FLOOR_MS)));
            starts_ms.push(at);
        }

        Self {
            starts_ms,
            delays_ms,
        }
    }

    /// Number of frames the file plays (`delays_ms.len()`).
    pub(crate) fn frames(&self) -> usize {
        self.delays_ms.len()
    }

    /// Total run time in seconds (`starts_ms` last entry / 1000.0); 0.0 for an empty timeline.
    /// UNIT: seconds, f64.
    pub(crate) fn seconds(&self) -> f64 {
        self.starts_ms.last().copied().unwrap_or(0) as f64 / 1000.0
    }

    /// File's own pace in frames per second; the FPS slider opens at this value
    /// (`src/ui/preview_window/media_types.rs::AnimationPlayback::detected`).
    /// CONTRACT: unrounded (`frames() / seconds()`); returns 1.0 when `frames() == 0` or
    /// `seconds() <= 0.0`. Not clamped to the slider max
    /// (`src/ui/preview_window/engine_render.rs::current_animated_fps_max`).
    /// UNIT: frames per second, f64.
    pub(crate) fn rate(&self) -> f64 {
        let seconds = self.seconds();
        if seconds <= 0.0 || self.frames() == 0 {
            return 1.0;
        }

        self.frames() as f64 / seconds
    }

    /// Start of frame `index`, in seconds from frame 0.
    /// CONTRACT: `index >= frames()` returns the total run (`starts_ms` last); empty -> 0.0.
    pub(crate) fn begins_at(&self, index: usize) -> f64 {
        self.starts_ms
            .get(index)
            .or_else(|| self.starts_ms.last())
            .copied()
            .unwrap_or(0) as f64
            / 1000.0
    }

    /// Frame a bar dragged to `share` of its length lands on.
    /// CONTRACT: `share` clamped to `0.0..=1.0`, multiplied by `seconds()`, then
    /// `index_at_seconds`. Time-based rather than count-based because frame durations differ
    /// (a long-held last frame owns the whole back half of the bar).
    pub(crate) fn index_at_share(&self, share: f64) -> usize {
        let share = share.clamp(0.0, 1.0);
        let wanted = share * self.seconds();

        self.index_at_seconds(wanted)
    }

    /// Frame whose run contains `seconds`: last frame with `start <= round(seconds * 1000)`.
    /// CONTRACT: negative seconds -> frame 0; at/past total duration -> last frame; empty
    /// timeline -> 0.
    pub(crate) fn index_at_seconds(&self, seconds: f64) -> usize {
        if self.frames() == 0 {
            return 0;
        }

        let wanted = (seconds.max(0.0) * 1000.0).round() as u64;
        self.starts_ms
            .partition_point(|start| *start <= wanted)
            .saturating_sub(1)
            .min(self.frames() - 1)
    }
}

/// Cache key: path + mtime + byte length (one file version).
#[derive(Clone, PartialEq, Eq, Hash)]
struct TimelineKey {
    path: PathBuf,
    modified: Option<SystemTime>,
    len: u64,
}

/// Process-wide timeline cache (LRU, `TIMELINES_MAX_ENTRIES`); stores `None` misses too.
static TIMELINES: Lazy<Mutex<crate::cache::BoundedCache<TimelineKey, Option<Arc<FrameTimeline>>>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(TIMELINES_MAX_ENTRIES)));

/// Drop every cached timeline; called by the away flush (`src/app/away_flush.rs`, which runs
/// only with nothing on screen).
/// CONTRACT: no caller keeps an `Arc<FrameTimeline>` across events (pins store only extracted
/// seconds/rate/frame counts), so the next ask re-walks the container from disk (one block
/// walk under `read_within_budget`), never a frame decode.
pub(crate) fn clear_timelines() {
    if let Ok(mut timelines) = TIMELINES.lock() {
        timelines.clear();
    }
}

/// Timeline for `path`, cached by `TimelineKey` (path + mtime + len).
/// CONTRACT: `None` when the walk yields no delays (non-walked family, over budget,
/// truncated mid-block, still PNG/WebP); `None` is cached too so repaints do not re-read.
pub(crate) fn timeline(path: &Path) -> Option<Arc<FrameTimeline>> {
    let key = key_of(path);
    if let Ok(mut timelines) = TIMELINES.lock() {
        if let Some(held) = timelines.get(&key) {
            return held.clone();
        }
    }

    let answer = read_timeline(path).map(Arc::new);
    if let Ok(mut timelines) = TIMELINES.lock() {
        timelines.insert(key, answer.clone());
    }

    answer
}

fn key_of(path: &Path) -> TimelineKey {
    let metadata = std::fs::metadata(path);
    let len = metadata.as_ref().map(|meta| meta.len()).unwrap_or(0);
    let modified = metadata.ok().and_then(|meta| meta.modified().ok());

    TimelineKey {
        path: path.to_path_buf(),
        modified,
        len,
    }
}

/// Head window probed to classify a file before any whole-file read: enough for GIF (`GIF8`,
/// 4), WebP (`RIFF....WEBP`, 12) and PNG signature (8).
/// UNIT: bytes.
const CONTAINER_HEAD: usize = 12;

/// Whether `path`'s first `CONTAINER_HEAD` bytes match GIF, WebP (`RIFF....WEBP`) or PNG.
///
/// WHY: `timeline` is asked on repaint for any previewed file; without this gate every film,
/// document or non-PNG/WebP still paid the whole-file `read_within_budget` read before its walk
/// reported nothing. Still PNG/WebP pass here and do pay that read (empty delay list -> `None`).
/// XREF: `src/readers/webp_image.rs::read` makes the same 12-byte RIFF/WEBP check.
/// CONTRACT: unreadable/empty/short head -> false; short reads are tolerated until EOF.
fn begins_a_walked_container(path: &Path) -> bool {
    let mut head = [0u8; CONTAINER_HEAD];
    let Ok(mut file) = std::fs::File::open(path) else {
        return false;
    };

    let mut filled = 0;
    while filled < head.len() {
        match std::io::Read::read(&mut file, &mut head[filled..]) {
            Ok(0) => break,
            Ok(read) => filled += read,
            // Read error -> not a walked container: same `None`, without the whole-file read.
            Err(_) => return false,
        }
    }

    let head = &head[..filled];
    head.starts_with(b"GIF8")
        || (head.len() >= 12 && &head[..4] == b"RIFF" && &head[8..12] == b"WEBP")
        || head.starts_with(&PNG_SIGNATURE)
}

/// Walk `path`'s container for raw frame delays; `None` when not a walked family, over
/// `read_within_budget`, unsupported container, or zero delays.
fn read_timeline(path: &Path) -> Option<FrameTimeline> {
    if !begins_a_walked_container(path) {
        return None;
    }

    let bytes = read_within_budget(path)?;

    let delays = if bytes.starts_with(b"GIF8") {
        gif_delays(&bytes)?
    } else if bytes.len() >= 12 && &bytes[..4] == b"RIFF" && &bytes[8..12] == b"WEBP" {
        webp_delays(&bytes)?
    } else if bytes.starts_with(&PNG_SIGNATURE) {
        apng_delays(&bytes)?
    } else {
        return None;
    };

    if delays.is_empty() {
        return None;
    }

    Some(FrameTimeline::new(delays))
}

const PNG_SIGNATURE: [u8; 8] = [0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];

/// GIF frame delays in play order, in ms, from one block walk: each graphic control
/// extension's delay applies to the next image descriptor.
///
/// CONTRACT: GCE delay is u16 LE hundredths -> ms (x10); extensions and pixel data are
/// skipped by sub-block lengths; a file ending cleanly before the `0x3B` trailer yields its
/// declared frames, while a file truncated mid-block returns `None` (never a partial timeline).
/// XREF: `src/formats/head.rs::gif_is_animated` walks the same blocks for frame count.
fn gif_delays(bytes: &[u8]) -> Option<Vec<u32>> {
    if bytes.len() < 13 {
        return None;
    }

    let packed = bytes[10];
    let mut at = 13usize;
    if packed & 0x80 != 0 {
        at = at.checked_add(colour_table_bytes(packed))?;
    }

    let mut delays = Vec::new();
    let mut pending = 0u32;

    while at < bytes.len() {
        match bytes[at] {
            // Image descriptor (0x2C): pushes the pending GCE delay for this frame.
            0x2C => {
                let descriptor = bytes.get(at + 1..at + 10)?;
                at += 10;
                if descriptor[8] & 0x80 != 0 {
                    at = at.checked_add(colour_table_bytes(descriptor[8]))?;
                }
                // LZW minimum code size byte, then pixel sub-blocks.
                at = at.checked_add(1)?;
                at = skip_sub_blocks(bytes, at)?;
                delays.push(pending);
                pending = 0;
            }
            // Extension (0x21): label byte, then length-prefixed sub-blocks.
            0x21 => {
                let label = bytes.get(at + 1).copied()?;
                at += 2;
                if label == 0xF9 {
                    let body = bytes.get(at..at + 5)?;
                    if body[0] == 4 {
                        // UNIT: GCE delay is u16 LE hundredths of a second -> ms (x10); body[0] is block size 4.
                        pending = u32::from(u16::from_le_bytes([body[2], body[3]])) * 10;
                    }
                }
                at = skip_sub_blocks(bytes, at)?;
            }
            // Trailer (0x3B): end of stream.
            0x3B => break,
            _ => break,
        }
    }

    Some(delays)
}

/// GIF colour table byte size from its packed byte: 3 * 2^(N+1) for N = packed & 0x07.
fn colour_table_bytes(packed: u8) -> usize {
    3 * (1usize << (u32::from(packed & 0x07) + 1))
}

/// Advance past a GIF sub-block run (length byte per block, 0 terminates); `None` if out of
/// bounds or overflowing.
fn skip_sub_blocks(bytes: &[u8], mut at: usize) -> Option<usize> {
    loop {
        let length = usize::from(*bytes.get(at)?);
        at += 1;
        if length == 0 {
            return Some(at);
        }
        at = at.checked_add(length)?;
    }
}

/// Animated WebP frame durations in play order, in ms: walks top-level RIFF chunks from
/// offset 12, reads the 24-bit LE duration at payload offset 12 of each `ANMF` chunk, and
/// skips other chunks by declared length (+1 pad byte when odd).
/// CONTRACT: still WebP (no `ANMF`) -> `Some(vec![])`; declared length past EOF -> `None`.
/// UNIT: milliseconds (24-bit LE, high byte 0). `ANIM` is not required by this walk.
fn webp_delays(bytes: &[u8]) -> Option<Vec<u32>> {
    let mut at = 12usize;
    let mut delays = Vec::new();

    while at + 8 <= bytes.len() {
        let kind = &bytes[at..at + 4];
        let length =
            u32::from_le_bytes([bytes[at + 4], bytes[at + 5], bytes[at + 6], bytes[at + 7]])
                as usize;
        let body = at + 8;

        if kind == b"ANMF" {
            // ANMF payload header (16 bytes): x/y (6), w-1/h-1 (6), duration u24 LE at
            // 12..15, flags at 15. UNIT: milliseconds.
            let header = bytes.get(body..body.checked_add(16)?)?;
            let duration = u32::from_le_bytes([header[12], header[13], header[14], 0]);
            delays.push(duration);
        }

        // RIFF chunks are padded to even size; the pad byte is not counted in `length`.
        at = body.checked_add(length)?.checked_add(length % 2)?;
    }

    Some(delays)
}

/// APNG frame delays in play order, in ms, from `fcTL` chunks: delay numerator and
/// denominator (u16 BE) converted as `numerator * 1000 / denominator` (integer division,
/// truncating; numerator multiply saturates).
/// CONTRACT: denominator 0 is treated as 100; walk starts at byte 8 (big-endian length +
/// 4-byte type), advances body + 4-byte CRC, stops at `IEND`; a PNG without `fcTL` yields
/// `Some(vec![])` (`read_timeline` maps empty -> `None`).
/// UNIT: milliseconds.
fn apng_delays(bytes: &[u8]) -> Option<Vec<u32>> {
    let mut at = 8usize;
    let mut delays = Vec::new();

    while at + 8 <= bytes.len() {
        let length =
            u32::from_be_bytes([bytes[at], bytes[at + 1], bytes[at + 2], bytes[at + 3]]) as usize;
        let kind = &bytes[at + 4..at + 8];
        let body = at + 8;

        if kind == b"fcTL" {
            // fcTL body: sequence (4), frame box w/h/x/y (4 x 4 bytes), then delay_num
            // u16 BE at 20..22 and delay_den u16 BE at 22..24.
            let header = bytes.get(body..body.checked_add(24)?)?;
            let numerator = u32::from(u16::from_be_bytes([header[20], header[21]]));
            let denominator = match u16::from_be_bytes([header[22], header[23]]) {
                0 => 100,
                given => u32::from(given),
            };
            delays.push(numerator.saturating_mul(1000) / denominator);
        }

        if kind == b"IEND" {
            break;
        }

        // Chunk body + 4-byte CRC.
        at = body.checked_add(length)?.checked_add(4)?;
    }

    Some(delays)
}

#[cfg(test)]
mod tests;
