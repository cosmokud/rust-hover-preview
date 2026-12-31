//! Content-based classification: what a file's bytes say it is where that differs from its name.
//!
//! ORDER: `crate::formats::head::Head::front` names (picture families from the short front) ->
//! `infer::get` (`names_of`) -> `super::signatures::SIGNATURES` (tests in `super::matchers`) ->
//! `KIND_BY_NAME` / `GUARDS` via `kind_by_name`. All byte tables read the same
//! `crate::formats::head::PROBE_BYTES` (4096-byte) window. Answers are cached in `ANSWERS`
//! keyed by `crate::formats::head::Key` (path + mtime + len).

use super::matchers::{
    names_the_container_of_a_raw, palm_ebook_or_program_database, spreadsheet_or_dv_stream,
    vhdl_source_or_disk_image,
};
use super::signatures::SIGNATURES;
use crate::config::config::{AppConfig, PreviewType};
use infer::{MatcherType, Type};
use once_cell::sync::Lazy;
use std::path::{Path, PathBuf};
use std::sync::Mutex;

/// Capacity of [`ANSWERS`]: 512 entries.
///
/// `ANSWERS` is a `crate::cache::BoundedCache` LRU, so reaching the cap evicts only the
/// least-recently-used answer (not the whole map). Bounds what a pointer dragged across a large
/// folder holds between sweeps.
const ANSWERS_MAX_ENTRIES: usize = 512;

/// What a file's content says it is, where that differs from what its name says.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Content {
    /// Content belongs to one of this app's kinds — or, when no byte table named it, the kind
    /// its name is written for (`KIND_BY_NAME`). On disagreement this is the kind the file
    /// should be handed to; on agreement it is the kind the name already gave it.
    Kind(PreviewType),
    /// Content is a format no kind of this app previews: a program (`MatcherType::App`), a
    /// `midi` sequence (no decoder here), a format no list claims, or the other format of a
    /// guarded name (`.pdb` Microsoft program database; see `GUARDS`). Nothing is shown and
    /// no engine starts.
    Foreign,
    /// No opinion: nothing recognized, bytes agree with the file's own extension, no extension
    /// to disagree with, the head could not be read, or `crate::CONFIG` was poisoned in
    /// `of_reaching_config`. The name's list decides.
    Unknown,
}

/// One file's head read once: directory entry (`crate::formats::head::Facts`), short front
/// (`crate::formats::head::of*`), and the full `PROBE_BYTES` window only when
/// `needs_the_window` holds for the front.
///
/// WHY split from the list lookup: [`Probe::read`] takes no `AppConfig`, so no caller can hold
/// `crate::CONFIG` (a process-wide, non-reentrant `Mutex<AppConfig>`) across the disk I/O here;
/// a guard held over a slow-volume read stalls every app thread, including the message pump.
/// [`answer`] takes the config and does the list lookups on an already-read probe (except the
/// unclaimed-front fallback in `window_of`).
///
/// INVARIANT: [`Probe::read`] reads the directory entry once per probe. `ENTRY_READS` counts it
/// per thread; `src/ui/preview_window/tests/hover.rs::a_hover_reads_the_files_entry_once` pins
/// one entry read for the six questions a hover asks about the same file. The short front costs
/// 16 bytes (`crate::formats::head::SHORT_BYTES`); the whole window (`PROBE_BYTES`, 4096) is
/// read only where the front settles nothing, so no bytes are read that the tables would not
/// have asked for.
pub struct Probe {
    path: PathBuf,
    facts: Option<crate::formats::head::Facts>,
    front: Option<std::sync::Arc<crate::formats::head::Head>>,
    /// Full window when [`needs_the_window`] held for the front; `None` when the front settled
    /// a non-raw form (answered from `front` without a window) or the head could not be read.
    window: Option<std::sync::Arc<crate::formats::head::Head>>,
}

impl Probe {
    /// Read every byte-table input for `path` once: the entry, the front, and the window when
    /// `needs_the_window` says so.
    ///
    /// `ENTRY_READS` (test only) counts this call. A cloud placeholder is never opened:
    /// `Facts::needs_download` / `crate::shell::cloud_files::needs_download` is checked from
    /// the entry before `File::open` inside `head::of*`.
    pub fn read(path: &Path) -> Self {
        #[cfg(test)]
        ENTRY_READS.with(|reads| reads.set(reads.get() + 1));

        let Some(facts) = crate::formats::head::Facts::read(path) else {
            let front = crate::formats::head::of(path);
            let window = front.clone().filter(|head| needs_the_window(head));
            return Self {
                path: path.to_path_buf(),
                facts: None,
                front,
                window,
            };
        };

        let front = crate::formats::head::of_with_facts(path, &facts);
        let window = front
            .as_ref()
            .filter(|head| needs_the_window(head))
            .and_then(|_| crate::formats::head::full_with_facts(path, &facts));

        Self {
            path: path.to_path_buf(),
            facts: Some(facts),
            front,
            window,
        }
    }

    /// Like [`Probe::read`] for a caller that already holds `Facts`: passes `facts` to
    /// `head::of_with_facts` and `head::full_with_facts` instead of reading the entry again.
    ///
    /// GOTCHA: `facts` is not retained (`facts: None`), so [`Probe::facts`] returns `None` here
    /// and [`window_of`] falls back to `head::full` (one fresh metadata read) when no window was
    /// pre-read.
    fn borrowed(path: &Path, facts: &crate::formats::head::Facts) -> Self {
        let front = crate::formats::head::of_with_facts(path, facts);
        let window = front
            .as_ref()
            .filter(|head| needs_the_window(head))
            .and_then(|_| crate::formats::head::full_with_facts(path, facts));

        Self {
            path: path.to_path_buf(),
            facts: None,
            front,
            window,
        }
    }

    /// The directory entry [`Probe::read`] read, for callers needing the file's version key,
    /// length, `is_file` or `needs_download` without another `fs::metadata`: routing's
    /// `kind_of_with_facts`/`page_of`, `native_formats::job_for`, the pin info panel.
    ///
    /// `None` when `Facts::read` failed (missing/unreadable file) or for a `Probe::borrowed`
    /// built by [`of_with_facts`].
    pub fn facts(&self) -> Option<&crate::formats::head::Facts> {
        self.facts.as_ref()
    }

    /// The file this probe is of.
    pub fn path(&self) -> &Path {
        self.path.as_path()
    }

    /// Whether reading the file would have to fetch cloud content first
    /// (`crate::shell::cloud_files`).
    ///
    /// CONTRACT: uses `Facts::needs_download` when the entry was read; `facts == None` (missing
    /// file or `Probe::borrowed`) returns `true` (`Option::is_none_or`), so callers such as
    /// `src/ui/preview_window/load_dispatch.rs` refuse the load rather than open it.
    pub fn needs_download(&self) -> bool {
        self.facts
            .as_ref()
            .is_none_or(crate::formats::head::Facts::needs_download)
    }
}

// Test counter of `Facts::read` (`fs::metadata`) calls made by `Probe::read` on this thread.
// WHY per-thread: tests run in parallel and a shared count would include other tests' probes.
// `//` not `///`: a `thread_local!` block cannot carry a doc comment.
// INVARIANT: `src/ui/preview_window/tests/hover.rs::a_hover_reads_the_files_entry_once` pins
// this to 1 for the six questions one hover asks about a file (was six entry reads).
#[cfg(test)]
thread_local! {
    static ENTRY_READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// `ENTRY_READS` for this thread.
#[cfg(test)]
pub(crate) fn entry_reads() -> usize {
    ENTRY_READS.with(std::cell::Cell::get)
}

/// Reset this thread's `ENTRY_READS` counter to 0.
#[cfg(test)]
pub(crate) fn count_entry_reads_from_now() {
    ENTRY_READS.with(|reads| reads.set(0));
}

/// `Probe`'s window pre-read predicate: true when the short head cannot answer alone —
/// `complete()` (whole window already in hand), `front()` names nothing, or `nature()` marks a
/// camera-raw container (TIFF, whose real kind comes from the name / infer tables).
///
/// [`read`] mirrors the front half inline (a named front that is not a raw container answers
/// from `front` without a window). Blind to `AppConfig` on purpose: a front naming a format no
/// list claims is answered by [`window_of`] (served from `head`'s `HEADS` cache after the first
/// read), because only the lists can say "no".
fn needs_the_window(head: &crate::formats::head::Head) -> bool {
    head.complete()
        || head.front().is_none()
        || head
            .nature()
            .is_some_and(|nature| nature.container_of_a_raw)
}

/// Classify one file from its path and a config in hand: [`Probe::read`] then [`answer`].
///
/// `config.excludes(path)` is checked before the disk read, so an excluded file is never
/// opened; `answer` repeats the check for callers that pass a [`Probe`] directly. `Unknown`
/// leaves the kind to the name's list. Callers: `of_reaching_config` (engine tiers) and
/// tests; the hook uses [`of_with_facts`], the loader/layout use `Probe::read` + `answer` via
/// `crate::formats::routing::resolve`.
///
/// WHY the config is passed in, never locked here: `crate::CONFIG` is a non-reentrant
/// `std::sync::Mutex`; a second lock on one thread deadlocks. `of`/`answer`/`read` never lock
/// it (only `of_reaching_config` does, cloning under a short lock); the hook's gate, the
/// loader, the layout and the engines' request sides all call in.
pub fn of(path: &Path, config: &AppConfig) -> Content {
    // Exclusion outranks bytes and lists; checked before `Probe::read` so an excluded file is
    // never opened (`answer` repeats it for direct callers).
    if config.excludes(path) {
        return Content::Foreign;
    }
    answer(&Probe::read(path), config)
}

/// [`of`] for callers with no `AppConfig` in hand: snapshot `crate::CONFIG`, classify from it.
///
/// ORDER: `CONFIG.lock()` -> `AppConfig::clone` -> guard dropped -> `of(path, &snapshot)`
/// (disk read, then list lookups against the snapshot). The guard is never held across the
/// read; these are asked from engine threads as well as the preview's. Callers:
/// `calibre_formats::is_engine_ebook` (via `content_of`), `libre_formats::engine_page_kind`,
/// `magick_formats::{is_engine_picture, is_the_only_reader}`, `peazip_formats::is_engine_archive`.
/// CONTRACT: poisoned `CONFIG` lock -> `Content::Unknown` (no lists consulted). Test
/// `crate::formats::content_type::tests::of_reaching_config_snapshots_config_and_classifies_without_holding_lock`
/// checks classification and that `CONFIG` is unlocked afterwards.
pub(crate) fn of_reaching_config(path: &Path) -> Content {
    // Snapshot config under a short lock so CONFIG is never held across disk I/O.
    let Ok(config) = crate::CONFIG.lock().map(|config| config.clone()) else {
        return Content::Unknown;
    };

    of(path, &config)
}

/// Classify a file whose head was already read into `probe`, using `config`'s lists.
///
/// Separate from [`Probe::read`] so a caller holding `CONFIG` holds it only over the cache
/// lookup and list comparisons, not over the head read.
/// ORDER: `config.excludes` -> key (from `probe.facts`, else `head::key(path)` — an extra
/// `fs::metadata` for a probe with no facts) -> `answered`.
/// GOTCHA: `read` can still hit `window_of`'s full-window read for a front naming a format no
/// list claims.
pub fn answer(probe: &Probe, config: &AppConfig) -> Content {
    // Excluded name -> `Foreign` before key/cache/audio-probe; outranks the bytes and every list.
    if config.excludes(probe.path()) {
        return Content::Foreign;
    }

    let key = probe.facts.as_ref().map_or_else(
        || crate::formats::head::key(&probe.path),
        |facts| facts.key().clone(),
    );

    answered(key, probe, config)
}

/// [`answer`] for a caller that already holds `Facts` (the hook's gate): `config.excludes`
/// check -> `answered` with `facts.key()` and a `Probe::borrowed`.
///
/// Caller: `src/shell/explorer_hook/probe_trace.rs::is_media_file_with_facts` (reached from
/// `src/shell/explorer_hook/locations.rs::normalize_media_path`), which passes an owned `CONFIG`
/// snapshot with no guard held. No entry re-read for the head; the borrowed probe keeps
/// `facts: None`, so a window read later (`window_of`) falls back to `head::full(path)`.
pub fn of_with_facts(
    path: &Path,
    facts: &crate::formats::head::Facts,
    config: &AppConfig,
) -> Content {
    if config.excludes(path) {
        return Content::Foreign;
    }
    answered(facts.key().clone(), &Probe::borrowed(path, facts), config)
}

/// Cached classification for `key`: audio-only verdict -> `ANSWERS` -> [`read`] -> store.
///
/// ORDER: `audio_formats::probed_audio_only_in` is asked before the cache: the probe verdict
/// overrides a `Content` cached earlier as the container's brand kind (an `.mp4` holding only a
/// sound), and keying by `head::Key` avoids a metadata read when the entry is already in hand.
fn answered(key: crate::formats::head::Key, probe: &Probe, config: &AppConfig) -> Content {
    // Audio-only verdict outranks the cached answer: a container a probe found a sound in and
    // no picture is Audio whatever its brand kind cached earlier (see
    // `crate::formats::audio_formats::probed_audio_only_in`).
    if crate::formats::audio_formats::probed_audio_only_in(&key) {
        return Content::Kind(PreviewType::Audio);
    }

    if let Ok(mut answers) = ANSWERS.lock() {
        if let Some(answer) = answers.get(&key) {
            return *answer;
        }
    }

    let answer = read(probe, config);

    if let Ok(mut answers) = ANSWERS.lock() {
        answers.insert(key, answer);
    }

    answer
}

/// Uncached classification of `probe` against `config`'s lists; no `CONFIG` lock is taken (see
/// [`of`]).
///
/// ORDER: (1) `probe.front` names (short picture-family front from `head`) -> [`kind_claiming`],
/// unless the front is a camera-raw container or no list claims a name; (2) [`window_of`] bytes
/// -> [`detected_names`] (`infer::get`, then `signatures::SIGNATURES`) -> [`classify`];
/// (3) `text_formats::lookup_extension` + [`kind_by_name`] name table; else `Unknown`.
fn read(probe: &Probe, config: &AppConfig) -> Content {
    let path = probe.path.as_path();
    // Front-form fast path: a non-raw front naming a list-claimed format answers without a
    // window read. A raw container (TIFF) falls through so the name picks the raw kind; a front
    // naming nothing, or a format no list claims, falls through to `window_of`.
    if let Some(head) = probe.front.as_deref() {
        if let Some(names) = head.front() {
            if !head
                .nature()
                .is_some_and(|nature| nature.container_of_a_raw)
            {
                if let Some(kind) = kind_claiming(names, config) {
                    return Content::Kind(kind);
                }
            }
        }
    }

    let Some(head) = window_of(probe) else {
        return Content::Unknown;
    };
    let probe = head.bytes();

    if let Some(names) = detected_names(probe) {
        return classify(path, names, config);
    }

    // No byte table named the window: the name table answers for extensions that no head can
    // settle (`KIND_BY_NAME` / `GUARDS`). An extensionless file has nothing to ask here and is
    // left to the lists (`Unknown`).
    crate::formats::text_formats::lookup_extension(path)
        .and_then(|extension| kind_by_name(&extension, probe))
        .unwrap_or(Content::Unknown)
}

/// The `PROBE_BYTES` window for the tables: `probe.window` when `Probe::read`/`borrowed`
/// pre-read it, else read here via `head::full_with_facts` (facts in hand) or `head::full`.
///
/// GOTCHA: reached with `window == None` when the front named a format no list claims (the one
/// case `needs_the_window` could not pre-read because only the lists can say "no"), so that
/// 4 KiB read happens with `config` in hand; or when the head was unreadable (`None`).
/// Pre-reading the window for every named front would read 4 KiB for every picture; the read
/// here leaves the complete head in `head`'s `HEADS` cache for the next hover.
fn window_of(probe: &Probe) -> Option<std::sync::Arc<crate::formats::head::Head>> {
    if let Some(window) = probe.window.as_ref() {
        return Some(std::sync::Arc::clone(window));
    }

    match probe.facts.as_ref() {
        Some(facts) => crate::formats::head::full_with_facts(&probe.path, facts),
        None => crate::formats::head::full(&probe.path),
    }
}

/// Names for the format the bytes hold: `infer::get` via [`names_of`], else
/// `signatures::SIGNATURES`; `None` when neither table names the window.
///
/// An `infer` match whose [`names_of`] is `None` (archives/boxes, `ogg`, `qcow2`, `heif`) falls
/// through to `SIGNATURES` so a more specific app signature (Theora Ogg, `QFI\xFB`, ...) can
/// still match. `Some(&[])` marks a recognized foreign format (program, `midi`).
pub(super) fn detected_names(probe: &[u8]) -> Option<&'static [&'static str]> {
    // Common formats (`infer`); `Some(&[])` marks a recognized un-previewable format.
    if let Some(kind) = infer::get(probe) {
        if let Some(names) = names_of(&kind) {
            return Some(names);
        }
    }

    // App-specific signatures `infer` lacks, or leaves to the name (`signatures::SIGNATURES`).
    SIGNATURES
        .iter()
        .find(|signature| signature.matches(probe))
        .map(|signature| signature.names)
}

/// Map an `infer` format (`Type::extension`) to the list names it answers with.
///
/// CONTRACT: `Some(&[...])` -> names [`classify`] compares case-insensitively with the file's
/// own extension (agreement -> `Unknown`) and turns into a kind via [`kind_claiming`];
/// `Some(&[])` -> recognized but unclaimed -> `Content::Foreign`; `None` -> fall through to
/// `signatures::SIGNATURES`, then the name table.
///
/// A format has many spellings (JPEG `jpg`/`mjpeg`, ISO BMFF `mp4`/`mov`), and all must be
/// listed: a name the file already carries is agreement, anything else is an override.
///
/// WHY `None` for containers: zip/7z/rar/tar/gz/bz2/xz/cab/iso/dmg are boxes, not kinds, so the
/// name decides (keeps OpenDocument/iWork/Office packages working). `ogg` is left to the Theora
/// video vs sound entries in `signatures::SIGNATURES`; text-signature formats (SVG/HTML) fall
/// to the `_` arm for the same reason.
fn names_of(kind: &Type) -> Option<&'static [&'static str]> {
    match kind.extension() {
        "zip" | "7z" | "rar" | "tar" | "gz" | "tgz" | "bz2" | "xz" | "cab" | "iso" | "dmg"
        | "ogg" => None,

        // `infer` files `qcow2` under `MatcherType::App`; the App arm below would answer
        // `Foreign`, but a QEMU image is a disk image `[peazip]` claims. Returning `None` lets
        // `signatures::SIGNATURES` (`QFI\xFB`) name it `qcow`/`qcow2` so `classify`/name order
        // reaches PeaZip (`src/formats/peazip_formats.rs`).
        "qcow2" => None,

        // `MatcherType::App`: programs, executables and certs (wasm/elf/exe/dll/mach/class/bc/
        // dex/obj/der/pem, etc.). Recognized with no names -> `classify` yields `Foreign`, so an
        // executable under a document's name starts no engine.
        _ if matches!(kind.matcher_type(), MatcherType::App) => Some(&[]),

        // `MatcherType::Audio`: map to the names the `[audio]` list carries. Which of the two
        // players plays the file (Windows media engine or FFmpeg `ffplay`) and the card facts
        // are `src/formats/audio_formats.rs` / `src/readers/audio_track.rs` business.
        //
        // `midi` -> `Some(&[])` (Foreign): GS Wavetable is a MIDI out device, not a decoder, so
        // neither player here plays `.mid` (see `TODO.md`).
        "midi" => Some(&[]),
        "mp3" => Some(&["mp3"]),
        "m4a" => Some(&["m4a", "m4b"]),
        "opus" => Some(&["opus", "ogg", "oga"]),
        "flac" => Some(&["flac"]),
        "wav" => Some(&["wav", "wave"]),
        "aac" => Some(&["aac"]),
        "aiff" => Some(&["aiff", "aif", "aifc"]),
        "amr" => Some(&["amr", "awb"]),
        "dsf" => Some(&["dsf"]),
        "ape" => Some(&["ape"]),

        "mp4" | "m4v" => Some(&["mp4", "m4v", "mov", "qt", "3gp", "3g2", "f4v"]),
        "mov" => Some(&["mov", "qt", "mp4"]),
        "mkv" => Some(&["mkv", "mk3d", "mka"]),
        "webm" => Some(&["webm", "mkv"]),
        "avi" => Some(&["avi", "divx"]),
        "flv" => Some(&["flv", "f4v"]),
        "wmv" | "asf" => Some(&["wmv", "asf", "dvr-ms"]),
        "mpg" => Some(&["mpg", "mpeg", "vob", "m2v", "m1v", "mpv"]),
        "swf" => Some(&["swf"]),

        "png" => Some(&["png", "apng"]),
        "jpg" => Some(&["jpg", "jpeg", "jpe", "jfif", "mjpg", "mjpeg"]),
        "gif" => Some(&["gif"]),
        "bmp" => Some(&["bmp"]),
        "tif" => Some(&["tif", "tiff"]),
        "webp" => Some(&["webp"]),
        "ico" => Some(&["ico"]),
        "psd" => Some(&["psd", "psb"]),
        "heic" => Some(&["heic", "heif"]),
        "avif" => Some(&["avif"]),
        // `jxl`: animated `.jxl` is routed straight to `jxl-oxide` (`Plays(Jxl)` ->
        // `src/ui/preview_window/animated.rs::load_animated_jxl`); still `.jxl` goes through the
        // Windows JPEG XL codec (`PictureCodec`), and `src/readers/jxl_image.rs` has no still
        // decoder. `ora`: OpenRaster project read from its zip container
        // (`src/readers/project_image.rs`). Both names are carried by lists (`[image]`, `[design]`)
        // and named by `infer`.
        "jxl" => Some(&["jxl"]),
        "ora" => Some(&["ora"]),

        "pdf" => Some(&["pdf"]),
        "ttf" => Some(&["ttf"]),
        "otf" => Some(&["otf"]),
        "woff" => Some(&["woff"]),
        "woff2" => Some(&["woff2"]),

        _ => None,
    }
}

/// Pair an FFmpeg/video-list name with `PreviewType::Videos` for [`KIND_BY_NAME`]: a container,
/// raw stream, capture, game or camera format that no signature names.
const fn video(extension: &'static str) -> (&'static str, PreviewType) {
    (extension, PreviewType::Videos)
}

/// Pair a `[libre]` (render engine) name with `PreviewType::Libre` for [`KIND_BY_NAME`].
const fn engine(extension: &'static str) -> (&'static str, PreviewType) {
    (extension, PreviewType::Libre)
}

/// Pair a `[calibre]` (ebook engine) name with `PreviewType::Calibre` for [`KIND_BY_NAME`].
const fn ebook(extension: &'static str) -> (&'static str, PreviewType) {
    (extension, PreviewType::Calibre)
}

/// Name-only fallback table (`extension, kind`) for names no byte signature settles.
///
/// INVARIANT: every entry is claimed by its kind's default list (`[video]`, `[libre]`,
/// `[calibre]`) and by no `signatures::SIGNATURES` entry. Pinned by
/// `src/formats/content_type/tests/answers.rs::{the_table_holds_the_names_the_lists_hold,
/// a_name_a_signature_answers_is_not_answered_by_its_name}`.
///
/// Entries by reason:
/// - documents that are containers/compressed and silent in the probe: iWork (`key`, `numbers`,
///   `pages`), StarOffice 5 (`sda`, `sdc`, `sdd`, `sdw`), Visio (`vsd`, `vsdm`, `vsdx`, `vstx`),
///   Publisher (`pub`), Pocket Word (`psw`), Zoner (`zmf`), AbiWord/Gnumeric (`abw`, `gnm`,
///   `gnumeric`, `zabw`), Mac Word (`mw`), Palm `.pdb` (guarded first; see [`GUARDS`]);
/// - formats whose signature is their own text (deliberately absent from `SIGNATURES`): flat
///   OpenDocument (`fodg`, `fodp`, `fodt`), Visio `.vdx`;
/// - names no head can settle: `flm` (magic 36 bytes before EOF), `mvi`/`mxg` (FFmpeg reads
///   them by name), `psp`/`vw` (no registered demuxer), `cin` (demuxer removed), TiVo `ty`/`ty+`
///   (chunk headers 128 KiB apart);
/// - ebooks whose head is nothing to ask: `htmlz` (zip), `snb` (SQLite), `pml`, `tcr`.
///
/// CONTRACT: answers `Kind` unconditionally, ignoring `config.ini` lists — what a format is
/// does not change with a setting; the tray's `Preview Types` switch (`PreviewType::enabled`)
/// gates the preview instead.
pub(super) static KIND_BY_NAME: &[(&str, PreviewType)] = &[
    // Video names no byte probe can ask about.
    video("cin"),
    video("flm"),
    video("mvi"),
    video("mxg"),
    video("psp"),
    video("ty"),
    video("ty+"),
    video("vw"),
    // Render-engine documents that are containers, text, or both.
    engine("abw"),
    engine("fodg"),
    engine("fodp"),
    engine("fodt"),
    engine("gnm"),
    engine("gnumeric"),
    engine("key"),
    engine("mw"),
    engine("numbers"),
    engine("pages"),
    engine("pdb"),
    engine("psw"),
    engine("pub"),
    engine("sda"),
    engine("sdc"),
    engine("sdd"),
    engine("sdw"),
    engine("vdx"),
    engine("vsd"),
    engine("vsdm"),
    engine("vsdx"),
    engine("vstx"),
    engine("zabw"),
    engine("zmf"),
    // Ebooks with no byte signature: `htmlz` (zip), `snb` (SQLite), `pml`/`tcr` (dedicated reader
    // text). Other ebook names are answered by their own bytes above.
    ebook("htmlz"),
    ebook("pml"),
    ebook("snb"),
    ebook("tcr"),
];

/// Extension guards: names shared by two formats, disambiguated by the file's head before any
/// name-table answer (checked first in [`kind_by_name`]).
///
/// CONTRACT: each guard returns the same three outcomes as the byte tables (`Kind` / `Foreign`
/// / `Unknown`); `Unknown` leaves the answer to the list order. Not all names here are in
/// [`KIND_BY_NAME`] (`vhd`, `dif` are not).
/// - `pdb`: Palm OS database -> `Kind(Libre)` (render-engine filters read it); Microsoft program
///   database (v2/v7) or anything else -> `Foreign`
///   (`matchers::palm_ebook_or_program_database`). A Mobipocket `.pdb` (`BOOK`/`MOBI`) is
///   caught earlier by `signatures::SIGNATURES` and answers `Calibre`.
/// - `vhd`: text head (no NUL byte) -> `Kind(Text)` (VHDL source); binary/disk image ->
///   `Unknown` (list order: `[peazip]` claims `vhd`) (`matchers::vhdl_source_or_disk_image`).
/// - `dif`: text head -> `Kind(Libre)` (DIF spreadsheet); DV stream is caught earlier by
///   `signatures::SIGNATURES` (`dv`/`dif`), any other binary -> `Unknown` (list order: `[video]`
///   claims `dif`) (`matchers::spreadsheet_or_dv_stream`).
pub(super) static GUARDS: &[(&str, Guard)] = &[
    ("pdb", palm_ebook_or_program_database),
    ("vhd", vhdl_source_or_disk_image),
    ("dif", spreadsheet_or_dv_stream),
];

/// Head test for one [`GUARDS`] extension; same three outcomes as the byte tables (`Kind` /
/// `Foreign` / `Unknown`). `probe` is the head window bytes (`Head::bytes`).
type Guard = fn(&[u8]) -> Content;

/// Name-table answer for an extension whose bytes matched no signature: [`GUARDS`] first
/// (byte-disambiguated shared names), then [`KIND_BY_NAME`] (`Kind`); `None` when neither table
/// holds the extension, leaving the kind to the lists.
///
/// ORDER: called from [`read`] after [`detected_names`] returned `None`; matches
/// case-insensitively. `probe` is the window bytes handed to a guard.
pub(super) fn kind_by_name(extension: &str, probe: &[u8]) -> Option<Content> {
    if let Some((_, guard)) = GUARDS
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(extension))
    {
        return Some(guard(probe));
    }

    KIND_BY_NAME
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(extension))
        .map(|(_, kind)| Content::Kind(*kind))
}

/// Turn the names [`detected_names`] answered with into `Content` for `path` under `config`.
///
/// CONTRACT: `Unknown` when `path` has no extension (`text_formats::lookup_extension` `None`)
/// or its own extension is among `names` (agreement); `Kind(Magick)` when `names` is the TIFF
/// container (`matchers::names_the_container_of_a_raw`) and `[magick]` claims `path`; else
/// `Kind` for the first name any list claims ([`kind_claiming`]) or `Foreign` when none does.
pub(super) fn classify(path: &Path, names: &[&str], config: &AppConfig) -> Content {
    // Agreement or no extension -> no override; the name's lists decide.
    let Some(own) = crate::formats::text_formats::lookup_extension(path) else {
        return Content::Unknown;
    };

    if names.iter().any(|name| name.eq_ignore_ascii_case(&own)) {
        return Content::Unknown;
    }

    // TIFF container bytes under a name the `[magick]` list claims -> `Kind(Magick)`: the
    // camera raw's own name says what is inside the box (`names_the_container_of_a_raw`).
    // Default camera-raw names are `[image]` entries (`DEFAULT_IMAGE_EXTENSIONS`), not
    // `[magick]`, so they fall through to `kind_claiming` below (IMAGE -> `Images`); a `.tif`
    // is taken for the picture it is.
    if names_the_container_of_a_raw(names) && crate::formats::lists::MAGICK.claims(path, config) {
        return Content::Kind(PreviewType::Magick);
    }

    match kind_claiming(names, config) {
        Some(kind) => Content::Kind(kind),
        None => Content::Foreign,
    }
}

/// First of `names` claimed by any list, in `crate::formats::routing::CLAIMS` order.
///
/// Each name is asked as a synthetic `content.<name>` path through
/// `routing::kind_of_content_name` (`routing::claims` with `Asked::Name`): extension-only list
/// lookups, no file open, and no `config.excludes` check (the exclusion list names the user's
/// file, not a content-format name). `Asked::Name` skips the video kind's content probe for
/// `.ts`/`.mts` shared with the text lists, since the content already answered here.
/// `None` -> no list previews the format -> [`Content::Foreign`].
fn kind_claiming(names: &[&str], config: &AppConfig) -> Option<PreviewType> {
    names.iter().find_map(|name| {
        let named = PathBuf::from(format!("content.{name}"));

        crate::formats::routing::kind_of_content_name(&named, config)
    })
}

/// Per-run answer cache: `BoundedCache` LRU keyed by `crate::formats::head::Key` (path + mtime +
/// len), so a re-saved or replaced file misses and is re-read. Capacity
/// `ANSWERS_MAX_ENTRIES`; cleared by [`clear_answers`].
static ANSWERS: Lazy<Mutex<crate::cache::BoundedCache<crate::formats::head::Key, Content>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(ANSWERS_MAX_ENTRIES)));

/// Clear [`ANSWERS`]; called by the away flush (`src/app/away_flush.rs::flush_the_caches`) so
/// the next hover re-classifies.
pub(crate) fn clear_answers() {
    if let Ok(mut answers) = ANSWERS.lock() {
        answers.clear();
    }
}
