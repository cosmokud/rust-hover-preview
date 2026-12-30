//! f3d's stdout loading report, drained from its pipe: the truth the model preview's show gate waits on.
//!
//! WHY the report rather than pixels: VTK clears f3d's surface to the backdrop colour before the
//! model is drawn, so a lit pixel is already true for the grey rectangle (the old black/grey/model
//! look; see `src/ui/preview_window/pin_film_thumbnail.rs::the_source_drew`, whose gate this feeds).
//! Measured on f3d 4.0.1 with `loading-progress=true` (`src/formats/f3d_render.rs::launch_args`):
//! stdout receives `\rLoading probe.stl :   0% ...\r... : 100% ...\r` (~150 bytes, ~150-200 ms
//! from cold start), flushed while the process lives; `100%` is the semantic marker and the earlier
//! percentages are the same `\r`-overwritten line.
//!
//! CONTRACT: stdout is piped only for a viewer launch (`src/ui/preview_window/f3d_player.rs::launch`,
//! creating the pipe in `src/ui/preview_window/never_shown.rs::spawn`) and drained only there.
//! `drain_it`'s thread is the pipe's sole reader, so f3d can never block on writing; no app thread
//! blocks on a read; the thread ends when the pipe closes with the process.
//!
//! Record per pid (`ModelLoad`): `reported`, `loaded`, `ended`, `begun`. All `a_models_loading`
//! decisions (Waiting/Loaded/Unreported) come from it
//! (`src/ui/preview_window/pin_film_thumbnail.rs::a_models_loading`).

use std::collections::HashMap;
use std::io::Read;
use std::sync::Mutex;
use std::time::Instant;

use once_cell::sync::Lazy;

/// Loaded marker in f3d's stdout: the literal `100%` token on the final `\r`-overwritten loading line.
/// GOTCHA: progress updates end in `\r`, never `\n`; match the raw 5-byte window so `0%`, `10%` and
/// partial tokens do not match (see `the_file_is_loaded`).
const THE_FILE_IS_LOADED: &[u8] = b"100%";

/// Bytes of each chunk kept for the next: marker length - 1, enough to re-scan any marker split
/// across two reads together with the bytes that follow it.
const LONGEST_TAIL: usize = THE_FILE_IS_LOADED.len() - 1;

/// Read chunk size in bytes (512): one stack buffer in `read_the_report`, sized for one loading line.
const A_READ: usize = 512;

/// Max report records kept; when full `note_the_launch` evicts the oldest `begun`. WHY 4: a model
/// preview's swap starts a second viewer while the first still shows the picture, and the evicted
/// record is normally a viewer this app ended long ago, whose pid nothing asks about any more.
const LIVE_REPORTS: usize = 4;

/// One viewer's loading report, keyed by the viewer process pid.
#[derive(Clone, Copy)]
pub(super) struct ModelLoad {
    /// True once the viewer has written any byte; a silent viewer times out at `MODEL_REPORT_WAIT`
    /// and falls back to pixel sampling (see `src/ui/preview_window/pin_film_thumbnail.rs::a_models_loading`).
    pub(super) reported: bool,
    /// When the `100%` marker first arrived (latched once, never overwritten).
    pub(super) loaded: Option<Instant>,
    /// True once the pipe has closed (EOF or read error): nothing more is coming either way.
    pub(super) ended: bool,
    /// When the record was created; the clock for the `MODEL_REPORT_WAIT`/`MODEL_LOAD_CAP` timeouts in `a_models_loading`.
    pub(super) begun: Instant,
}

static LOADING: Lazy<Mutex<HashMap<u32, ModelLoad>>> = Lazy::new(|| Mutex::new(HashMap::new()));

/// Begin a launch's record immediately after spawn, before its window/source can be adopted (ORDER:
/// `f3d_player::launch` spawns -> `note_the_launch` -> `drain_it`; adoption happens later). Without a
/// record `the_load_of` returns `None` and the gate falls back to pixels as for a silent viewer.
///
/// CONTRACT: replaces any existing record for `pid` whole, so a recycled Windows pid is the new
/// viewer's report, never the old one's; `pid == 0` is ignored; at `LIVE_REPORTS` the oldest `begun`
/// record is evicted first.
pub(super) fn note_the_launch(pid: u32) {
    if pid == 0 {
        return;
    }
    let Ok(mut held) = LOADING.lock() else {
        return;
    };
    if held.len() >= LIVE_REPORTS {
        let oldest = held
            .iter()
            .min_by_key(|(_, report)| report.begun)
            .map(|(pid, _)| *pid);
        if let Some(oldest) = oldest {
            held.remove(&oldest);
        }
    }
    held.insert(
        pid,
        ModelLoad {
            reported: false,
            loaded: None,
            ended: false,
            begun: Instant::now(),
        },
    );
}

/// Copy of the record for `pid`; `None` for a pid this app never launched as a model viewer or a
/// poisoned lock.
pub(super) fn the_load_of(pid: u32) -> Option<ModelLoad> {
    LOADING.lock().ok().and_then(|held| held.get(&pid).copied())
}

/// Drain `report` on a dedicated thread ("model-load") to EOF/error, then mark the record `ended`.
///
/// The reader is any `Read + Send + 'static` because the report pipe is created by
/// `src/ui/preview_window/never_shown.rs::spawn` (a raw `CreatePipe` handle, not `Command` stdout);
/// the thread must be its only reader, and the reader must outlive this call for the thread's life.
/// GOTCHA: thread spawn failure is ignored, so `ended` is never set and the gate falls back by timeout.
pub(super) fn drain_it(report: impl Read + Send + 'static, pid: u32) {
    let _ = std::thread::Builder::new()
        .name("model-load".to_string())
        .spawn(move || {
            read_the_report(report, pid);
            note_the_end(pid);
        });
}

/// Mark the report ended: nothing that did not arrive by now is coming.
fn note_the_end(pid: u32) {
    if let Ok(mut held) = LOADING.lock() {
        if let Some(report) = held.get_mut(&pid) {
            report.ended = true;
        }
    }
}

/// Whether `output` contains the literal marker `100%` anywhere.
///
/// GOTCHA: f3d writes progress with `\r` (overwriting one line), never `\n`, so match the raw window;
/// do not split on `\r` (that would drop a token half a read ended in) and never accept `0%`/`10%`.
fn the_file_is_loaded(output: &[u8]) -> bool {
    output
        .windows(THE_FILE_IS_LOADED.len())
        .any(|window| window == THE_FILE_IS_LOADED)
}

/// Read `report` in `A_READ` chunks until EOF/error, feeding each chunk (prefixed with the prior
/// tail) to `note_the_bytes`; `drain_it` calls `note_the_end` after this returns.
///
/// INVARIANT: keeping the last `LONGEST_TAIL` bytes and re-scanning them with the next chunk finds
/// any marker split across two reads.
fn read_the_report(mut report: impl Read, pid: u32) {
    let mut tail: Vec<u8> = Vec::with_capacity(LONGEST_TAIL);
    let mut chunk = [0u8; A_READ];
    loop {
        let count = match report.read(&mut chunk) {
            Ok(0) | Err(_) => return,
            Ok(count) => count,
        };
        let mut seen = std::mem::take(&mut tail);
        seen.extend_from_slice(&chunk[..count]);
        note_the_bytes(pid, &seen);
        tail = seen[seen.len().saturating_sub(LONGEST_TAIL)..].to_vec();
    }
}

/// Record `reported` when `seen` is non-empty, and latch `loaded` once on the first chunk carrying
/// the marker (never overwritten afterwards).
fn note_the_bytes(pid: u32, seen: &[u8]) {
    let loaded = the_file_is_loaded(seen);
    let Ok(mut held) = LOADING.lock() else {
        return;
    };
    let Some(report) = held.get_mut(&pid) else {
        return;
    };
    report.reported |= !seen.is_empty();
    if loaded && report.loaded.is_none() {
        report.loaded = Some(Instant::now());
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Test `Read` yielding at most `each` bytes per call, simulating pipe chunk boundaries (see `read_the_report`).
    struct InPieces<'a> {
        bytes: &'a [u8],
        each: usize,
    }

    impl Read for InPieces<'_> {
        fn read(&mut self, into: &mut [u8]) -> std::io::Result<usize> {
            if self.bytes.is_empty() {
                return Ok(0);
            }
            let count = self.each.min(self.bytes.len());
            into[..count].copy_from_slice(&self.bytes[..count]);
            self.bytes = &self.bytes[count..];
            Ok(count)
        }
    }

    /// Test pids in the 0xF3D0_000x range, chosen away from real Windows pids and other tests' pids so
    /// `LOADING` records cannot collide (see `note_the_launch`).
    const A_VIEWER: u32 = 0xF3D0_0001;
    const ANOTHER_VIEWER: u32 = 0xF3D0_0002;

    /// `100%` alone is the loaded marker: `0%`, `10%` and partial `100`/`10` do not match; a
    /// `\r`-overwritten `0%` followed by `100%` does.
    #[test]
    fn only_the_last_percentage_is_the_file_loaded() {
        assert!(!the_file_is_loaded(b""));
        assert!(!the_file_is_loaded(
            b"\rLoading probe.stl :   0% |  | [00:00/00:00]"
        ));
        assert!(!the_file_is_loaded(
            b"\rLoading probe.stl :  10% |# | [00:00/00:00]"
        ));
        assert!(
            !the_file_is_loaded(b"\rLoading probe.stl : 100"),
            "a token whose last byte has not arrived yet is not the marker"
        );
        assert!(
            !the_file_is_loaded(b"\rLoading probe.stl : 10"),
            "and neither is one still being written into"
        );
        assert!(the_file_is_loaded(
            b"\rLoading probe.stl :   0% |  | [00:00/00:00]\rLoading probe.stl : 100% |####| \
              [00:00/00:00]\r"
        ));
    }

    /// A marker split across pipe reads is still found for every chunk size; `reported` is set and
    /// `ended` stays false because only `drain_it` calls `note_the_end`.
    #[test]
    fn a_report_is_read_whole_however_the_pipe_splits_it() {
        let report = b"\rLoading probe.stl :   0% |  | [00:00/00:00]\rLoading probe.stl : 100% \
                       |####| [00:00/00:00]\r";

        for each in [1, 2, 3, 5, 7, 64] {
            note_the_launch(A_VIEWER);
            read_the_report(
                InPieces {
                    bytes: report,
                    each,
                },
                A_VIEWER,
            );
            let read = the_load_of(A_VIEWER).expect("the record the launch made");
            assert!(
                read.reported,
                "a viewer that wrote is one that reports, read {each} bytes at a time"
            );
            assert!(
                read.loaded.is_some(),
                "and the marker is found wherever a read ends, read {each} bytes at a time"
            );
            assert!(
                !read.ended,
                "the end is noted by the thread, not by the reading"
            );
        }
    }

    /// Silent viewer: `reported=false`, `loaded=None`, `note_the_end` sets `ended=true`; a pid never
    /// launched has no record (`the_load_of` -> `None`).
    #[test]
    fn a_silent_viewer_is_ended_and_never_loaded() {
        note_the_launch(ANOTHER_VIEWER);
        read_the_report(
            InPieces {
                bytes: b"",
                each: 1,
            },
            ANOTHER_VIEWER,
        );
        note_the_end(ANOTHER_VIEWER);

        let read = the_load_of(ANOTHER_VIEWER).expect("the record the launch made");
        assert!(!read.reported, "nothing was said");
        assert_eq!(read.loaded, None, "and nothing was loaded");
        assert!(read.ended, "and its pipe is closed");

        assert!(
            the_load_of(0xF3D0_0003).is_none(),
            "a process that was never begun is no viewer of this app's"
        );
    }
}
