//! Drain threads for a player's own stdout/stderr lines (mpv log, ffplay stderr), forwarding them to
//! `playback_trace` and, for ffplay, `audio_guard`.
//!
//! WHY: a film playing with no sound and no entry in Windows' Volume Mixer has two causes: the launch
//! gave the player no track (app's choice, traced at launch), or the player had a track and found no
//! audio device to open. Only the player can report the second — mpv logs `Could not open/initialize
//! audio device -> no sound` and plays on silently — and nothing here can ask: ffplay and mpv are
//! separate processes (see `playback_trace`).
//!
//! GOTCHA: mpv 0.41 on Windows writes its terminal output to `stdout`, not `stderr` (measured: a
//! missing file with both redirected printed 134 bytes on stdout and 0 on stderr, twice over; same
//! with `--terminal=yes` and default `auto`), and the pipe is live rather than flushed at exit (a
//! traced file grew 297 -> 365 bytes between 2 s and 5 s of a still-running player). ffplay's errors
//! do reach `stderr` (see `drain_a_players_errors`).
//!
//! CONTRACT: a stream is piped and a drain thread spawned only on launches that keep a line:
//! - mpv stdout: traced launches only (`playback_trace::asked()`); an untraced launch gets `null` and
//!   no thread.
//! - ffplay stderr: traced or guard-backed launches (`audio_guard::guarded`; hover ffplay is never
//!   guard-backed), otherwise `null` with `-loglevel quiet`.
//!
//! The pipe must have its reader from the moment the player exists: a full pipe blocks the player.
//! `lines_of` reads in 4 KiB chunks, keeps one line, and the thread ends at pipe EOF (player exit).
//! Nothing here runs on the UI thread or holds a lock the paint path takes.
//! XREF: launch wiring `src/ui/preview_window/video_playback.rs`; trace
//! `src/ui/preview_window/playback_trace.rs::a_players_line`; guard
//! `src/ui/preview_window/audio_guard.rs::{a_players_line, a_player_ended}`.

use super::*;

/// Max bytes kept per line (newline excluded); a longer line is dropped whole (see `lines_of`).
/// UNIT: bytes.
const LONGEST_LINE: usize = 512;

/// Piped `Stdio` for a launch whose stream has a drain (see `drain_a_player_log`,
/// `drain_a_players_errors`).
///
/// WHY `piped` rather than inherited: a preview must not write into a console it does not own, and
/// the player's output must never reach an app window.
pub(super) fn a_stream_to_drain() -> Stdio {
    Stdio::piped()
}

/// Spawn a `player-log` thread that reads mpv's piped stdout to EOF, forwarding each line to
/// `playback_trace::a_players_line(pid, "mpv log", line)`, then calls `audio_guard::a_player_ended(pid)`.
///
/// CONTRACT: sole reader of the pipe from the player's spawn (a player blocked on a full pipe stops
/// playing); ends at EOF = player exit. No line is stored here.
pub(super) fn drain_a_player_log(stream: std::process::ChildStdout, pid: u32) {
    let _ = std::thread::Builder::new()
        .name("player-log".to_string())
        .spawn(move || {
            lines_of(stream, |line| {
                playback_trace::a_players_line(pid, "mpv log", line);
            });
            // Pipe EOF = player exited; releases any audio_guard entry for this pid.
            audio_guard::a_player_ended(pid);
        });
}

/// Spawn a `player-errors` thread that reads ffplay's piped stderr to EOF, forwarding each line to
/// `playback_trace::a_players_line(pid, "ffplay stderr", line)` and `audio_guard::a_players_line(pid, line)`,
/// then calls `audio_guard::a_player_ended(pid)`.
///
/// WHY: ffplay says everything on stderr, and the launch used to discard it (`-loglevel quiet` into a
/// null stream), so a start that found no audio device left no trace anywhere. Every launch that keeps
/// a line pipes this stream and spawns this thread — traced or guard-backed; a launch with no reader
/// gets `null` and no thread. The level decides whether anything is written: verbose when traced,
/// warning when guarded, quiet otherwise (`video_playback.rs`).
/// GOTCHA: the child is windowless (`engine_processes::hidden_command` passes `CREATE_NO_WINDOW`), so
/// a redirected stream is a pipe, never a console.
pub(super) fn drain_a_players_errors(stream: std::process::ChildStderr, pid: u32) {
    let _ = std::thread::Builder::new()
        .name("player-errors".to_string())
        .spawn(move || {
            lines_of(stream, |line| {
                playback_trace::a_players_line(pid, "ffplay stderr", line);
                audio_guard::a_players_line(pid, line);
            });
            // Pipe EOF = player exited; releases any audio_guard entry for this pid.
            audio_guard::a_player_ended(pid);
        });
}

/// Feed every complete, valid-UTF-8 line of `reader` to `on_line` until EOF.
///
/// The single line splitter for both player streams, so what a line is cannot differ between them.
/// CONTRACT:
/// - A line is bytes up to `\n`; a trailing `\r` is stripped before UTF-8 decoding (Windows CRLF).
/// - A trailing run with no `\n` before EOF is not delivered.
/// - A line longer than `LONGEST_LINE` bytes (the length check counts `\r` too) is dropped whole,
///   never grown or split; the next line after its `\n` resumes normally.
/// - Invalid UTF-8 lines are dropped.
/// - `on_line` gets a `&str` borrowed from one reusable `Vec<u8>`; no per-line `String` copy.
fn lines_of(mut reader: impl std::io::Read, mut on_line: impl FnMut(&str)) {
    let mut chunk = [0u8; 4096];
    let mut line: Vec<u8> = Vec::with_capacity(LONGEST_LINE);
    let mut over_long = false;

    loop {
        let count = match reader.read(&mut chunk) {
            Ok(0) | Err(_) => return,
            Ok(count) => count,
        };

        for &byte in &chunk[..count] {
            if byte != b'\n' {
                if !over_long {
                    if line.len() < LONGEST_LINE {
                        line.push(byte);
                    } else {
                        // Drop the whole line rather than deliver a truncated half; reset at its
                        // `\n`.
                        over_long = true;
                    }
                }
                continue;
            }

            if !over_long {
                if line.last() == Some(&b'\r') {
                    line.pop();
                }
                if let Ok(line) = std::str::from_utf8(&line) {
                    on_line(line);
                }
            }

            line.clear();
            over_long = false;
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Lines `lines_of` yields from an in-memory stream (EOF at end of bytes).
    fn the_lines_of(bytes: &[u8]) -> Vec<String> {
        let mut lines = Vec::new();
        lines_of(std::io::Cursor::new(bytes.to_vec()), |line| {
            lines.push(line.to_string())
        });
        lines
    }

    #[test]
    fn a_line_is_read_off_the_pipe_where_it_lies() {
        assert_eq!(
            the_lines_of(
                b"[cplayer] Starting playback...\r\n\
                  [mkv] Invalid EBML length at position 20511866\r\n"
            ),
            vec![
                "[cplayer] Starting playback...",
                "[mkv] Invalid EBML length at position 20511866",
            ],
            "the `\\r` a Windows player ends a line with is trimmed, and the line reaches the \
             trace as it was written"
        );
    }

    #[test]
    fn the_last_line_of_a_player_that_was_still_writing_it_is_not_a_line_yet() {
        assert_eq!(
            the_lines_of(b"Failed to recognize file format."),
            Vec::<String>::new(),
            "a line without its end is not a line yet"
        );
    }

    #[test]
    fn a_line_with_no_newline_in_it_never_grows_a_buffer() {
        let mut stream = Vec::new();
        stream.extend(std::iter::repeat_n(b'x', LONGEST_LINE * 4));
        stream.extend_from_slice(b"\n[cplayer] Starting playback...\n");

        assert_eq!(
            the_lines_of(&stream),
            vec!["[cplayer] Starting playback..."],
            "the long run is dropped whole, and the line after it is read as the line it is"
        );
    }
}
