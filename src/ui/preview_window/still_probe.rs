//! What the pin actually shows while a relaunch has no source of its own drawing in it, sampled off
//! the composed desktop rather than from this app's bookkeeping.
//!
//! On a relaunch's release (`pin_playback::relaunch_pinned_player` ->
//! `pin_film_thumbnail::stand_the_outgoing_picture_from_its_dc`, `FreezeRoad::Dc` default) the frame is
//! copied from the source window's own DC, painted as the host's cover, flushed, then the registration
//! is dropped and the outgoing player ended (`stand_the_still`). Whether that still really covers the
//! pin is not internally observable — a DWM thumbnail cannot outlive its source's drawing — so the
//! pin's box is sampled on the desk: percentage of lit grid points at 20 Hz (`SAMPLE_EVERY`), from the
//! release to `AFTER_SWAP` past the swap.
//!
//! CONTRACT: every measurement writes exactly one `still probe result ...` line, whatever the end:
//! the swap (`note_swapped`), a newer relaunch (`start`), the pin going (`forget`) or `THE_BOUND`;
//! `start` with no host/box writes an `unavailable` line plus that `result` line (`announce_unmeasured`).
//!
//! The same sampler ruled out the deleted `hide` road (hiding the outgoing player to freeze it): on
//! glass a hidden source's thumbnail went black 18-71 ms after the hide and stayed black until the
//! swap — gaps of 415, 500, 520, 555 and 700 ms across five seeks (`ARCHITECTURE.md`,
//! `pin_playback::FreezeRoad`).
//!
//! Read via `surfaces::screen_pixels` (desktop `BitBlt` via `GetDC(NULL)`): asking a window for its
//! last presented frame answers black for a layered/D3D window, measuring the sampler not the pin.
//! Taskbar captures use the opposite route (`pin_taskbar_mirror::capture_window_pixels` never reads
//! the desktop DC). Gate: `RHP_PIN_TRACE` (`pin_trace::asked`, cached); unset -> `start` does nothing.

use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;
use std::time::{Duration, Instant};

use windows::Win32::Foundation::{HWND, RECT};

use super::pin_trace::{asked, note_pin_trace};

/// Sampling period: 20 Hz (resolves a 400-700 ms relaunch gap and its black).
const SAMPLE_EVERY: Duration = Duration::from_millis(50);

/// How long sampling continues past the swap, so a picture that only arrives with the swap is seen
/// arriving rather than assumed.
const AFTER_SWAP: Duration = Duration::from_millis(300);

/// Bound on a probe that never sees a swap (a relaunch that died): `VIDEO_START_WAIT_SECS` (10 s,
/// `video_playback::VIDEO_START_WAIT_SECS`) plus margin, so the thread never reads on forever.
const THE_BOUND: Duration = Duration::from_secs(12);

/// Grid side used to count lit percentage on both the pin sample and the captured-frame gate
/// (`pin_film_thumbnail::the_frames_lit_share`), so pin and still are measured identically.
pub(super) const GRID: u32 = 16;

/// One relaunch's measurement.
struct Probe {
    /// Outgoing player pid; `outgoing=` reads `engine_processes::is_running(pid)` on it.
    pid: u32,
    /// Host window handle (`isize`) the pin is drawn through; `z=` asks
    /// `pin_film_thumbnail::the_standing_source_process` which process its registration draws.
    host: isize,
    /// Screen-space `RECT` of the pin host's client area, captured in `start` while it had an area.
    area: RECT,
    /// Moment the measurement began (the release), zero point of every `t=+<N>ms`.
    started: Instant,
    /// Moment the still was painted (`note_painted`), or `None`; the measured gap runs from here to
    /// the swap, since before it the pin shows the outgoing player's own picture.
    painted_at: Option<Instant>,
    /// First sample time (ms since `started`) where `the_pin_is_lit` was 0 during the covered gap
    /// (painted, not yet swapped), or `None` if the pin never went black under the cover.
    black_at: Option<u128>,
    /// First sample time (ms since `started`) the outgoing source's own client read black (`Some(false)`
    /// from `pin_film_thumbnail::the_sources_picture_is_lit`), counted from the release; `None` if it
    /// stayed lit/unreadable. Separates a player that stopped drawing from a compositor that did.
    src_first_black_at: Option<u128>,
    /// Last readable source reading as percent (`0` or `100`), copied to `src_lit_at_swap` at swap.
    last_src: Option<u32>,
    /// `last_src` at the moment the picture changed hands, or `None` (unreadable at swap or no swap).
    src_lit_at_swap: Option<u32>,
    /// Moment the picture changed hands (`note_swapped`), or `None` until then.
    swapped_at: Option<Instant>,
    /// Whether `announce` already wrote the result line, so one measurement yields one result line.
    result: bool,
}

impl Probe {
    /// Write the single `still probe result` line, once (`self.result`).
    /// CONTRACT: `painted=yes` (road proven) iff a still was painted and no covered-gap sample read the
    /// pin black (`painted_at` is `Some`, `black_at` `None`); otherwise `painted=no` — black under the
    /// cover, or nothing painted (`Off` road, rejected `Dc` capture, or unmeasured). A caller passing
    /// `Some(note)` (`start`'s newer relaunch, `forget`) writes `still probe ended without a swap: <note>`
    /// first; `run`'s bound path passes `None`.
    fn announce(&mut self, note: Option<&str>) {
        if self.result {
            return;
        }
        self.result = true;
        if let Some(note) = note {
            note_pin_trace!("still probe ended without a swap: {note}");
        }
        let painted = match self.painted_at {
            Some(_) if self.black_at.is_none() => "yes",
            _ => "no",
        };
        note_pin_trace!(
            "still probe result painted={painted} black_at={} src_first_black_at={} src_lit_at_swap={}",
            match self.black_at {
                Some(t) => format!("+{t}ms"),
                None => "never".to_string(),
            },
            match self.src_first_black_at {
                Some(t) => format!("+{t}ms"),
                None => "never".to_string(),
            },
            match self.src_lit_at_swap {
                Some(pct) => format!("{pct}%"),
                None => "-".to_string(),
            },
        );
    }
}

/// The relaunch being measured, or `None` between relaunches: one at a time; a second seek announces
/// the older probe and replaces this record (`start`).
static PROBE: Mutex<Option<Probe>> = Mutex::new(None);

/// Whether the sampling thread is up: one thread serves all relaunches it spans (`start` spawns only
/// when `swap(true)` finds it false; see `the_measurement_is_over`).
static RUNNING: AtomicBool = AtomicBool::new(false);

/// Begin measuring a relaunch for outgoing player `pid`; called at the release in
/// `pin_film_thumbnail::stand_the_outgoing_picture_from_its_dc`, before the frame capture.
/// CONTRACT: gated on `pin_trace::asked()` (`RHP_PIN_TRACE`). Writes `note_the_covering_registration`
/// first, then needs `pin_film_host::film_host` and a non-empty box from
/// `pin_taskbar_mirror::client_area_on_the_screen`; either missing -> `announce_unmeasured`. Any older
/// probe is announced (`a newer relaunch is the one measured`) and replaced. Spawns the thread only
/// when `RUNNING` flips false -> true. The counted gap is paint -> swap (`note_painted`).
pub(super) fn start(pid: u32) {
    if !asked() {
        return;
    }
    // Record what this app believes the pin's box is drawn through (`pin_film_thumbnail::
    // note_the_covering_registration`) so a run can compare it with the Shell's answer.
    super::pin_film_thumbnail::note_the_covering_registration();
    let Some(host) = super::pin_film_host::film_host() else {
        announce_unmeasured(pid, "the pin has no host to be read from");
        return;
    };
    // SAFETY: the host is this app's own window; `client_area_on_the_screen` only reads its client box.
    let Some(area) = (unsafe { super::pin_taskbar_mirror::client_area_on_the_screen(host) }) else {
        announce_unmeasured(pid, "the pin's box is not on the screen");
        return;
    };
    let now = Instant::now();
    let Ok(mut held) = PROBE.lock() else {
        return;
    };
    // A newer relaunch does not swallow the older one's answer: announce it before replacing.
    if let Some(mut older) = held.take() {
        older.announce(Some("a newer relaunch is the one measured"));
    }
    *held = Some(Probe {
        pid,
        host: host.0 as isize,
        area,
        started: now,
        painted_at: None,
        black_at: None,
        src_first_black_at: None,
        last_src: None,
        src_lit_at_swap: None,
        swapped_at: None,
        result: false,
    });
    drop(held);

    if RUNNING.swap(true, Ordering::AcqRel) {
        return;
    }
    std::thread::spawn(run);
}

/// A measurement with nothing to measure still answers: an `unavailable` line naming `pid` and `why`,
/// then the same `still probe result painted=no ...` line every other end writes (`announce`).
fn announce_unmeasured(pid: u32, why: &str) {
    note_pin_trace!("still probe unavailable pid {pid}: {why}");
    note_pin_trace!(
        "still probe result painted=no black_at=never src_first_black_at=never src_lit_at_swap=-"
    );
}

/// The still was painted (`pin_film_thumbnail::stand_the_still`): the measured gap starts here (before
/// it the pin is the outgoing player's picture). No-op with no probe or if already painted.
pub(super) fn note_painted() {
    let Ok(mut held) = PROBE.lock() else {
        return;
    };
    let Some(probe) = held.as_mut() else {
        return;
    };
    if probe.painted_at.is_some() {
        return;
    }
    probe.painted_at = Some(Instant::now());
}

/// The picture changed hands (`pin_film_thumbnail::hand_the_picture_over`): write the result once
/// here (`announce`); sampling continues `AFTER_SWAP` to see the new picture arrive. No-op with no
/// probe or if already swapped.
pub(super) fn note_swapped() {
    let Ok(mut held) = PROBE.lock() else {
        return;
    };
    let Some(probe) = held.as_mut() else {
        return;
    };
    if probe.swapped_at.is_some() {
        return;
    }
    probe.swapped_at = Some(Instant::now());
    // Snapshot the outgoing source's last reading before the swap; after the replacement is adopted
    // `the_sources_picture_is_lit(pid)` answers `None` (`the_source_reading`).
    probe.src_lit_at_swap = probe.last_src;
    probe.announce(None);
}

/// Give the measurement up with `why` (the pin going; sole caller
/// `pin_film_thumbnail::forget_the_thumbnail_because`), writing `why` and the result if none yet
/// (`announce`). CONTRACT: a probe is never left unanswered; the thread sees the empty slot and exits
/// (`the_measurement_is_over`).
pub(super) fn forget(why: &str) {
    let Ok(mut held) = PROBE.lock() else {
        return;
    };
    if let Some(mut probe) = held.take() {
        probe.announce(Some(why));
    }
}

/// One sample's snapshot `(pid, host, area, started, painted_at, swapped_at)`.
type Step = (u32, isize, RECT, Instant, Option<Instant>, Option<Instant>);

/// Snapshot the current probe's fields under the lock, or `None` with no probe held, so pixels are
/// read without the lock.
fn the_step() -> Option<Step> {
    let held = PROBE.lock().ok()?;
    let probe = held.as_ref()?;
    Some((
        probe.pid,
        probe.host,
        probe.area,
        probe.started,
        probe.painted_at,
        probe.swapped_at,
    ))
}

/// Clear `RUNNING` and answer whether this thread is done: `true` when no probe waits, `false` when it
/// re-claims `RUNNING` to sample a probe that arrived in the gap.
/// ORDER: `RUNNING` is stored `false` *before* `PROBE` is checked. WHY: `start` stores the probe then
/// spawns only if `RUNNING.swap(true)` is `false`; clearing the flag after seeing an empty slot would let
/// a start in between find it up, spawn no thread, and leave a probe unsampled. `swap(true)` returning
/// `false` re-claims ownership of that probe.
fn the_measurement_is_over() -> bool {
    RUNNING.store(false, Ordering::Release);
    let waiting = PROBE.lock().ok().is_some_and(|held| held.is_some());
    !(waiting && !RUNNING.swap(true, Ordering::AcqRel))
}

/// Sampling thread loop: one `still probe t=+<N>ms ...` line per sample, the pin read off the composed
/// desktop (`the_pin_is_lit`) and the outgoing source's client beside it. CONTRACT: sets `black_at` only
/// inside the covered gap (painted, not swapped), `src_first_black_at` from the release whenever the
/// source reads black, `last_src` on every readable sample. Exits when no probe is left and
/// `the_measurement_is_over` says done; else samples until `AFTER_SWAP` after swap or `THE_BOUND`.
fn run() {
    loop {
        let Some((pid, host, area, started, painted_at, swapped_at)) = the_step() else {
            if the_measurement_is_over() {
                return;
            }
            continue;
        };
        let t = started.elapsed().as_millis();
        let lit = the_pin_is_lit(area);
        // Read the outgoing source's client beside the pin box: a black pin cannot say which side
        // stopped — lit source = compositor stopped drawing, black source = player stopped drawing
        // (`the_source_reading`; `facts` = vis/layered/topmost, `pin_film_thumbnail::the_sources_window_facts`).
        let source = super::pin_film_thumbnail::the_sources_picture_is_lit(pid);
        let facts = super::pin_film_thumbnail::the_sources_window_facts(pid);
        // `z` = process the standing registration in `host` draws per this app's record: `pid` (the
        // outgoing player), `other` (re-pointed), `none` (`pin_film_thumbnail::the_standing_source_process`).
        let drawn = super::pin_film_thumbnail::the_standing_source_process(HWND(host as *mut _));
        let z = match drawn {
            Some(drawn) if drawn == pid => "pid",
            Some(_) => "other",
            None => "none",
        };
        // This app's own honest facts: outgoing player process running? DWM registration standing? A
        // proven-still run reads `outgoing=ended thumb=unregistered`.
        let outgoing = if super::engine_processes::is_running(pid) {
            "alive"
        } else {
            "ended"
        };
        let thumb = if super::pin_film_thumbnail::a_registration_stands() {
            "registered"
        } else {
            "unregistered"
        };
        let state = if swapped_at.is_some() {
            "swapped"
        } else if painted_at.is_some() {
            "painted"
        } else {
            "waiting"
        };
        note_pin_trace!(
            "still probe t=+{t}ms pin lit={lit}% src lit={} vis={} layered={} topmost={} z={z} outgoing={outgoing} thumb={thumb} state={state}",
            the_source_reading(source),
            a_flag(facts.map(|facts| facts.0)),
            a_flag(facts.map(|facts| facts.1)),
            a_flag(facts.map(|facts| facts.2)),
        );

        let done = {
            let Ok(mut held) = PROBE.lock() else {
                RUNNING.store(false, Ordering::Release);
                return;
            };
            let Some(probe) = held.as_mut() else {
                RUNNING.store(false, Ordering::Release);
                return;
            };
            // Only the covered gap counts for `black_at`: before paint = outgoing picture, after swap =
            // replacement; a film opening on black is not a pin going black (`note_painted`).
            let covered = probe.painted_at.is_some() && probe.swapped_at.is_none();
            if covered && probe.black_at.is_none() && lit == 0 {
                probe.black_at = Some(t);
            }
            // Source readings count from the release, not only the covered gap (first black is the answer).
            if probe.src_first_black_at.is_none() && source == Some(false) {
                probe.src_first_black_at = Some(t);
            }
            if let Some(pct) = source.map(|lit| u32::from(lit) * 100) {
                probe.last_src = Some(pct);
            }
            let done = probe
                .swapped_at
                .is_some_and(|at| at.elapsed() >= AFTER_SWAP)
                || probe.started.elapsed() >= THE_BOUND;
            if done {
                if let Some(mut probe) = held.take() {
                    probe.announce(None);
                }
            }
            done
        };
        if done {
            if the_measurement_is_over() {
                return;
            }
            continue;
        }
        std::thread::sleep(SAMPLE_EVERY);
    }
}

/// Percentage (integer floor, 0..=100) of `GRID`x`GRID` points across the middle half of `area` lit on
/// the composed desktop (`surfaces::screen_pixels`); 0 on a failed/empty screen read. UNIT: percent.
/// WHY the middle half: the pin's chrome (caption strip, transport bar) sits along the band's edges, so
/// a lit bar over a black film would read as a picture.
/// shortcut: a genuinely black film (fade, black leader, dark scene) reads `0%` like a black hole; runs
/// must use a bright film (run book). Upgrade to comparing samples for a dark-film road.
fn the_pin_is_lit(area: RECT) -> u32 {
    let Some((pixels, width, height)) = super::surfaces::screen_pixels(area) else {
        return 0;
    };
    if width == 0 || height == 0 {
        return 0;
    }
    let stride = width as usize * 4;
    let (left, right) = (width / 4, width * 3 / 4);
    let (top, bottom) = (height / 4, height * 3 / 4);
    let mut lit = 0;
    for row in 0..GRID {
        let y = top + (bottom - top) * row / GRID;
        for column in 0..GRID {
            let x = left + (right - left) * column / GRID;
            let at = y as usize * stride + x as usize * 4;
            if pixels[at] | pixels[at + 1] | pixels[at + 2] != 0 {
                lit += 1;
            }
        }
    }
    // Every sample point is lit or not; count over the full grid = percentage.
    lit * 100 / (GRID * GRID)
}

/// Format a source reading `<pct>%|<state>`: `100%|ok` (`Some(true)`), `0%|black` (`Some(false)`),
/// `-|none` (`None`; never reported as black).
fn the_source_reading(lit: Option<bool>) -> &'static str {
    match lit {
        Some(true) => "100%|ok",
        Some(false) => "0%|black",
        None => "-|none",
    }
}

/// Format one window fact (`vis`/`layered`/`topmost`): `1`/`0` (`Some(bool)`), `-` (`None`).
fn a_flag(asked: Option<bool>) -> &'static str {
    match asked {
        Some(true) => "1",
        Some(false) => "0",
        None => "-",
    }
}

#[cfg(test)]
mod tests {
    use super::super::tests::the_room_to_itself;
    use super::*;

    fn a_probe(painted: bool) -> Probe {
        let now = Instant::now();
        Probe {
            pid: 0,
            host: 0,
            area: RECT::default(),
            started: now,
            painted_at: painted.then_some(now),
            black_at: None,
            src_first_black_at: None,
            last_src: None,
            src_lit_at_swap: None,
            swapped_at: None,
            result: false,
        }
    }

    /// One result line per measurement: painted + never black -> `painted=yes black_at=never`; a black
    /// sample in the gap -> `painted=no black_at=+Nms`; a second end writes nothing; a given-up probe
    /// writes the reason line then the result.
    #[test]
    fn the_still_probe_answers_once_and_says_what_it_saw() {
        // The trace buffer is process-wide, so the tests that read it go one at a time.
        let _room = the_room_to_itself();

        super::super::pin_trace::clear_noted();

        let mut proven = a_probe(true);
        proven.swapped_at = Some(Instant::now());
        proven.announce(None);
        proven.announce(Some("the pin is going"));
        let lines = super::super::pin_trace::noted_lines();
        assert_eq!(
            lines.len(),
            1,
            "a still that was never read black is the road proven, and one end is one line:              {lines:?}"
        );
        assert!(
            lines[0]
                .starts_with("still probe result painted=yes black_at=never src_first_black_at="),
            "{lines:?}"
        );

        super::super::pin_trace::clear_noted();
        let mut black = a_probe(true);
        black.black_at = Some(142);
        black.swapped_at = Some(Instant::now());
        black.announce(None);
        let lines = super::super::pin_trace::noted_lines();
        assert_eq!(lines.len(), 1, "one result for one measurement: {lines:?}");
        assert!(
            lines[0].starts_with("still probe result painted=no black_at=+142ms "),
            "a pin read black inside the gap is not the road proven: {lines:?}"
        );

        super::super::pin_trace::clear_noted();
        let mut unpainted = a_probe(false);
        unpainted.announce(Some("the pin is going"));
        let lines = super::super::pin_trace::noted_lines();
        assert_eq!(
            lines.len(),
            2,
            "a measurement given up says why and then what it had: {lines:?}"
        );
        assert_eq!(
            lines[0],
            "still probe ended without a swap: the pin is going"
        );
        assert!(
            lines[1].starts_with("still probe result painted=no black_at=never"),
            "and a road with no still in it never claims one was painted: {lines:?}"
        );
        super::super::pin_trace::clear_noted();
    }

    /// The source's own client is reported beside the pin: `100%|ok` (lit source under black pin =
    /// compositor stopped drawing) vs `0%|black` (player stopped drawing) vs `-|none` (no answer, never
    /// black). `src_first_black_at` = first black reading; `src_lit_at_swap` = last reading at swap.
    #[test]
    fn the_source_is_read_beside_the_pin_and_says_which_of_the_two_went_black() {
        // Both tests announce into the one process-wide trace buffer, so they run one at a time.
        let _room = the_room_to_itself();

        assert_eq!(the_source_reading(Some(true)), "100%|ok");
        assert_eq!(the_source_reading(Some(false)), "0%|black");
        assert_eq!(the_source_reading(None), "-|none");
        assert_eq!(
            (a_flag(Some(true)), a_flag(Some(false)), a_flag(None)),
            ("1", "0", "-"),
            "a fact no window answered is not a zero"
        );

        // First black reading of the source, and its last reading before the swap.
        super::super::pin_trace::clear_noted();
        let mut probe = a_probe(true);
        probe.src_first_black_at = Some(72);
        probe.last_src = Some(0);
        probe.swapped_at = Some(Instant::now());
        probe.src_lit_at_swap = probe.last_src;
        probe.announce(None);
        let lines = super::super::pin_trace::noted_lines();
        let result = lines
            .iter()
            .find(|line| line.starts_with("still probe result"))
            .unwrap_or_else(|| {
                panic!("the source's readings are written with the pin's: {lines:?}")
            });
        assert!(
            result.ends_with("src_first_black_at=+72ms src_lit_at_swap=0%"),
            "where the source first went black, and what it was at the swap: {result}"
        );
        super::super::pin_trace::clear_noted();
    }
}
