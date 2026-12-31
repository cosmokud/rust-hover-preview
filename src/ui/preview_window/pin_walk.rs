//! Pin walk through a folder: playlist state (`PinStep`), the off-thread planner (`PinJob`,
//! `PIN_JOBS`, `spawn_pin_planner`), pick/install sync helpers, the failure mark, and the pin
//! hand-off helpers (default app, Open With dialog, reveal in Explorer).

use super::*;

use crate::formats::lists;
use crate::formats::routing::NavCategory;
use std::hash::{Hash, Hasher};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::{SystemTime, UNIX_EPOCH};

/// Fisher-Yates shuffle of `rest` (`i` from `len-1` down to `1`, swapping `rest[i]` with
/// `rest[roll() % (i + 1)]`); callers prepend the showing file as the playlist head.
///
/// WHY drawn once per spawn/respawn: a fixed `PinStep::order` makes every step the next file of
/// the same permutation rather than a fresh draw (a draw is what `Previous` must never be); the
/// head is never shuffled (`PinStep::order`, `around_the_showing_file`).
fn shuffle_rest(rest: &mut [PathBuf]) {
    for i in (1..rest.len()).rev() {
        rest.swap(i, roll() % (i + 1));
    }
}

/// Files of `list` accepted by `claims`: the shuffled pool for one anchor kind.
///
/// CONTRACT: the shuffled pool holds only the anchor's own category (Audio, Video, or Images;
/// `crate::formats::lists::{AUDIO,VIDEO,IMAGE}::claims`), never another kind's files; the showing
/// file `at` is still kept as head even when it is not in the pool (`answer_pin_job`).
fn kind_of_the_list(list: &[PathBuf], claims: impl Fn(&Path) -> bool) -> Vec<PathBuf> {
    list.iter().filter(|path| claims(path)).cloned().collect()
}

/// Ensure the showing file `at` is on `order` exactly once, in the slot the walk stands on.
///
/// CONTRACT: empty `order` -> no-op (`PinStep::advance` returns `None`); `at` on `order` -> keep
/// only its first occurrence (`same_file`), order otherwise untouched (never moves a file or
/// redraws the permutation); `at` absent -> insert at `standing`'s index (`same_file`), else at
/// the head when `standing` is `None` or not on `order`, clamped to `order.len()`.
///
/// WHY: `pin_navigation::step_to` locates `at` by `same_file`; absent `at`, forward answers
/// `order.first()` and backward answers `order.last()` (a Previous landing on a file the user
/// never came from); a duplicate `at` gives two slots a step back can land on.
fn around_the_showing_file(order: &mut Vec<PathBuf>, at: &Path, standing: Option<&Path>) {
    if order.is_empty() {
        // Empty playlist: nothing to walk; inserting `at` would make a one-file playlist that can
        // only self-step (`PinStep::advance` returns `None`).
        return;
    }

    if order.iter().any(|file| pin_navigation::same_file(file, at)) {
        // Keep the first occurrence of `at` (the slot a step reaches); drop later duplicates.
        let mut kept = false;
        let mut walked: Vec<PathBuf> = Vec::with_capacity(order.len());
        for file in std::mem::take(order) {
            if pin_navigation::same_file(&file, at) {
                if kept {
                    continue;
                }
                kept = true;
            }
            walked.push(file);
        }
        *order = walked;
        return;
    }

    // Absent: insert at the slot of `standing` (the carried `PinStep::at`), else at the head for a
    // fresh spawn (`answer_pin_job`), clamped to `order.len()`.
    let slot = standing
        .and_then(|standing| {
            order
                .iter()
                .position(|file| pin_navigation::same_file(file, standing))
        })
        .unwrap_or(0)
        .min(order.len());

    order.insert(slot, at.to_path_buf());
}

/// Pseudo-random `usize` roll for the playlist shuffle.
///
/// Source: Unix-epoch nanoseconds XOR a per-run `DRAWN` counter times the golden-ratio constant,
/// hashed with `DefaultHasher`. WHY clock+counter, not the clock alone: two steps a moment apart
/// must not land on the same file when the clock barely moves; nothing is seeded from the path.
/// XREF: `src/readers/audio_seek.rs::anywhere` draws a fraction the same way.
fn roll() -> usize {
    static DRAWN: AtomicU64 = AtomicU64::new(0);

    let clock = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|since| since.as_nanos() as u64)
        .unwrap_or(0);
    let throw = clock
        ^ DRAWN
            .fetch_add(1, Ordering::Relaxed)
            .wrapping_mul(0x9E37_79B9_7F4A_7C15);

    let mut hasher = std::collections::hash_map::DefaultHasher::new();
    throw.hash(&mut hasher);

    hasher.finish() as usize
}

/// A step the pin's own walk has taken, and the playlist it steps through.
///
/// `at` is where the walk stands after its last step; `from` is the file the ask was made from.
/// A file that cannot be shown is stepped over (`step_over`, `pin_step_off`) without being
/// installed, so the walk can stand ahead of the pin's own path: the pin keeps showing its
/// previous file while `at` moves on.
#[derive(Clone)]
pub(crate) struct PinStep {
    /// The file the walk last landed on; the next step is taken from it (`advance`).
    pub(super) at: PathBuf,
    /// The file the ask was made from, matched against `pinned_path()` by the `PinAnswered`
    /// handler (`src/ui/preview_window/event_loop.rs`); equals `at` when the step moved nothing
    /// (empty order, `step == 0`, or `jump` already on that end).
    ///
    /// The first step runs on the planner thread, so by the time the loop holds the walk `at` is
    /// already the landed file; a late answer for a file the pin has left is dropped
    /// (`PreviewMessage::PinAnswered`).
    pub(super) from: PathBuf,
    /// Step direction: `1` forward along `order`, `-1` backward; `0` only for an order-only ask
    /// (`step == 0` with `to_the_end: None`, e.g. `ask_the_walk_again`). A jump sets it to `1` for
    /// `End` and `-1` for `Home` (`answer_pin_job`).
    pub(super) direction: i32,
    /// Jump target when `step == 0`: `Some(false)` = first file, `Some(true)` = last file
    /// (`jump_pinned_file`); `None` for a step or an order-only ask.
    pub(super) to_the_end: Option<bool>,
    /// The playlist the walk steps through. Linear: the folder's list
    /// (`pin_navigation::list_for`) as-is. Shuffled: permutation anchored by
    /// `around_the_showing_file` (fresh spawn: showing file at index 0, shuffled pool after it;
    /// later asks: carried order reconciled with the pool). Recomputed by `answer_pin_job` on
    /// each ask, so every step is along this order, never a fresh draw.
    pub(super) order: Vec<PathBuf>,
    /// Count of files stepped over without being shown (`step_over`). Bounded so an all-failing
    /// folder ends at the failure mark instead of cycling: `step_over` refuses once
    /// `missed >= order.len().saturating_sub(1)`. A planner-answered walk starts at 0 (`answer_pin_job`);
    /// `advance` (navigation) never bumps it.
    pub(super) missed: usize,
    /// Whether `order` is a shuffled playlist: true only for an anchor of Audio, Video, or Images
    /// with `config.pin_mode_{audio,video,image}_shuffle` on (`answer_pin_job`); false means the
    /// folder's own order.
    pub(super) shuffle: bool,
    /// How far forward this walk has walked along `order` since the permutation was spawned: the
    /// measure of whether a shuffle is spent.
    ///
    /// INVARIANT: forward steps (`direction >= 0`) increment `(progress + 1).min(order.len())`,
    /// back steps decrement (`saturating_sub(1)`); `jump` writes `0` (head) or `order.len()`
    /// (end); a respawn resets to `1`; `answer_pin_job` carries the session's value.
    ///
    /// GOTCHA: spent-ness is not position. The last file is reached both by walking forward
    /// (`progress >= order.len() - 1`) and by wrapping back from the head (`progress == 0`); only
    /// a forward step from the last file with the higher count respawns the permutation
    /// (`advance`, and the planner's folder respawn in `answer_pin_job`). Otherwise a Previous
    /// walking round to the end would make the next Next draw a file the user never came from.
    pub(super) progress: usize,
    /// Anchor category of the walk: the ask's `anchor` if given (`PinJob::Walk.anchor`), else
    /// `pin_navigation::wanted_category(at, config)` (`None` when no kind claims `at`). Carried
    /// in later asks so an Audio-anchored walk stays Audio after stepping onto another kind
    /// (`pin_walk_anchor`, `list_for`, `answer_pin_job`).
    pub(super) anchor: Option<NavCategory>,
}

impl PinStep {
    /// The file this walk was asked from (`PinStep::from`); matched against `pinned_path()` by
    /// the `PinAnswered` handler.
    pub(super) fn from(&self) -> &Path {
        &self.from
    }

    /// Advance one step via `advance(self.direction)`: the landed file (walk now standing on
    /// it), or `None` when there is nowhere to step (empty order, single-file shuffle).
    ///
    /// ORDER: the entry point every press and end-of-file road reaches through `answer_pin_job`
    /// (caption Next/Previous, film end `video_retire::answer_native_pass_end`, sound end
    /// `audio_engine::wrap_audio_player` / `end_a_sound_a_pin_took_up`). A step moves along the
    /// stored `order` (next/previous entry), never a draw.
    pub(super) fn step(&mut self) -> Option<PathBuf> {
        self.advance(self.direction)
    }

    /// Move the walk to the playlist's first (`to_the_end == false`) or last (`to_the_end == true`)
    /// file and return it; `None` when `order` is empty or `at` is already there.
    ///
    /// WHY a jump, not a step: `advance` wraps at both ends, so a step back from the first file
    /// lands on the last — the wrong end for "go to the beginning". CONTRACT: on `None`,
    /// `at`/`progress` are untouched; on success sets `progress = order.len()` for the last file
    /// and `0` for the first, so the shuffle reads spent at the end and fresh at the head
    /// (`progress`). A no-op reload for a key that moved nothing avoids a flicker (`jump_pinned_file`).
    pub(super) fn jump(&mut self, to_the_end: bool) -> Option<PathBuf> {
        let next = if to_the_end {
            self.order.last().cloned()?
        } else {
            self.order.first().cloned()?
        };

        if pin_navigation::same_file(&next, &self.at) {
            return None;
        }

        self.at = next;
        // Jump writes the spent/fresh extreme to match where it lands (last -> len, head -> 0):
        // neither a forward nor a back step for the count (`progress`).
        self.progress = if to_the_end { self.order.len() } else { 0 };
        Some(self.at.clone())
    }

    /// Advance forward over a file that could not be shown: `advance(1)`, incrementing `missed`.
    ///
    /// CONTRACT: `None` when `missed >= order.len().saturating_sub(1)` (every other file already
    /// tried; checked before `missed` is bumped), when `advance(1)` returns `None` (empty order,
    /// single-file shuffle), or when the step lands back on `at` (non-shuffle single-file
    /// order). `missed` stays bumped when `advance` returns `None`.
    ///
    /// WHY forward only: whether the failed press was Next or Previous, the broken file is
    /// skipped forward so the folder can still be walked past with Next; stepping back would
    /// land on the file the walk came from.
    pub(super) fn step_over(&mut self) -> Option<PathBuf> {
        if self.missed >= self.order.len().saturating_sub(1) {
            return None;
        }
        self.missed += 1;
        let leaving = self.at.clone();
        let next = self.advance(1)?;
        if pin_navigation::same_file(&next, &leaving) {
            return None;
        }
        Some(next)
    }

    /// Move along the playlist without recording the file left; shared by `step` (navigation) and
    /// `step_over` (failed file).
    ///
    /// CONTRACT:
    ///
    /// - Re-anchors to `self.at` inside `order` (`pin_navigation::step_to`, `same_file`), so a
    ///   press while the last landed file is still loading continues the same playlist.
    /// - Shuffled walk at the last file with `direction >= 0` and `progress >= order.len() - 1`:
    ///   respawns from the order in hand (head `at` + `shuffle_rest` of the rest), sets
    ///   `progress = 1`, returns `order[1]`; `None` when no other file exists. `answer_pin_job`
    ///   respawns from the fresh folder pool instead, so files added since join there.
    /// - Otherwise `step_to` along `order`: linear wraps at both ends; a file no longer on
    ///   `order` lands on `order.first()` (`direction >= 0`) or `order.last()` (`direction < 0`).
    /// - Shuffled self-step (`same_file(next, at)`) is `None` (single-file shuffle).
    /// - Updates `progress`: forward `(progress + 1).min(order.len())`, back `saturating_sub(1)`.
    fn advance(&mut self, direction: i32) -> Option<PathBuf> {
        if self.order.is_empty() {
            return None;
        }
        // Spent shuffle stepped forward from its last file: respawn from the order in hand
        // rather than wrapping (a single-file shuffle has no rest -> None). Only forward arrival
        // counts: a back step from the head wraps to the last file with `progress == 0`, and the
        // next Next walks round to the head (the file the pin was taken up on), not a new
        // permutation (`progress`).
        if direction >= 0
            && self.shuffle
            && self.progress >= self.order.len().saturating_sub(1)
            && self
                .order
                .last()
                .is_some_and(|last| pin_navigation::same_file(last, &self.at))
        {
            let at = self.at.clone();
            let mut rest: Vec<PathBuf> = self
                .order
                .iter()
                .filter(|file| !pin_navigation::same_file(file, &at))
                .cloned()
                .collect();
            if rest.is_empty() {
                return None;
            }
            shuffle_rest(&mut rest);
            self.order = std::iter::once(at).chain(rest).collect();
            self.at = self.order[1].clone();
            // New permutation: head (`order[0]`) plus `order[1]` walked -> `progress = 1` for the
            // order in hand, not the spent one's count.
            self.progress = 1;
            return Some(self.at.clone());
        }
        // Normal step along the order (`pin_navigation::step_to`): wraps at both ends; a file not
        // on the order lands on the first entry forward, the last entry backward.
        let next = pin_navigation::step_to(&self.at, &self.order, direction)?;
        // Single-file shuffle: stepping onto itself is no step; answering with the file already
        // on screen would keep the walk going round forever (`step_over` bounds on the same
        // answer).
        if self.shuffle && pin_navigation::same_file(&next, &self.at) {
            return None;
        }
        self.at = next;
        if direction >= 0 {
            self.progress = (self.progress + 1).min(self.order.len());
        } else {
            self.progress = self.progress.saturating_sub(1);
        }
        Some(self.at.clone())
    }
}

/// Planner walk-wait state: a `PinArc` spinner for a folder read, not a media load.
///
/// No `PinLoad`/frame decode is in flight; the next file is unknown while the planner reads the
/// folder. Uses the same `PinArc` delay (`load_spinner_delay`) and `SPINNER_TURN_MS` cadence as
/// a load arc, painted by `src/ui/preview_window/loading_paint.rs::paint_pin_spinner`;
/// `event_loop.rs` clears it on `PinAnswered` or after `PIN_JOB_GIVEUP`.
pub(super) type PinWait = PinArc;

/// Ask the planner for a step (`step` = ±1) along the pin's walk (`PinJob::Walk`); always
/// returns `None` (the answer arrives later as `PreviewMessage::PinAnswered`, installed in
/// `src/ui/preview_window/event_loop.rs`).
///
/// CONTRACT: `None` when no pin is up (`pinned_path()` is `None`) or the ask failed to queue
/// (`ask_pin_walk` false: `CONFIG`/`PIN_JOBS` lock poisoned); `*wait` is armed only when the
/// ask was queued. The folder read is off-thread because `pin_navigation::list_for` does a
/// `read_dir` plus per-file kind probes and per-kind reader-availability checks (registry
/// `CLSIDFromProgID` reads via `formats::codecs::prog_id_installed`), which must not run on
/// the message-pumping preview thread.
pub(super) fn step_pinned_file(
    step: i32,
    wait: &mut Option<PinWait>,
    anchor: Option<NavCategory>,
) -> Option<PinStep> {
    let at = pinned_path()?;

    if !ask_pin_walk(at, step, anchor) {
        return None;
    }

    // Start the wait clock when the ask is queued, not when the planner picks it up, so a busy
    // planner does not delay the spinner past the same `spinner_delay` a load uses.
    *wait = Some(PinWait::new());

    None
}

/// Ask the planner to put the pin's walk on the first (`to_the_end == false`) or last
/// (`to_the_end == true`) file of its playlist (`PinJob::Walk` with `step: 0`,
/// `to_the_end: Some(to_the_end)`); always returns `None` (answer arrives as `PinAnswered`).
///
/// CONTRACT: `None` when no pin is up or the ask failed to queue; `*wait` armed only when
/// queued. `step: 0` leaves `walk.at == walk.from`, so `answer_pin_job` reads the order and calls
/// `PinStep::jump` on it without stepping off the file.
pub(super) fn jump_pinned_file(
    to_the_end: bool,
    wait: &mut Option<PinWait>,
    anchor: Option<NavCategory>,
) -> Option<PinStep> {
    let at = pinned_path()?;

    if !ask_pin_walk_jump(at, to_the_end, anchor) {
        return None;
    }

    *wait = Some(PinWait::new());

    None
}
/// Anchor category for a walk ask: the pin's held walk (`PinUp::walk`) when one exists, else the
/// loop-local `walk` fallback, then that walk's `anchor`.
///
/// CONTRACT: the held walk is chosen before `.anchor` is read, so a held walk with
/// `anchor: None` returns `None` rather than falling through to `walk`. `None` makes
/// `answer_pin_job` resolve `pin_navigation::wanted_category(at, config)` (first press, or after
/// a listing pick cleared the walk).
///
/// The walk lives with the pin (`PinUp::walk`), so nothing has to clear it when a pin ends; a
/// pin taken up after a previous one holds no walk and anchors on its own file.
pub(super) fn pin_walk_anchor(walk: &Option<PinStep>) -> Option<NavCategory> {
    pin_state()
        .as_ref()
        .and_then(|state| state.walk())
        .or(walk.as_ref())
        .and_then(|walk| walk.anchor)
}

/// Slow work the pin hands to its planner thread (`spawn_pin_planner`); `PIN_JOBS` holds one job
/// at a time.
///
/// WHY off-thread: the preview thread drains window messages, so slow work there blocks painting
/// and button response (`spawn_pin_planner`). Each arm touches disk/registry/Shell: `Walk` scans
/// a folder (`pin_navigation::list_for`), probes kinds (`routing::kind_of_name`,
/// `routing::kind_of`), and checks reader availability (registry `CLSIDFromProgID` via
/// `formats::codecs::prog_id_installed`); `OpenWith` asks the Shell association
/// (`AssocQueryStringW` via `pin_model::default_app_name`).
pub(super) enum PinJob {
    /// The folder's list for a step of the pin's own walk (`answer_pin_job`).
    ///
    /// CONTRACT: `config` and `session` are `Box`ed so `PinJob` stays small in the `PIN_JOBS`
    /// slot; both are snapshotted on the preview thread before queueing (`ask_the_planner`), so
    /// the planner reads neither `CONFIG` nor `PIN_STATE`.
    Walk {
        at: PathBuf,
        step: i32,
        /// Category the walk is anchored on, or `None` to resolve it from `at`
        /// (`pin_navigation::wanted_category(at, config)`); carried in `PinStep::anchor` so
        /// later presses reuse the first file's category (`list_for`).
        anchor: Option<NavCategory>,
        /// Jump target when the ask is a jump rather than a step: `Some(false)` = first file
        /// (`Home`/`PageTop`), `Some(true)` = last (`End`/`PageBottom`); `None` for a step or an
        /// order-only ask (`jump_pinned_file`).
        to_the_end: Option<bool>,
        config: Box<AppConfig>,
        /// The pin's own walk this press continues (`session_walk`), or `None` when the pin holds
        /// none (first press / after a pick cleared it). `Box`ed and carried so the planner never
        /// reads `PIN_STATE`; `answer_pin_job` reconciles its `order` against the fresh list.
        session: Option<Box<PinStep>>,
    },
    /// Shell default-app name for the hand-off button: `answer_pin_job` returns
    /// `PinPlanned::OpenWith { path, name: default_app_name(path) }`.
    OpenWith { path: PathBuf },
}

/// Planner job slot and wake-up: `(Mutex<Option<PinJob>>, Condvar)`.
///
/// Newest wins: `queue_pin_job` overwrites any queued job; the planner takes the slot's job
/// (`pending.take()`) before answering, so while one job runs the slot is `None` until the next
/// is queued. WHY no queue: a user holding Next is asking for one walk, not one per file, and a
/// queue would spend the planner reading folders nobody waits for.
pub(super) type PinJobSlot = (Mutex<Option<PinJob>>, Condvar);
pub(super) static PIN_JOBS: Lazy<PinJobSlot> = Lazy::new(|| (Mutex::new(None), Condvar::new()));

/// How long `event_loop.rs` keeps `pin_walk_wait` before clearing the wait spinner.
///
/// UNIT: 15 s. WHY: a planner job that never answers (e.g. a folder on a dead network share)
/// must not leave the arc turning forever; the pin keeps showing its current file. ORDER: the
/// give-up runs before the message drain, so an answer landing after it still installs
/// (`src/ui/preview_window/event_loop.rs`). XREF: `src/ui/preview_window/video_playback.rs::player_wait`
/// bounds the player-start wait the same way (`VIDEO_START_WAIT_SECS`, 10 s).
pub(super) const PIN_JOB_GIVEUP: Duration = Duration::from_secs(15);

/// Clone of the pin's held walk (`PinUp::walk`), if any, for `PinJob::Walk.session`.
///
/// Carried without matching the file the ask is about: `advance` re-anchors to that file in the
/// carried order, so a press made while the last landed file is still loading steps the same
/// playlist instead of drawing another (`answer_pin_job`). The lock is dropped here, never held
/// across the planner's folder read.
fn session_walk() -> Option<PinStep> {
    pin_state().as_ref().and_then(|state| state.walk()).cloned()
}

/// Remove and return the pin's held walk (`PinUp::walk`), leaving the pin holding none.
///
/// Caller: `src/ui/preview_window/event_loop.rs` `pin_media_failed_before_a_frame` arm, feeding
/// `pin_step_off(take_pin_walk(), &mut pin_walk)` so the stepped walk is queued in `pin_walk`
/// for the next pick; the pin keeps showing its previous file until the next file lands.
pub(super) fn take_pin_walk() -> Option<PinStep> {
    pin_state()
        .as_mut()
        .and_then(|state| state.walk_mut())
        .and_then(|held| held.take())
}

/// Sync the answered walk onto the pin's held walk (`PinUp::walk`) without moving the pin.
///
/// CONTRACT:
///
/// - Held walk exists: copies `order`, `shuffle`, `anchor` only; keeps the held walk's `at`,
///   `from`, `direction`, `to_the_end`, `missed`, `progress` (the pin has not moved; the next
///   press re-anchors to its file in this order).
/// - Held walk is `None` and the answer is order-only (`walk.direction == 0 &&
///   walk.to_the_end.is_none()`, i.e. `ask_the_walk_again`): stores the whole walk; the band's
///   rows then come from `walk.order`.
/// - Held walk is `None` and the answer is not order-only (e.g. a `jump`, direction ±1): no-op;
///   the install that shows the landed file stores the walk (`install_walk`).
///
/// ORDER: called by the `PinAnswered` handler before deciding whether to set loop `pin_walk`;
/// `src/ui/preview_window/event_loop.rs` accepts a walk answer only while pinned and
/// `pinned_path() == walk.from()`, and sets `pin_walk` only when `from != at`.
pub(super) fn pin_walk_synced_its_playlist(walk: &PinStep) {
    let Some(mut state) = pin_state() else {
        return;
    };
    let Some(held) = state.walk_mut() else {
        return;
    };

    match held {
        Some(held) => {
            held.order = walk.order.clone();
            held.shuffle = walk.shuffle;
            held.anchor = walk.anchor;
        }
        None if walk.direction == 0 && walk.to_the_end.is_none() => *held = Some(walk.clone()),
        None => {}
    }
}

/// Take the next file the pin should show: `(path, walk, user_named)`.
///
/// Precedence (each `take`s its slot): `pin_pick` (listing pick / drop / box-wait retry), then
/// `held_pick` (a pick held while a hover load was in flight), then `swap_requested` (bubble
/// restore), then the parked walk's `at` — the last only when `!awaiting` (a box wait is still
/// pending; the plan would only find the same wait). Returns `None` when all are empty.
///
/// CONTRACT: the returned walk is the parked walk unless `path` is neither the same file nor in
/// the same folder as `walk.at` (`same_file`/`same_folder`), in which case `None` (a pick
/// elsewhere starts a fresh walk anchored on the picked file). A pick in the walk's folder
/// keeps the playlist: the next press re-anchors to the file on screen in that order
/// (`PinUp::walk`). `user_named` = (`pin_pick` or `swap_requested` was populated before the
/// takes) and (`walk` is `None` or `!pin_navigation::same_file(&walk.at, &path)`); the
/// `Update Preview` gate in `src/ui/preview_window/event_loop.rs` (`pin_pick_dropped ||
/// pin_update_enabled() || !user_named`) governs only user-named picks, never a retried walk step
/// (`src/ui/preview_window/pin_drop.rs`).
pub(super) fn take_pin_pick(
    pin_pick: &mut Option<PathBuf>,
    held_pick: &mut Option<PathBuf>,
    swap_requested: &mut Option<PathBuf>,
    walk: &mut Option<PinStep>,
    awaiting: bool,
) -> Option<(PathBuf, Option<PinStep>, bool)> {
    // Read before the takes empty the slots: `named` is true only for `pin_pick` or
    // `swap_requested` (a `held_pick` is not a naming road).
    let named = pin_pick.is_some() || swap_requested.is_some();
    let stepped = (!awaiting)
        .then(|| walk.as_ref().map(|step| step.at.clone()))
        .flatten();
    let path = pin_pick
        .take()
        .or_else(|| held_pick.take())
        .or_else(|| swap_requested.take())
        .or_else(|| stepped.clone())?;

    // Camera flag: set only when the taken path is the parked walk's `at` and no naming slot was
    // populated (`!named`) — the pin simply walked to it. `pin_playlist::STEPPED` centres the row
    // when it is out of sight (`pin_playlist::the_camera_follows_the_walk`); a hand-named file
    // skips `STEPPED` and only gets `keep_the_selection_in_sight` (minimal scroll, no centre).
    if stepped.as_deref() == Some(path.as_path()) && !named {
        pin_playlist::the_camera_follows_the_walk();
    }
    // `user_named`: only `pin_pick`/`swap_requested` count as naming, and a retried walk step
    // (`same_file(walk.at, path)`) is the walk's own pick, not the user's.
    let user_named = named
        && !walk
            .as_ref()
            .is_some_and(|step| pin_navigation::same_file(&step.at, &path));
    let mut step = walk.take();
    if step.as_ref().is_some_and(|step| {
        !pin_navigation::same_file(&step.at, &path) && !pin_navigation::same_folder(&step.at, &path)
    }) {
        step = None;
    }
    Some((path, step, user_named))
}

/// Walk held by the pin after showing `path`: `walk` (the walk arriving with the file) wins;
/// else `held` is kept when `held.at` and `path` share a folder (`same_folder`); else `None`
/// starts fresh.
///
/// WHY keep `held` in the same folder: a file named in the walk's folder moves the pointer, so
/// the next press re-anchors to it in the held playlist (`answer_pin_job`, `take_pin_pick`).
/// Caller: `src/ui/preview_window/pin_install.rs::install_pinned_media`.
pub(super) fn install_walk(
    held: Option<PinStep>,
    walk: Option<PinStep>,
    path: &Path,
) -> Option<PinStep> {
    walk.or_else(|| held.filter(|held| pin_navigation::same_folder(&held.at, path)))
}

/// Queue a walk step ask for `at` (`PinJob::Walk`, `to_the_end: None`); `true` when queued.
///
/// CONTRACT: `false` when `CONFIG` or `PIN_JOBS` lock is poisoned (`ask_the_planner`), so the
/// caller leaves the spinner down for a question never asked. WHY snapshot here: `CONFIG` is
/// cloned and its guard dropped, and the pin's held walk cloned into `session`
/// (`session_walk`), before `queue_pin_job` — the planner must not lock `CONFIG` or `PIN_STATE`
/// across a folder read (`answer_pin_job`).
pub(super) fn ask_pin_walk(at: PathBuf, step: i32, anchor: Option<NavCategory>) -> bool {
    ask_the_planner(PinWalkAsk {
        at,
        step,
        anchor,
        to_the_end: None,
    })
}

/// Queue a jump ask (`PinJob::Walk` with `step: 0`, `to_the_end: Some(to_the_end)`); `true` when
/// queued. The question a `Home`/`End` (or `PageTop`/`PageBottom`) the page caret or band did not
/// take asks (`jump_pinned_file`); the planner reads the order and `answer_pin_job` calls
/// `PinStep::jump` on it.
pub(super) fn ask_pin_walk_jump(
    at: PathBuf,
    to_the_end: bool,
    anchor: Option<NavCategory>,
) -> bool {
    ask_the_planner(PinWalkAsk {
        at,
        step: 0,
        anchor,
        to_the_end: Some(to_the_end),
    })
}

/// Parameters of a walk ask before it becomes a `PinJob::Walk`: source file `at`, signed `step`
/// (`0` for jump/order-only), anchor category, and `to_the_end` for a jump (`ask_pin_walk`,
/// `ask_pin_walk_jump`).
struct PinWalkAsk {
    at: PathBuf,
    step: i32,
    anchor: Option<NavCategory>,
    to_the_end: Option<bool>,
}

/// Snapshot `CONFIG` and the pin's walk, then queue one `PinJob::Walk`; `true` when queued.
///
/// CONTRACT: `false` if `CONFIG` lock fails or `PIN_JOBS` lock fails (`queue_pin_job`). Locks
/// are released before the job is queued.
fn ask_the_planner(ask: PinWalkAsk) -> bool {
    let Some(config) = CONFIG.lock().ok().map(|config| config.clone()) else {
        return false;
    };

    let session = session_walk().map(Box::new);

    queue_pin_job(PinJob::Walk {
        at: ask.at,
        step: ask.step,
        to_the_end: ask.to_the_end,
        anchor: ask.anchor,
        config: Box::new(config),
        session,
    })
}

/// Re-ask the pin's walk with `step: 0` for the mode that now applies; the pin keeps its file.
///
/// Callers: `PreviewMessage::PinWalkAgain` handler in `src/ui/preview_window/event_loop.rs`,
/// sent by `pin_playlist::toggle` (band opens -> folder's sounds via
/// `pin_navigation::nav_mode_for`; band closes -> `pin_nav_audio`) and by
/// `pin_menu::toggle_pin_audio_shuffle` while the band is open, plus `ask_the_bands_playlist`.
///
/// Asked with `step: 0` and `pin_walk_anchor(&None)` (held walk's anchor, or `None`); the answer
/// leaves `at == from`, so `event_loop.rs` does not queue a pick, and `pin_walk_synced_its_playlist`
/// only syncs the order (or stores the whole walk when the pin holds none). Asked from the loop,
/// not from `pin_playlist::toggle`: toggle runs with `PIN_STATE` held and the ask re-locks it.
pub(super) fn ask_the_walk_again() {
    let Some(at) = pinned_path() else {
        return;
    };

    ask_pin_walk(at, 0, pin_walk_anchor(&None));
}

/// Spawn the playlist for a newly taken-up sound pin when the band is already open and the pin
/// holds no walk yet.
///
/// WHY: `pin_playlist`'s `OPEN` outlives pins, so a band left open comes up on the next pin. With
/// no walk, `refresh_the_rows` draws the single showing row (`vec![pin.path]`), and the first
/// Next would spawn a playlist the band was not showing. Asking `ask_the_walk_again` (step 0,
/// `direction == 0`, `to_the_end: None`) makes `pin_walk_synced_its_playlist` store the whole
/// answered walk because the pin holds none; rows then come from `walk.order` from the first
/// paint. Note only a shuffled order has the showing file as head (`answer_pin_job` prepends
/// `at`); a linear order is the folder's own list.
///
/// CONTRACT: no-op unless `pin_playlist::the_band_is_open()` and the pin shows a sound card
/// (`pin_shows_an_audio_card`) with `state.walk().is_none()`. Caller:
/// `src/ui/preview_window/event_loop.rs` take-up after `install(pin)`.
pub(super) fn ask_the_bands_playlist() {
    if !pin_playlist::the_band_is_open() {
        return;
    }

    // Read under `PIN_STATE` and dropped before asking: `ask_the_walk_again` -> `ask_pin_walk`
    // re-locks `PIN_STATE` (`pin_walk_anchor`, `session_walk`).
    let owed = pin_state().as_ref().is_some_and(|state| {
        state.walk().is_none() && state.pin().is_some_and(pin_shows_an_audio_card)
    });

    if owed {
        ask_the_walk_again();
    }
}

/// Queue the Shell default-app name lookup for `path` (`PinJob::OpenWith`); the answer
/// (`PinPlanned::OpenWith { path, name }`) is written to `pin.tooltip.default_app` only while
/// the pin still shows `path` (`src/ui/preview_window/event_loop.rs`).
pub(super) fn ask_pin_open_with(path: PathBuf) {
    queue_pin_job(PinJob::OpenWith { path });
}

/// Store `job` in the planner slot (overwriting any queued job — newest wins) and wake the
/// planner; `true` when queued.
///
/// CONTRACT: `false` only when `PIN_JOBS` is poisoned — the question was never asked, so the
/// caller (`step_pinned_file`/`jump_pinned_file`) does not arm `PinWait`; a queued job may still
/// answer with nothing (e.g. empty order), which is different from never being asked.
pub(super) fn queue_pin_job(job: PinJob) -> bool {
    let (lock, cvar) = &*PIN_JOBS;
    if let Ok(mut pending) = lock.lock() {
        *pending = Some(job);
        cvar.notify_one();
        return true;
    }

    false
}

/// Wake the planner's `Condvar` wait at loop exit and drop any queued job (`*pending = None`).
///
/// ORDER: called after `RUNNING.store(false)` in `src/ui/preview_window/event_loop.rs` loop
/// exit; the planner's wait loop re-checks `RUNNING` and returns.
pub(super) fn stop_the_pin_planner() {
    let (lock, cvar) = &*PIN_JOBS;
    if let Ok(mut pending) = lock.lock() {
        *pending = None;
        cvar.notify_all();
    }
}

/// Run the planner thread: one job at a time, newest first (`PIN_JOBS`), each answered via
/// `send_preview(PreviewMessage::PinAnswered(answer))`.
///
/// WHY: a caption is painted by the preview thread that pumps its messages; moving folder reads
/// and Shell lookups here (`PinJob`) keeps the tick free. `PinAnswered` never crosses the seam
/// ring (`SeamMessage::of_preview` returns `None`), so `send_preview` always lands it on the
/// local preview channel (`src/app/seam.rs::send_preview`).
///
/// CONTRACT: the handler in `src/ui/preview_window/event_loop.rs` acts on an answer only while
/// the pin still matches: `pinned_path() == walk.from()` for `PinPlanned::Walk`, and
/// `pinned_path() == path` for `PinPlanned::OpenWith`.
pub(super) fn spawn_pin_planner() {
    std::thread::spawn(|| {
        // ORDER: MTA apartments before the first job, same pair as `spawn_load_worker`
        // (`src/ui/preview_window/load_dispatch.rs`): `pdf_preview` (WinRT PDF, MTA) and
        // `wic_image` (WIC). Process-lifetime thread: never balanced with `CoUninitialize`.
        pdf_preview::initialize_apartment();
        wic_image::initialize_apartment();

        while RUNNING.load(Ordering::Acquire) {
            let job = {
                let (lock, cvar) = &*PIN_JOBS;
                let mut pending = match lock.lock() {
                    Ok(guard) => guard,
                    Err(_) => return,
                };

                while pending.is_none() && RUNNING.load(Ordering::Acquire) {
                    pending = match cvar.wait(pending) {
                        Ok(guard) => guard,
                        Err(_) => return,
                    };
                }

                if !RUNNING.load(Ordering::Acquire) {
                    return;
                }

                // Take the job out of the slot: while one runs the slot is `None` (a newer
                // queued job waits for the next pass).
                pending.take()
            };

            let Some(job) = job else {
                continue;
            };

            // `catch_unwind`: a panicking job must not kill the planner thread.
            // `unwrap_or_default()` yields `None` (no `PinAnswered` is sent), so the waiting arc
            // ends at `PIN_JOB_GIVEUP` in `event_loop.rs`; a normal read failure is handled
            // inside `answer_pin_job` (empty folder -> `Some(Walk)`).
            let answer =
                std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| answer_pin_job(&job)))
                    .unwrap_or_default();

            if let Some(answer) = answer {
                send_preview(PreviewMessage::PinAnswered(answer));
            }
        }
    });
}

/// Answer one planner job on the planner thread.
///
/// CONTRACT: returns `Some` for every job — `PinPlanned::Walk` always (even for an unreadable or
/// empty folder: `list_for` errors become an empty list, `order` empty or `[at]`, `step()` is
/// `None`, `at == from`) and `PinPlanned::OpenWith { path, name: default_app_name(path) }`.
/// Returning `None` would leave `pin_walk_wait` turning until `PIN_JOB_GIVEUP` for a press that
/// had nowhere to go (a one-file folder, a folder whose only walkable file is the pinned one, or
/// a dead share); an empty order means the walk is spent and the pin keeps what it shows
/// (`PinStep`, `src/ui/preview_window/event_loop.rs` installs only when `from != at`).
pub(super) fn answer_pin_job(job: &PinJob) -> Option<PinPlanned> {
    match job {
        PinJob::Walk {
            at,
            step,
            to_the_end,
            anchor,
            config,
            session,
        } => {
            // `list_for` is `None` only when `at` has no parent folder; an unreadable folder
            // comes back as `Some(vec![])` (`pin_navigation::scan`). Both take the empty-list
            // path below.
            let empty = Vec::new();
            // Resolve the anchor: a carried anchor wins; `None` (first press / cleared walk)
            // derives it from `at` via `pin_navigation::wanted_category` (may stay `None` for an
            // unclaimed kind). The list and shuffled pool below follow this resolved anchor.
            let anchor = anchor.or_else(|| pin_navigation::wanted_category(at, config));
            // Reconcile against the folder as it is now: drop the cached scan (`forget_folder`)
            // before `list_for` reads, so added files join and moved/deleted ones leave.
            if let Some(folder) = at.parent() {
                pin_navigation::forget_folder(folder);
            }
            // Band open: `nav_mode_for` forces `Category` for an Audio anchor (the band lists the
            // folder's sounds regardless of `pin_nav_audio`); other anchors ignore `band_open`.
            let band_open = pin_playlist::playlist_band_is_open();
            let list = pin_navigation::list_for(at, anchor, config, band_open)
                .unwrap_or_else(|| empty.clone());

            // Shuffle switch and pool: only Audio/Video/Images anchors shuffle, each gated by
            // its switch (`pin_mode_audio_shuffle`, `pin_mode_video_shuffle`,
            // `pin_mode_image_shuffle`); the pool is that anchor's own list claims over `list`
            // (`kind_of_the_list`), evaluated once here with the snapshotted `config`.
            let (shuffle, pool): (bool, Vec<PathBuf>) = match anchor {
                Some(NavCategory::Audio) if config.pin_mode_audio_shuffle => (
                    true,
                    kind_of_the_list(&list, |path| lists::AUDIO.claims(path, config)),
                ),
                Some(NavCategory::Video) if config.pin_mode_video_shuffle => (
                    true,
                    kind_of_the_list(&list, |path| lists::VIDEO.claims(path, config)),
                ),
                Some(NavCategory::Images) if config.pin_mode_image_shuffle => (
                    true,
                    kind_of_the_list(&list, |path| lists::IMAGE.claims(path, config)),
                ),
                _ => (false, Vec::new()),
            };
            // Order, three roads: linear -> fresh `list.clone()` (sorted folder order, additions
            // and deletions applied); shuffle with a matching carried session (`anchor` and
            // `shuffle` equal) -> carried `order` filtered to `at` or current pool, then pool
            // additions appended (new files at the end); no matching session (new anchor,
            // shuffle flipped, or no session) -> shuffle: `[at]` + `shuffle_rest(pool minus
            // at)`, linear: `list.clone()`.
            let mut order: Vec<PathBuf> = match session {
                Some(session) if session.anchor == anchor && session.shuffle == shuffle => {
                    if shuffle {
                        let mut kept: Vec<PathBuf> = session
                            .order
                            .iter()
                            .filter(|file| {
                                pin_navigation::same_file(file, at)
                                    || pool
                                        .iter()
                                        .any(|pooled| pin_navigation::same_file(pooled, file))
                            })
                            .cloned()
                            .collect();
                        let mut additions: Vec<PathBuf> = pool
                            .iter()
                            .filter(|file| {
                                !kept
                                    .iter()
                                    .any(|kept| pin_navigation::same_file(kept, file))
                            })
                            .cloned()
                            .collect();
                        kept.append(&mut additions);
                        kept
                    } else {
                        list.clone()
                    }
                }
                _ => {
                    if shuffle {
                        let mut rest: Vec<PathBuf> = pool
                            .iter()
                            .filter(|file| !pin_navigation::same_file(file, at))
                            .cloned()
                            .collect();
                        shuffle_rest(&mut rest);
                        std::iter::once(at.clone()).chain(rest).collect()
                    } else {
                        list.clone()
                    }
                }
            };
            // Spent shuffle stepped forward (`step > 0`, `at` is `order`'s last, carried session
            // had walked the permutation out): respawn from the fresh folder pool (head `at`,
            // shuffled rest) so files added since join the new permutation now.
            if shuffle
                && *step > 0
                && session
                    .as_ref()
                    .is_some_and(|session| session.progress >= order.len().saturating_sub(1))
                && order
                    .last()
                    .is_some_and(|last| pin_navigation::same_file(last, at))
            {
                let mut rest: Vec<PathBuf> = pool
                    .iter()
                    .filter(|file| !pin_navigation::same_file(file, at))
                    .cloned()
                    .collect();
                shuffle_rest(&mut rest);
                order = std::iter::once(at.clone()).chain(rest).collect();
            }
            // Every shuffled order must contain the showing file (`around_the_showing_file`);
            // otherwise Previous answers the last file of an order the pin was never walking.
            // Linear orders stay as the folder's own list, deleted file included.
            if shuffle {
                around_the_showing_file(
                    &mut order,
                    at,
                    session.as_deref().map(|session| session.at.as_path()),
                );
            }
            let mut walk = PinStep {
                at: at.clone(),
                // Asked from the pin's current file; the dispatch below moves `at` ahead of it.
                from: at.clone(),
                // Jump direction = the end asked for (`End`: 1, `Home`: -1) so the queued walk
                // steps the way the press pointed; a plain step keeps `*step`; order-only is 0.
                direction: match to_the_end {
                    Some(to_the_end) => {
                        if *to_the_end {
                            1
                        } else {
                            -1
                        }
                    }
                    None => *step,
                },
                to_the_end: *to_the_end,
                missed: 0,
                order,
                shuffle,
                // Carried from the session: whether this press reads as a spent permutation or
                // as a walk round the order (`advance`).
                progress: session.as_ref().map_or(0, |session| session.progress),
                // Carried so the next press reuses this anchor instead of recomputing it from
                // the file then on screen (`pin_walk_anchor`, `list_for`).
                anchor,
            };

            // CONTRACT: `step()`'s answer is ignored; `None` leaves `walk.at == walk.from`, which
            // `src/ui/preview_window/event_loop.rs` (`PreviewMessage::PinAnswered`) reads as no
            // step (order synced via `pin_walk_synced_its_playlist`, pin not moved). `step == 0`
            // with no end (`ask_the_walk_again`) moves nothing either.
            if *step != 0 {
                walk.step();
            } else if let Some(to_the_end) = to_the_end {
                // Jump (`Home`/`End`, `jump_pinned_file`): `jump` returns `None` when already on
                // that end; walk stays at `from` and is not picked up.
                walk.jump(*to_the_end);
            }

            Some(PinPlanned::Walk(walk))
        }
        PinJob::OpenWith { path } => Some(PinPlanned::OpenWith {
            path: path.clone(),
            name: default_app_name(path),
        }),
    }
}

/// Answer to a `PinJob`, carried by `PreviewMessage::PinAnswered` (never the cross-thread ring;
/// `src/app/seam.rs::SeamMessage::of_preview` returns `None` for it).
///
/// `Clone` because `PreviewMessage` is cloned; hence `PinStep` owns `order` instead of borrowing
/// it. Not the decode answer (`src/ui/preview_window/pin_install.rs::PinLoad` -> `PinAnswer`,
/// which installs a frame): the loop matches `Walk` against `pinned_path() == walk.from()` and
/// `OpenWith` against `path` (`src/ui/preview_window/event_loop.rs`, `PreviewMessage::PinAnswered`).
#[derive(Clone)]
pub(crate) enum PinPlanned {
    /// Walk answer; `at` is the landed file, `from` the file it was asked from (`at == from` = no step).
    Walk(PinStep),
    /// Default-app display name for the hand-off button (`PinJob::OpenWith`).
    OpenWith { path: PathBuf, name: String },
}

/// Advance the walk past a file that could not be shown; write it back into `held` only when it
/// still has a next file (`PinStep::step_over`).
///
/// CONTRACT: `walk: None` (e.g. a failed listing pick,
/// `src/ui/preview_window/pin_install.rs::refuse_pinned_media`) queues nothing; `step_over()`
/// returns `None` (bounded by `missed >= order.len().saturating_sub(1)`, empty order, or
/// single-file shuffle self-step) and `held` is left untouched. Caller then shows the failure mark
/// (`show_pin_failure`): a window with nothing queued would come apart.
///
/// WHY forward only (`step_over` always calls `advance(1)`): stepping back onto the previous file
/// would undo the navigation, so one unshowable file would block Next forever.
pub(super) fn pin_step_off(walk: Option<PinStep>, held: &mut Option<PinStep>) {
    if let Some(mut walk) = walk {
        if walk.step_over().is_some() {
            *held = Some(walk);
        }
    }
}

/// Failure-mark box side (`UNIT`: physical px, 128) used by `pin_failure_plan` as the mark's shape;
/// `unplayable_media` itself can build any size (hover/spinner marks).
///
/// WHY fixed square: the failed file's own shape is untrustworthy (corrupt headers) and a 4K-sized
/// cross would need dragging to read; a square fits any pin bound without measuring the file.
pub(super) const PIN_FAILURE_SIDE: u32 = 128;

/// Build the failure mark frame (`MediaType::Unplayable`): `pin_chrome::paint_failure_mark`
/// (`src/text/pin_chrome/bubble.rs`) paints a `ChromePalette::background` panel with a
/// `foreground` cross.
///
/// Built, never decoded or cached: a file fixed later re-renders instead of showing the cross
/// (cf. the image cache in `src/ui/preview_window/load.rs::load_static_image`).
pub(super) fn unplayable_media(size: (u32, u32)) -> MediaData {
    let (width, height) = (size.0.max(1), size.1.max(1));
    let mut pixels = vec![0u8; width as usize * height as usize * 4];

    // CONTRACT: `ChromePalette::current()` `None` (poisoned CONFIG lock or unloadable theme;
    // bundled themes ship) leaves the zeroed, transparent frame — no mark painted, no guessed ink.
    if let Some(palette) = pin_chrome::ChromePalette::current() {
        pin_chrome::paint_failure_mark(&mut pixels, width, height, &palette);
    }

    static_image_media(
        Arc::new(ImageFrame::new(pixels, width, height, 0)),
        MediaType::Unplayable,
    )
}

/// `PinUpdate` for the failure mark: `(PIN_FAILURE_SIDE, PIN_FAILURE_SIDE)` at
/// `PreviewScale::Percent(100)` fitted into `pin_swap_room(space, bounds, dpi)` — centred on the
/// pin's current box via `pin_swap_room`/`pin_swap_centre`.
///
/// WHY `Percent(100)` not `FitToScreen`: `Percent(100)` = own 128 px, capped to fit the room
/// (`src/ui/preview_window/pin_model.rs::pinned_media_box`), so the small mark is neither blown
/// up to the display nor left larger than a smaller room.
///
/// CONTRACT: `None` when no pin or `pin.collapsed` (bubble has no mark window; restore goes through
/// `pin_bubble_pick`).
pub(super) fn pin_failure_plan() -> Option<PinUpdate> {
    let (space, volume, collapsed) = {
        let state = pin_state()?;
        let pin = state.pin()?;
        (pin_swap_space(pin), pin.volume.level, pin.collapsed)
    };

    // Collapsed pin = bubble: no mark window; a restore swaps in the held `pin_bubble_pick` file.
    if collapsed {
        return None;
    }

    let dpi = dpi_at(space.current.0, space.current.1);
    let screen_height = screen_height_at(space.current.0, space.current.1);
    let bounds = work_area_at(space.current.0, space.current.1);

    Some(PinUpdate {
        content: pin_update_box(
            pin_swap_room(space, bounds, dpi),
            (PIN_FAILURE_SIDE, PIN_FAILURE_SIDE),
            PreviewScale::Percent(100),
        ),
        dpi,
        screen_height,
        volume,
    })
}

/// Queue the failure mark into `pin_load` as an already-answered `PinLoad` (prefilled channel,
/// no thread/decode: `src/ui/preview_window/pin_install.rs::PinLoad::answered`); returns `false`
/// when `pin_failure_plan()` is `None` (no pin / collapsed). Overwrites `pin_load`.
///
/// WHY a load, not a direct install: the ordinary take-up (`take_pin_load` -> `swap_pinned_media`)
/// does the window work once for cross and picture alike (player end, browser, chrome, box, path).
///
/// ORDER: queued at tick start (`pin_media_failed_before_a_frame` in
/// `src/ui/preview_window/event_loop.rs`) it makes `a_file_is_on_its_way` true, so
/// `pin_media_is_alive` (asked by `pin_command_request`) answers `true` while the media is still
/// the dead file's; `settle_pin_swap` then takes the answered load the same tick. Queued later
/// (`refuse_pinned_media`) it lands next tick.
pub(super) fn show_pin_failure(path: &Path, pin_load: &mut Option<PinLoad>) -> bool {
    let Some(update) = pin_failure_plan() else {
        return false;
    };

    *pin_load = Some(PinLoad::answered(path, update));
    true
}

/// Whether a press of the pin key restores a collapsed pin (bubble): the collapsed half of the
/// pin key's answer.
///
/// CONTRACT: `collapsed && !bubble_focused && (listing_reaches || shortcut_reach)`;
/// `listing_reaches = mode != InFocusOnly && explorer_focused`;
/// `shortcut_reach` = `src/ui/preview_window/pin_lifecycle.rs::shortcut_reaches_the_pin` (Global
/// anywhere; ExplorerOnly while a listing is in front; InFocusOnly only with Follow Selection and
/// a focused item in the listing's file view; plus detached/always-on-top bounds).
/// `bubble_focused` (`src/ui/preview_window/pin_bubble.rs::bubble_is_focused`): a focused bubble
/// answers its own Space (`bubble_space_command`), so the hook-counted press is not a second answer.
///
/// Caller: `src/ui/preview_window/event_loop.rs` collapsed-pin arm (passes `true`, mode,
/// `explorer_focused`, `shortcut_reach`, `bubble_is_focused()`); restores onto `pin_bubble_pick`.
pub(super) fn pin_key_restores_bubble(
    collapsed: bool,
    mode: PinShortcutsMode,
    explorer_focused: bool,
    shortcut_reach: bool,
    bubble_focused: bool,
) -> bool {
    let listing_reaches = mode != PinShortcutsMode::InFocusOnly && explorer_focused;
    collapsed && !bubble_focused && (listing_reaches || shortcut_reach)
}

/// Whether the pin holds the keyboard: focused pin window (`pin_is_focused`: `pinned() &&
/// GetFocus() == pinned_window()`) or `foreground` is a published pin window
/// (`crate::app::seam::the_pin_of_the_window`: matches `PIN_KEYS_OWNER` = `pinned_window()` or
/// `PIN_KEYS_VIDEO` = film-host source window, else `VIDEO_HWND` external player/model window;
/// published each tick in `src/ui/preview_window/event_loop.rs`).
pub(super) fn the_pin_holds_the_keyboard(foreground: u64) -> bool {
    pin_is_focused() || crate::app::seam::the_pin_of_the_window(foreground).is_some()
}

/// Whether a press of the pin key closes a standing pin (second press = pin mode down).
///
/// CONTRACT: `(focused || global_mode || (document_window_focused && prioritize_shortcuts)) &&
/// !model_band`. `global_mode` is the caller's `shortcut_reach`
/// (`src/ui/preview_window/pin_lifecycle.rs::shortcut_reaches_the_pin`: Global anywhere;
/// ExplorerOnly in a listing; InFocusOnly with Follow Selection + focused file-view item; plus
/// detached/always-on-top bounds; `pin_shortcuts_global_mode` is a dead legacy reader).
/// `focused`: `the_pin_holds_the_keyboard`. `document_window_focused`:
/// `src/engines/pdf_viewer.rs::a_documents_window` (Chromium page keeps Space unless
/// `Prioritize Shortcuts` reclaimed the pin key; `src/shell/key_input.rs::key_hook_proc`).
/// `model_band`: caller sets `focused && current_media_type_try() == Some(MediaType::Model)` — a
/// middle press there is f3d's pan (hover analogue:
/// `src/ui/preview_window/f3d_player.rs::the_press_over_a_model_is_the_engines`).
pub(super) fn pin_key_closes_the_pin(
    focused: bool,
    global_mode: bool,
    document_window_focused: bool,
    prioritize_shortcuts: bool,
    model_band: bool,
) -> bool {
    let the_pin_answers_the_key =
        focused || global_mode || (document_window_focused && prioritize_shortcuts);
    the_pin_answers_the_key && !model_band
}

/// Open `path` with its default app (Shell `open` verb): `crate::app::hand_off::open` with the
/// pin's monitor hint, falling back to `shell_open_on(hwnd, path)` when it returns `false`.
///
/// CONTRACT: asks nothing of the file and waits for no program; caller then calls
/// `note_pin_handed_off` + `request_pin_end` whatever the answer — a format with no association
/// still takes the pin down (`src/ui/preview_window/pin_input.rs::pinned_release` and
/// `src/ui/preview_window/pin_menu.rs::pin_menu_hand_off_release`; the answer only says whether a
/// program started).
///
/// GOTCHA: on an elevated run with `through_the_shell()` (`!elevate_hand_offs`, default)
/// `hand_off::open` starts the program as the desktop user via Explorer and drops the monitor
/// hint; if that fails, the `shell_open_on` fallback runs in-process (this process's token).
/// Programs that restore their own last window position ignore `SEE_MASK_HMONITOR`; only
/// programs asking the Shell where to go follow it.
///
/// # Safety
/// `hwnd` must be the live pin/preview window: read by `MonitorFromWindow(..., MONITOR_DEFAULTTONEAREST)`
/// and passed as `ShellExecuteExW`'s owner in the fallback (`shell_open_on`). Nothing is kept past
/// the call: `plain_path(path)` is an owned `String` for the duration.
pub(super) unsafe fn open_path_with_default_app(path: &Path, hwnd: HWND) {
    // WHY `hand_off::open`: on an elevated run (`through_the_shell`, `!elevate_hand_offs` default)
    // it starts the program as the desktop user via Explorer rather than with this admin token,
    // giving up the monitor hint (a window on the wrong display is moved by hand; an
    // administrator's browser cannot be de-elevated). The fallback uses this process's token.
    let file = plain_path(path);

    let monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
    let handed = crate::app::hand_off::open(&file, Some(monitor.0 as isize));

    if !handed {
        shell_open_on(hwnd, path);
    }
}

/// Hand the pinned file to its default app and ask for the pin's end: the open key's road
/// (`PinCommand::OpenWithDefaultApp`, and `PinCommand::PlayRow` falling through when
/// `play_the_pick()` returns false and the open key is plain `Return`
/// (`src/ui/preview_window/window_proc.rs::pin_open_includes_plain_enter`); both in
/// `src/ui/preview_window/pin_geometry.rs::pin_command_request`).
///
/// ORDER: `open_path_with_default_app` -> `note_pin_handed_off` -> `request_pin_end` (same three
/// as the caption `OpenWith` arm in `src/ui/preview_window/pin_input.rs::pinned_release` and
/// `src/ui/preview_window/pin_menu.rs::pin_menu_hand_off_release`). The end ask is unconditional: a
/// topmost preview left over the opened program is in its way. A detached window swaps
/// `PIN_END_REQUESTED` and ignores it (`src/ui/preview_window/event_loop.rs`), so it stays up.
///
/// # Safety
/// As `open_path_with_default_app`: `hwnd` must be the live pin/preview window; the path is cloned
/// out of `pinned_path()` before the call.
pub(super) unsafe fn open_the_pinned_file(hwnd: HWND) {
    if let Some(path) = pinned_path() {
        open_path_with_default_app(&path, hwnd);
        note_pin_handed_off();
        request_pin_end();
    }
}

/// Open Explorer on `path`'s folder with the file selected and scrolled into view
/// (`SHOpenFolderAndSelectItems`): the card's `Open Path` / menu road
/// (`src/ui/preview_window/pin_menu.rs::pin_menu_hand_off_release`).
///
/// WHY the Shell call: it reuses an already-open folder window and selects the file the way
/// Explorer's own `Show in folder` does; IDs are built from the paths (`ILCreateFromPathW`), the
/// file's is handed in as the last ID of its own list.
///
/// GOTCHA: `SHOpenFolderAndSelectItems` takes no monitor and no window, so no display hint
/// (`SEE_MASK_HMONITOR` has no road here); Explorer places the folder itself.
///
/// CONTRACT: the pin stays up and keeps playing — no `note_pin_handed_off` / `request_pin_end`
/// (unlike `Open in Default App` and `Open With...`, which hand the file away and end the pin).
///
/// ORDER: spawns a thread named "pin-reveal-in-explorer" running `select_in_explorer` — the Shell
/// answers when the running Explorer is ready and this is called from the pin's release path on
/// the window-procedure thread, which must not block. Result deliberately ignored.
pub(super) fn reveal_in_explorer(path: &Path) {
    // No parent folder (bare name) has nowhere to be shown; every pinned file came from a listing.
    let Some((folder, file)) = the_folder_and_the_file(path) else {
        return;
    };

    let _ = std::thread::Builder::new()
        .name("pin-reveal-in-explorer".to_string())
        .spawn(move || select_in_explorer(&folder, &file));
}

/// Shell-spelled `(folder, file)` for `reveal_in_explorer`: both through `plain_path`
/// (`src/paths.rs::plain_path`, strips the `\\?\` verbatim prefix). `None` when `path` has no
/// folder (`parent()` is `None` or empty — bare name); the Shell needs a file in a folder.
pub(super) fn the_folder_and_the_file(path: &Path) -> Option<(String, String)> {
    let folder = path
        .parent()
        .filter(|folder| !folder.as_os_str().is_empty())?;
    Some((crate::paths::plain_path(folder), plain_path(path)))
}

/// Thread body of `reveal_in_explorer`: select `file` in `folder` via
/// `SHOpenFolderAndSelectItems`, then free both IDLists and balance the apartment.
///
/// WHY own apartment: the preview thread runs the multithreaded apartment
/// (`run_preview_window`), while the Shell's folder objects need STA as Explorer has. A fresh
/// spawned thread has no apartment yet, so the `CoInitializeEx(None, COINIT_APARTMENTTHREADED)`
/// taken here (when Ok) is always this function's to balance with `CoUninitialize`.
fn select_in_explorer(folder: &str, file: &str) {
    // SAFETY: fresh spawned thread, no prior apartment; balanced below only when `taken.is_ok()`.
    let taken = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) };

    let folder: Vec<u16> = std::ffi::OsStr::new(folder)
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();
    let file: Vec<u16> = std::ffi::OsStr::new(file)
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();

    // SAFETY: both IDLists are made here from this frame's NUL-terminated UTF-16 buffers and freed
    // on every path; `child` points inside `file_id`, which outlives the call; nothing is kept.
    unsafe {
        let folder_id = ILCreateFromPathW(PCWSTR(folder.as_ptr()));
        let file_id = ILCreateFromPathW(PCWSTR(file.as_ptr()));

        if !folder_id.is_null() && !file_id.is_null() {
            // `SHOpenFolderAndSelectItems` needs child IDs relative to `folder_id`; the file's
            // full IDList ends with its child ID under the folder (`ILFindLastID`).
            let child = ILFindLastID(file_id);
            if !child.is_null() {
                let children: [*const ITEMIDLIST; 1] = [child.cast_const()];
                let _ = SHOpenFolderAndSelectItems(folder_id, Some(&children[..]), 0);
            }
        }

        if !folder_id.is_null() {
            ILFree(Some(folder_id));
        }
        if !file_id.is_null() {
            ILFree(Some(file_id));
        }

        if taken.is_ok() {
            CoUninitialize();
        }
    }
}

/// Fallback open through `ShellExecuteExW` (`open` verb, `SEE_MASK_HMONITOR | SEE_MASK_ASYNCOK`,
/// `hwnd` as owner, monitor of `hwnd`); only used when `crate::app::hand_off::open` returns false.
///
/// GOTCHA: `SEE_MASK_ASYNCOK` makes the call return without waiting on the launched program (the
/// pin's end ask runs right after in the same press). Return value ignored on purpose: no
/// association is the machine's business, and `src/ui/preview_window/pin_input.rs::pinned_release`
/// ends the pin whatever came back.
///
/// # Safety
/// `hwnd` must be the live pin/preview window (`MonitorFromWindow` and `SHELLEXECUTEINFOW.hwnd`);
/// `file` is a NUL-terminated UTF-16 buffer owned by this frame; `hMonitor` is a value cast into
/// the union, never dereferenced; nothing outlives the call.
unsafe fn shell_open_on(hwnd: HWND, path: &Path) {
    let file: Vec<u16> = std::ffi::OsStr::new(&plain_path(path))
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();

    let monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);

    let mut info = SHELLEXECUTEINFOW {
        cbSize: std::mem::size_of::<SHELLEXECUTEINFOW>() as u32,
        fMask: SEE_MASK_HMONITOR | SEE_MASK_ASYNCOK,
        hwnd,
        lpVerb: w!("open"),
        lpFile: PCWSTR(file.as_ptr()),
        nShow: SW_SHOWNORMAL.0,
        Anonymous: SHELLEXECUTEINFOW_0 {
            hMonitor: HANDLE(monitor.0),
        },
        ..Default::default()
    };

    let _ = ShellExecuteExW(&mut info);
}

/// Raise the Shell's "How do you want to open this?" dialog for `path` via
/// `rundll32.exe shell32.dll,OpenAs_RunDLL <plain path>` (spawned hidden, stdio null, child
/// dropped). The caption `Open With` button and the menu's `Open in Default App` can only reach
/// the default program.
///
/// WHY rundll32 `OpenAs_RunDLL`: the system dialog lists the user's live associations (theme,
/// language, accessibility included) instead of a copied list that goes stale. `SHOpenWithDialog`
/// is a no-op since Windows 11 22H2 (it tells the caller to change the default in Settings), and
/// the Shell's `openas` verb via `ShellExecuteExW` misreports "no app associated". This works
/// without a COM apartment.
///
/// CONTRACT: caller puts the pin down at the same press (`note_pin_handed_off` + `request_pin_end`)
/// and carries the list onto the pin's box with `carry_open_with_to`; the pin does not wait for the
/// dialog to close — it is not this app's window/thread/class, and on Windows 11 the Shell may
/// hand it to a process that has already exited. A cancelled dialog costs a hover to get back.
pub(super) fn show_open_with_dialog(path: &Path) {
    // GOTCHA (`raw_arg`): `rundll32` does not parse a list of arguments — it takes everything up
    // to the first space as the `<dll>,<entry>` pair and hands the function the rest of the line
    // verbatim as one opaque tail (quotes included, spaces preserved). `raw_arg` writes the tail
    // exactly as built; `.arg` would quote any argument holding a space. The bare `plain_path`
    // (verbatim prefix stripped, no surrounding quotes) must follow the entry point directly:
    // quoting the path or passing it as a separate `.arg` embeds literal quote characters in the
    // filename, and `rundll32` exits silently — a button that does nothing.
    let tail = format!("shell32.dll,OpenAs_RunDLL {}", plain_path(path));

    let mut command = engine_processes::hidden_command("rundll32.exe");
    command.raw_arg(&tail);

    // Child dropped: the pin is going down and nothing waits on it; waiting here would block
    // this thread's message loop.
    let _ = command
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn();
}

/// Snapshot of the `Open With` dialog windows already up, as `isize` (Send) so a thread can carry
/// them: `carry_open_with_to` skips any window present here.
pub(super) fn open_with_snapshot() -> Vec<isize> {
    open_with_dialogs()
        .into_iter()
        .map(|hwnd| hwnd.0 as isize)
        .collect()
}

/// Find the system `Open With` dialogs currently up by window class "Open With", walking the
/// desktop-level `FindWindowExW(HWND::default(), after, ...)` chain (`after = found`, capped at 17).
///
/// GOTCHA (measured): `EnumWindows` does not list this dialog on this build; a process id is no
/// identity either (the snapshot is taken before the dialog's process exists).
fn open_with_dialogs() -> Vec<HWND> {
    let mut dialogs = Vec::new();
    unsafe {
        let mut after = HWND::default();
        loop {
            match FindWindowExW(HWND::default(), after, w!("Open With"), PCWSTR::null()) {
                Ok(found) if !found.is_invalid() => {
                    dialogs.push(found);
                    after = found;
                }
                _ => break,
            }
            if dialogs.len() > 16 {
                break;
            }
        }
    }
    dialogs
}

/// Whether `hwnd`'s class name is exactly "Open With" (UTF-16 read into a 256-wchar buffer,
/// lossy compare): confirms the foreground fallback window is the list (`foreground_open_with_dialog`).
fn is_open_with_dialog(hwnd: HWND) -> bool {
    let mut class = [0u16; 256];
    let read = unsafe { GetClassNameW(hwnd, &mut class) };
    read > 0 && String::from_utf16_lossy(&class[..read as usize]) == "Open With"
}

/// `UNIT`: 10 s; total deadline of `carry_open_with_to`'s loop (appear wait + settle watch), so a
/// dialog that never appears (failed launch) ends the wait.
pub(super) const OPEN_WITH_WAIT: Duration = Duration::from_secs(10);

/// `UNIT`: 2 s; if no window of this press's has appeared and none is watched by then,
/// `carry_open_with_to` falls back to the foreground window (`foreground_open_with_dialog`) —
/// the system may show the list in a window it already had.
const OPEN_WITH_APPEAR_WAIT: Duration = Duration::from_secs(2);

/// `UNIT`: 1500 ms; once a window was moved and nothing has needed moving for this long,
/// `carry_open_with_to` returns: the dialog centres itself after appearing, so a drift back is
/// re-carried; after this, whatever the window does is the user's.
const OPEN_WITH_SETTLE: Duration = Duration::from_millis(1500);

/// `UNIT`: 25 ms; sleep between `carry_open_with_to` loop iterations.
pub(super) const OPEN_WITH_POLL: Duration = Duration::from_millis(25);

/// Carry this press's "How do you want to open this?" dialog onto the pin's display box.
///
/// CONTRACT: `at` is the pin's screen box (captured by the caller before the pin ends; no window
/// left to measure later); `before` is `open_with_snapshot()` taken before the dialog was raised —
/// windows in it are skipped, so only this press's dialog is moved (or the foreground fallback).
/// Only a window whose centre is still on the primary display is moved
/// (`carry_open_with_window`): the system centres new dialogs there, so a user-moved dialog stays.
///
/// ORDER: loop polls every `OPEN_WITH_POLL` until `OPEN_WITH_WAIT`; fresh windows and `watch`
/// windows go through `carry_open_with_window`; if none fresh and none watched after
/// `OPEN_WITH_APPEAR_WAIT`, try the foreground dialog; return once `OPEN_WITH_SETTLE` elapsed
/// since the last move (settled) or a seen dialog vanished with nothing moved (picked/cancelled).
/// `watch` holds windows this carry moved, retained while `IsWindow`.
pub(super) fn carry_open_with_to(at: ScreenRegion, before: Vec<isize>) {
    let start = Instant::now();
    let deadline = start + OPEN_WITH_WAIT;
    // Windows moved onto the pin's box; still re-carried if they drift back (until settled).
    let mut watch: Vec<HWND> = Vec::new();
    let mut seen = false;
    let mut last_move: Option<Instant> = None;

    loop {
        let now = Instant::now();
        if now >= deadline {
            return;
        }

        watch.retain(|hwnd| unsafe { IsWindow(*hwnd) }.as_bool());
        let mut fresh: Vec<HWND> = Vec::new();
        for hwnd in open_with_dialogs() {
            if before.contains(&(hwnd.0 as isize)) {
                continue;
            }
            fresh.push(hwnd);
        }
        seen |= !fresh.is_empty();
        let fresh_empty = fresh.is_empty();

        // Watched windows ride along with fresh ones: a drift back to the system's spot is re-carried.
        let mut moving: Vec<HWND> = fresh;
        moving.extend(watch.iter().copied());
        for hwnd in moving {
            if carry_open_with_window(hwnd, at) {
                last_move = Some(now);
                if !watch.iter().any(|held| held.0 as isize == hwnd.0 as isize) {
                    watch.push(hwnd);
                }
            }
        }

        // No fresh window and none watched after OPEN_WITH_APPEAR_WAIT: the foreground dialog, if
        // it is the list's own and still centred on the primary display.
        if fresh_empty && watch.is_empty() && now.duration_since(start) >= OPEN_WITH_APPEAR_WAIT {
            if let Some(hwnd) = foreground_open_with_dialog() {
                if carry_open_with_window(hwnd, at) {
                    last_move = Some(now);
                    seen = true;
                    watch.push(hwnd);
                }
            }
        }

        // Settled: last move older than OPEN_WITH_SETTLE -> subsequent moves are the user's.
        if last_move.is_some_and(|moved| now.duration_since(moved) >= OPEN_WITH_SETTLE) {
            return;
        }
        // Seen then gone with nothing moved: picked/cancelled before the carry reached it.
        if seen && fresh_empty && last_move.is_none() {
            return;
        }

        std::thread::sleep(OPEN_WITH_POLL);
    }
}

/// Foreground window if it is an `Open With` dialog (`is_open_with_dialog`); `None` otherwise.
///
/// Fallback when the class chain cannot say which dialog is live (`carry_open_with_to`); the
/// carry only runs for this app's presses, so a press from another program has no pin box.
fn foreground_open_with_dialog() -> Option<HWND> {
    // SAFETY: reads the live foreground HWND; `is_open_with_dialog` only reads its class name and
    // refuses a window that is gone.
    let foreground = unsafe { GetForegroundWindow() };
    if foreground.is_invalid() || !is_open_with_dialog(foreground) {
        return None;
    }
    Some(foreground)
}

/// Move one `Open With` window onto the pin's box (`open_with_spot`); returns whether it moved.
///
/// CONTRACT: returns false on failed `GetWindowRect`, empty rect, or a centre not on the primary
/// display (`on_primary_display`) — a user-moved dialog stays put. Keeps size and z-order and
/// never activates (`SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE`): the pin is coming down and the
/// user's keyboard focus must not be stolen.
fn carry_open_with_window(hwnd: HWND, at: ScreenRegion) -> bool {
    let mut rect = RECT::default();
    // SAFETY: `hwnd` came from `open_with_dialogs`/`foreground_open_with_dialog`/`watch`; a window
    // gone since fails `GetWindowRect` and returns false.
    if unsafe { GetWindowRect(hwnd, &mut rect) }.is_err() {
        return false;
    }
    if rect.right <= rect.left || rect.bottom <= rect.top {
        return false;
    }
    let middle = (
        rect.left.saturating_add(rect.right) / 2,
        rect.top.saturating_add(rect.bottom) / 2,
    );
    if !on_primary_display(middle.0, middle.1) {
        return false;
    }

    let (width, height) = (rect.right - rect.left, rect.bottom - rect.top);
    let (left, top) = open_with_spot(at, (width, height));
    // SAFETY: live dialog HWND; only its position is set — size, z-order, activation untouched.
    unsafe {
        let _ = SetWindowPos(
            hwnd,
            HWND(std::ptr::null_mut()),
            left,
            top,
            0,
            0,
            SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE,
        );
    }
    true
}

/// Top-left for an `Open With` list of `size` centred on the pin's box `at` (`ScreenRegion` =
/// (left, top, right, bottom), physical screen px), clamped into the work area of the display at
/// the pin centre (`work_area_at`) so a pin on a display edge still leaves the list on screen.
fn open_with_spot(at: ScreenRegion, size: (i32, i32)) -> (i32, i32) {
    let middle = (
        (at.0.saturating_add(at.2)) / 2,
        (at.1.saturating_add(at.3)) / 2,
    );
    open_with_spot_in(work_area_at(middle.0, middle.1), middle, size)
}

/// Centre-then-clamp arithmetic of `open_with_spot` over an explicit room. Tests:
/// `src/ui/preview_window/tests/walk.rs::the_open_with_list_is_carried_onto_the_pin_s_box`,
/// `::the_open_with_carry_leaves_a_moved_list_where_it_is`.
/// CONTRACT: centred on `middle`; if the box is wider/taller than `bounds`, the lower clamp bound
/// collapses to `bounds.left`/`bounds.top` (pinned to the room's corner, never off its edge).
pub(super) fn open_with_spot_in(
    bounds: ScreenBounds,
    middle: (i32, i32),
    size: (i32, i32),
) -> (i32, i32) {
    let left = middle.0.saturating_sub(size.0 / 2).clamp(
        bounds.left,
        bounds.right.saturating_sub(size.0).max(bounds.left),
    );
    let top = middle.1.saturating_sub(size.1 / 2).clamp(
        bounds.top,
        bounds.bottom.saturating_sub(size.1).max(bounds.top),
    );
    (left, top)
}

/// Whether (x, y) is inside the primary display's work area (`DESKTOPS.primary()`,
/// `src/ui/preview_window/displays.rs::Desktop::primary_work_area`); the system centres the list
/// there, so a centre here identifies an untouched dialog (`carry_open_with_window`).
fn on_primary_display(x: i32, y: i32) -> bool {
    centre_on_display((x, y), DESKTOPS.primary())
}

/// Whether `point` lies in `bounds` (half-open: left/top inclusive, right/bottom exclusive). Test:
/// `src/ui/preview_window/tests/walk.rs::the_open_with_carry_leaves_a_moved_list_where_it_is`.
pub(super) fn centre_on_display(point: (i32, i32), bounds: ScreenBounds) -> bool {
    point.0 >= bounds.left
        && point.0 < bounds.right
        && point.1 >= bounds.top
        && point.1 < bounds.bottom
}
