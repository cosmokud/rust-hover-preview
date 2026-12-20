//! The walk a pin takes through a folder: the next and previous file, the planner that is handed
//! one, and the failure a file that cannot be shown ends in.

use super::*;

use crate::formats::lists;
use crate::formats::routing::NavCategory;
use std::hash::{Hash, Hasher};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::{SystemTime, UNIX_EPOCH};

/// Put the files an order is walked in after its head: one permutation of them, drawn once — when
/// the playlist is spawned or respawned — so every step after it is the next file of the order
/// rather than a fresh draw (see `PinStep::order`). What is never drawn is the head: the playlist
/// is built around the file the pin is showing, and that file is the slot the walk stands on
/// (see `around_the_showing_file`).
fn shuffle_rest(rest: &mut [PathBuf]) {
    for i in (1..rest.len()).rev() {
        rest.swap(i, roll() % (i + 1));
    }
}

/// The files of a walk's list that are of the anchor's own kind, as `claims` answers for
/// them: the whole of what a shuffled step picks from, and nothing of any other kind — a
/// shuffle is a walk through one kind of file, whichever of the three it is.
fn kind_of_the_list(list: &[PathBuf], claims: impl Fn(&Path) -> bool) -> Vec<PathBuf> {
    list.iter().filter(|path| claims(path)).cloned().collect()
}

/// Put the file the pin is showing on the playlist that walks it, once, so that a step from it is
/// a step from where the user is looking rather than from a slot the playlist was never built
/// around.
///
/// **A playlist is built *around* the file on the screen, and this is what says so.** The walk
/// steps from that file by finding it on the order (`pin_navigation::step_to`), so a playlist the
/// file is not on answers **Next** with its first file and **Previous** with its last — a step
/// taken from a slot nobody is looking at, which is a **Previous** that lands on a file the user
/// never came from. A file on it twice is the same fault the other way: two slots a step back can
/// land on, and only one of them is where the user was.
///
/// What this does *not* do is move a file already on the order. A step already taken stays where
/// the step put it, and the walk finds its own place on the playlist wherever that is; nothing here
/// re-draws the permutation, because a draw is what a **Previous** must never be (see
/// `PinStep::order`).
fn around_the_showing_file(order: &mut Vec<PathBuf>, at: &Path, standing: Option<&Path>) {
    if order.is_empty() {
        // A playlist of nothing is a walk with nowhere to go, and the file on screen is not a
        // step it could take: the pin keeps what it is showing (see `PinStep::advance`).
        return;
    }

    if order.iter().any(|file| pin_navigation::same_file(file, at)) {
        // A second entry of the same file goes, the first one stays: which of the two the walk
        // stands on is the first one a step back can reach, and the user's file is that one.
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

    // A file the order is not on is put where the walk is: the slot of the file the press was
    // asked from, or the head where this is a playlist being spawned and the walk is standing on
    // the file it is built around (see `answer_pin_job`).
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

/// A roll for the playlist: a number drawn from the clock mixed
/// with a count of how many have been drawn in this run, so that two
/// steps a moment apart do not land on the same file the way two
/// reads of a clock that barely moves would. Nothing here needs a
/// generator anyone could reproduce, and nothing is seeded from the
/// file (see `audio_seek::anywhere`, which draws its rolls the same
/// way).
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
/// The walk is a playlist and a pin can only be shown one file of it at a time: a file that
/// is not there, a file nothing here can read, a file whose decode comes back with nothing at
/// all. Those are not where a walk stops. A caption button is one press and one gesture, and
/// the gesture is *the next file I can look at* — so the file that cannot be shown is stepped
/// over and the walk carries on from it, which is the one place the file the pin has to stop
/// being what the walk steps from: a file that was not shown leaves the pin showing what it
/// was showing, so the pin's own path is not where the walk is.
#[derive(Clone)]
pub(crate) struct PinStep {
    /// The file the walk last landed on, which is where the next step is taken from.
    pub(super) at: PathBuf,
    /// The file the walk was *asked* from, which is what an answer is matched against.
    ///
    /// It is not `at` and cannot become it: a walk's first step is taken on the planner's
    /// thread, so by the time the loop holds this walk, `at` is already the file the walk
    /// landed on rather than the one the press was made on. A walk that lands after the
    /// pin has been given another file is an answer to a press about a file the pin is no
    /// longer showing, and this is what says so (see `PreviewMessage::PinAnswered`).
    pub(super) from: PathBuf,
    /// Which way the walk goes: `1` along the playlist, `-1` against it, and `0` where the pin was put
    /// on the file itself rather than stepped onto it — the press that asks for the beginning of a
    /// playlist or for the end of it (see `jump_pinned_file`).
    pub(super) direction: i32,
    /// Which end of the playlist a press of `0` asked for: `false` for its first file, `true` for its
    /// last, and nothing for a walk that steps.
    pub(super) to_the_end: Option<bool>,
    /// The playlist the walk steps through: the folder's own order where the pin walks
    /// linearly, or the file the pin was standing on first and the anchor's own kind of the
    /// folder shuffled after it where the pin shuffles. Spawned when the pin is triggered and
    /// reconciled on every step after it, so every file is stepped onto once before any
    /// repeats; a step back is the previous file of the order and the step forward after it
    /// the file it was interrupted on — the order itself, never a draw.
    pub(super) order: Vec<PathBuf>,
    /// How many files in a row were stepped over without being shown: a folder of files
    /// nothing can show is a walk that ends rather than one that goes round for ever, so each
    /// file is tried once and then the mark is what the pin is left standing over (see
    /// `step_over`). A fresh walk starts at none; a step is navigation rather than a miss.
    pub(super) missed: usize,
    /// Whether `order` is a shuffled playlist: the pin's own shuffle — the audio one for a
    /// walk anchored on a sound, the video one for a film, the image one for a picture — and
    /// the folder's own order everywhere else.
    pub(super) shuffle: bool,
    /// How far forward this walk has got along `order` since the playlist was spawned: the one
    /// measure of whether the permutation is spent.
    ///
    /// **A permutation is spent by being walked forward, not by where the walk happens to
    /// stand.** The last file of the order is the same file whether the walk stepped forward
    /// onto it or wrapped onto it with **Previous**, and a playlist read off the position alone
    /// redrew its permutation the moment a back press had walked round to the end — which is a
    /// **Next** that answers with a file the user had not come from. So a forward step counts
    /// and a back step gives the count back, and only a walk that has walked the whole order
    /// forward draws another (see `advance` and `answer_pin_job`).
    pub(super) progress: usize,
    /// The category of the first file pinned, which is what `order` was filtered by and
    /// what the next press reuses instead of recomputing from the file the pin is
    /// standing on — or nothing where the walk was asked with no session behind it, in
    /// which case the next press anchors on the file it stands on, as a first press does.
    pub(super) anchor: Option<NavCategory>,
}

impl PinStep {
    /// The file this walk was asked from, which is what a late answer is matched against.
    pub(super) fn from(&self) -> &Path {
        &self.from
    }

    /// The file the next step of this walk lands on, and where the walk stands after it, or
    /// nothing where the walk has nowhere to step to.
    ///
    /// What a step *is* is decided here and nowhere else, because every road that asks for
    /// one is the same question: a caption's **Next**/**Previous**, a film's end of file and
    /// a sound's all ask the walk for its next file. A step is a move along the playlist: back
    /// is the previous file of the order and forward the next one — the file itself, never a
    /// draw, which is what makes **Previous** take you back exactly where you were and a
    /// **Next** after it land on the file it was interrupted on.
    pub(super) fn step(&mut self) -> Option<PathBuf> {
        self.advance(self.direction)
    }

    /// Put the walk on the first file of its playlist, or on the last, and say which it is.
    ///
    /// **A jump and not a step, which is the whole of why it is here.** A step is taken from where the
    /// walk stands and wraps at either end — so a step back from the first file is the last one, and a
    /// press that means "the beginning of this list" would arrive at the end of it (see `advance`). The
    /// beginning is the playlist's own first entry and the end is its last, whatever file the pin is
    /// standing on, and nothing at all where the pin already stands on it: a reload of the file on
    /// screen is a window that flickers for a key that moved nothing (see `jump_pinned_file`).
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
        // A jump is neither a step forward nor a step back for the permutation's own count: the
        // head of a shuffle is where a fresh one begins and its last file is what a spent one ends
        // at, so the count is written to match where the walk now stands (see `progress`).
        self.progress = if to_the_end { self.order.len() } else { 0 };
        Some(self.at.clone())
    }

    /// The same step forward over a file that could not be shown (see `pin_step_off`):
    /// navigation moves forward only, so a walk that fell back would be walked back to where
    /// it came from. Nothing where every other file of the order has been tried, and nothing
    /// rather than the file itself where there is nowhere to step to.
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

    /// Move along the playlist without writing anything down about the file left: the half of
    /// a step both roads share — the navigation, and the step-over of a file that could not
    /// be shown (see `step_over`).
    ///
    /// A step re-anchors to the file it is standing on in the order in hand, so a press made
    /// while the file the last step landed on is still being read steps the same playlist
    /// rather than starting another. A shuffled walk stepping past its last file respawns the
    /// playlist from the order in hand — the planner respawns from the folder instead, so
    /// files added since join on the next press — and a linear one wraps, the way a folder is
    /// a ring. A file no longer on the order steps onto the end it points at.
    fn advance(&mut self, direction: i32) -> Option<PathBuf> {
        if self.order.is_empty() {
            return None;
        }
        // A shuffled walk stepping past its last file respawns the playlist rather than
        // wrapping it; a single-file shuffle has nowhere to respawn to.
        // **And only where the walk got there by walking the order forward** (see `progress`).
        // A step back from the head wraps onto the last file of the shuffle, and a **Next** from
        // there is the order walked round to the head — the file the pin was taken up on —
        // rather than a permutation a back press is read as having spent.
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
            // The new permutation has had its head and one file of its own walked: the count
            // starts again for the order in hand rather than carrying the spent one's.
            self.progress = 1;
            return Some(self.at.clone());
        }
        // Every other step is along the order — back the previous file, forward the next
        // one — which wraps at either end, and a file no longer on it steps onto the end it
        // points at.
        let next = pin_navigation::step_to(&self.at, &self.order, direction)?;
        // A shuffled playlist of one file has nowhere to step to: the step onto itself is no step,
        // and answering with the file already on screen would be a walk that goes round for ever
        // (see `step_over`, which bounds itself on the same answer).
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

/// A walk the planner is reading a folder for, and the wait it is.
///
/// It is the pin's spinner over a wait that is not a load: no frame is being decoded, so
/// there is nothing to be in flight on the media side, but the file the pin is about to be
/// shown is not known yet and the user is owed an answer either way. Painted on the arc the
/// pin already turns, on the same delay, because it is the same question to the person
/// looking at it (see `PinLoad` and `paint_pin_spinner`).
pub(super) type PinWait = PinArc;

/// The file a step along the folder's walk takes the pin to, and the walk that step began,
/// or nothing where the walk has nowhere to step to.
///
/// The walk itself is the folder's own, and reading a folder is a felt read: a whole
/// `read_dir`, and a registry `ProgID` read for every distinct kind in it. So it is not read
/// here. This asks the planner for it and answers nothing this tick, and the wait is painted
/// as the arc the pin already knows how to paint (see `PinPlanner` and `PinWait`).
///
/// Nothing is lost by the round trip: a walk that lands is taken up by the answer, and a
/// walk that does not is a walk with nowhere to step to, which is what this already
/// answered with.
pub(super) fn step_pinned_file(
    step: i32,
    wait: &mut Option<PinWait>,
    anchor: Option<NavCategory>,
) -> Option<PinStep> {
    let at = pinned_path()?;

    if !ask_pin_walk(at, step, anchor) {
        return None;
    }

    // The wait starts when the question is asked, not when the planner gets to it, so the
    // arc is put up on the same delay a load's is however long the planner is busy.
    *wait = Some(PinWait::new());

    None
}

/// The file the beginning or the end of the pin's playlist holds, and the walk that press joins, or
/// nothing where there is no playlist to jump into.
///
/// It is the press beside `step_pinned_file` and the same round trip: a folder the pin holds no order
/// for yet is a folder that has to be read, so the question goes to the planner and the arc turns while
/// it is answered. What differs is the step it is asked with — `0` is the walk standing on the file it
/// was asked from rather than stepping off it, which is where the order a jump reads is worked out
/// (see `answer_pin_job` and `PinStep::jump`).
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
/// walk the pin is standing on — or nothing where the pin holds no walk, which is a first
/// press or a press after a listing pick cleared it, and anchors on the file the pin is
/// standing on.
///
/// The walk is the pin's own and lives with the pin (see `PinUp::walk`), so there is nothing
/// for the loop to clear when a pin comes down and nothing for it to carry: a pin that is
/// over holds no walk, and the one taken up after it anchors on the file it is shown.
pub(super) fn pin_walk_anchor(walk: &Option<PinStep>) -> Option<NavCategory> {
    pin_state()
        .as_ref()
        .and_then(|state| state.walk())
        .or(walk.as_ref())
        .and_then(|walk| walk.anchor)
}

/// A question the pin asks that only a thread of its own may answer.
///
/// Each arm is work whose cost is not known in advance and not bounded by this app: a
/// folder is read from the disk, a file is opened through the system's own codecs and its
/// Shell, a registry is consulted. None of it can run on the preview thread, because that
/// thread is the one that pumps this window's messages — see `PinPlanner` for what that
/// means to a caption's buttons.
pub(super) enum PinJob {
    /// The folder's list, for a step of the pin's own walk.
    ///
    /// The configuration is carried by the walk rather than read off a global where it is
    /// wanted, and it is the one field here big enough to be worth boxing: a job slot is
    /// one of them at a time, and a walk that made every queued question as large as the
    /// configuration would be paying for the second question's sake too.
    Walk {
        at: PathBuf,
        step: i32,
        /// The category of the first file pinned, or nothing where the press had no walk
        /// behind it — a first press, or one after a listing pick cleared the walks — in
        /// which case the planner anchors on `at` itself. Carried rather than recomputed
        /// so a press standing on a sound keeps the first file's walk (see `list_for`).
        anchor: Option<NavCategory>,
        /// Which end of the playlist the walk is to be put on, where it is a jump rather than a step: a
        /// `Home` or an `End` the page's caret has not taken (see `jump_pinned_file`). Nothing for a
        /// step, which is every other press of the pin.
        to_the_end: Option<bool>,
        config: Box<AppConfig>,
        /// The walk this press is a step of — the pin's own playlist — so that the read the
        /// planner does behind it continues one walk rather than starting another. Nothing
        /// where the press had no walk behind it, which is the same first press and the
        /// same case `anchor` describes.
        ///
        /// Carried rather than read off the pin where it is wanted, the way the
        /// configuration is: the planner is another thread, and a walk it read off the pin's
        /// own state would be the pin's lock taken across a folder read.
        session: Option<Box<PinStep>>,
    },
    /// The name of the program this file would open with, for the hand-off button.
    OpenWith { path: PathBuf },
}

/// The job the planner is working on, and the one it will work on next, coalesced.
///
/// Newest wins, and that is the whole of the design: a user holding the next button is
/// asking for one walk, not one per file, and a queue would spend the planner reading
/// folders nobody is waiting for.
pub(super) type PinJobSlot = (Mutex<Option<PinJob>>, Condvar);
pub(super) static PIN_JOBS: Lazy<PinJobSlot> = Lazy::new(|| (Mutex::new(None), Condvar::new()));

/// The give-up on a job that has not answered.
///
/// It is the bound that turns an unbounded wait into a failed one: a folder on a network
/// share that never answers is a walk that ends rather than a window that never comes back.
/// The pin keeps the file it is showing, which is the only other answer a window that is
/// already up has (see `player_wait`, which bounds the same way for the same reason).
pub(super) const PIN_JOB_GIVEUP: Duration = Duration::from_secs(15);

/// The pin's own walk — the playlist it is standing on — whatever file it is standing on.
///
/// The walk the pin holds is its session and not one ask's (see `PinUp::walk`). It is carried
/// without matching the file the question was asked about: a step re-anchors to that file in
/// the order, so a press made while the file the last step landed on is still being read steps
/// the same playlist rather than starting another (see `advance`).
fn session_walk() -> Option<PinStep> {
    pin_state().as_ref().and_then(|state| state.walk()).cloned()
}

/// The pin's own walk, taken, and the pin left holding none: the walk the pin is standing on,
/// for the step-off that carries it past a file that could not be shown (see `pin_step_off`).
pub(super) fn take_pin_walk() -> Option<PinStep> {
    pin_state()
        .as_mut()
        .and_then(|state| state.walk_mut())
        .and_then(|held| held.take())
}

/// The playlist the walk was answered with goes onto the pin's own walk, without the pin
/// moving.
///
/// Where the order is decided is a load apart from where the file it lands on is installed:
/// a press made while that load is still reading re-anchors to the file on screen in this
/// order, so it steps the same playlist instead of starting another. Only the order goes —
/// the pin has not moved, so where it is standing is still where the next step is taken from
/// (see `PinUp::walk`).
///
/// **And where the pin holds no walk at all it is taken whole**, which is a pin nothing has
/// stepped yet: `step: 0` with no end named is the walk asked for its order rather than for a
/// step — the question the band behind a sound's card asks (see `ask_the_walk_again`) — and a
/// jump's answer is not one of those: a `Home` or an `End` asked for the order of a playlist the
/// pin holds none of yet lands on a file the pin has never been shown, which the install that
/// shows it is what puts its walk on the pin (see `PinStep::jump`).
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

/// The file the pin is shown next, the walk it is a step of if any, and whether a file the
/// user named is what picked it.
///
/// A file the user named comes first — a listing pick, a held one, a bubble restored — and
/// then the pin's own walk, which is a step of the playlist it holds. A walk parked for a
/// file still waited on is not picked up until the wait ends: the plan would only find the
/// same wait. A pick in the walk's own folder carries the playlist on: the next press
/// re-anchors to the file on screen in the order, so a file clicked in the listing moves the
/// pointer rather than starting another playlist. Only a pick in another folder drops it, so
/// the walk that follows there is anchored on the picked file (see `PinUp::walk`).
///
/// What is "named" is the road and not the slot: a file a press of the pin's own was stepped
/// onto is the walk's, asked for again where its box was not ready rather than named by
/// anyone, so the setting that gates a file the user picked in the listing has nothing to
/// refuse it for.
pub(super) fn take_pin_pick(
    pin_pick: &mut Option<PathBuf>,
    held_pick: &mut Option<PathBuf>,
    swap_requested: &mut Option<PathBuf>,
    walk: &mut Option<PinStep>,
    awaiting: bool,
) -> Option<(PathBuf, Option<PinStep>, bool)> {
    // The slots are emptied by the takes below, so which road the pick came in by is read
    // here rather than after them.
    let named = pin_pick.is_some() || swap_requested.is_some();
    let stepped = (!awaiting)
        .then(|| walk.as_ref().map(|step| step.at.clone()))
        .flatten();
    let path = pin_pick
        .take()
        .or_else(|| held_pick.take())
        .or_else(|| swap_requested.take())
        .or_else(|| stepped.clone())?;

    // **A file the walk stepped onto is the one file the band's camera follows.** Nothing named it —
    // not the listing, not a drop, not a row of the band's own — the pin simply walked to it, so the
    // row it landed on is a row a hand hearing it has to find in a list that has not moved (see
    // `pin_playlist::the_camera_follows_the_walk`). A file a hand named is left where the hand left
    // it, and so is a file a walk re-asked for the mode that now applies keeps the pin on.
    if stepped.as_deref() == Some(path.as_path()) && !named {
        pin_playlist::the_camera_follows_the_walk();
    }
    // A held pick rides with the walk it was held with, and the walk's own pick is the
    // walk's: only a listing pick and a bubble restored are files the user named.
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

/// The walk the pin holds after showing `path`: the walk the file arrived with, or the held
/// playlist where the file joins it rather than starting another — a file the user named in
/// the walk's own folder moves the pointer, so the next press re-anchors to it. Anywhere
/// else starts fresh (see `take_pin_pick`).
pub(super) fn install_walk(
    held: Option<PinStep>,
    walk: Option<PinStep>,
    path: &Path,
) -> Option<PinStep> {
    walk.or_else(|| held.filter(|held| pin_navigation::same_folder(&held.at, path)))
}

/// Ask the planner for a walk, answering whether the question was asked at all.
///
/// The configuration is taken by copy and the lock let go before the job is queued: the
/// walk reads a folder behind it, and a lock held across a folder read is a lock every
/// other thread of the app waits on for as long as the disk takes.
///
/// The pin's own walk goes with it, for the same reason: the press is a step of the playlist
/// the pin is standing on, and the order that walk holds is what makes the next file a
/// continuation of the same playlist rather than a fresh draw (see `answer_pin_job`).
pub(super) fn ask_pin_walk(at: PathBuf, step: i32, anchor: Option<NavCategory>) -> bool {
    ask_the_planner(PinWalkAsk {
        at,
        step,
        anchor,
        to_the_end: None,
    })
}

/// Ask the planner for the pin's walk put on the beginning or the end of its playlist: the question a
/// `Home` or an `End` that the page's caret has not taken is (see `jump_pinned_file`).
///
/// It is the walk with no step asked for, and the end written down beside it, because a jump is off
/// the walk rather than along it: the file it lands on is the playlist's own first or last, which is
/// work the planner does on the order it just read (see `PinStep::jump`).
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

/// A walk question as it is asked: the file it is asked from, the step along the playlist, the category
/// it is anchored on, and the end where it is a jump rather than a step.
struct PinWalkAsk {
    at: PathBuf,
    step: i32,
    anchor: Option<NavCategory>,
    to_the_end: Option<bool>,
}

/// Leave a walk question for the planner, answering whether it was left.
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

/// Ask the pin's walk again for the mode that now applies, with no step asked for.
///
/// The band under a sound's card turns the walk behind it over — up, it is the folder's sounds;
/// down, the order the setting asks for — and nothing else asks the walk again when it does (see
/// `pin_navigation::nav_mode_for`). A walk with no step asked for stands on the file it asked
/// from, so asking again moves nothing (see `answer_pin_job`).
///
/// Asked from the loop rather than from `pin_playlist::toggle`, because the path it is asked
/// about is the pin's and the toggle is reached with the pin's own lock held.
pub(super) fn ask_the_walk_again() {
    let Some(at) = pinned_path() else {
        return;
    };

    ask_pin_walk(at, 0, pin_walk_anchor(&None));
}

/// Ask the walk behind the band for the playlist a pin that has just come up is owed, where the
/// band is already up over it.
///
/// **A band left up is a band the next pin comes up with** (see `pin_playlist`), and the press that
/// turned it over was the pin before this one's: nothing has asked *this* pin's walk for an order,
/// so the band draws the one row the pin is standing on and the first **Next** spawns a playlist
/// nothing on screen was showing. The order is spawned here instead — with the file the pin came up
/// on as its head, which is where a playlist is built around (see `around_the_showing_file`) — so
/// the rows are the walk's own from the first paint and the press after them steps that playlist
/// rather than drawing another (see `ask_pin_walk`).
///
/// Only a sound's card is asked for it, because the band is drawn under one and nothing else, and
/// only where the pin holds no walk: a walk carried onto the file is the playlist already, and
/// asking again would be a second one drawn over it.
pub(super) fn ask_the_bands_playlist() {
    if !pin_playlist::the_band_is_open() {
        return;
    }

    // Read under the pin's lock and let go of before the question is asked: the ask takes that lock
    // again, for the file the walk is built around and for the walk it carries (see `ask_pin_walk`).
    let owed = pin_state().as_ref().is_some_and(|state| {
        state.walk().is_none() && state.pin().is_some_and(pin_shows_an_audio_card)
    });

    if owed {
        ask_the_walk_again();
    }
}

/// Ask the planner which program this file would open with.
pub(super) fn ask_pin_open_with(path: PathBuf) {
    queue_pin_job(PinJob::OpenWith { path });
}

/// Leave a job for the planner, answering whether it was left.
///
/// A job that cannot be queued is a question that was never asked, which is a different
/// thing from one whose answer is nothing: the caller starts a wait only for the former, so
/// an arc is never turned for a walk that was not asked.
pub(super) fn queue_pin_job(job: PinJob) -> bool {
    let (lock, cvar) = &*PIN_JOBS;
    if let Ok(mut pending) = lock.lock() {
        *pending = Some(job);
        cvar.notify_one();
        return true;
    }

    false
}

/// Tell the planner thread that the loop is ending, so its blocking wait returns (see
/// `spawn_pin_planner`).
pub(super) fn stop_the_pin_planner() {
    let (lock, cvar) = &*PIN_JOBS;
    if let Ok(mut pending) = lock.lock() {
        *pending = None;
        cvar.notify_all();
    }
}

/// Run the planner: one thread, one job at a time, newest first.
///
/// This is the reason a pinned window's caption keeps answering its buttons while the file
/// behind it is slow. Everything the pin wants to know that could be slow goes through here,
/// and the preview thread's tick is left holding only the work that cannot be moved — a
/// repaint, a hit-test, a key, and the engines this app's own windows are drawn by. That
/// separation is what the window needs: a caption is painted by the thread that drains its
/// messages, so anything slow run on that thread is a window whose buttons do nothing for
/// as long as it takes.
///
/// Answers come back as `PreviewMessage::PinAnswered` on the same channel every other
/// answer arrives on, and each is acted on only where it still applies: a walk is dropped
/// unless the pin is standing where the walk was asked from, and a name is dropped unless
/// the pin is standing on the file it names (see `PinStep::from`).
pub(super) fn spawn_pin_planner() {
    std::thread::spawn(|| {
        // A folder is read through the Shell's own directory entry and a file is opened
        // through the system's codecs, so this thread needs an apartment before the first
        // job asks for either (see `spawn_load_worker`, which takes the same two).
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

                // The job is taken rather than left for the next pass, which is what makes
                // this one-at-a-time rather than a queue.
                pending.take()
            };

            let Some(job) = job else {
                continue;
            };

            // A job that came apart is answered as a question that had nothing to say, and
            // it *is* answered rather than dropped: `answer_pin_job` is what turns a folder
            // that could not be read into a walk that is over, so a read that unwound past
            // the take above arrives as that walk — the pin's arc comes down and it keeps
            // the file it is showing. An unwound thread past the take would instead leave
            // the question with nothing to end it at all.
            let answer =
                std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| answer_pin_job(&job)))
                    .unwrap_or_default();

            if let Some(answer) = answer {
                send_preview(PreviewMessage::PinAnswered(answer));
            }
        }
    });
}

/// Answer one job, on the planner's own thread.
///
/// A walk is *always* answered, and that is the whole of what this returns `Some` for: a
/// folder that cannot be read, and a folder with nothing in it this app can step onto, are
/// both ordinary answers rather than the absence of one. A walk answered with nothing would
/// leave the pin's arc turning until `PIN_JOB_GIVEUP` for what is really a press that had
/// nowhere to go — a one-file folder, a folder whose only walkable file is the pinned one,
/// or a share that is not answering. `left: 0` is how that says itself: the walk is spent,
/// so the loop has nothing to ask of it and the pin keeps what it is showing (see `PinStep`).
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
            // A folder that cannot be walked is walked as a folder with nothing in it, so
            // that the answer below is the same shape whichever of the two it was.
            let empty = Vec::new();
            // Anchored on the first file pinned: `anchor` is `None` only where the press
            // had no walk behind it, in which case the walk anchors on `at` itself. The
            // sounds below come out of this list, so they follow the same anchor.
            let anchor = anchor.or_else(|| pin_navigation::wanted_category(at, config));
            // The playlist is reconciled against the folder as it is rather than as it was
            // when the pin went up, so the cached scan is dropped before the list is read:
            // a file copied in joins the playlist and one moved or deleted leaves it.
            if let Some(folder) = at.parent() {
                pin_navigation::forget_folder(folder);
            }
            // The band a sound's playlist is drawn in is a list of the folder's sounds, so the walk
            // behind it is `Category` while it is up (see `nav_mode_for`).
            let band_open = pin_playlist::playlist_band_is_open();
            let list = pin_navigation::list_for(at, anchor, config, band_open)
                .unwrap_or_else(|| empty.clone());

            // Whether steps along this walk follow a shuffled playlist or the folder's own
            // order: the pin's own shuffle says so — the audio one for a walk anchored on a
            // sound, the video one for a film, the image one for a picture. The pool is the
            // anchor's kind of the list, read where the list is: which files those are is a
            // question of the anchor's own list of the `config.ini` the walk was asked with,
            // so it is answered here once rather than on every step.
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
            // The playlist: the folder's own order where the walk is linear, so an addition
            // lands in its sorted place and a deletion is gone with the fresh list — or the
            // walk's own order reconciled where it shuffles, so a file gone since is dropped
            // and a file added since goes on the end — or a fresh one where no walk is
            // carried: a shuffle thrown either way, a new anchor, or the trigger that took
            // the pin up at all. A playlist is spawned once per trigger and stepped along
            // after it, so every file is stepped onto once before any repeats.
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
            // A shuffled walk stepping past its last file respawns the playlist from the
            // folder rather than from the order in hand, so files added since join the new
            // permutation instead of waiting for the step after it.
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
            // Whatever road built the order, a playlist that shuffles is one the file on screen is
            // on — otherwise **Previous** answers with the last file of an order the pin was never
            // walking (see `around_the_showing_file`). A linear walk is the folder's own order and
            // is left exactly as the folder is, a deleted file and all.
            if shuffle {
                around_the_showing_file(
                    &mut order,
                    at,
                    session.as_deref().map(|session| session.at.as_path()),
                );
            }
            let mut walk = PinStep {
                at: at.clone(),
                // The walk is asked from the file the pin is standing on, and steps from it
                // along the playlist.
                from: at.clone(),
                // A jump's direction is the end it was asked for, so that the walk the pin is left
                // holding steps the way the press was pointing: `End` walks forward after it and
                // `Home` back.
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
                // Carried like the playlist itself: how far forward the walk has got says
                // whether this press is the permutation spent or the order walked round (see
                // `advance`).
                progress: session.as_ref().map_or(0, |session| session.progress),
                // Carried so the next press reuses it: the walk the pin lands on is kept
                // as the walk of the file on screen, whose anchor this is (see
                // `step_pinned_file`).
                anchor,
            };

            // A step that lands is the walk; one that does not leaves it standing where it
            // was asked from, which the loop reads as a walk with nowhere to step to.
            //
            // No step asked for is no step taken: the walk stands where it asked from, which is
            // what a walk re-asked for the mode that now applies wants — the file the pin is
            // showing is the file it keeps (see `ask_the_walk_again`).
            if *step != 0 {
                walk.step();
            } else if let Some(to_the_end) = to_the_end {
                // No step asked for and an end named: the walk is put on the playlist's first file or
                // its last, which is what a `Home` or an `End` asks for. One that lands nothing — the
                // pin is already there — is left standing, and the loop holds nothing to show.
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

/// An answer to a question the planner was asked, matched back to the walk or the pin
/// that is waiting for it.
///
/// It is a message body, so it is cloned with the message it travels in — which is why
/// the walk it carries is a whole list rather than a borrowed one. It is not the load's
/// answer of the same shape above: that one is a frame a pinned window is installed from,
/// and this one is what the pin asked a question of.
#[derive(Clone)]
pub(crate) enum PinPlanned {
    /// A walk, ready to be handed the file it landed on.
    Walk(PinStep),
    /// The program this file would open with, for the hand-off button's name.
    OpenWith { path: PathBuf, name: String },
}

/// Put the pin on its next file after one it could not be shown, and say where that is.
///
/// A walk is put back where the loop holds it, with the next file of the playlist standing
/// under it, and that is the whole of what makes a walk more than one file: the file it lands
/// on next is picked up on a tick of its own, and a walk dropped after the first file it could
/// not show is a walk of one — which is the navigation stopping on a corrupted file with the
/// button still pressed. The playlist wraps and a spent shuffle respawns it, so a walk put back
/// is a walk that ends only where there is nowhere to step to (see `PinStep::advance`).
///
/// Where the walk has run out — or where the failure had no walk to begin with, which is what a
/// file a pick in the listing failed at is — nothing is queued. Navigation moves forward only, and
/// that is the whole of the rule: a walk that had fallen back to the file before it would have
/// been walked back to where it came from, so a folder with one corrupted file in it could not be
/// got past by pressing **Next** at all. A file that cannot be shown is stepped over; a file that
/// was working is not something to step back onto.
///
/// Which is what leaves the placeholder: with nothing queued there is nowhere to step to, and a
/// window with nothing to show is a window that comes apart. So the file that failed is shown as
/// the cross instead — the window stays up, says so about the file it could not draw, and the
/// walk is free to start again from wherever the user presses next (see `show_pin_failure`).
pub(super) fn pin_step_off(walk: Option<PinStep>, held: &mut Option<PinStep>) {
    if let Some(mut walk) = walk {
        if walk.step_over().is_some() {
            *held = Some(walk);
        }
    }
}

/// The side a failed file is shown at, in pixels: the shape the cross is drawn in and the box a
/// pin is given for it.
///
/// It is its own size rather than the shape of the file that failed, for two reasons. The file's
/// own shape is not knowable — a corrupted container has whatever the header claims, and a header
/// that survived is exactly what a file nobody can play usually has — and a window the size of a
/// 4K frame with a cross in the middle of it is a window that has to be dragged to be read. And a
/// square is a shape the pin can be given whatever the pin's bound is, so installing it never
/// depends on measuring the file, which is the measurement that cannot be trusted here.
pub(super) const PIN_FAILURE_SIDE: u32 = 128;

/// The mark a failed file is shown as, as a frame of a preview.
///
/// It is built rather than loaded, and that is the whole of what it is for: there is no picture
/// of a file that could not be shown, so anything that came out of a decoder would be a
/// fabrication. Which also settles the cache question — a frame handed in here never goes near
/// the image cache, so the next visit to a file that has since been fixed re-renders the file
/// rather than painting the cross over a picture that is now there (see `load_static_image`).
pub(super) fn unplayable_media(size: (u32, u32)) -> MediaData {
    let (width, height) = (size.0.max(1), size.1.max(1));
    let mut pixels = vec![0u8; width as usize * height as usize * 4];

    // No palette is a mark with no ink, which is the same answer the chrome gives everywhere else
    // it is asked for one and cannot read a theme: nothing is painted, and the frame is the
    // tray's own backdrop showing through it. The bundled themes make this unreachable in
    // practice, and a wrong guess of a colour would be worse than none (see `ChromePalette`).
    if let Some(palette) = pin_chrome::ChromePalette::current() {
        pin_chrome::paint_failure_mark(&mut pixels, width, height, &palette);
    }

    static_image_media(
        Arc::new(ImageFrame::new(pixels, width, height, 0)),
        MediaType::Unplayable,
    )
}

/// The plan a pin is given the mark for a file it could not draw: the square of
/// `PIN_FAILURE_SIDE`, fitted into the pin's own room and centred on the box the pin has now.
///
/// It is the same room every other swap is fitted into and at `Percent(100)` rather than
/// `FitToScreen`, which is the one place the two differ and matters: fitted to the screen, a
/// mark this small would be blown up to the size of the display, and a cross across the whole
/// screen is not a thing anyone is meant to read. A room smaller than the mark clamps it, which
/// is the ordinary rule (see `pin_swap_room` and `pinned_media_box`).
pub(super) fn pin_failure_plan() -> Option<PinUpdate> {
    let (space, volume, collapsed) = {
        let state = pin_state()?;
        let pin = state.pin()?;
        (pin_swap_space(pin), pin.volume.level, pin.collapsed)
    };

    // A bubble has no window to show the mark in, and a pin that is collapsed is one about to
    // be restored on a file the user picked (see `pin_bubble_pick`).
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

/// Hand the pin the mark for a file it could not draw, in the slot every other swap's file is
/// handed in, and say whether it was.
///
/// It is a load rather than an installation, which is the whole of the design: everything a swap
/// has to do to the window — end the player the dead file had, take a browser down, work out the
/// chrome, put the window up at a new box, write down the file on screen — is the same work for
/// a cross as for a picture, and re-doing it here would be a second copy of the take-up that
/// drifts from the first (see `take_pin_load`). The load is answered before it is handed over,
/// because there is nothing to read and nothing to decode, so it is taken up on the very tick
/// that noticed the failure rather than a tick later — which matters, because the tick that
/// notices is the tick `pin_command_request` asks on the same breath whether the pin is still
/// there, and it is asked while the media is still the dead file's own.
pub(super) fn show_pin_failure(path: &Path, pin_load: &mut Option<PinLoad>) -> bool {
    let Some(update) = pin_failure_plan() else {
        return false;
    };

    *pin_load = Some(PinLoad::answered(path, update));
    true
}

/// Whether the pin key brings a bubble back, from the facts that make the question askable.
///
/// It is the collapsed half of the pin key's own answer: a bubble is a window the user put away on
/// purpose, so the key that put it away is the key that brings it back — on the file picked behind
/// it, which is what the listing behind a bubble is being worked in for (see `pin_bubble_pick`).
/// It is answered only where the keyboard is in Explorer, because anywhere else the key is that
/// program's — except under `In-Focus Only`, where the listing reaches a bubble only while the
/// pin follows an item focused in its file view (`shortcut_reach`), never merely because a
/// listing is in front or its chrome is focused;
/// and it is answered wherever it is pressed under `Pin Mode → Shortcuts → Global Mode`, which
/// is the user saying the shortcut is global rather than the listing's.
///
/// A bubble that holds the keyboard itself is the one window the press is not answered for here:
/// the bubble's own procedure answers its Space (see `pin_bubble`'s `bubble_space_command`), and
/// the pin press the hook counted for the same key is a duplicate rather than a second press.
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

/// Whether the pin up in this viewer is the window the keyboard is in: its own window holds the
/// focus, or one of the windows it answers keys for — the film host's player, a pinned model's
/// engine window — is the window in front (see `the_pin_of_the_window` and `pin_is_focused`).
///
/// It is the focused half of the pin key's answer, asked of Windows rather than remembered
/// (see `pin_is_focused`) and of the run's published handles for the player's window, which
/// belongs to another thread of this process (see `the_pin_of_the_window`).
pub(super) fn the_pin_holds_the_keyboard(foreground: u64) -> bool {
    pin_is_focused() || crate::app::seam::the_pin_of_the_window(foreground).is_some()
}

/// Whether a press of the pin key answers a standing pin by closing it, from the facts that make
/// the question askable.
///
/// **The pin key's second press takes pin mode down again**, in the one focused case it always
/// had — a pin window or its player's window is the window the keyboard is in — and, under `Pin
/// Mode → Shortcuts → Global Mode`, from wherever the user is working, in `Pin Mode Only` and in
/// `Both Mode` alike (see `pin_shortcuts_global_mode`). A pinned document's band is Chromium's
/// window and takes the key only where `Prioritize Shortcuts` took its Space from the page (see
/// `key_input::key_hook_proc`), which is the `document_window_focused` half.
///
/// A pinned model's band is f3d's pointer, so a middle press there is the engine's pan and not the
/// pin key — the same rule that keeps a middle press over a model's hover window from pinning it
/// (see `f3d_player::the_press_over_a_model_is_the_engines`).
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

/// Hand a file to whatever the machine has filed it under - the program the user chose for
/// this kind of file, or the one Windows picked — which is the one way out of a pin into the
/// program that owns the format. A pin shows a file rather than opening it, so this is the
/// only button that gives it away.
///
/// Nothing is asked of the file here and nothing is waited for: the Shell hands the file to
/// the program and returns, and what that program does with it is the program's own business
/// and never the pin's — a pin that came back up afterwards would be a second window of a
/// file this app is already showing. The caller asks for the pin's end as it returns, so that
/// the program it starts is not opening behind a topmost window of the same file, and it asks
/// for it whatever the Shell answered — a format with nothing filed against it takes the pin
/// down too, which is the trade taken here and written down at `pinned_release`: the answer
/// says whether a program started, not whether the user still wanted the preview (see
/// `pinned_release`).
///
/// The program is opened where the pin is standing rather than where the Shell would put it
/// on its own: the pin's own window goes in as the parent and its monitor as `SEE_MASK_HMONITOR`,
/// which is the same context Explorer hands its own launches, so a preview on a second display
/// hands the file to a program on that display rather than on the primary one.
///
/// shortcut: a program that puts its window back where it was last closed ignores the hint and
/// reopens there, and only a program asking the system where to go follows it — nothing here can
/// move another program's window for it, so those keep opening where they were.
///
/// # Safety
///
/// `ShellExecuteExW` is a plain `extern "system"` call with no caller-supplied pointers kept past
/// it: the verb and the file are this function's own null-terminated buffers, and the window handle
/// handed it is the live preview window the press was released on, so there is nothing for the caller
/// to keep alive across the call and nothing it can invalidate underneath it. The file itself belongs to
/// whichever program the Shell starts, and this side has no handle on it to release.
pub(super) unsafe fn open_path_with_default_app(path: &Path, hwnd: HWND) {
    // **A hand-off, and on an elevated run the Shell performs it.** The program the file opens in is
    // the user's own — not an administrator's — so it is started as the desktop user rather than
    // inheriting this process's elevated token, which is the whole of `app::hand_off`. The display
    // hint is what is given up for that, and it is the right way round: a window on the wrong
    // display is moved by hand, a browser running as administrator is not.
    let file = plain_path(path);

    let monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
    let handed = crate::app::hand_off::open(&file, Some(monitor.0 as isize));

    if !handed {
        shell_open_on(hwnd, path);
    }
}

/// Hand the file the pin is showing to its default app, and ask for the pin's end: what the
/// open key (`pin_open_key`) asks for, on the loop's own turn (see `pin_command_request`).
///
/// The caption's own open button does the same three things at its press and is the shape
/// this copies: the file handed over first, the hand-off noted so the hook does not raise a
/// hover over the program just started, then the pin asked for its end — whatever the Shell
/// answered, because a topmost preview left over the program it opened is in its way. A
/// window of its own spends that ask without acting on it, so in detached mode the window
/// stays up and only the program is new (see `request_pin_end`).
///
/// # Safety
///
/// As `open_path_with_default_app`: the buffers are that function's own, the path is this
/// pin's own clone out of its state, and `hwnd` is the live preview window.
pub(super) unsafe fn open_the_pinned_file(hwnd: HWND) {
    if let Some(path) = pinned_path() {
        open_path_with_default_app(&path, hwnd);
        note_pin_handed_off();
        request_pin_end();
    }
}

/// Show a file where it lives: Windows Explorer comes up on the folder holding it **with the file
/// picked out and scrolled to**, which is where the card's `Open Path` row takes a hand.
///
/// **The Shell's own selection rather than a window of this app's, or a folder opened beside a file
/// the user then has to find.** `SHOpenFolderAndSelectItems` is the one call in the Shell that does
/// what Explorer's own `Show in folder` does: a folder already open in an Explorer window is taken to
/// and reused rather than opened a second time, the window it raises is the user's own Explorer with
/// their own settings, and the file is selected and brought into view inside it — which is the whole
/// point of asking where a sound lives: the folder is a list of hundreds of files and the one the card
/// is playing is the one the hand is looking for. The folder's item and the file's are both made by
/// the Shell from the paths this app already holds (`ILCreateFromPathW`), and the file is handed in as
/// the last id of its own list.
///
/// **What is given up for the selection is the display hint.** `SHOpenFolderAndSelectItems` takes no
/// monitor and no window: Explorer decides for itself where the folder window goes, and the
/// `SEE_MASK_HMONITOR` hint every other hand-off of this app's carries has no road here. A folder
/// opened on the primary display for a pin standing on a second one is the price of the file being
/// marked, and it is the right way round: the folder is where the hand is going next, and a folder
/// that opened on the right display with nothing selected would still leave the user hunting for the
/// file in it.
///
/// **What it does not do is end the pin.** `Open in Default App` and `Open With...` both hand the file
/// away and take the pin down with them, because a preview left standing over the program the user
/// just opened is in the way of it. This one hands nothing over: the sound goes on playing and the
/// card stays where it is, and the folder comes up beside it — which is what a playlist is for
/// (see `pin_menu::pin_menu_hand_off_release`).
///
/// **And it is done on a thread of its own.** Selecting an item in a folder is a question put to the
/// running Explorer, and the Shell answers it when it is ready — this call is made from the window
/// procedure of a pin that is still on screen and still playing, and a card that waited there would
/// be a card that stopped drawing until another program had finished its own work. The thread takes
/// a single-threaded apartment of its own for the length of the call, gives it back, and is gone; the
/// pin has already been painted for the release by the time Explorer hears about it.
///
/// Nothing is asked of the folder and nothing is waited for, and the answer is read and deliberately
/// not acted on: a folder the Shell will not select in is the user's machine rather than a fault in
/// this one.
pub(super) fn reveal_in_explorer(path: &Path) {
    // A path with no folder of its own has nowhere to be shown: the pin is never handed one — every
    // file a pin holds came out of a listing — and a folder invented here would be a window opened
    // on nothing (see `the_folder_and_the_file`).
    let Some((folder, file)) = the_folder_and_the_file(path) else {
        return;
    };

    let _ = std::thread::Builder::new()
        .name("pin-reveal-in-explorer".to_string())
        .spawn(move || select_in_explorer(&folder, &file));
}

/// The two names `reveal_in_explorer` hands the Shell: the folder the file lives in, and the file
/// itself — both in the spelling the Shell reads, which is a path with no verbatim prefix on it
/// (see `plain_path`).
///
/// `None` where the path has no folder of its own — a bare name, whose parent is the empty path —
/// because the one thing the Shell is asked for is a file *in a folder*, and there is no folder to
/// put a window on.
pub(super) fn the_folder_and_the_file(path: &Path) -> Option<(String, String)> {
    let folder = path
        .parent()
        .filter(|folder| !folder.as_os_str().is_empty())?;
    Some((crate::paths::plain_path(folder), plain_path(path)))
}

/// The body of `reveal_in_explorer` on the thread it was given: the file picked out in the folder it
/// lives in, then every id this made given back and the apartment with it.
///
/// Its own apartment rather than the one the preview thread took at start-up, which is the
/// multithreaded one (see `run_preview_window`): `SHOpenFolderAndSelectItems` goes through the
/// Shell's own folder objects, and those are written for the single-threaded apartment Explorer
/// itself runs in. A thread of its own has no apartment before this call, so the one taken here is
/// always this function's to give back.
fn select_in_explorer(folder: &str, file: &str) {
    // Safety: an apartment taken on a thread of its own and released at the end of this function;
    // nothing here is a pointer into another thread's stack.
    let taken = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) };

    let folder: Vec<u16> = std::ffi::OsStr::new(folder)
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();
    let file: Vec<u16> = std::ffi::OsStr::new(file)
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();

    // Safety: both ids are this function's own — made from its own null-terminated buffers, freed
    // here on every road out — and the child handed over is a pointer inside the file's own list,
    // which is alive until after the call returns. Nothing outlives the call.
    unsafe {
        let folder_id = ILCreateFromPathW(PCWSTR(folder.as_ptr()));
        let file_id = ILCreateFromPathW(PCWSTR(file.as_ptr()));

        if !folder_id.is_null() && !file_id.is_null() {
            // The file's own list is the folder's ids and then the file's, so the part the folder
            // view is asked to select is the last id of it.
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

/// Ask the Shell to open a file on the monitor the pin is standing on, through `ShellExecuteExW`
/// with the pin's own window as the parent and its monitor as `SEE_MASK_HMONITOR`.
///
/// `SEE_MASK_ASYNCOK` is what keeps this from blocking the window procedure it is pressed on:
/// the pin's end is asked for as this returns, and a call that waited would hold the loop that
/// ends it behind the program it starts.
///
/// The answer is read and deliberately not asserted on, and not acted on either: a format with
/// nothing filed against it is the user's machine rather than a fault in this one, and a check that
/// panicked on it would be an alarm that goes off for an ordinary machine (see `pinned_release`,
/// which takes the pin down whatever came back rather than leaving a topmost window over the program
/// the button exists to start).
///
/// # Safety
///
/// The verb and the file are this function's own null-terminated buffers living past the call, and
/// the window handle is the live preview window the press was released on; the monitor is a number
/// read off that window and never dereferenced. Nothing is kept past the call and nothing borrowed
/// outlives it.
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

/// Show the Shell's own "How do you want to open this?" dialog for a file: the list of
/// programs installed on this machine that could open it, which is the only way into a second
/// program when the default is the wrong one. The button beside this one can only ever reach
/// the program the Shell has already chosen.
///
/// It is the system's dialog rather than a list this app drew, and that is the whole of the
/// decision: the answer to "what can open this?" is the set of associations the user has
/// installed and chosen, it changes under them, and a list built here would be a copy of it
/// that is wrong the moment they install anything. Windows draws it in the user's own theme,
/// in their own language, with their own accessibility, and it is the dialog they have already
/// seen a thousand times from Explorer's own context menu.
///
/// It is raised by handing `shell32`'s `OpenAs_RunDLL` export the file, which is the route
/// Explorer's own "Open with" item takes and the one a caller without a COM apartment can
/// still reach. It is *not* the Shell's own `openas` verb: performed through `ShellExecuteExW`
/// that verb answers files with an association but comes back with "no app associated" on a
/// file that has one, the way a plain `open` answers both. The obvious alternative,
/// `SHOpenWithDialog`, cannot be used either: since Windows 11 22H2 that entry point opens
/// nothing at all and says so, telling the caller to go and change the default in Settings
/// instead of offering the list. A button whose only job is to offer the list cannot be built
/// on an entry point that has stopped offering it, so this is the other way in and not a
/// preference between two that both work.
///
/// The list is then carried onto the pin's display: once it is up it is this app's window to
/// find — a top-level window of the system's `OpenWith.exe` — and it is moved to the pin's
/// box before the pin comes down from over it (see `carry_open_with_to`).
///
/// The pin is not up while this is: the caller asks for its end as the dialog is put up, so
/// that the list is not behind a topmost window of the file it is listing ways to open, and
/// so that the program the user goes on to choose is not opening behind that window too. A
/// pin that waited for the dialog to go instead would be a pin that has to be right about
/// when the dialog has gone — a question this app cannot answer, because the dialog is not
/// its window, its class, or on any thread it owns, and on Windows 11 the Shell
/// may hand the list to a process that has already exited by the time anyone looks. Asking
/// nothing and closing is the one answer that cannot be wrong, and the cost of being wrong
/// the other way is the whole of it: a cancelled dialog costs the user a hover to get the
/// pin back.
///
/// Show the Shell's own "How do you want to open this?" dialog for a file: the list of
/// programs installed on this machine that could open it, which is the only way into a second
/// program when the default is the wrong one. The button beside this one can only ever reach
/// the program the Shell has already chosen.
///
/// # Safety
///
/// Nothing here is a borrowed pointer: the command line is a `String` this function owns,
/// handed to the standard library as one argument, and no handle is involved at all. The
/// file belongs to whichever program the user goes on to pick, and this side has no handle
/// on it to release.
pub(super) fn show_open_with_dialog(path: &Path) {
    // The one argument `rundll32` is given, in the spelling it wants.
    //
    // `rundll32` does not read its command line as a list of arguments. It takes everything up
    // to the first space as the "<library>,<entry>" pair, and then hands the function the whole
    // of the rest of the line as one opaque tail — whatever is in it, verbatim, quotes and all.
    // So the tail is passed with `raw_arg`, which puts it on the wire exactly as written and
    // skips the quoting `arg` would otherwise add to any argument holding a space.
    //
    // Two spellings that look reasonable both put a filename into that tail that cannot exist,
    // and neither fails loudly — `rundll32` simply exits at once, and a button that does that
    // is a button that does nothing. Passing the path as a second argument reaches the tail as
    // `"C:\...\my file.md"`, quotes included, because the library was already split off before
    // the path was reached; and quoting it inside a single argument nests a second pair in the
    // same place. Either way the Shell is handed a name with quote characters in it, finds no
    // such file, and shows nothing. The path goes in bare, and `plain_path` above is what
    // guarantees the only space in the tail is the one separating the entry point from it.
    let tail = format!("shell32.dll,OpenAs_RunDLL {}", plain_path(path));

    let mut command = engine_processes::hidden_command("rundll32.exe");
    command.raw_arg(&tail);

    // The child is dropped on the floor rather than kept: nothing here is waiting on it and
    // nothing comes after it, since the pin this was raised from is on its way down. Waiting
    // for it would be waiting on this thread's message loop from inside itself.
    let _ = command
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn();
}

/// The windows of the list already up, as numbers a thread can carry: only a window that appears
/// after this snapshot is this press's to move (see `carry_open_with_to`).
pub(super) fn open_with_snapshot() -> Vec<isize> {
    open_with_dialogs()
        .into_iter()
        .map(|hwnd| hwnd.0 as isize)
        .collect()
}

/// The system's "How do you want to open this?" dialogs now up, found by class rather than by
/// process or by `EnumWindows`: on this build that call does not list the dialog at all — a
/// visible, top-level, unowned window the desktop's own `FindWindowExW` names (measured) — and
/// its process is no identity either, since the id is already in a snapshot before its window
/// exists. So this is the chain off the desktop for the class itself, newest last.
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

/// Whether a window is the list's own: the class the chain above is walked for, asked of one
/// window — the one in front — where the chain cannot say which dialog is the live one (see
/// `carry_open_with_to`).
fn is_open_with_dialog(hwnd: HWND) -> bool {
    let mut class = [0u16; 256];
    let read = unsafe { GetClassNameW(hwnd, &mut class) };
    read > 0 && String::from_utf16_lossy(&class[..read as usize]) == "Open With"
}

/// How long the carry waits for the list to put its window up, which bounds a wait on a window
/// this app does not own: the dialog usually arrives in well under a second, and a list that has
/// not appeared by then is a launch that failed rather than one still starting (see
/// `show_open_with_dialog`).
pub(super) const OPEN_WITH_WAIT: Duration = Duration::from_secs(10);

/// How long the carry waits for a window of this press's before reading the one in front
/// instead: every press raises a window of its own, so a press with nothing new after this is
/// one whose dialog the system is showing in a window it already had (see `carry_open_with_to`).
const OPEN_WITH_APPEAR_WAIT: Duration = Duration::from_secs(2);

/// How long after its last move the carry keeps watching: the dialog centres itself after it
/// comes up, so a window put onto the pin's box that drifts back where the system puts it is
/// carried again — and after this, whatever the window does is the user's (see
/// `carry_open_with_to`).
const OPEN_WITH_SETTLE: Duration = Duration::from_millis(1500);

/// How often the carry looks for the list's window while it waits for it.
pub(super) const OPEN_WITH_POLL: Duration = Duration::from_millis(25);

/// Carry the "How do you want to open this?" list onto the display the pin is standing on.
///
/// The dialog opens wherever the system puts it — on this build the primary display's centre —
/// so once it is up it is moved to the pin's box, which is the display the hand pressed on.
/// `at` is the pin's own screen box, read by the caller holding the release, because the pin
/// comes down as the dialog goes up and there is no window left to measure afterwards.
/// `before` holds the dialogs already up when this press was made, so a list left over from
/// an earlier press is not mistaken for this one's: only a window this press raised is this
/// press's to carry.
///
/// Only a window still sitting where the system put it is touched: one the user has already
/// carried somewhere is theirs, and a second press reaching for it again must not yank it
/// back. Which is what the centre says: a list the system has just put up is still centred on
/// the primary display, and a list the user has touched is not. A press with no window up yet
/// waits for it; a press whose window never comes is a launch that failed, and there is
/// nothing to carry.
///
/// The carry ends settled: a window put onto the pin's box is watched a moment longer and
/// carried again if it drifts back where the system puts it — the dialog centres itself after
/// it comes up — and after that, whatever the window does is the user's. A dialog that went
/// again — picked or cancelled faster than the carry — ends the wait rather than running it
/// out. No window of this press's after a while is the system showing the dialog in a window
/// it already had: the live dialog is the one in front, and only while it too is still where
/// the system put it.
pub(super) fn carry_open_with_to(at: ScreenRegion, before: Vec<isize>) {
    let start = Instant::now();
    let deadline = start + OPEN_WITH_WAIT;
    // Windows this carry has put onto the pin's box, watched until the settle below runs out.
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

        // The watched ones ride along: a window put onto the pin's box that drifts back
        // where the system puts it is carried again while the settle below runs.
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

        // No window of this press's after a while, and none watched: the dialog in front is
        // the live one, if it is still where the system put it.
        if fresh_empty && watch.is_empty() && now.duration_since(start) >= OPEN_WITH_APPEAR_WAIT {
            if let Some(hwnd) = foreground_open_with_dialog() {
                if carry_open_with_window(hwnd, at) {
                    last_move = Some(now);
                    seen = true;
                    watch.push(hwnd);
                }
            }
        }

        // Settled: something was moved and nothing has needed moving for a while, so a window
        // the user carries after this stays carried.
        if last_move.is_some_and(|moved| now.duration_since(moved) >= OPEN_WITH_SETTLE) {
            return;
        }
        // Gone again after being seen, with nothing moved: picked or cancelled before the
        // carry got to it, and there is nothing left to move.
        if seen && fresh_empty && last_move.is_none() {
            return;
        }

        std::thread::sleep(OPEN_WITH_POLL);
    }
}

/// The live dialog where the chain cannot say which one it is: the window in front, and only
/// while it is the list's own — a press from another program has no pin box to carry anything
/// onto, and this carry only ever runs for one of this app's presses (see `carry_open_with_to`).
fn foreground_open_with_dialog() -> Option<HWND> {
    // Safety: the handle is read off the live desktop and only read from; a window gone since
    // is refused by the calls made on it rather than acted on.
    let foreground = unsafe { GetForegroundWindow() };
    if foreground.is_invalid() || !is_open_with_dialog(foreground) {
        return None;
    }
    Some(foreground)
}

/// Move one of the list's windows onto the pin's box, answering whether it was carried.
///
/// A window is only moved while its centre is still on the primary display: that is where the
/// system centres the dialog, so a window whose middle is there is one nobody has touched yet,
/// and a window the user has carried elsewhere is left alone (see `carry_open_with_to`). The
/// move keeps the window's own size and z-order and never activates it — the pin is coming
/// down and the dialog is the hand's next stop, but stealing the keyboard to say so would
/// take it from wherever the user has since put it.
fn carry_open_with_window(hwnd: HWND, at: ScreenRegion) -> bool {
    let mut rect = RECT::default();
    // Safety: the handle was just named by the desktop's own chain, and only its box is read;
    // a window gone since is refused rather than acted on.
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
    // Safety: the handle is the dialog's own live window and only its position is
    // touched — size, order and activation all left as they are (see above).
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

/// Where the list goes on the pin's display: centred on the pin's own box, clamped onto the
/// display the pin is standing on so a pin half off a display's edge still leaves a list that
/// is wholly on it.
fn open_with_spot(at: ScreenRegion, size: (i32, i32)) -> (i32, i32) {
    let middle = (
        (at.0.saturating_add(at.2)) / 2,
        (at.1.saturating_add(at.3)) / 2,
    );
    open_with_spot_in(work_area_at(middle.0, middle.1), middle, size)
}

/// The arithmetic of `open_with_spot` over an explicit room, which is what the test below holds:
/// the middle centred and then clamped, so a box smaller than the room is centred and a box
/// the room cannot hold at full size is pushed wholly onto it rather than hung off its edge.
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

/// Whether a point is on the primary display, whose room is the fallback `primary` names: the
/// system centres the list there, so a list whose middle answers yes is one nobody has moved
/// yet (see `carry_open_with_window`).
fn on_primary_display(x: i32, y: i32) -> bool {
    centre_on_display((x, y), DESKTOPS.primary())
}

/// Whether a point is inside a display's room, which is what `on_primary_display` asks of the
/// primary one — and what the test below holds without a screen attached.
pub(super) fn centre_on_display(point: (i32, i32), bounds: ScreenBounds) -> bool {
    point.0 >= bounds.left
        && point.0 < bounds.right
        && point.1 >= bounds.top
        && point.1 < bounds.bottom
}
