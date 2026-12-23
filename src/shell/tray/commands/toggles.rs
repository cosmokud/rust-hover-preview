//! The switches: what a row of the tray turns the other way round.
//!
//! A toggle writes a setting the same way a setter in `setters` beside it does, and tells
//! whatever else reads it the same way too. The one thing that differs is where the answer
//! comes from: a toggle asks the setting what it is before putting it the other way, and
//! what it asks is not always the file. `toggle_startup` asks the registry, because an entry
//! can be taken away from outside this app and a flip that trusted the record would then need
//! two clicks to put back.
//!
//! A switch read per hover or per frame needs nothing said at all — the next hover answers for
//! itself — and the ones that do rebuild are the backdrops and the kinds of preview, where
//! what stands behind a picture, or the engine behind a kind of it, is part of what is on
//! screen. The lookups the setters write through live in `setters`; the window proc in
//! `event_loop` reaches both through their parent.
//!
//! Every function here is `pub(in super::super)` rather than `pub(super)`: the parent re-exports
//! each of them under the name the window proc already knows it by, and a re-export cannot be
//! wider than the thing it names. `super::super` is `tray`, which is exactly as wide as the
//! `pub(super)` these were written as when they all lived in one file.

use crate::app::dialogs;
use crate::app::seam::{
    refresh_pin, refresh_preview, refresh_preview_types, refresh_render_html, send_preview,
    PreviewMessage,
};
use crate::app::startup;
use crate::config::config::{HoverChromeBar, PreviewType, ToggleKeyTarget};
use crate::config::{commit_config, publish_config_change};
use std::path::Path;
use std::sync::atomic::Ordering;
use std::time::{Duration, Instant};

pub(in super::super) fn toggle_startup() {
    // What is flipped is the machine, and what is read to decide which way to flip is the machine
    // too: an entry or a task can be taken away from outside this app, and a toggle that trusted the
    // configuration would then need two clicks to put back — the first turning off something already
    // off. The configuration is the record of the choice, written to agree with what was just done.
    let enable = !startup::is_startup_enabled();

    let outcome = if enable {
        startup::enable_startup()
    } else {
        startup::disable_startup()
    };

    // **What is written down is what the machine holds, not what was asked for.** A write the
    // registry refused — a `Run` key a policy or another tool holds, a hive this process may not
    // open — used to leave `run_at_startup=true` in the file beside no entry at all, which is the
    // one failure that reads as the app forgetting the choice it was given. The row says so as
    // well, since a switch that flips back by itself is a switch nobody trusts.
    // The elevated row is in effect where a logon starts this app as an administrator **or** where
    // the file asks for one on every launch, which are one row with two roads (see
    // `toggle_run_as_administrator`).
    let (held, elevated) = {
        let held = startup::machine();
        (
            held.started().runs(),
            held.elevates() || held.compat_elevation(),
        )
    };
    commit_config(|config| {
        config.run_at_startup = held;
        config.run_as_administrator = elevated;
    });

    match outcome {
        // The logon that is to start this app has to start it elevated, which is a scheduled task,
        // and a task is a machine write this token may not make. What an unelevated run does about
        // that is hand the write to an elevated copy of itself (see `hand_the_write_to_an_elevated_copy`).
        startup::Outcome::NeedsElevation | startup::Outcome::TaskRefused => {
            hand_the_write_to_an_elevated_copy(if enable {
                startup::Applied::TurnOn
            } else {
                startup::Applied::TurnOff
            });
        }
        other if !other.settled() => dialogs::report_startup_failure(other),
        _ => {}
    }
}

/// Hand the one write an unelevated process may not make — registering or removing the scheduled
/// task that starts this app **elevated** at a logon — to an elevated copy of this app, and then
/// become what that write leaves behind rather than keeping two of them.
///
/// **The elevated copy is started first and this one leaves second**, which is the order the single
/// instance mutex allows: a second tray begun while this one still holds the mutex would exit, and
/// the elevated copy would then be the app's only process — which is exactly what the row asked for
/// and what the tray the user is looking at would no longer be. So the helper is begun (it writes
/// one thing and exits, and takes no mutex), and this process then starts whatever the machine now
/// holds and ends itself: the task it just registered for a turn-on, or the ordinary `Run` value it
/// just wrote for a turn-off. What the user sees either way is the tray icon coming back as the copy
/// a logon would start.
fn hand_the_write_to_an_elevated_copy(apply: startup::Applied) {
    let helper = match startup::raise_to_elevation(apply) {
        startup::Elevated::Started(helper) => helper,
        startup::Elevated::Refused => {
            // The prompt was answered with no, or no elevated copy could be started at all: the row
            // says the machine did not move, and nothing of this process's changes.
            dialogs::report_startup_failure(startup::Outcome::NotWritten {
                held: startup::is_startup_enabled(),
            });
            return;
        }
    };

    // **The wait ends with the helper, not with a clock.** Waiting is what keeps this process alive
    // until the machine holds what was asked for, so that the tray the user is looking at does not
    // blink out of the task list before there is anything to come back to — but what is waited on is
    // the helper's own process, which exits the moment its one write is behind it. A poll that ran
    // to a deadline instead was this thread frozen for the whole of it, and a write the machine
    // refused cost the user half a minute of a tray that answered no click.
    let exited = match helper {
        Some(helper) => startup::wait_for_the_helper(helper),
        // The one Shell that begins the copy without leaving a handle leaves nothing to wait on, and
        // the machine's own state is then what is asked, until it moves.
        None => wait_for_the_write(apply),
    };

    let outcome = match exited {
        true => what_the_machine_holds(apply),
        false => startup::Outcome::TaskRefused,
    };

    if !outcome.settled() {
        dialogs::report_startup_failure(outcome);
        return;
    }

    hand_over_to_the_successor();
}

/// Wait until the machine holds what the elevated copy was begun to write, for the Shell that began
/// it without leaving a process to wait on.
///
/// It is the poll the process handle replaced, kept for the one case where there is no handle: the
/// helper is one COM call and an exit, so this is a short deadline on a machine under a scanner's
/// thumb rather than an expectation.
fn wait_for_the_write(apply: startup::Applied) -> bool {
    let deadline = Instant::now() + Duration::from_secs(10);

    while Instant::now() < deadline {
        if what_the_machine_holds(apply).settled() {
            return true;
        }

        std::thread::sleep(Duration::from_millis(100));
    }

    false
}

/// What the machine holds now, as the row reports it: settled where the elevated copy put in place
/// what was asked for, and the outcome that names what it did not.
///
/// The helper says nothing back beyond exiting, so what it did is read off the machine rather than
/// taken on trust — the same reads the tray's rows are drawn from, asked once the process that was to
/// make the write is gone. Both halves are asked: the task that starts this copy at a logon, and the
/// mark on the file every other launch of it goes through.
fn what_the_machine_holds(apply: startup::Applied) -> startup::Outcome {
    match apply {
        startup::Applied::TurnOn => {
            let exe = std::env::current_exe().ok();
            let task =
                startup::task_facts().starts_this_copy(exe.as_deref().unwrap_or(Path::new("")));

            match (task, startup::compat_elevation_is_set()) {
                (false, _) => startup::Outcome::TaskRefused,
                // The logon is elevated and every other launch is not, which is the row half in place.
                (true, false) => startup::Outcome::MarkRefused { on: true },
                (true, true) => startup::Outcome::Settled,
            }
        }
        startup::Applied::TurnOff => {
            let machine = startup::machine();
            let entry = machine.started().runs() && !machine.elevates();

            match (entry, startup::compat_elevation_is_set()) {
                // The mark still on the file is a `Run` value Windows starts nothing from, so the
                // machine is not the one the row asked to be left with either way.
                (_, true) => startup::Outcome::MarkRefused { on: false },
                // The entry is what a logon runs and no task is left beside it: the unelevated copy
                // is the one that starts, which is what the row asked for.
                (true, false) if !machine.task_present => startup::Outcome::Settled,
                // A task that stayed starts the app elevated as well, so a logon that runs both is
                // not the machine the row asked for.
                (true, false) => startup::Outcome::TaskStayed,
                (false, false) => startup::Outcome::TaskRefused,
            }
        }
    }
}

/// Start the copy the machine now holds and end this one — the half of a hand-over that both
/// directions share.
///
/// **The single-instance name is given up before the successor is started, not after.** A copy begun
/// while this process still holds it would find the app already running and exit, and the tray that
/// was meant to come back would be no tray at all. So the name goes first (see
/// `single_instance::let_go_early`), the successor is asked for, and only then does this process
/// leave.
///
/// **And a name given up for a successor that did not come is taken back.** The machine is right —
/// the task or the entry was written — and what failed is only this copy's replacement: a tray that
/// stayed as the app's only window without being the app's only instance would be one a second copy
/// could stand beside, two trays over one name nobody holds. Taking it back leaves the app exactly
/// as it was, and the copy the machine now names is the one the next logon starts.
/// How long a successor is given to take the app's single-instance name. A copy takes it in the
/// first moments of its life — before its first window, hook or thread — so this is a ceiling on a
/// machine under a scanner's thumb rather than an expectation.
const THE_SUCCESSOR_TAKES_THE_NAME_IN: Duration = Duration::from_secs(10);

fn hand_over_to_the_successor() {
    crate::app::single_instance::let_go_early();

    let started = {
        let machine = startup::machine();

        match machine.started() {
            // The elevated answer: the record Windows itself will run at the next logon.
            startup::Started::Task => startup::start_the_task(),
            // The ordinary one: the value a logon runs, started through the Shell's own token so
            // that it is the unelevated copy rather than a second elevated one.
            _ => startup::start_through_the_entry(),
        }
    };

    // **What makes a successor real is the app's own name, not the answer to the start.** The Shell
    // answers that it took a request, and a scheduled task whose own instance is already running
    // starts nothing at all — both are a tray that would be gone with nothing to come back to. A copy
    // that holds the single-instance name is a copy that got as far as being the app, and one that is
    // still holding it a moment later is one that stood (see
    // `single_instance::wait_for_a_successor`).
    let standing = started
        && crate::app::single_instance::wait_for_a_successor(THE_SUCCESSOR_TAKES_THE_NAME_IN);

    // A successor that did not stand leaves this copy as the app: the name it gave up is taken
    // again, and only a copy that got there first — which is then the app — keeps it.
    if !standing && crate::app::single_instance::acquire() {
        // **The row is in place; what did not happen is this copy's replacement.** Leaving anyway
        // would be the app gone with nothing to come back to — the tray that was there for the row
        // the user just flipped is better than none at all, and the one thing they cannot act on is
        // an app that vanished without saying why.
        dialogs::report_restart_failure();
        return;
    }

    crate::RUNNING.store(false, Ordering::SeqCst);
    crate::shell::tray::leave_the_tray();
}

/// Whether this app runs **elevated** — the row under `Run at Startup`, and the one thing in this
/// app that asks Windows for a token it does not have.
///
/// **The row is two mechanisms, because Windows has two ways to start this app.** A logon is the
/// scheduled task with the highest run level, which is a machine write that needs the elevated token
/// — an unelevated run hands it to an elevated copy of itself exactly as the startup row does (see
/// `hand_the_write_to_an_elevated_copy`) and comes back elevated. Every other launch is the mark on
/// the file itself, the *Run this program as an administrator* flag in its own compatibility
/// properties: a double-click, a shortcut, an association and a `Start → Run` line all begin the
/// executable and never touch the task, and that flag is the only thing Windows reads for one of
/// them. Both are written together, because a row that meant "elevated at a logon" while saying
/// "elevated" would be a row that lies about a double-click.
///
/// **Turning it off is the mirror of turning it on, all the way down.** The mark on the exe is
/// cleared first (a `RUNASADMIN` layer is the same request, and Windows starts no `Run` value whose
/// exe carries it), then the machine is left with the ordinary entry, and *then* the tray restarts
/// itself through that entry so that the icon that comes back is the unelevated copy — the one the
/// next logon will start. Turning it off without that restart left an administrator's tray running
/// under a row that said otherwise, which is the state this is written to avoid.
pub(in super::super) fn toggle_run_as_administrator() {
    let machine = startup::machine();
    // The mark on the file counts as the row being on: it is the same request, made in Windows'
    // own properties, and it is what the row says when it is read back from the machine.
    let on = !(machine.elevates() || startup::compat_elevation_is_set());

    // **The mark's direction is the row's direction.** Off, it goes first, and it is the whole of
    // what the row is turning off: a machine still asking for elevation starts no `Run` value, so an
    // entry written under it is a logon that starts nothing — and the write below would answer with
    // the task rather than the entry, which is the opposite of the row. On, it is written by the
    // write itself — after the task and never before, because Windows starts no `Run` value whose
    // file carries it (see `startup::enable_the_task`).
    let mark_gone = on || startup::clear_compat_elevation();

    commit_config(|config| {
        config.run_as_administrator = on;
    });

    // **A mark that did not go is said out loud before anything is restarted.** Under it nothing
    // starts at a logon at all — Windows starts no `Run` value whose file asks for elevation — and a
    // checkmark that flipped back by itself is the one thing a user cannot act on.
    if !mark_gone {
        dialogs::report_startup_failure(startup::Outcome::MarkRefused { on: false });
        return;
    }

    let wanted = crate::CONFIG
        .lock()
        .map(|config| config.run_at_startup)
        .unwrap_or(false);

    // **Nothing at a logon is nothing for the task to be, and the row still means what it says.**
    // With `Run at Startup` off there is no mechanism to write and no prompt to raise — but every
    // launch of the file is one the mark is for, and that is the half of this row a logon never goes
    // through. The task is written by the row above, when it is turned on.
    //
    // An entry still on the machine is the one case nothing is written over: Windows starts no `Run`
    // value whose file carries the mark, so a mark put on beside one would be a logon that starts
    // nothing — and that entry is the row above's to remove, not this one's.
    if !wanted {
        if on && !machine.entry_present && !startup::set_compat_elevation() {
            dialogs::report_startup_failure(startup::Outcome::MarkRefused { on: true });
            return;
        }

        // Off, the tray standing here is an administrator's copy under a row that says otherwise,
        // and nothing at a logon is no reason to keep it: what is started is the executable itself,
        // unelevated, exactly as the next launch by hand will be — and the row is in place either
        // way, so a copy that does not come leaves this one where it is and says so.
        if !on {
            hand_over_to_the_successor();
        }

        return;
    }

    // **The row above decides whether a logon starts this app; this one decides how.** On, the
    // mechanism is the task — and the mark beside it — which is a machine write that needs the
    // elevated token, so an unelevated run hands it to an elevated copy of itself. Off, it is the
    // ordinary `Run` value with the task taken away, and that is asked for rather than derived: a
    // write that asked the machine whether it wanted an elevated start would be answered by the mark
    // this row has just cleared, and a mark that did not go would answer with the task the row is
    // turning off (see `startup::settle_as_unelevated`).
    let outcome = if on {
        startup::enable_startup()
    } else {
        startup::settle_as_unelevated()
    };

    match outcome {
        // **A write this token may not make is one an elevated copy of this app can.** Registering
        // the task and deleting it are both `E_ACCESSDENIED` without the elevated token, so a row
        // whose write answered with the task is handed over rather than reported as a machine that
        // refused it.
        startup::Outcome::NeedsElevation
        | startup::Outcome::TaskRefused
        | startup::Outcome::TaskStayed => {
            hand_the_write_to_an_elevated_copy(if on {
                startup::Applied::TurnOn
            } else {
                startup::Applied::TurnOff
            });
            return;
        }
        other if !other.settled() => {
            dialogs::report_startup_failure(other);
            return;
        }
        _ => {}
    }

    // And the hand-over, in the one direction that needs it: turning the elevated start off leaves
    // this process with an administrator's token, and an unelevated copy is what a logon will now
    // start — so the tray is replaced by that copy rather than left standing as the old state.
    if !on {
        // The entry is written, so the copy to be looking at is the one it names: this one hands the
        // single-instance name over, asks for that copy and leaves, and the tray that comes back is
        // the unelevated one a logon starts.
        hand_over_to_the_successor();
    }
}

/// Whether the programs this app hands a file over to while it is elevated are started with this
/// process's own token — the row a user ticks after being warned about what that means.
///
/// **Turning it on is the direction that asks, and the asking is the warning.** Off is the safe
/// side: every hand-off is started with the Shell's own unelevated token, so nothing inherits this
/// process's administrator rights. On is the one answer that gives a program the user did not
/// start as administrator that token, which is what the label's warning is about — so the whole of
/// what it means is read in a box before the click is taken rather than after (see
/// `dialogs::confirm_elevate_hand_offs`). Turning it off asks nothing: nothing is handed over by
/// the safe answer, and a box in front of it is one a user learns to click through.
///
/// Nothing is restarted by either direction: a hand-off is read at the moment a program is started,
/// so the next file opened takes the new answer and the programs already on screen keep the token
/// they have.
pub(in super::super) fn toggle_elevate_hand_offs() {
    if !crate::config::snapshot().elevate_hand_offs && !dialogs::confirm_elevate_hand_offs() {
        return;
    }

    commit_config(|config| {
        config.elevate_hand_offs = !config.elevate_hand_offs;
    });
}

/// Whether the app asks GitHub for a newer release on its own: the `System → Check
/// for Updates` row, on where the app starts. Turning it on asks at once rather than
/// at the next opening of the menu or the next turn of the tray's timer, so the row
/// above the submenu reports what the check found without waiting for one; turning it
/// off asks nothing further, and the row is gone while there is nothing already on
/// offer to say.
pub(in super::super) fn toggle_check_for_updates() {
    let enabled = commit_config(|config| {
        config.check_for_updates = !config.check_for_updates;
        config.check_for_updates
    });

    if enabled {
        crate::app::updates::request_check();
    }
}

/// Whether an update a check finds is put on without asking: the `System → Silent Auto-Update`
/// row under the switch above it, off where the app starts. Turning it on while one is already on
/// offer puts that one on at once, so the switch is not one that waits for a later check to do
/// anything — and it waits for the screen to empty where a pin or a menu is on it, since nothing
/// of the user's may be closed by an install nobody asked for (see `updates::the_app_is_idle`).
/// Turning it off leaves an install already in flight alone, as a switch reading a file cannot
/// take back a program that has been started, and drops one it was owed.
pub(in super::super) fn toggle_silent_auto_update() {
    let enabled = commit_config(|config| {
        config.silent_auto_update = !config.silent_auto_update;
        config.silent_auto_update
    });

    if enabled {
        crate::app::updates::install_silently_in_background();
    }
}

/// One throw of the toggle key's switch — one press of the key wherever it is pressed, or a
/// click on the tray's **Enable Preview** row: the gate after the mode, turned the other way
/// round.
///
/// What it flips is what the **Preview Mode → Toggle Key** submenu names — both gates, the hover
/// gate, or the pin gate — and the flip is kept in the file like every other switch, so it
/// survives a restart and lasts until the key is pressed again. In any mode but `Both` there is
/// only the one gate standing under the mode to flip, so the key turns that one whatever the
/// target still names from the last time `Both` stood; that is also why the target row is greyed
/// there. In `HoverPromotion` that gate is the hover gate: turning it off leaves a pin already
/// standing (or detached) where it is — the hover gate is never part of the pin's gate — but
/// no hover can be raised while it is off, so no promotion can be invoked anywhere until the
/// key turns it back on.
///
/// `Both` is one switch over the pair rather than two flips: it turns both on, unless both are
/// already on, in which case it turns both off. Independent flips could leave the gates
/// anti-phased — pin off by a pin-only press, then a both press turning the hover off as it
/// turned the pin back on — with no press that ever had both on again, and resyncing is the
/// recovery the key itself owes.
///
/// Two things have to be told about a flip that may close the pin gate: the hook procedure that
/// watches the pin key reads a number rather than the configuration, and a preview that is pinned
/// when its gate closes is a window nothing would ever take down again.
pub(crate) fn toggle_by_the_toggle_key() {
    commit_config(|config| {
        // The switch the tray's Enable Preview row shows is the one this throws, so the rule
        // lives on `toggle_key_switch_is_on` alone and the two cannot drift apart.
        let target = config.toggle_key_target_in_effect();
        let turn_on = !config.toggle_key_switch_is_on();
        match target {
            ToggleKeyTarget::Both => {
                config.preview_enabled = turn_on;
                config.pin_enabled = turn_on;
            }
            ToggleKeyTarget::HoverOnly => {
                config.preview_enabled = turn_on;
            }
            ToggleKeyTarget::PinOnly => {
                config.pin_enabled = turn_on;
            }
        }
    });
    crate::shell::key_input::refresh();
    refresh_pin();
}

pub fn toggle_pin_always_on_top() {
    publish_config_change(
        |config| {
            config.pin_always_on_top = !config.pin_always_on_top;
        },
        &[PreviewMessage::PinChanged],
    );
}

/// Whether `Always on Top` also reaches a detached window, from
/// `Pin Mode → Always on Top → Shared Across Windows`.
///
/// A detached window reads the row off its own configuration reload, and a normal pin is
/// untouched by it, so nothing on screen is rebuilt here.
pub(in super::super) fn toggle_pin_always_on_top_affect_detached_window() {
    commit_config(|config| {
        config.pin_always_on_top_affect_detached_window =
            !config.pin_always_on_top_affect_detached_window;
    });
}

/// Whether a preview is made where a **browse dialog** is showing is a setting rather than a view of
/// one, and it is read by the Explorer hook on its next tick like the pick switches above (see
/// `browse_dialog_preview_enabled`).
///
/// What it also does is tell the run's published fact, because the press road and the pin's own
/// placement may take no lock and answer for a dialog they find where neither the configuration nor
/// a tick has been read: a switch thrown off with a pin standing in a dialog would otherwise leave
/// the pin owing a front to a listing the app no longer answers for until the next tick noticed
/// (see `app::seam::BROWSE_DIALOG_PREVIEWS`).
pub(in super::super) fn toggle_browse_dialog_preview() {
    let enabled = commit_config(|config| {
        config.browse_dialog_preview_enabled = !config.browse_dialog_preview_enabled;
        config.browse_dialog_preview_enabled
    });

    crate::app::seam::publish_browse_dialog_previews(enabled);
    refresh_preview();
}

/// Whether a preview is made where **voidtools Everything** is showing its results is a setting rather
/// than a view of one, and it is read by the Explorer hook on its next tick like the dialog switch above
/// (see `everything_previews`).
///
/// What it also does is tell the run's published fact, because the press road and the pin's own
/// placement may take no lock and answer for an Everything window they find before any tick has been
/// read (see `app::seam::EVERYTHING_PREVIEWS`).
pub(in super::super) fn toggle_everything_previews() {
    let enabled = commit_config(|config| {
        config.everything_previews = !config.everything_previews;
        config.everything_previews
    });

    crate::app::seam::publish_everything_previews(enabled);
    refresh_preview();
}

/// Whether a preview is made where **Q-Dir** is showing its panes is a setting rather than a view of one,
/// and it is read by the Explorer hook on its next tick like the two above (see `q_dir_previews`).
///
/// What it also does is tell the run's published fact, because the press road and the pin's own placement
/// may take no lock and answer for a Q-Dir frame they find before any tick has been read (see
/// `app::seam::Q_DIR_PREVIEWS`).
pub(in super::super) fn toggle_q_dir_previews() {
    let enabled = commit_config(|config| {
        config.q_dir_previews = !config.q_dir_previews;
        config.q_dir_previews
    });

    crate::app::seam::publish_q_dir_previews(enabled);
    refresh_preview();
}

/// Whether a preview is made where **rustyfiles** is showing a folder is a setting rather than a view of
/// one, and it is read by the Explorer hook on its next tick like the three above (see
/// `rustyfiles_previews`).
///
/// What it also does is tell the run's published fact, because the press road and the pin's own placement
/// may take no lock and answer for a rustyfiles window they find before any tick has been read (see
/// `app::seam::RUSTYFILES_PREVIEWS`).
pub(in super::super) fn toggle_rustyfiles_previews() {
    let enabled = commit_config(|config| {
        config.rustyfiles_previews = !config.rustyfiles_previews;
        config.rustyfiles_previews
    });

    crate::app::seam::publish_rustyfiles_previews(enabled);
    refresh_preview();
}

/// Whether a preview is made where **Arke** is showing a folder is a setting rather than a view of one,
/// read the same way (see `arke_previews` and `app::seam::ARKE_PREVIEWS`).
pub(in super::super) fn toggle_arke_previews() {
    let enabled = commit_config(|config| {
        config.arke_previews = !config.arke_previews;
        config.arke_previews
    });

    crate::app::seam::publish_arke_previews(enabled);
    refresh_preview();
}

/// Whether a preview is made in **any other GPUI application** is a setting rather than a view of one,
/// read the same way (see `gpui_app_previews` and `app::seam::GPUI_APP_PREVIEWS`).
pub(in super::super) fn toggle_gpui_app_previews() {
    let enabled = commit_config(|config| {
        config.gpui_app_previews = !config.gpui_app_previews;
        config.gpui_app_previews
    });

    crate::app::seam::publish_gpui_app_previews(enabled);
    refresh_preview();
}

/// Whether a pin that is up is shown the file the user picks next is a setting rather than a
/// view of one, and it is the one switch here that changes nothing that is already on screen:
/// the pin keeps the file it is showing until the user picks another, and what the switch says
/// is read by the Explorer hook on its next tick (see `pin_update_enabled`).
pub(in super::super) fn toggle_pin_update_enabled() {
    commit_config(|config| {
        config.pin_update_enabled = !config.pin_update_enabled;
    });
}

/// And whether the pointer's own hover is one of the ways it is told about one, which is read
/// in the same place and changes nothing on screen either (see `pin_update_on_hover`).
pub(in super::super) fn toggle_pin_update_on_hover() {
    commit_config(|config| {
        config.pin_update_on_hover = !config.pin_update_on_hover;
    });
}

/// Whether an update also brings the pin in front of what it was behind, which is read by the
/// preview loop at the next pick and so changes nothing that is already on screen (see
/// `pin_update_move_to_top`).
pub(in super::super) fn toggle_pin_update_move_to_top() {
    commit_config(|config| {
        config.pin_update_move_to_top = !config.pin_update_move_to_top;
    });
}

/// Whether a pin collapsed into its bubble holds the video it is playing is a setting rather than
/// a view of one, and the side that acts on a change is the preview loop on its next tick: a film
/// that is running because the switch was off is held the moment it is switched on, and one that
/// is already held is left where it is until the pin is put back up, because a player started
/// beside a bubble would be a picture on screen next to it (see `settle_bubble_playback`).
pub(in super::super) fn toggle_pin_pause_video() {
    commit_config(|config| {
        config.pin_pause_video = !config.pin_pause_video;
    });
}

/// The sound's half of the pair above, read on the same tick and acting the same way.
pub(in super::super) fn toggle_pin_pause_audio() {
    commit_config(|config| {
        config.pin_pause_audio = !config.pin_pause_audio;
    });
}

/// Whether a hover preview's `Info Panel` persists in Pin Mode (see
/// `Information -> Info Panel -> Persist in Pin Mode`).
///
/// Turning it on also turns the hover's `Info Panel` on, the way picking a `Position` or a
/// `Columns` mode does, so the switch has a panel to persist. The pinned preview's panel is
/// written by the viewer's `Refresh` paint, which reads the setting again.
pub(in super::super) fn toggle_hover_info_panel_persist_in_pin_mode() {
    publish_config_change(
        |config| {
            config.hover_info_panel_persist_in_pin_mode =
                !config.hover_info_panel_persist_in_pin_mode;
            if config.hover_info_panel_persist_in_pin_mode {
                config.hover_chrome_bar = HoverChromeBar::InfoPanel;
            }
        },
        &[PreviewMessage::Refresh],
    );
}

/// Whether a plain right-click on a pin navigates and `Ctrl`+right-click asks for its menu,
/// from `Pin Mode -> QoL -> Plain Right Click Navigates`.
///
/// **Nothing on screen changes and nothing is told.** The switch is read at the press, on
/// the preview loop, and a pin already up answers its next right-click the new way; a pin
/// with the menu already up keeps the panel it has. Off, a right-click is the menu again,
/// exactly as it was before the row existed.
pub(in super::super) fn toggle_pin_ctrl_right_click_menu() {
    commit_config(|config| {
        config.pin_ctrl_right_click_menu = !config.pin_ctrl_right_click_menu;
    });
}

/// Select `Global Mode` for the pin mode shortcut, the radio row above `Explorer Only`.
///
/// Kept under the name the switch had while it was a toggle so any caller that still names it
/// selects the same answer the menu row does (see `set_pin_shortcuts_mode`).
#[allow(dead_code)]
pub(in super::super) fn toggle_pin_shortcuts_global_mode() {
    super::setters::set_pin_shortcuts_global_mode();
}

/// Select `Explorer Only` for the pin mode shortcut, the radio row below `Global Mode`.
#[allow(dead_code)]
pub(in super::super) fn toggle_pin_shortcuts_explorer_only() {
    super::setters::set_pin_shortcuts_explorer_only();
}

/// Select `In-Focus Only` for the pin mode shortcut, the default radio row below `Explorer
/// Only`.
#[allow(dead_code)]
pub(in super::super) fn toggle_pin_shortcuts_in_focus_only() {
    super::setters::set_pin_shortcuts_in_focus_only();
}

/// Whether the pin mode shortcut's mode in force also reaches an `Always on Top` pin, from
/// `Pin Mode → Shortcuts → Affect Always On Top`.
///
/// Read at the press on the preview loop beside the mode itself, so nothing on screen is
/// rebuilt and a pin already up answers its next press the new way.
pub(in super::super) fn toggle_pin_shortcuts_global_mode_affect_always_on_top() {
    commit_config(|config| {
        config.pin_shortcuts_global_mode_affect_always_on_top =
            !config.pin_shortcuts_global_mode_affect_always_on_top;
    });
}

/// Whether `Out of Focus → Close` also closes an `Always on Top` pin, from
/// `Pin Mode → Out of Focus → Affect Always On Top`.
///
/// Read on the tick that checks whether the pin lost the focus it held, so nothing on screen
/// changes here and a pin already up answers its next focus loss the new way.
pub(in super::super) fn toggle_pin_out_of_focus_affect_always_on_top() {
    commit_config(|config| {
        config.pin_out_of_focus_affect_always_on_top =
            !config.pin_out_of_focus_affect_always_on_top;
    });
}

/// Whether the pin key wins over a conflicting Space shortcut of the file on screen, from
/// `Pin Mode → Shortcuts → Prioritize Shortcuts`.
///
/// The switch is read at the press, on the preview loop and in the hook's document-window branch
/// (through the atomic copy `refresh` keeps), so nothing on screen is rebuilt and a pin already
/// up answers its next Space the new way.
pub(in super::super) fn toggle_pin_shortcuts_prioritize() {
    commit_config(|config| {
        config.pin_shortcuts_prioritize = !config.pin_shortcuts_prioritize;
    });
    crate::shell::key_input::refresh();
}

/// Whether the key is watched is a setting rather than a view of one, so the preview
/// on screen is rebuilt: switching the key off while it is held lets a preview
/// through, and switching it back on while it is held takes one away.
pub(in super::super) fn toggle_trigger_key_enabled() {
    commit_config(|config| {
        config.trigger_key_enabled = !config.trigger_key_enabled;
    });
    // The hook's own chord table carries whether the key is watched at all, so the switch is
    // handed to it here or a key turned off would keep its latch (see `key_input::refresh`).
    crate::shell::key_input::refresh();
    refresh_preview();
}

/// Whether the key reaches a pin is a setting rather than a view of one, and nothing on screen
/// is rebuilt here: the hook reads the switch on its next tick, and a pin it is thrown under is
/// answered from the key's own state as that tick finds it — nothing of the pin belongs to this
/// thread.
pub(in super::super) fn toggle_trigger_key_affect_pin_mode() {
    commit_config(|config| {
        config.trigger_key_affect_pin_mode = !config.trigger_key_affect_pin_mode;
    });
}

/// Whether the keyboard driving Explorer holds a parked pointer back is a setting rather
/// than a view of one: nothing on screen is rebuilt and nothing is taken down — the switch
/// is read by the hook on its next tick — so a preview that is up when it is thrown is left
/// where it is.
pub(in super::super) fn toggle_prioritize_keyboard() {
    commit_config(|config| {
        config.prioritize_keyboard = !config.prioritize_keyboard;
    });
}

/// Switching a kind of preview off drops the one on screen when it is of that
/// kind — the hover that produced it no longer measures — and switching one back
/// on leaves the preview that is up alone, since a preview of another kind has
/// nothing to do with the gate that changed. The Explorer hook reads the gates
/// fresh on every tick, so a change needs no restart and no cache to clear.
///
/// A kind switched off also takes the engine behind it: what an engine is for is
/// previews of its own kind, and one kept warm for a kind nobody can be shown is a
/// process — and a licence, and a few hundred megabytes — held for nothing.
pub(in super::super) fn toggle_preview_type(kind: PreviewType) {
    let now_enabled = commit_config(|config| {
        let enabled = kind.enabled_in(config);
        kind.set_enabled_in(config, !enabled);
        !enabled
    });

    if !now_enabled {
        // An engine only one kind of preview is ever started for goes with that
        // kind's gate. The Office processes are asked for as a whole rather than
        // through the worker — a worker inside a call it cannot cut short would hold
        // one of them for good, and this thread may not wait on one — while the
        // browser needs nothing said to it at all: its own thread reads this gate and
        // lets the engine go. Both are the viewer's processes, ended where they run
        // (see `PreviewMessage::StopEngines`).
        if let PreviewType::Document = kind {
            send_preview(PreviewMessage::StopEngines);
        }

        // A page of HTML the browser is drawing rides the text kind's gate: switched off,
        // the page comes down with it, in the process drawing it (see
        // `refresh_render_html`).
        if let PreviewType::Text = kind {
            refresh_render_html();
        }
    }

    refresh_preview_types();
}

/// Whether a video is decoded on the graphics card, turned the other way round.
///
/// Nothing *already on screen* changes when this is switched: the setting is read when a player is
/// launched and a film already playing was launched with the other answer, so it is kept playing
/// rather than being relaunched under the user's feet. That is the same bargain every other switch
/// in this menu makes, and it is why the row is a question about the next preview rather than about
/// the one under the pointer.
///
/// It is mpv's switch and nobody else's, so the file is the whole of what this writes: there is no
/// answer of this app's own to give up with it. A machine whose `config.ini` says on and which has
/// no `mpv.exe` reads it as off all the same, which is what keeps every config written before the
/// row said so working (see `video_hw_accel_wanted`).
pub(in super::super) fn toggle_video_hw_accel() {
    commit_config(|config| {
        config.video_hw_accel = !config.video_hw_accel;
    });
}

/// Whether the away timer reaches the app's memory caches as well as its engines, from
/// `Performance → Memory → Respect Away Timer`.
///
/// **Nothing on screen changes and nothing is told.** The row is read where the flush is decided,
/// which is the viewer's tick, and the setting is read there live rather than captured — so the
/// first tick after the row is turned on is the first one that answers the new value, and a machine
/// that is away when it is turned on flushes on that tick (see `app::away_flush`). A refresh would
/// be a repaint of a preview for a setting that changes none of its pixels.
pub(in super::super) fn toggle_respect_away_timer() {
    commit_config(|config| {
        config.respect_away_timer = !config.respect_away_timer;
    });
}

/// Whether an explicitly chosen video engine falls through to the others when it cannot play a
/// file, from the `Fallback` row at the top of `Engine → Video Engine`.
///
/// **Nothing on screen changes: the switch is half of the engine choice**, read with it where a
/// preview is begun, so a film already playing keeps the fall-through it was started under —
/// the switch was already *said* to apply on the next hover and was not, because the router
/// asked it again on every question a resize, a gesture or a step put to it. It is one move on
/// the choice of the file, and what the geometry probe holds is given up where that choice is
/// read rather than here (see `engines_in_effect`, `forget_video_geometry`).
pub(in super::super) fn toggle_video_engine_fallback() {
    commit_config(|config| {
        config.video_engine_fallback = !config.video_engine_fallback;
    });
}

/// Whether a film's own subtitle tracks are probed for and copied out at all,
/// from the `Subtitles` row under `Preview Settings → Video`.
///
/// Nothing on screen is rebuilt: the switch is read where a probe runs and
/// where a player is started, on the next hover. What the probe holds is
/// given up for the reason the engine choice moving gives it up — a geometry
/// answered while subtitles were wanted carries subtitle streams, a sidecar
/// and a copy that a probe under the new answer would not have (see
/// `forget_video_geometry`), and an extraction running for a film is dropped
/// rather than left to read a film nobody will draw subtitles from (see
/// `keep_extraction_for`).
pub(in super::super) fn toggle_video_subtitles() {
    publish_config_change(
        |config| {
            config.video_subtitles = !config.video_subtitles;
        },
        &[
            PreviewMessage::ForgetVideoGeometry,
            PreviewMessage::KeepExtraction { path: None },
        ],
    );
}

/// Whether a page of HTML is drawn by the browser engine rather than shown as its markup.
///
/// What changes is which of the two things draws a `.htm`, and the whole menu is read from
/// the configuration, so the row is ticked from the setting on the next open rather than
/// kept in step by hand. The two renderers are not one swapped in place of the other — the
/// page is a window of the engine's and the markup a frame of this app's — so the preview
/// on screen is rebuilt from the hover it came from rather than left standing. The direction
/// that leaves the engine has its page taken down with the switch, though a pin's is left
/// as it is (see `refresh_render_html` and `refresh_preview`).
pub(in super::super) fn toggle_render_html() {
    let turned_off = commit_config(|config| {
        config.render_html = !config.render_html;
        !config.render_html
    });

    // The direction that leaves the engine is the one that has to say so: a preview
    // rebuilt from its hover is what a painted page owes (see `refresh_preview`), while
    // a page the engine is drawing for a hover is a window nothing else would take down
    // — and a pin's page is left as it is (see `refresh_render_html`).
    if turned_off {
        refresh_render_html();
    }

    refresh_preview();
}

/// Whether an extensionless file is opened as raw text.
pub(in super::super) fn toggle_text_show_extensionless() {
    publish_config_change(
        |config| {
            config.text_show_extensionless = !config.text_show_extensionless;
        },
        &[PreviewMessage::Refresh],
    );
}

/// Whether secret and sensitive files are refused for text preview.
pub(in super::super) fn toggle_text_dont_preview_secrets() {
    publish_config_change(
        |config| {
            config.text_dont_preview_secrets = !config.text_dont_preview_secrets;
        },
        &[PreviewMessage::Refresh],
    );
}

/// Whether a pinned document's viewer takes the caret as it is revealed — `Preview Settings → Document →
/// Pin Mode → Get Focused`.
///
/// **Nothing on screen is rebuilt for it, and nothing is told.** The row is read where a viewer is
/// revealed and where one is resumed, which is the pin's or the browser's to do and not this
/// process's (see `pdf_autofocus` and `engines::pdf_viewer::Host::take_the_caret`): a viewer that is
/// up keeps the keyboard it has, and the reveal after this one — or the resume after a pin put away
/// and brought back — is the first to answer the new value. A refresh would be a pin laid out again
/// for a setting that changes nothing of what is on screen.
pub(in super::super) fn toggle_pdf_autofocus() {
    publish_config_change(
        |config| {
            config.pdf_autofocus = !config.pdf_autofocus;
        },
        &[PreviewMessage::Refresh],
    );
}

/// The six metadata families `Image -> Apply Metadata` switches.
///
/// One enum rather than six functions because the six rows answer one question with six
/// answers, and the window proc's match is then one arm per family with the same call in
/// each (see `formats::metadata`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in super::super) enum MetadataFamily {
    Exif,
    Iptc,
    Xmp,
    C2pa,
    Icc,
    MakerNotes,
}

/// Whether a metadata family is read, listed by the details card and applied to a picture
/// - `Preview Settings -> Image -> Apply Metadata`.
///
/// A refresh rather than nothing: what is on screen was drawn with the old answer, and
/// orientation and colour are applied after the decode. The image cache is keyed on the
/// families that can change a pixel, so the refresh decodes again rather than handing back
/// the frame the old setting made (see `ImageCacheKey`).
pub(in super::super) fn toggle_metadata(family: MetadataFamily) {
    publish_config_change(
        |config| match family {
            MetadataFamily::Exif => config.metadata_exif = !config.metadata_exif,
            MetadataFamily::Iptc => config.metadata_iptc = !config.metadata_iptc,
            MetadataFamily::Xmp => config.metadata_xmp = !config.metadata_xmp,
            MetadataFamily::C2pa => config.metadata_c2pa = !config.metadata_c2pa,
            MetadataFamily::Icc => config.metadata_icc = !config.metadata_icc,
            MetadataFamily::MakerNotes => {
                config.metadata_maker_notes = !config.metadata_maker_notes
            }
        },
        &[PreviewMessage::Refresh],
    );
}

/// Whether a pinned document is handed to Chromium's own viewer — `Preview Settings → Document → Pin Mode →
/// Full Mode`.
///
/// **The row is where a pin's mode starts and nothing more**: it is read at a take-up of a pin — in
/// this process and in a detached window's — and no pin already standing is moved by it. Turning it
/// off or on leaves every standing pin in the mode it was taken up in and its viewer standing; the
/// pin's own right-click menu is the road that turns one pin over (see `pdf_full_mode`,
/// `the_pinned_document_is_full`, `begin_a_take_up` and `pin_bubble::switch_document_mode`).
///
/// **Nothing is closed and nothing is rebuilt on screen**: a box, a size and a file are the same ones
/// either way, and the pin that is up keeps the band it has. The reload the tray's `ConfigChanged`
/// wakes on each process puts the new value where the next take-up reads it.
pub(in super::super) fn toggle_pdf_full_mode() {
    commit_config(|config| {
        config.pdf_full_mode = !config.pdf_full_mode;
    });
    refresh_preview();
}

/// Whether a fresh document pin in a solo pin mode starts in Chromium's viewer — `Preview
/// Settings → Document → Pin Mode → Full Mode in Solo Pin Mode`, off where the app starts.
///
/// Off, the new behaviour and the default, a pin pressed into being where no hover can be raised
/// and only a hand-invoked pin is available (see `only_a_hand_invoked_pin_is_available`) starts
/// its document as the single fast page this app draws itself. On, the previous behaviour,
/// `Full Mode` decides it as it does in every other run. **The row is only where a fresh pin's
/// mode starts**, read at the next take-up and at a pin's end: it moves no pin already standing,
/// and a standing document pin's own right-click menu still swaps that pin over. Nothing is
/// closed and nothing is rebuilt on screen, so the reload `ConfigChanged` wakes each process
/// with puts the new value where the next take-up reads it (see `pinned_document_starts_full`).
pub(in super::super) fn toggle_solo_pin_mode() {
    commit_config(|config| {
        config.solo_pin_mode = !config.solo_pin_mode;
    });
    refresh_preview();
}

/// The switch above a sound's levels: whether a file's measured loudness is brought to one level
/// before it is played, which is read where a player is started the way the level
/// beside it is — nothing on screen is rebuilt, and a sound already playing is left where it is.
///
/// It is the file that is measured rather than the playing that is re-scaled, so a file switched
/// on for while it was already known is measured off the tick, and what that measurement is for is
/// the hover after the one that asked for it (see `spawn_gain_scan`).
pub(in super::super) fn toggle_normalize_volume() {
    commit_config(|config| {
        config.normalize_volume = !config.normalize_volume;
    });
}

/// And the video's own switch, which is the same question asked about a film's soundtrack: read
/// where its player is started, like the level beside it, and off where the app starts — a film is
/// looked at, and a measurement of its audio is a decode of the film.
pub(in super::super) fn toggle_normalize_video_volume() {
    commit_config(|config| {
        config.normalize_video_volume = !config.normalize_video_volume;
    });
}

/// The row under a sound's `Normalize`: whether a level turned on a pinned window's own knob is
/// the level the next sound is previewed at.
///
/// Nothing on screen is rebuilt, and a sound already playing is left where it is: what the switch
/// changes is where the *next* player starts, which is the same bargain the level beside it makes.
pub(in super::super) fn toggle_remember_audio_volume() {
    commit_config(|config| {
        config.remember_audio_volume = !config.remember_audio_volume;
    });
}

/// And the video's own, which is the same switch asked about a soundtrack and off where the app
/// starts, like the video's level it decides.
pub(in super::super) fn toggle_remember_video_volume() {
    commit_config(|config| {
        config.remember_video_volume = !config.remember_video_volume;
    });
}
