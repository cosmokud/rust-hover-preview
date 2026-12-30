//! Tray switch handlers: flip one setting and notify its readers.
//!
//! Toggles write `CONFIG` through `commit_config`/`publish_config_change` (`ConfigChanged` wakes
//! hook, viewers and rings); most are read live on the next hover, press or tick. A toggle whose
//! setting decides what is already on screen sends the matching follow-up (`PreviewMessage::Refresh`,
//! `RefreshTypes`, `HideHtmlPage`, `StopEngines`, `ForgetVideoGeometry`, `KeepExtraction`,
//! `PinChanged`), publishes a lock-free seam fact (`app::seam::*_PREVIEWS`) or refreshes hook
//! chords (`crate::shell::key_input::refresh`).
//!
//! GOTCHA: `toggle_startup` and `toggle_run_as_administrator` flip machine state, so they ask
//! `src/app/startup.rs::machine` first (an entry or task can be changed outside this app); task
//! writes needing elevation go to `hand_the_write_to_an_elevated_copy`.
//!
//! XREF: `src/shell/tray/commands.rs` re-exports every item here to `src/shell/tray.rs`,
//! `event_loop.rs` and `tests.rs`. Items are `pub(in super::super)` (= `crate::shell::tray`);
//! `toggle_by_the_toggle_key` (`pub(crate)`) and `toggle_pin_always_on_top` (`pub`) are wider
//! for their `pub(crate)` re-exports in `commands.rs` and `tray.rs`.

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

/// Toggle `Run at Startup` (`config.run_at_startup`): flips the machine's startup (Run entry or
/// logon task) and writes the machine's resulting state back into `config.ini`.
///
/// CONTRACT: direction = `!startup::is_startup_enabled()` (reads the machine, never stored
/// config); non-settled outcomes report via `dialogs::report_startup_failure`; task writes needing
/// elevation go to `hand_the_write_to_an_elevated_copy`.
pub(in super::super) fn toggle_startup() {
    // INVARIANT: config.run_at_startup/run_as_administrator are written from startup::machine()
    // after the write, never from the requested direction: config.ini matches the machine even
    // when the write was refused.
    let enable = !startup::is_startup_enabled();

    let outcome = if enable {
        startup::enable_startup()
    } else {
        startup::disable_startup()
    };

    // CONTRACT: run_as_administrator = logon starts this copy elevated (`Started::Task` ->
    // `Machine::elevates`) OR the exe carries the `RUNASADMIN` mark (`Machine::compat_elevation`);
    // one row, two roads (see `toggle_run_as_administrator`).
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
        // NeedsElevation/TaskRefused: the elevated logon start needs a scheduled task, which can
        // answer E_ACCESSDENIED without the elevated token; retry the write in an elevated copy.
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

/// Hand the one write an unelevated process may not make — registering or removing the elevated
/// logon task — to an elevated copy of the app, then replace this tray with the copy the machine
/// now holds.
///
/// ORDER: helper first, this tray leaves second. The helper (`startup::raise_to_elevation` ->
/// `src/main.rs` `Startup::Elevated` -> `startup::apply_for_the_helper`) writes once and exits
/// before `single_instance::acquire` is reached in that copy, so it never competes for the app's
/// name. After it exits, `what_the_machine_holds` reads the machine; if settled,
/// `hand_over_to_the_successor` releases the name, starts the copy the machine names (task for
/// `Started::Task`, exe via the desktop Shell token otherwise) and leaves only if a successor
/// holds the name.
fn hand_the_write_to_an_elevated_copy(apply: startup::Applied) {
    let helper = match startup::raise_to_elevation(apply) {
        startup::Elevated::Started(helper) => helper,
        startup::Elevated::Refused => {
            // UAC declined or Shell started nothing: report NotWritten with the machine's current
            // startup state; nothing in this process changes.
            dialogs::report_startup_failure(startup::Outcome::NotWritten {
                held: startup::is_startup_enabled(),
            });
            return;
        }
    };

    // WHY wait on the helper process (`startup::wait_for_the_helper`, 30 s ceiling): it exits
    // the moment its one write is done; polling to a fixed deadline froze the tray even when the
    // write was refused.
    let exited = match helper {
        Some(helper) => startup::wait_for_the_helper(helper),
        // Elevated::Started(None): Shell returned no process handle; poll the machine state
        // (`wait_for_the_write`, 10 s ceiling).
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

/// Poll `what_the_machine_holds(apply).settled()` every 100 ms up to a 10 s deadline; `true` when
/// it settles. Used only for `Elevated::Started(None)` (Shell gave no process handle to wait on).
/// UNIT: 10 s deadline, 100 ms poll; a ceiling, not an expectation (the helper is one write).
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

/// Read the machine after the helper exited and map it to the `Outcome` the tray row reports.
/// CONTRACT: the helper reports nothing back beyond exiting. `TurnOn`: task starts this copy and
/// mark set -> `Settled`; task only -> `MarkRefused { on: true }`; no task -> `TaskRefused`.
/// `TurnOff`: mark still set -> `MarkRefused { on: false }`; entry starts this copy and no task
/// present -> `Settled`; task present -> `TaskStayed`; no entry -> `TaskRefused`.
fn what_the_machine_holds(apply: startup::Applied) -> startup::Outcome {
    match apply {
        startup::Applied::TurnOn => {
            let exe = std::env::current_exe().ok();
            let task =
                startup::task_facts().starts_this_copy(exe.as_deref().unwrap_or(Path::new("")));

            match (task, startup::compat_elevation_is_set()) {
                (false, _) => startup::Outcome::TaskRefused,
                // Task starts this copy at logon, but the exe lacks the `RUNASADMIN` mark: hand
                // launches stay unelevated.
                (true, false) => startup::Outcome::MarkRefused { on: true },
                (true, true) => startup::Outcome::Settled,
            }
        }
        startup::Applied::TurnOff => {
            let machine = startup::machine();
            let entry = machine.started().runs() && !machine.elevates();

            match (entry, startup::compat_elevation_is_set()) {
                // Mark still on the exe: Windows starts no `Run` value whose file carries it.
                (_, true) => startup::Outcome::MarkRefused { on: false },
                // Entry starts this copy and no task is left beside it: unelevated logon start.
                (true, false) if !machine.task_present => startup::Outcome::Settled,
                // Task still present beside the entry: the row asked for the entry alone.
                (true, false) => startup::Outcome::TaskStayed,
                (false, false) => startup::Outcome::TaskRefused,
            }
        }
    }
}

/// How long a successor may take to hold the app's single-instance name
/// (`single_instance::wait_for_a_successor`). UNIT: `Duration::from_secs(10)`.
const THE_SUCCESSOR_TAKES_THE_NAME_IN: Duration = Duration::from_secs(10);

/// Start the copy the machine now holds and end this one — the shared tail of both hand-over
/// directions (`toggle_startup`, `toggle_run_as_administrator`).
///
/// ORDER: `single_instance::let_go_early` -> start successor -> `wait_for_a_successor` -> leave.
/// The name is released first: a copy begun while this process holds the mutex exits as a second
/// instance and no tray comes back.
///
/// CONTRACT: a `true` start answer is not proof a successor stood; holding the app's mutex name
/// for `src/app/single_instance.rs::A_SUCCESSOR_SETTLES_IN` (250 ms) is. If `acquire` takes the
/// name back, this copy stays and reports `dialogs::report_restart_failure`; if `acquire` fails,
/// another copy holds the name and this one leaves.
fn hand_over_to_the_successor() {
    crate::app::single_instance::let_go_early();

    let started = {
        let machine = startup::machine();

        match machine.started() {
            // Started::Task: run the registered logon task now (`startup::start_the_task`).
            startup::Started::Task => startup::start_the_task(),
            // Other: launch this exe via `startup::start_through_the_entry` (desktop Shell token;
            // ignores `elevate_hand_offs`) so the successor is unelevated.
            _ => startup::start_through_the_entry(),
        }
    };

    // CONTRACT: `standing` = start accepted AND a copy holds the single-instance name for
    // `A_SUCCESSOR_SETTLES_IN` (250 ms); a Shell request can be accepted with nothing starting.
    let standing = started
        && crate::app::single_instance::wait_for_a_successor(THE_SUCCESSOR_TAKES_THE_NAME_IN);

    // No successor stood: take the name back; only a copy that got there first keeps it.
    if !standing && crate::app::single_instance::acquire() {
        // The machine holds the row; only this tray's replacement failed. Stay up and report
        // rather than leaving the app with no tray.
        dialogs::report_restart_failure();
        return;
    }

    // Same exit road as `Exit`: clear `RUNNING`, then post `WM_TRAY_LEAVE` to the tray window
    // (`src/shell/tray/event_loop.rs::leave_the_tray`).
    crate::RUNNING.store(false, Ordering::SeqCst);
    crate::shell::tray::leave_the_tray();
}

/// Toggle `System → Run as Administrator` (`config.run_as_administrator`): whether the app runs
/// elevated, through the logon scheduled task (highest run level) and/or the exe's `RUNASADMIN`
/// compatibility mark.
///
/// CONTRACT: two mechanisms for the two ways Windows starts this app. Logon: the scheduled task
/// (`src/app/task.rs`), a machine write needing the elevated token; with `Run at Startup` on, an
/// unelevated run hands it to `hand_the_write_to_an_elevated_copy` and then to the elevated copy
/// (`hand_over_to_the_successor`). Other launches (double-click, shortcut, association,
/// `Start → Run`): only the exe's `RUNASADMIN` mark. With `Run at Startup` off, turning the row
/// on writes only that mark: no task, no prompt, no restart.
///
/// ORDER (off): clear the mark (`startup::clear_compat_elevation`), write
/// `run_as_administrator = false`, write the ordinary `Run` entry and remove the task
/// (`startup::settle_as_unelevated`, `run_at_startup` on), then `hand_over_to_the_successor`.
pub(in super::super) fn toggle_run_as_administrator() {
    let machine = startup::machine();
    // `on` is the direction to apply: turn on when the machine holds neither mechanism — no
    // logon task starting this copy elevated (`Machine::elevates`) and no `RUNASADMIN` mark
    // (`compat_elevation_is_set`) — turn off when either is present.
    let on = !(machine.elevates() || startup::compat_elevation_is_set());

    // ORDER: off -> clear the exe's `RUNASADMIN` mark first (`clear_compat_elevation`): Windows
    // starts no `Run` value whose exe carries it, and `elevated_start_wanted()` ORs in the mark.
    // On -> the mark is written by `startup::enable_the_task` (after the task and Run removal).
    let mark_gone = on || startup::clear_compat_elevation();

    commit_config(|config| {
        config.run_as_administrator = on;
    });

    // CONTRACT: off with a mark that did not clear: report `MarkRefused { on: false }` and return
    // before writing an entry or handing over (a `Run` value under the mark starts nothing).
    if !mark_gone {
        dialogs::report_startup_failure(startup::Outcome::MarkRefused { on: false });
        return;
    }

    let wanted = crate::CONFIG
        .lock()
        .map(|config| config.run_at_startup)
        .unwrap_or(false);

    // CONTRACT: `Run at Startup` off (`wanted == false`): no task, no prompt. On -> add the mark
    // only when no `Run` entry is present (a mark beside an entry makes a logon start nothing;
    // that entry belongs to the row above). Off -> start this exe unelevated via
    // `hand_over_to_the_successor`.
    if !wanted {
        if on && !machine.entry_present && !startup::set_compat_elevation() {
            dialogs::report_startup_failure(startup::Outcome::MarkRefused { on: true });
            return;
        }

        // Off: the running tray may still hold an administrator's token; replace it with the
        // unelevated copy a hand launch would start. On failure this tray stays and is reported.
        if !on {
            hand_over_to_the_successor();
        }

        return;
    }

    // `Run at Startup` on: on -> `enable_startup` (task + mark). Off -> `settle_as_unelevated`
    // directly (not `enable_startup`: `elevated_start_wanted()` ORs in the exe mark, which would
    // route back to the task this row is turning off).
    let outcome = if on {
        startup::enable_startup()
    } else {
        startup::settle_as_unelevated()
    };

    match outcome {
        // A task write this token may not make (E_ACCESSDENIED) is one an elevated copy can:
        // retry the write in the helper rather than reporting refusal.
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

    // Off with `Run at Startup` on: `settle_as_unelevated` wrote the `Run` entry; replace the
    // running (possibly elevated) tray with the unelevated copy a logon will now start.
    if !on {
        // The entry is written, so the successor is the exe it names; that copy returns unelevated.
        hand_over_to_the_successor();
    }
}

/// Toggle `System → Elevate Hand-Offs (Warning)` (`config.elevate_hand_offs`, default false):
/// whether an elevated run starts the programs it hands a file to with this process's
/// administrator token instead of the Shell's desktop-user token.
///
/// CONTRACT: `src/app/hand_off.rs::through_the_shell()` = `elevation::is_elevated() &&
/// !elevate_hand_offs`. Off (safe): elevated hand-offs use the Shell's unelevated token; an
/// unelevated run uses its own token either way. On: children inherit this process's token.
///
/// Turning it on asks first (`dialogs::confirm_elevate_hand_offs`); turning it off asks nothing.
/// Nothing is restarted: the next hand-off reads the setting, running programs keep their token.
pub(in super::super) fn toggle_elevate_hand_offs() {
    if !crate::config::snapshot().elevate_hand_offs && !dialogs::confirm_elevate_hand_offs() {
        return;
    }

    commit_config(|config| {
        config.elevate_hand_offs = !config.elevate_hand_offs;
    });
}

/// Toggle `System → Check for Updates` (`config.check_for_updates`, default true): whether the app
/// asks GitHub for a newer release on its own (start, menu open and `TIMER_CHECK` share one period,
/// `update_check_hours`).
///
/// Turning it on calls `updates::request_check()` at once so the update row above `System` can
/// report a version without waiting for the next menu open or timer. Turning it off starts no
/// check; the update row shows only while this is true and `updates::available()` is `Some`.
pub(in super::super) fn toggle_check_for_updates() {
    let enabled = commit_config(|config| {
        config.check_for_updates = !config.check_for_updates;
        config.check_for_updates
    });

    if enabled {
        crate::app::updates::request_check();
    }
}

/// Toggle `System → Silent Auto-Update` (`config.silent_auto_update`, default false): whether a
/// found update installs without asking, only while `updates::the_app_is_idle()` (no pin,
/// detached viewer, held preview, engine page, dialog or menu on screen).
///
/// Turning it on installs an offered update at once (`updates::install_silently_in_background`:
/// starts when idle, else marks it owed as `AWAITING_INSTALL` for the tray's 1 s `TIMER_DUE`
/// tick). Turning it off leaves an in-flight install alone and drops an owed one
/// (`updates::settle_the_owed_install`).
pub(in super::super) fn toggle_silent_auto_update() {
    let enabled = commit_config(|config| {
        config.silent_auto_update = !config.silent_auto_update;
        config.silent_auto_update
    });

    if enabled {
        crate::app::updates::install_silently_in_background();
    }
}

/// Flip the toggle key's switch: one toggle-key press (`TrayMessage::TogglePreviewEnabled` from
/// `src/shell/explorer_hook/main_loop.rs::answer_what_the_preview_side_asked`) or a click on the
/// tray's `Enable Preview` row.
///
/// CONTRACT: flips the gate(s) `AppConfig::toggle_key_target_in_effect()` names (`Both` uses
/// `toggle_key_target`; `HoverOnly`/`HoverPromotion` force `HoverOnly`; `PinOnly` forces
/// `PinOnly`; the tray greys the target submenu outside `Both`). `turn_on =
/// !toggle_key_switch_is_on()`: `Both` turns both gates on unless both are already on, then both
/// off (independent flips could leave them anti-phased with no press resyncing them);
/// `HoverOnly` flips `preview_enabled`; `PinOnly` flips `pin_enabled`; saved to `config.ini`. In
/// `HoverPromotion` only `preview_enabled` flips: a standing or detached pin is untouched, but no
/// hover can be raised, so no new promotion until the key turns it back on.
///
/// ORDER: `crate::shell::key_input::refresh()` (republishes the chord table's atomic copy of the
/// pin gate; the low-level hook may not lock `CONFIG`), then `refresh_pin()`
/// (`PreviewMessage::PinChanged`: ends a standing pin when its invocation gate is now closed
/// (not detached), re-evaluates topmost otherwise).
pub(crate) fn toggle_by_the_toggle_key() {
    commit_config(|config| {
        // INVARIANT: the tray's `Enable Preview` checkmark reads `toggle_key_switch_is_on()`, the
        // same rule `turn_on` negates.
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

/// Toggle `Pin Mode → Always on Top` (`config.pin_always_on_top`, default true) and follow with
/// `PreviewMessage::PinChanged` so a standing pin re-evaluates topmost (`apply_pin_topmost_change`
/// in `src/ui/preview_window/event_loop.rs`; clears `PIN_FRONT_OWED` when topmost is on or Move to
/// Top is off).
///
/// XREF: also reached from the pin's own caption button via `TrayMessage::TogglePinAlwaysOnTop`
/// (`src/shell/explorer_hook/main_loop.rs::answer_what_the_preview_side_asked`); written before
/// `PinChanged` (`publish_config_change` sends `ConfigChanged` then the follow-up).
pub fn toggle_pin_always_on_top() {
    publish_config_change(
        |config| {
            config.pin_always_on_top = !config.pin_always_on_top;
        },
        &[PreviewMessage::PinChanged],
    );
}

/// Toggle `Pin Mode → Always on Top → Shared Across Windows`
/// (`config.pin_always_on_top_affect_detached_window`, default false): whether `Always on Top`
/// also applies to a detached window (`src/ui/preview_window/pin_lifecycle.rs::pin_always_on_top_for`).
///
/// No follow-up message: `commit_config`'s `ConfigChanged` reload applies
/// `pin_always_on_top_changed` in a detached window (`apply_config_reload_diff`); a normal pin's
/// effective topmost is unchanged.
pub(in super::super) fn toggle_pin_always_on_top_affect_detached_window() {
    commit_config(|config| {
        config.pin_always_on_top_affect_detached_window =
            !config.pin_always_on_top_affect_detached_window;
    });
}

/// Toggle `Preview Settings → General → Enable in Browse Dialogs`
/// (`config.browse_dialog_preview_enabled`, default true): whether a Common Item Dialog is a
/// previewed listing (`src/app/seam.rs::a_listing_is_previewed` dialog arm).
///
/// WHY publish `app::seam::BROWSE_DIALOG_PREVIEWS` immediately instead of waiting for the hook's
/// generation-cached config snapshot: the keyboard hook and pin placement read that lock-free
/// fact, so a switch turned off while a pin stands in a dialog must read false at once.
/// Follows with `refresh_preview()`.
pub(in super::super) fn toggle_browse_dialog_preview() {
    let enabled = commit_config(|config| {
        config.browse_dialog_preview_enabled = !config.browse_dialog_preview_enabled;
        config.browse_dialog_preview_enabled
    });

    crate::app::seam::publish_browse_dialog_previews(enabled);
    refresh_preview();
}

/// Toggle `Preview Settings → General → Enable in Everything` (`config.everything_previews`,
/// default true): whether voidtools Everything result windows are previewed listings
/// (`src/app/seam.rs::a_listing_is_previewed` Everything arm). Publishes
/// `app::seam::EVERYTHING_PREVIEWS` immediately (lock-free fact read by hook callbacks and pin
/// placement before the next snapshot republish), then `refresh_preview()`.
pub(in super::super) fn toggle_everything_previews() {
    let enabled = commit_config(|config| {
        config.everything_previews = !config.everything_previews;
        config.everything_previews
    });

    crate::app::seam::publish_everything_previews(enabled);
    refresh_preview();
}

/// Toggle `Preview Settings → General → Enable in Q-Dir` (`config.q_dir_previews`, default true):
/// whether Q-Dir panes are previewed listings (`src/app/seam.rs::a_listing_is_previewed` Q-Dir
/// arm). Publishes `app::seam::Q_DIR_PREVIEWS` immediately (lock-free fact read by hook callbacks
/// and pin placement), then `refresh_preview()`.
pub(in super::super) fn toggle_q_dir_previews() {
    let enabled = commit_config(|config| {
        config.q_dir_previews = !config.q_dir_previews;
        config.q_dir_previews
    });

    crate::app::seam::publish_q_dir_previews(enabled);
    refresh_preview();
}

/// Toggle `Preview Settings → General → Enable in rustyfiles` (`config.rustyfiles_previews`,
/// default true): whether rustyfiles windows are previewed listings (GPUI class plus process image
/// `rustyfiles.exe`; `src/app/seam.rs::a_listing_is_previewed`). Publishes
/// `app::seam::RUSTYFILES_PREVIEWS` immediately (lock-free fact read by hook callbacks and pin
/// placement), then `refresh_preview()`.
pub(in super::super) fn toggle_rustyfiles_previews() {
    let enabled = commit_config(|config| {
        config.rustyfiles_previews = !config.rustyfiles_previews;
        config.rustyfiles_previews
    });

    crate::app::seam::publish_rustyfiles_previews(enabled);
    refresh_preview();
}

/// Toggle `Preview Settings → General → Enable in Arke` (`config.arke_previews`, default true):
/// whether Arke windows are previewed listings (`src/app/seam.rs::a_listing_is_previewed` Arke
/// arm). Publishes `app::seam::ARKE_PREVIEWS` immediately, then `refresh_preview()`.
pub(in super::super) fn toggle_arke_previews() {
    let enabled = commit_config(|config| {
        config.arke_previews = !config.arke_previews;
        config.arke_previews
    });

    crate::app::seam::publish_arke_previews(enabled);
    refresh_preview();
}

/// Toggle `Preview Settings → General → Enable in GPUI App` (`config.gpui_app_previews`, default
/// false): whether GPUI windows other than `rustyfiles.exe` are previewed listings
/// (`src/app/seam.rs::a_listing_is_previewed` GPUI-app arm). Publishes
/// `app::seam::GPUI_APP_PREVIEWS` immediately, then `refresh_preview()`.
pub(in super::super) fn toggle_gpui_app_previews() {
    let enabled = commit_config(|config| {
        config.gpui_app_previews = !config.gpui_app_previews;
        config.gpui_app_previews
    });

    crate::app::seam::publish_gpui_app_previews(enabled);
    refresh_preview();
}

/// Toggle `Pin Mode → Update Preview` (`config.pin_update_enabled`, default true): whether a
/// standing pin swaps to the file picked next (click or keyboard pick).
///
/// Read by the hook's generation-cached snapshot
/// (`src/shell/explorer_hook/hook_session.rs::HookConfigSnapshot`) and live by the preview loop
/// (`src/ui/preview_window/pin_lifecycle.rs::pin_update_enabled`,
/// `requests.rs::update_pinned_preview`). Nothing already on screen changes.
pub(in super::super) fn toggle_pin_update_enabled() {
    commit_config(|config| {
        config.pin_update_enabled = !config.pin_update_enabled;
    });
}

/// Toggle `Pin Mode → Update Preview → On Hover` (`config.pin_update_on_hover`, default false):
/// whether pointer hover also updates a standing pin. Read by the hook snapshot as
/// `pin_update_follows_hover = pin_update_on_hover && preview_enabled`
/// (`src/shell/explorer_hook/main_loop.rs`); nothing already on screen changes.
pub(in super::super) fn toggle_pin_update_on_hover() {
    commit_config(|config| {
        config.pin_update_on_hover = !config.pin_update_on_hover;
    });
}

/// Toggle `Pin Mode → Update Preview → Move to Top` (`config.pin_update_move_to_top`, default
/// true): whether an update raises a non-always-on-top pin in front of what it was behind
/// (temporarily topmost, no keyboard). Read live at the next pick/raise
/// (`src/ui/preview_window/pin_lifecycle.rs::pin_update_move_to_top`); always-on-top pins and
/// bubbles are unaffected (`a_pin_may_hold_the_front`). Nothing already on screen changes.
pub(in super::super) fn toggle_pin_update_move_to_top() {
    commit_config(|config| {
        config.pin_update_move_to_top = !config.pin_update_move_to_top;
    });
}

/// Toggle `Pin Mode → Pause on Minimize` for videos (`config.pin_pause_video`, default true):
/// whether a pin collapsed into its bubble holds the playing video and resumes at the same second.
///
/// Read every tick by `settle_bubble_playback` (`src/ui/preview_window/pin_bubble.rs`): a film
/// still running because the switch was off is held on the next tick; one already held stays
/// parked until the pin is up again (see `bubble_playback_to_park`).
pub(in super::super) fn toggle_pin_pause_video() {
    commit_config(|config| {
        config.pin_pause_video = !config.pin_pause_video;
    });
}

/// Toggle `Pin Mode → Pause on Minimize` for sounds (`config.pin_pause_audio`, default true):
/// sound half of `toggle_pin_pause_video`, read by the same `settle_bubble_playback` tick.
pub(in super::super) fn toggle_pin_pause_audio() {
    commit_config(|config| {
        config.pin_pause_audio = !config.pin_pause_audio;
    });
}

/// Toggle `Information → Info Panel → Persist in Pin Mode`
/// (`config.hover_info_panel_persist_in_pin_mode`, default false): whether the hover's info panel
/// persists beside a pinned preview (effective only with `hover_chrome_bar == InfoPanel`).
///
/// Turning it on also sets `hover_chrome_bar = HoverChromeBar::InfoPanel` (as picking a
/// `Position`/`Columns` does); turning it off leaves the chrome style alone. Follows with
/// `PreviewMessage::Refresh`: the pinned arm repaints via `refresh_pin_info`
/// (`src/ui/preview_window/pin_info.rs`).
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

/// Toggle `Pin Mode → QoL → Plain Right Click Navigates` (`config.pin_ctrl_right_click_menu`,
/// default false): on, a plain right-click on a pin's body page navigates (left ninth back,
/// right ninth on, middle toggles maximize) and `Ctrl`+right-click opens the menu.
///
/// Read at the press (`src/ui/preview_window/pin_menu.rs::pin_right_click_answer`); nothing on
/// screen changes and no message is sent. GOTCHA: only a `Body` page navigates — caption, sound
/// card, text page and whole-handed Chromium PDF viewer still open the menu; a model's band goes
/// to the model viewer first.
pub(in super::super) fn toggle_pin_ctrl_right_click_menu() {
    commit_config(|config| {
        config.pin_ctrl_right_click_menu = !config.pin_ctrl_right_click_menu;
    });
}

/// Select `Global Mode` for the pin mode shortcut (`Pin Mode → Shortcuts`, first radio row).
/// Legacy alias for `src/shell/tray/commands/setters.rs::set_pin_shortcuts_global_mode`
/// (`#[allow(dead_code)]`: no in-tree caller; kept for callers using the old toggle name).
#[allow(dead_code)]
pub(in super::super) fn toggle_pin_shortcuts_global_mode() {
    super::setters::set_pin_shortcuts_global_mode();
}

/// Select `Explorer Only` for the pin mode shortcut (`Pin Mode → Shortcuts`, second radio row).
/// Legacy alias for `src/shell/tray/commands/setters.rs::set_pin_shortcuts_explorer_only`;
/// `#[allow(dead_code)]`.
#[allow(dead_code)]
pub(in super::super) fn toggle_pin_shortcuts_explorer_only() {
    super::setters::set_pin_shortcuts_explorer_only();
}

/// Select `In-Focus Only` (the default) for the pin mode shortcut (`Pin Mode → Shortcuts`, third
/// radio row). Legacy alias for
/// `src/shell/tray/commands/setters.rs::set_pin_shortcuts_in_focus_only`; `#[allow(dead_code)]`.
#[allow(dead_code)]
pub(in super::super) fn toggle_pin_shortcuts_in_focus_only() {
    super::setters::set_pin_shortcuts_in_focus_only();
}

/// Toggle `Pin Mode → Shortcuts → Affect Always On Top`
/// (`config.pin_shortcuts_global_mode_affect_always_on_top`, default true): whether the shortcut
/// mode reaches an always-on-top pin that does not hold the keyboard.
///
/// Read live at the press (`global_mode_reaches_the_pin = global_mode && !detached &&
/// (!always_on_top || affect_always_on_top)`, `src/ui/preview_window/pin_lifecycle.rs`); detached
/// pins are always immune. Nothing on screen is rebuilt.
pub(in super::super) fn toggle_pin_shortcuts_global_mode_affect_always_on_top() {
    commit_config(|config| {
        config.pin_shortcuts_global_mode_affect_always_on_top =
            !config.pin_shortcuts_global_mode_affect_always_on_top;
    });
}

/// Toggle `Pin Mode → Out of Focus → Affect Always On Top`
/// (`config.pin_out_of_focus_affect_always_on_top`, default false): whether `Out of Focus → Close`
/// also closes an always-on-top pin.
///
/// Read live on the tick that checks focus loss / outside press
/// (`src/ui/preview_window/pin_lifecycle.rs::a_pin_may_close_out_of_focus`), effective only while
/// `pin_out_of_focus == Close`; detached pins are never closed. Nothing on screen changes.
pub(in super::super) fn toggle_pin_out_of_focus_affect_always_on_top() {
    commit_config(|config| {
        config.pin_out_of_focus_affect_always_on_top =
            !config.pin_out_of_focus_affect_always_on_top;
    });
}

/// Toggle `Pin Mode → Shortcuts → Prioritize Shortcuts` (`config.pin_shortcuts_prioritize`,
/// default false): whether the pin key wins over a conflicting Space action of the file on screen.
///
/// Read at the press by the preview loop
/// (`src/ui/preview_window/pin_lifecycle.rs::pin_shortcuts_prioritize`) and in the hook's
/// document-window branch via the atomic copy `key_input::refresh` stores; this toggle calls
/// `crate::shell::key_input::refresh()` to republish it. Nothing on screen is rebuilt.
pub(in super::super) fn toggle_pin_shortcuts_prioritize() {
    commit_config(|config| {
        config.pin_shortcuts_prioritize = !config.pin_shortcuts_prioritize;
    });
    crate::shell::key_input::refresh();
}

/// Toggle `Preview Mode → Trigger Key → Enable Trigger Key` (`config.trigger_key_enabled`,
/// default true): whether the trigger key is watched at all; off binds nothing and previews
/// behave as if no key were held.
///
/// ORDER: `commit_config` -> `crate::shell::key_input::refresh()` (clears/installs the hook chord
/// table so a key turned off cannot keep its latch) -> `refresh_preview()`. The hook reads the
/// new gate on its next tick: turned off while held it lets a preview through, turned on while
/// held it takes one away.
pub(in super::super) fn toggle_trigger_key_enabled() {
    commit_config(|config| {
        config.trigger_key_enabled = !config.trigger_key_enabled;
    });
    // The hook's chord table carries whether the key is watched at all; hand the switch to it or
    // a key turned off keeps its latch (`src/shell/key_input.rs::refresh`).
    crate::shell::key_input::refresh();
    refresh_preview();
}

/// Toggle `Preview Mode → Trigger Key → Affect Pin Mode` (`config.trigger_key_affect_pin_mode`,
/// default false): whether the trigger key also reaches a pin in `Disable` mode; no effect in
/// `Enable` mode. Read by the hook on its next tick from `HookConfigSnapshot`
/// (`trigger_key_muted_by_pin`, `src/shell/explorer_hook/main_loop.rs`); nothing on screen changes.
pub(in super::super) fn toggle_trigger_key_affect_pin_mode() {
    commit_config(|config| {
        config.trigger_key_affect_pin_mode = !config.trigger_key_affect_pin_mode;
    });
}

/// Toggle `Timing → Prioritize Keyboard` (`config.prioritize_keyboard`, default true): whether
/// Explorer keyboard input holds a parked pointer back. Read by the hook on its next tick
/// (`HookConfigSnapshot`, `src/shell/explorer_hook/main_loop.rs`); nothing on screen is rebuilt and
/// a preview already up stays where it is.
pub(in super::super) fn toggle_prioritize_keyboard() {
    commit_config(|config| {
        config.prioritize_keyboard = !config.prioritize_keyboard;
    });
}

/// Toggle one preview-kind gate (`PreviewType::enabled_in` / `set_enabled_in`) and send
/// `PreviewMessage::RefreshTypes`.
///
/// CONTRACT: off drops the on-screen preview when it is of that kind — `RefreshTypes` replays the
/// hover and layout finds no size for a disabled kind; a pin of that kind ends
/// (`Reason::SwitchedOff`). On leaves the current preview alone. Gates are read from `CONFIG`
/// (`PreviewType::enabled`); no restart or cache clear.
///
/// ORDER on off: `Document` -> `PreviewMessage::StopEngines` (ends the viewer's owned Office
/// engines via `office_render::worker::stop_engines`; a worker inside a call it cannot cut short
/// would hold one for good); `Text` -> `refresh_render_html()` (`HideHtmlPage`); then
/// `refresh_preview_types()`. The browser engine thread reads `PreviewType::Vector`/`Fonts`/`Text`
/// plus `render_html` itself and closes its host (`src/engines/webview_preview/engine.rs`).
pub(in super::super) fn toggle_preview_type(kind: PreviewType) {
    let now_enabled = commit_config(|config| {
        let enabled = kind.enabled_in(config);
        kind.set_enabled_in(config, !enabled);
        !enabled
    });

    if !now_enabled {
        // Document off -> end owned Office engines in the viewer (`PreviewMessage::StopEngines`
        // -> `src/engines/office_render/worker.rs::stop_engines`).
        if let PreviewType::Document = kind {
            send_preview(PreviewMessage::StopEngines);
        }

        // Text off -> take down the hover's HTML page (`HideHtmlPage` ->
        // `src/ui/preview_window/requests.rs::hide_html_page`); a pin's page is left alone.
        if let PreviewType::Text = kind {
            refresh_render_html();
        }
    }

    refresh_preview_types();
}

/// Toggle `Performance → Hardware Acceleration (MPV Only)` (`config.video_hw_accel`, default
/// true): mpv's `--hwdec=auto` only; FFmpeg's player is never given `-hwaccel`, and without
/// `mpv.exe` the answer is off whatever config says
/// (`src/ui/preview_window/video_hw.rs::video_hw_accel_wanted`, read live at player launch).
/// No message or restart: a film already playing keeps the answer it was launched under.
pub(in super::super) fn toggle_video_hw_accel() {
    commit_config(|config| {
        config.video_hw_accel = !config.video_hw_accel;
    });
}

/// Toggle `Performance → Memory → Respect Away Timer` (`config.respect_away_timer`, default
/// true): whether the away timer flushes the app's memory caches as well as its engines.
///
/// Read live each preview-loop tick (`src/app/away_flush.rs::the_flush_is_owed` locks `CONFIG`
/// per call), so a run already away flushes on the first tick after turning it on. Nothing on
/// screen changes and no message is sent; the flush runs only while nothing of ours is on screen.
pub(in super::super) fn toggle_respect_away_timer() {
    commit_config(|config| {
        config.respect_away_timer = !config.respect_away_timer;
    });
}

/// Toggle `Engine → Video Engine → Fallback` (`config.video_engine_fallback`, default true):
/// whether an explicit video engine falls through when it cannot play a file (`Best`/`Hybrid`
/// build their own list; `Native`/`Ffmpeg` fall only to each other, `Mpv` falls to both —
/// `src/ui/preview_window/video_hw.rs::resolve_video_engine`).
///
/// Latched per preview (`src/config/config/engines_in_effect.rs::latch_engines`): a playing film
/// keeps its latched answer; the next preview build clears the geometry probe cache at the latch
/// (`latch_engines_for_the_preview`), not here.
pub(in super::super) fn toggle_video_engine_fallback() {
    commit_config(|config| {
        config.video_engine_fallback = !config.video_engine_fallback;
    });
}

/// Toggle `Preview Settings → Video → Subtitles` (`config.video_subtitles`, default false):
/// whether a film's embedded subtitle tracks are probed and copied out for hover playback
/// (`Subtitles (MPV)` when mpv plays, `Subtitles (Expensive)` otherwise).
///
/// Follow-ups: `PreviewMessage::ForgetVideoGeometry` (probe geometry carried subtitle facts; the
/// next hover probes again) and `PreviewMessage::KeepExtraction { path: None }` (drop a running
/// extraction). Nothing on screen is rebuilt; read at the next probe / player launch.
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

/// Toggle `Preview Settings → Text → Render HTML` (`config.render_html`, default false): whether
/// `.htm`/`.html` are drawn by WebView2 instead of shown as markup (other text names stay text;
/// without WebView2 the text preview is used regardless).
///
/// ORDER: off -> `refresh_render_html()` (`PreviewMessage::HideHtmlPage`; no-op on a pin), then
/// `refresh_preview()` (`PreviewMessage::Refresh`) rebuilds the hover from its `Show` because the
/// renderer changed (engine window vs app-painted frame).
pub(in super::super) fn toggle_render_html() {
    let turned_off = commit_config(|config| {
        config.render_html = !config.render_html;
        !config.render_html
    });

    if turned_off {
        refresh_render_html();
    }

    refresh_preview();
}

/// Toggle `Preview Settings → Text → Preview All Extensionless`
/// (`config.text_show_extensionless`, default false): whether extensionless files open as raw
/// text (`PreviewType::Text` only). Sends `PreviewMessage::Refresh` to rebuild the text preview.
pub(in super::super) fn toggle_text_show_extensionless() {
    publish_config_change(
        |config| {
            config.text_show_extensionless = !config.text_show_extensionless;
        },
        &[PreviewMessage::Refresh],
    );
}

/// Toggle `Preview Settings → Text → Don't Preview Secret Files`
/// (`config.text_dont_preview_secrets`, default true): whether secret/sensitive names are refused
/// the text preview (`PreviewType::Text`; `src/formats/secret_files.rs::is_secret_file`). Sends
/// `PreviewMessage::Refresh` to rebuild the text preview.
pub(in super::super) fn toggle_text_dont_preview_secrets() {
    publish_config_change(
        |config| {
            config.text_dont_preview_secrets = !config.text_dont_preview_secrets;
        },
        &[PreviewMessage::Refresh],
    );
}

/// Toggle `Preview Settings → Document → Pin Mode → Get Focused` (`config.pdf_autofocus`,
/// default true): whether a pinned document's viewer takes the caret on reveal/resume, and
/// `pin_ask_keyboard_back` leaves the keyboard to the document.
///
/// Read live (`src/engines/pdf_viewer.rs::pdf_autofocus` in `Host::take_the_caret`;
/// `src/ui/preview_window/pin_chrome_layout.rs::pin_ask_keyboard_back`): a standing viewer keeps
/// its keyboard; the next reveal/resume answers the new value. Follows with
/// `PreviewMessage::Refresh`; no viewer is recreated.
pub(in super::super) fn toggle_pdf_autofocus() {
    publish_config_change(
        |config| {
            config.pdf_autofocus = !config.pdf_autofocus;
        },
        &[PreviewMessage::Refresh],
    );
}

/// The six metadata families `Preview Settings → Image → Apply Metadata` switches.
/// One enum so the window proc matches one command id per family to `toggle_metadata(family)`
/// (`src/shell/tray/event_loop.rs`) and `append_metadata_menu` lists one row per variant
/// (`src/shell/tray/submenus.rs`); families live in `src/formats/metadata.rs::Settings`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in super::super) enum MetadataFamily {
    Exif,
    Iptc,
    Xmp,
    C2pa,
    Icc,
    MakerNotes,
}

/// Toggle one metadata family (`config.metadata_*`) for `Preview Settings → Image → Apply
/// Metadata`. Sends `PreviewMessage::Refresh`: orientation and ICC colour are applied after
/// decode, and `ImageCacheKey` (`src/ui/preview_window/image_cache.rs`) carries
/// `formats::metadata::Settings::pixel_key()`, so the refresh decodes again instead of handing
/// back a frame built under the old families.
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

/// Toggle `Preview Settings → Document → Pin Mode → Full Mode` (`config.pdf_full_mode`, default
/// true): whether a fresh document pin starts in Chromium's PDF viewer instead of the single page
/// this app draws.
///
/// CONTRACT: start mode only — read at a fresh pin's take-up and at a pin's end, never a live
/// switch over a standing pin. A standing pin keeps its mode and viewer; the pin's own menu flips
/// it over (`src/ui/preview_window/pin_bubble.rs::switch_document_mode`,
/// `src/ui/preview_window/pin_lifecycle.rs::the_pinned_document_is_full`). Follows with
/// `PreviewMessage::Refresh` (repaint only) — no pin is closed.
pub(in super::super) fn toggle_pdf_full_mode() {
    commit_config(|config| {
        config.pdf_full_mode = !config.pdf_full_mode;
    });
    refresh_preview();
}

/// Toggle `Preview Settings → Document → Pin Mode → Full Mode in Solo Pin Mode`
/// (`config.solo_pin_mode`, default false): whether a fresh document pin in a solo pin mode
/// (`only_a_hand_invoked_pin_is_available`: no hover can be raised, a cold pin can; never
/// `HoverPromotion`) starts in Chromium's PDF viewer.
///
/// CONTRACT: `pinned_document_starts_full() = pdf_full_mode && (solo_pin_mode ||
/// !only_a_hand_invoked_pin_is_available())`. Off in a solo pin mode: the fresh pin starts as
/// the single fast page. On (or outside a solo pin mode): `pdf_full_mode` decides as elsewhere.
/// Read only at a fresh pin's take-up and at a pin's end; a standing pin swaps only from its own
/// menu. Follows with `PreviewMessage::Refresh` — no pin is closed.
pub(in super::super) fn toggle_solo_pin_mode() {
    commit_config(|config| {
        config.solo_pin_mode = !config.solo_pin_mode;
    });
    refresh_preview();
}

/// Toggle `Volume → Audio → Normalize (Expensive)` (`config.normalize_volume`, default false):
/// whether a sound file's measured loudness (BS.1770, target `-14 LUFS`) is brought to one level
/// before playback. No-op and greyed without FFmpeg (`codecs::normalize_available`).
///
/// Read where the audio player starts
/// (`src/ui/preview_window/audio_engine.rs::start_audio_playback_at`); a sound already playing is
/// left alone. The file is measured, not the playback re-scaled: an unmeasured file plays as it
/// holds and `spawn_gain_scan` measures it off-thread for the next hover.
pub(in super::super) fn toggle_normalize_volume() {
    commit_config(|config| {
        config.normalize_volume = !config.normalize_volume;
    });
}

/// Toggle `Volume → Video → Normalize (Expensive)` (`config.normalize_video_volume`, default
/// false): video soundtrack half of `toggle_normalize_volume`, read at the film's player launch
/// (`src/ui/preview_window/video_playback.rs::start_video_playback_where`). A muted film measures
/// nothing; an unmeasured film plays as it holds and `spawn_gain_scan` measures it for the next
/// hover. No-op and greyed without FFmpeg; nothing on screen is rebuilt.
pub(in super::super) fn toggle_normalize_video_volume() {
    commit_config(|config| {
        config.normalize_video_volume = !config.normalize_video_volume;
    });
}

/// Toggle `Volume → Audio → Remember Level` (`config.remember_audio_volume`, default true):
/// whether releasing a pin's volume knob writes the level to `audio_volume` for later hovers and
/// across pin file swaps.
///
/// Read as the pinned knob moves (`src/ui/preview_window/pin_chrome_layout.rs::remember_pin_volume`)
/// and on release when the file is written (`save_remembered_pin_volume` ->
/// `put_remembered_pin_volume`); off, the knob is that pin window's level only. GOTCHA: detached
/// windows never write settings (`src/app/detach.rs::remember_the_detached_windows_level`).
/// Nothing on screen is rebuilt.
pub(in super::super) fn toggle_remember_audio_volume() {
    commit_config(|config| {
        config.remember_audio_volume = !config.remember_audio_volume;
    });
}

/// Toggle `Volume → Video → Remember Level` (`config.remember_video_volume`, default true): video
/// soundtrack half of `toggle_remember_audio_volume`, read at the pinned film's knob move and file
/// write on the same terms (`config.video_volume`).
pub(in super::super) fn toggle_remember_video_volume() {
    commit_config(|config| {
        config.remember_video_volume = !config.remember_video_volume;
    });
}
