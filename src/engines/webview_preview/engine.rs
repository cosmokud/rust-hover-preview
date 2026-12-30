use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc::{self, Receiver, RecvTimeoutError, Sender};
use std::time::{Duration, Instant};

use windows::Win32::System::Threading::GetCurrentThreadId;

use super::api::{
    drop_placement, is_showing, note_engine_up, note_failure, renders_html, take_placement, wanted,
    ENGINE_THREAD, SHOWING,
};
use super::host::Host;
use crate::engines::webview_host::{pump_messages, StaApartment};

use crate::config::config::{EngineIdle, PreviewType};
use crate::CONFIG;

/// Commands sent to the engine thread's channel (`Engine::sender`).
pub(super) enum Command {
    /// Draw the newest want if it is still the one made under `generation`: the document travels
    /// in `WANTED`; `WANTED.generation` is what tells the engine thread whether this ask is still
    /// newest when it gets to it (see `WANTED`).
    Show {
        generation: u64,
    },
    /// Carry out the newest placement published in `PLACED` (`carry_out_placement`): move the held
    /// document's window, or rewrite the page via `Host::show` when the backdrop changed
    /// (`Host::needs_page`).
    /// WHY no box in the command: a drag publishes a box per pointer move, so carrying one per
    /// command would queue one move per move for a thread that takes one command per pass. The box
    /// lives in the `PLACED` cell instead, where each ask replaces the last, so a drag of any
    /// length is answered by one move to where the hand ended up (see `PLACED`, `PLACE_ASKED`).
    Place,
    /// Hide the engine window and suspend the browser (`Host::hide`); resets `idle_since`.
    Hide,
    /// Re-read the kept browser's TTL clock after a configuration change: the wait is a deadline,
    /// not a poll, so a setting that moved must wake the thread to re-arm it (`pages::wake`).
    Wake,
    Shutdown,
}

pub(super) struct Engine {
    pub(super) sender: Sender<Command>,
    pub(super) thread: std::thread::JoinHandle<()>,
}

/// Set once `pages::shutdown` begins (`begin_shutting_down`): a late `pages::show` or
/// `Engine::start` must not begin a thread or a browser behind it.
static SHUTTING_DOWN: AtomicBool = AtomicBool::new(false);

/// Whether the engine is shutting down and must begin nothing new.
pub(super) fn shutting_down() -> bool {
    SHUTTING_DOWN.load(Ordering::Acquire)
}

/// Latch shutdown: `Engine::start` returns `None` and `pages::show` returns without publishing a
/// want; the engine thread breaks at its next loop-top `shutting_down()` check.
pub(super) fn begin_shutting_down() {
    SHUTTING_DOWN.store(true, Ordering::SeqCst);
}

/// Reset the shutdown latch for a test that sets it.
#[cfg(test)]
pub(super) fn reset_shutdown_latch_for_test() {
    SHUTTING_DOWN.store(false, Ordering::SeqCst);
}

impl Engine {
    /// Spawn the engine's thread. No browser is created until the first `Command::Show` creates
    /// its `Host`, so a machine that never hovers an SVG/font/HTML page never starts one. Returns
    /// `None` once `begin_shutting_down` has latched.
    pub(super) fn start() -> Option<Self> {
        if shutting_down() {
            return None;
        }

        let (sender, receiver) = mpsc::channel();
        let thread = std::thread::spawn(move || engine_thread(receiver));

        Some(Self { sender, thread })
    }
}

/// Whether the kept browser has been held as long as `webview_idle` allows. The setting is read
/// from `CONFIG` on each call (never captured), so an edit applies to a warm engine; the clock rule
/// is `crate::app::afk::engine_is_idle`: `Away` = run away or browser idle >= `afk_timer_seconds`,
/// `Seconds(n)` = browser idle >= n s, `Indefinite` = never.
fn idle_expired(idle_since: Instant) -> bool {
    // Read the setting before asking: `engine_is_idle` for `Away` locks `CONFIG` itself, and
    // holding this lock across that read is a thread waiting on a lock it owns (`std::sync::Mutex`
    // is not reentrant).
    let idle = CONFIG
        .lock()
        .map(|config| config.webview_idle)
        .unwrap_or(EngineIdle::Away);
    crate::app::afk::engine_is_idle(idle, idle_since.elapsed())
}

/// Time until the kept browser is due to be let go, or `None` when its setting holds it until a
/// command: `Indefinite` never expires; `Seconds(n)` deadline = `idle_since + n`; `Away` = earlier
/// of `crate::app::afk::until_away()` (`now + left`, `None` before any activity) and
/// `idle_since + afk::timer_duration()`, saturating at zero (see `idle_expired`).
fn idle_time_left(idle: EngineIdle, idle_since: Instant) -> Option<Duration> {
    let now = Instant::now();
    let deadline = match idle {
        EngineIdle::Indefinite => None,
        EngineIdle::Seconds(seconds) => Some(idle_since + Duration::from_secs(seconds)),
        EngineIdle::Away => {
            let cap = idle_since + crate::app::afk::timer_duration();
            let away = crate::app::afk::until_away().map(|left| now + left);
            Some(away.map_or(cap, |away| away.min(cap)))
        }
    };
    deadline.map(|deadline| deadline.saturating_duration_since(now))
}

/// Append one line to `rhp-webview-trace.log` under `std::env::temp_dir()` when
/// `RHP_WEBVIEW_TRACE` is set. WHY: an engine that fails to come up is otherwise silent.
/// No variable -> nothing is written and no file is created, so an ordinary run leaves no trace.
pub(crate) fn trace(message: &str) {
    if std::env::var_os("RHP_WEBVIEW_TRACE").is_none() {
        return;
    }

    if let Ok(mut file) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(std::env::temp_dir().join("rhp-webview-trace.log"))
    {
        use std::io::Write;
        let _ = writeln!(file, "{message}");
    }
}

fn engine_thread(commands: Receiver<Command>) {
    let _sta = StaApartment::enter();
    ENGINE_THREAD.store(unsafe { GetCurrentThreadId() }, Ordering::Release);

    // A fresh engine thread owes no placement: anything published before it was aimed at a window
    // this engine has not made, and a `PLACE_ASKED` left true by a previous thread would freeze all
    // later placements (see `PLACE_ASKED`, `drop_placement`).
    drop_placement();

    let mut host: Option<Host> = None;
    let mut idle_since = Instant::now();

    loop {
        if shutting_down() {
            break;
        }

        // While a document is on screen the wait is a 5 ms poll of the message queue, because the
        // browser needs the thread that made it to keep retrieving messages (`pump_messages`). A
        // kept browser off screen waits to its TTL deadline (`idle_time_left`, the setting's own
        // clock); with no deadline — `Indefinite`, or no host — the thread blocks on its channel
        // until a command wakes it (document, hide, placement, config change, shutdown).
        let wait = if SHOWING.load(Ordering::Acquire) {
            Some(Duration::from_millis(5))
        } else if host.is_some() {
            let idle = CONFIG
                .lock()
                .map(|config| config.webview_idle)
                .unwrap_or(EngineIdle::Away);
            idle_time_left(idle, idle_since)
        } else {
            None
        };

        match receive(&commands, wait) {
            Ok(Command::Shutdown) => break,
            Ok(Command::Wake) => {}
            Ok(Command::Hide) => {
                if let Some(host) = host.as_mut() {
                    host.hide();
                }
                idle_since = Instant::now();
            }
            Ok(Command::Place) => carry_out_placement(&mut host),
            Ok(Command::Show { generation }) => {
                // This show may already be superseded: a newer want advances `WANTED_GENERATION`
                // and replaces `WANTED`, and the pointer can cross files while a navigation runs. A
                // generation mismatch is dropped without navigating or showing, so a folder is not
                // drawn one file per hand movement.
                let ask = wanted().filter(|wanted| wanted.generation == generation);

                if ask.is_none() {
                    trace(&format!(
                        "engine: dropped a show the loop has moved on from (generation {generation})"
                    ));
                }

                if let Some(ask) = ask {
                    trace(&format!("engine: show {}", ask.path.display()));

                    if host.is_none() {
                        host = Host::create();

                        // A host that cannot be created is recorded by `note_failure` (stands the
                        // engine down for `api::ENGINE_RETRY_AFTER` = 60 s and sets the failure
                        // notice so the waiting hover ends); success clears the standdown via
                        // `note_engine_up`. `Host::create` can fail at window creation, profile
                        // folder, environment, controller retries (`HOST_CREATION_TIMEOUT` = 20 s)
                        // or `CoreWebView2`.
                        if host.is_some() {
                            note_engine_up();
                        } else {
                            note_failure();
                        }
                        trace(&format!("engine: host created: {}", host.is_some()));
                    }

                    if let Some(host) = host.as_mut() {
                        host.show(&ask);
                        trace(&format!("engine: shown: {}", is_showing()));
                    }

                    // A navigation the browser never answered is not a host to hand another
                    // document to: it stops answering rather than failing, and what it would put up
                    // next is the file before this one (`Host::is_hung`, set on `Arrival::TimedOut`
                    // after `NAVIGATION_TIMEOUT` 15 s). Drop it here; the next document creates a
                    // fresh host (`Host::show`).
                    if host.as_ref().is_some_and(Host::is_hung) {
                        trace("engine: let go, the browser stopped answering");

                        if let Some(mut host) = host.take() {
                            host.close();
                        }
                    }
                    idle_since = Instant::now();
                }
            }
            Err(RecvTimeoutError::Timeout) => {}
            Err(RecvTimeoutError::Disconnected) => break,
        }

        pump_messages();

        // The engine draws three kinds: SVG (`PreviewType::Vector`), font specimens
        // (`PreviewType::Fonts`) and HTML pages only while the `Text` gate is on and `render_html`
        // asks for pages (`renders_html`, off by default). With every gate that could reach one of
        // them off, the kept browser is warm for nothing — no hover can be answered from it — so
        // close the host. Read here rather than pushed because a gate can be closed from the tray
        // or from `config.ini` (config watcher reload) and the thread that would be told is this
        // one, parked on its channel. Ending the browser ends its own child processes.
        if host.is_some()
            && !PreviewType::Vector.enabled()
            && !PreviewType::Fonts.enabled()
            && !(PreviewType::Text.enabled() && renders_html())
        {
            trace("engine: let go, the kinds are switched off");

            if let Some(mut host) = host.take() {
                host.close();
            }
            idle_since = Instant::now();
        }

        // A document off screen for as long as the engine is kept for is let go, host and browser
        // with it. Which clock applies is `webview_idle` through `crate::app::afk::engine_is_idle`
        // (`idle_expired`): `Seconds(n)` counts from `idle_since`; `Away` (the default) is the run
        // away or the browser idle for `afk_timer_seconds`.
        //
        // The thread itself stays: the channel it holds is what hovers send into, so a thread that
        // ended here would leave every later document with no reader. The app would show no
        // document at all — the engine window is the whole of an SVG preview — for the rest of the
        // run.
        let expired = match host.as_ref() {
            None => false,
            // A document on screen is the engine earning its keep: the window is the
            // preview, and the browser behind it is what is drawing it.
            Some(_) if SHOWING.load(Ordering::Acquire) => false,
            Some(_) => idle_expired(idle_since),
        };

        if expired {
            trace("engine: let go after idle");

            if let Some(mut host) = host.take() {
                host.close();
            }
        }
    }

    if let Some(mut host) = host {
        host.close();
    }

    // The thread is exiting, so `ENGINE_THREAD` goes back to 0: no more `PostThreadMessageW` wakes
    // from `wake_engine_thread`, and a later want starts a new engine thread (see `ENGINE_THREAD`).
    ENGINE_THREAD.store(0, Ordering::Release);
}

/// Receive the next command: `Some(d)` = `recv_timeout(d)`, `None` = blocking `recv()`.
fn receive(
    commands: &Receiver<Command>,
    wait: Option<Duration>,
) -> Result<Command, RecvTimeoutError> {
    match wait {
        Some(wait) => commands.recv_timeout(wait),
        None => commands.recv().map_err(|_| RecvTimeoutError::Disconnected),
    }
}

/// Carry out the newest placement (`take_placement`), if it still belongs to a document this
/// engine holds (`Host::holds`) and that is still the wanted document (`WANTED.path`).
/// The box in hand is the newest one, not the one the command was sent for: a drag publishes a box
/// per pointer move and only the last is worth putting the window in (see `PLACED`).
fn carry_out_placement(host: &mut Option<Host>) {
    let Some(placement) = take_placement() else {
        return;
    };

    // A placement for a document the engine no longer holds (window swapped or closed since)
    // would put somebody else's document where the hand let go: drop it.
    if !host
        .as_ref()
        .is_some_and(|host| host.holds(&placement.path))
    {
        trace(&format!(
            "engine: dropped a placement for {} it does not hold",
            placement.path.display()
        ));
        return;
    }

    // The want has moved on to another document (or there is none): nothing to place and no rewrite
    // to trigger.
    let Some(ask) = wanted().filter(|ask| ask.path == placement.path) else {
        return;
    };

    // Backdrop is part of the page identity (`Host::current` holds path, background, face;
    // `Host::needs_page` compares background), so a box published under a backdrop the page was
    // not written for is a page to rewrite via `Host::show`, not a window move. It is asked once:
    // every box of the drag carries the same recorded backdrop, and after the show `Host::current`
    // matches again so later placements are moves.
    if host
        .as_ref()
        .is_some_and(|host| host.needs_page(&placement))
    {
        if let Some(host) = host.as_mut() {
            host.show(&ask);
        }

        return;
    }

    // Pure move: `Host::place` does not navigate, wake, re-show or re-assert visibility — those
    // describe a document arriving, not a window being carried (see `Host::place`).
    if let Some(host) = host.as_mut() {
        host.place(&placement);
    }
}
