//! Single-instance guard: named mutex `Local\rust-hover-preview-single-instance`, claimed by the
//! tray role at startup (`src/main.rs::main`) so a second launch exits.

use std::sync::Mutex;
use std::time::{Duration, Instant};

#[cfg(test)]
use std::os::windows::ffi::OsStrExt;

use once_cell::sync::Lazy;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{CloseHandle, GetLastError, BOOL, ERROR_ALREADY_EXISTS, HANDLE};
use windows::Win32::System::Threading::{CreateMutexW, OpenMutexW, SYNCHRONIZATION_SYNCHRONIZE};

/// `Local\` namespace: session-scoped, so each signed-in user gets their own instance and tray
/// icon. UNIT: UTF-16 NUL-terminated mutex name.
const INSTANCE_MUTEX: PCWSTR = w!(r"Local\rust-hover-preview-single-instance");

/// Owns the instance mutex handle; dropping it closes the handle and releases the name so the next
/// launch becomes the primary instance.
pub struct InstanceGuard {
    /// `None` when `CreateMutexW` failed: `claim` still returns a guard so the app runs unguarded
    /// rather than refusing to start.
    handle: Option<HANDLE>,
}

/// SAFETY: a guard is only a `HANDLE` with no thread affinity and no borrowed state; closing it from
/// any thread is valid, which lets `HELD` hold it in a static and drop it on any thread.
unsafe impl Send for InstanceGuard {}

/// This process's guard slot (the tray's single-instance claim).
///
/// WHY a static rather than a caller-held value: the hand-over must drop the guard *before* the
/// successor starts (`src/shell/tray/commands/toggles.rs::hand_over_to_the_successor` calls
/// `let_go_early`); otherwise the successor's `acquire` sees the name held, treats itself as a
/// second instance, and exits, leaving no tray.
/// CONTRACT: from `let_go_early` until process exit this process runs while no longer holding the
/// app's name; `wait_for_a_successor` and the hand-over failure path's `acquire` cover that window.
static HELD: Lazy<Mutex<Option<InstanceGuard>>> = Lazy::new(|| Mutex::new(None));

impl Drop for InstanceGuard {
    fn drop(&mut self) {
        if let Some(handle) = self.handle {
            unsafe {
                let _ = CloseHandle(handle);
            }
        }
    }
}

/// How long a holder of the app's name must stay holding it before `wait_for` counts it as a
/// successor that stood.
/// WHY: a copy that dies in its first moments (antivirus scan, failed start before its first
/// window) never settled; a tray that left for one would leave the app gone with nothing to come
/// back to. UNIT: ms.
const A_SUCCESSOR_SETTLES_IN: Duration = Duration::from_millis(250);

/// Poll interval while `wait_for` waits for the successor. UNIT: ms.
const THE_NAME_IS_ASKED_THIS_OFTEN: Duration = Duration::from_millis(25);

/// Claim the single-instance mutex; `false` when another instance already holds the name and this
/// process should exit.
///
/// CONTRACT: on `true` the guard is stored in `HELD` (not returned) so `let_go_early` can drop it
/// early for a hand-over. On `false` nothing is stored.
/// GOTCHA: a `CreateMutexW` failure still answers `true` via `claim`'s `Some(InstanceGuard { handle:
/// None })` — the app runs unguarded rather than refusing to start.
pub fn acquire() -> bool {
    let guard = claim(INSTANCE_MUTEX);

    if guard.is_none() {
        return false;
    }

    // GOTCHA: a poisoned lock still holds the slot; `into_inner` recovers it. Dropping the guard
    // here (or skipping the store) because a panic happened while unwinding elsewhere would release
    // the name while this process runs, letting a second copy stand beside it.
    let mut held = HELD.lock().unwrap_or_else(|poisoned| poisoned.into_inner());
    *held = guard;

    true
}

/// Release the single-instance name while this process keeps running, so a successor started by a
/// hand-over can claim it.
///
/// ORDER: called immediately before the successor is started
/// (`src/shell/tray/commands/toggles.rs::hand_over_to_the_successor`). WHY: a successor spawned
/// while this process still holds the name would exit as a second instance. The window matches
/// the one Windows has between closing and restarting a program.
/// CONTRACT: the only claim allowed afterwards is `acquire` on the hand-over failure path — a
/// successor that never stood took nothing, so this copy takes the name back instead of running
/// beside a name nobody holds.
pub(crate) fn let_go_early() {
    // Dropped now, not at process exit: `InstanceGuard::drop` closes the handle and closing the
    // last handle releases the name. GOTCHA: recover a poisoned lock the same way as `acquire`;
    // skipping the take would start a successor that finds the name held and exits.
    let mut held = HELD.lock().unwrap_or_else(|poisoned| poisoned.into_inner());
    let _ = held.take();
}

/// Wait up to `bound` for a hand-over's successor to take the app's name and hold it for
/// `A_SUCCESSOR_SETTLES_IN`; `true` when one did.
///
/// CONTRACT: an accepted start request is not a copy that stood — the Shell answers that it took
/// the request, and a task whose instance already runs starts nothing; holding the app's own mutex
/// name is what proves a copy got as far as being the app. A holder that releases the name before
/// settling is not a successor and the wait continues.
/// GOTCHA: at the deadline it answers `taken_at.is_some()`, so a holder still alive when `bound`
/// expires counts as success even if `settles_in` has not elapsed (a `bound` shorter than
/// `A_SUCCESSOR_SETTLES_IN` still reports success for a live holder).
pub(crate) fn wait_for_a_successor(bound: Duration) -> bool {
    wait_for(INSTANCE_MUTEX, bound, A_SUCCESSOR_SETTLES_IN)
}

fn wait_for(name: PCWSTR, bound: Duration, settles_in: Duration) -> bool {
    let deadline = Instant::now() + bound;
    let mut taken_at: Option<Instant> = None;

    loop {
        match (held(name), taken_at) {
            (true, None) => taken_at = Some(Instant::now()),
            (true, Some(since)) if since.elapsed() >= settles_in => return true,
            // A name taken then released before settling is a copy that did not stand; wait for
            // the next holder until the bound expires.
            (false, Some(_)) => taken_at = None,
            _ => {}
        }

        if Instant::now() >= deadline {
            return taken_at.is_some();
        }

        std::thread::sleep(THE_NAME_IS_ASKED_THIS_OFTEN);
    }
}

/// Whether some process currently holds the named mutex; probed with `OpenMutexW` without claiming
/// it.
fn held(name: PCWSTR) -> bool {
    // SAFETY: `OpenMutexW` opens a handle to an existing named mutex; `SYNCHRONIZATION_SYNCHRONIZE`
    // is minimal access and the returned handle is closed here. No holder => Err, not a handle.
    match unsafe { OpenMutexW(SYNCHRONIZATION_SYNCHRONIZE, false, name) } {
        Ok(handle) => {
            // SAFETY: handle returned by `OpenMutexW` above; only this scope owns it.
            unsafe {
                let _ = CloseHandle(handle);
            }
            true
        }
        Err(_) => false,
    }
}

/// Claim the named mutex. `None` when another process already holds the name; `Some(handle: None)`
/// when `CreateMutexW` fails (caller runs unguarded).
fn claim(name: PCWSTR) -> Option<InstanceGuard> {
    let handle = match unsafe { CreateMutexW(None, BOOL(0), name) } {
        Ok(handle) => handle,
        Err(error) => {
            eprintln!("Failed to create the single-instance mutex: {error}");
            // GOTCHA: creation failure still yields a guard (`handle: None`) so the app runs
            // unguarded rather than refusing to start.
            return Some(InstanceGuard { handle: None });
        }
    };

    // GOTCHA: `GetLastError` must be read immediately after `CreateMutexW`, before any other call
    // overwrites it; `ERROR_ALREADY_EXISTS` means another process created the name first.
    if unsafe { GetLastError() } == ERROR_ALREADY_EXISTS {
        unsafe {
            let _ = CloseHandle(handle);
        }
        return None;
    }

    Some(InstanceGuard {
        handle: Some(handle),
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::ffi::OsString;

    /// Per-test mutex name, so the checks never depend on whether a copy of the app is running on
    /// the machine (the real name cannot tell a test that).
    fn a_name_of_its_own(tag: &str) -> Vec<u16> {
        let name = format!(
            "Local\\rust-hover-preview-test-{tag}-{}",
            std::process::id()
        );
        OsString::from(name)
            .encode_wide()
            .chain(std::iter::once(0))
            .collect()
    }

    /// CONTRACT: a held name cannot be claimed twice; dropping the guard releases it and the next
    /// claim succeeds; the process-wide `acquire`/`let_go_early` pair answers honestly whatever the
    /// machine holds and `let_go_early` twice does not panic.
    #[test]
    fn a_name_is_taken_again_once_it_is_released() {
        let _folder = crate::config::config::ConfigFolderOfItsOwn::take();

        let name = a_name_of_its_own("hand-over");
        let first = claim(PCWSTR(name.as_ptr())).expect("a name nobody holds");
        assert!(
            claim(PCWSTR(name.as_ptr())).is_none(),
            "a name that is held is not taken a second time"
        );

        // Dropping the guard is the hand-over's early release before starting its successor.
        drop(first);
        drop(
            claim(PCWSTR(name.as_ptr()))
                .expect("a name given up early is one the copy begun right after it can take"),
        );

        // Process-wide entry point: honest about the name it holds, and releasing either way does
        // not panic.
        let _ = acquire();
        let_go_early();
        let_go_early();
    }

    /// CONTRACT: `wait_for` — an unheld name is not a successor, a held name is once settled, and a
    /// holder that gives the name up before `settles_in` is not one.
    #[test]
    fn a_successor_is_a_copy_that_holds_the_name() {
        let name = a_name_of_its_own("successor");

        assert!(
            !wait_for(
                PCWSTR(name.as_ptr()),
                Duration::from_millis(120),
                Duration::ZERO
            ),
            "a name nobody holds is a copy that never came"
        );

        let held = claim(PCWSTR(name.as_ptr())).expect("a name nobody holds");
        assert!(
            wait_for(
                PCWSTR(name.as_ptr()),
                Duration::from_millis(500),
                Duration::ZERO
            ),
            "a copy that took the name is one that stood"
        );

        // A copy that dies before settling is not a successor: the holder must still be there at
        // the end of `settles_in`.
        let dying = std::thread::spawn(move || {
            std::thread::sleep(Duration::from_millis(40));
            drop(held);
        });

        assert!(
            !wait_for(
                PCWSTR(name.as_ptr()),
                Duration::from_millis(600),
                Duration::from_millis(200)
            ),
            "a copy that gave the name up again is a copy that did not stand"
        );

        let _ = dying.join();
    }
}
