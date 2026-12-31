//! Taskbar stand-in tests: the borderless window the Shell draws a pin's taskbar button from, the
//! still a put-away pin's button holds (`PIN_PICTURE`), and the tick repair for a dead or
//! wrong-form stand-in.
//!
//! Asserted through the window (`pin_taskbar::pin_taskbar_window`, `keep_the_stand_in_up`,
//! `pin_taskbar_proc`): no frame around the picture, a taken handle remade, and `mirror_source`
//! refusing the square bubble and hidden windows.

use super::*;
use std::time::Duration;
use windows::core::w;
use windows::Win32::Foundation::{COLORREF, HWND, LPARAM, POINT, RECT, WPARAM};
use windows::Win32::Graphics::Dwm::DwmFlush;
use windows::Win32::Graphics::Gdi::{CreateSolidBrush, FillRect, GdiFlush, GetDC, ReleaseDC};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DestroyWindow, GetClientRect, GetForegroundWindow, GetWindow,
    GetWindowLongPtrW, GetWindowRect, IsIconic, IsWindow, IsWindowVisible, RegisterClassExW,
    SendMessageW, SetWindowPos, ShowWindow, GWL_EXSTYLE, GWL_STYLE, GW_HWNDPREV, HWND_TOPMOST,
    ICON_BIG, SC_RESTORE, SWP_NOACTIVATE, SW_MINIMIZE, SW_RESTORE, SW_SHOWNOACTIVATE, WA_ACTIVE,
    WA_INACTIVE, WINDOW_EX_STYLE, WM_ACTIVATE, WM_ACTIVATEAPP, WM_GETICON, WM_SETFOCUS, WM_SIZE,
    WM_SYSCOMMAND, WNDCLASSEXW, WS_CAPTION, WS_EX_APPWINDOW, WS_EX_LAYERED, WS_EX_TOOLWINDOW,
    WS_EX_TOPMOST, WS_MINIMIZEBOX, WS_POPUP, WS_SYSMENU,
};

/// Guard for the standing pin: holds the pin `take_pin_for_a_test` removed and puts it back on
/// drop (`stand_pin`, panic-safe), so a failing assertion cannot leave a pin up for the next test
/// (`src/ui/preview_window/pin_window.rs::stand_pin`).
struct PutBack(Option<PinnedPreview>);

impl Drop for PutBack {
    fn drop(&mut self) {
        stand_pin(self.0.take());
    }
}

/// Guard for `PREVIEW_HWND`: drop restores the handle the test found (panic-safe), so a stale
/// preview handle can never reach the next test's `player_insert_after`/paint roads.
struct PreviewHwndPutBack(isize);

impl PreviewHwndPutBack {
    fn take() -> Self {
        Self(PREVIEW_HWND.load(Ordering::SeqCst))
    }
}

impl Drop for PreviewHwndPutBack {
    fn drop(&mut self) {
        PREVIEW_HWND.store(self.0, Ordering::SeqCst);
    }
}

/// Guard for `CONFIG.pin_always_on_top`: drop restores the setting the test found (panic-safe).
struct PinAlwaysOnTopPutBack(bool);

impl PinAlwaysOnTopPutBack {
    fn take() -> Self {
        Self(pin_always_on_top())
    }
}

impl Drop for PinAlwaysOnTopPutBack {
    fn drop(&mut self) {
        if let Ok(mut config) = CONFIG.lock() {
            config.pin_always_on_top = self.0;
        }
    }
}

/// Guard for the app's taskbar stand-in: drop closes it (`forget_the_stand_in`), panic-safe, so a
/// stand-in this test made is not left for the next one.
struct ForgetTheStandInGuard;

impl Drop for ForgetTheStandInGuard {
    fn drop(&mut self) {
        forget_the_stand_in();
    }
}

/// Guard for the pin bubble: drop hides it (`hide_pin_bubble`), panic-safe.
struct HidePinBubbleGuard;

impl Drop for HidePinBubbleGuard {
    fn drop(&mut self) {
        hide_pin_bubble();
    }
}

/// Guard for `REAL_PIN_HWND` (`pin_real_window::stand_real_pin_window_for_a_test`): drop restores
/// the handle the test found (panic-safe), so a destroyed pin window can never be left as a stale
/// `Some(hwnd)` for `pin_chrome_occluded` (`bf3-d` #10-#13).
struct RealPinWindowPutBack(Option<HWND>);

impl RealPinWindowPutBack {
    fn take() -> Self {
        Self(pin_real_window::real_pin_window())
    }
}

impl Drop for RealPinWindowPutBack {
    fn drop(&mut self) {
        pin_real_window::stand_real_pin_window_for_a_test(self.0);
    }
}

/// Guard for `PIN_IS_ITS_OWN_WINDOW`: drop restores the flag the test found (panic-safe).
struct PinIsItsOwnWindowPutBack(bool);

impl PinIsItsOwnWindowPutBack {
    fn take() -> Self {
        Self(pin_is_its_own_window())
    }
}

impl Drop for PinIsItsOwnWindowPutBack {
    fn drop(&mut self) {
        pin_stands_in_its_own_window(self.0);
    }
}

/// Guard for a window this test made: drop destroys it, panic-safe, so no suite window outlives
/// the test (`src/ui/preview_window/tests.rs::a_window_of_the_suite_outlived_its_test`).
struct DestroyWindowOnDrop(HWND);

impl Drop for DestroyWindowOnDrop {
    fn drop(&mut self) {
        // SAFETY: the handle is a window this test created and owns.
        unsafe {
            let _ = DestroyWindow(self.0);
        }
    }
}

/// Register `PIN_TASKBAR_CLASS` with `pin_taskbar_proc` once per run.
///
/// XREF: production registration is `src/ui/preview_window/event_loop.rs::run_preview_window`;
/// same class name and proc, so `pin_taskbar_window` creates the app's own stand-in.
fn register_the_stand_in_class() {
    static REGISTERED: std::sync::Once = std::sync::Once::new();
    REGISTERED.call_once(|| {
        // SAFETY: process-local class registered once, with the proc the app's stand-in uses
        // (`pin_taskbar_proc`) and this module's own `hinstance`.
        unsafe {
            let hinstance = GetModuleHandleW(None).expect("the module's own handle");
            let class = WNDCLASSEXW {
                cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
                lpfnWndProc: Some(pin_taskbar_proc),
                hInstance: hinstance.into(),
                lpszClassName: PIN_TASKBAR_CLASS,
                ..Default::default()
            };
            RegisterClassExW(&class);
        }
    });
}

/// The app's stand-in handle (`pin_taskbar::pin_taskbar_window`), creating it if absent.
fn the_stand_in() -> HWND {
    register_the_stand_in_class();
    // SAFETY: class registered above; returns this app's own stand-in created on this thread.
    unsafe { pin_taskbar_window().expect("the stand-in the app holds") }
}

/// Release the app's stand-in (`pin_taskbar::close_pin_taskbar`), so the next ask creates a fresh
/// one.
fn forget_the_stand_in() {
    // SAFETY: `close_pin_taskbar` destroys only this app's own stand-in and clears its slot/mirror/
    // picture/toolbar.
    unsafe { close_pin_taskbar() };
}

/// Measured frame `(width, height)` = window rect minus client rect.
/// UNIT: pixels; what a taskbar hover draws around the mirrored picture (never read off the style).
unsafe fn the_frame_around(hwnd: HWND) -> (i32, i32) {
    let mut window = RECT::default();
    let mut client = RECT::default();
    let _ = GetWindowRect(hwnd, &mut window);
    let _ = GetClientRect(hwnd, &mut client);
    (
        (window.right - window.left) - (client.right - client.left),
        (window.bottom - window.top) - (client.bottom - client.top),
    )
}

/// Regression test: the stand-in is a borderless popup, so the Shell's hover of it draws no title
/// bar over the pin.
///
/// GOTCHA: the Shell draws a window's hover frame and all (`pin_taskbar::stand_in_style`);
/// `WS_EX_APPWINDOW` must stay set and the popup must still minimize (the put-away form).
#[test]
fn the_stand_in_wears_no_frame_over_the_picture() {
    let _room = the_room_to_itself();

    // Fresh window: the frame and styles measured are those the window is created with, not one a
    // previous test left in the slot.
    forget_the_stand_in();
    let hwnd = the_stand_in();

    // SAFETY: the handle is this app's own stand-in; `the_frame_around` only measures it.
    let frame = unsafe { the_frame_around(hwnd) };
    assert_eq!(
        frame,
        (0, 0),
        "the stand-in is a borderless popup: a hover drawn as the window would be a picture with a \
         title bar and a border around it"
    );

    // `WS_EX_APPWINDOW` survives the borderless popup change: it is what gives the window a taskbar
    // button (`pin_taskbar::stand_in_style`).
    let ex_style = unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) };
    assert_ne!(
        ex_style & WS_EX_APPWINDOW.0 as isize,
        0,
        "and the window is still one the Shell gives a taskbar button to"
    );

    // Put-away form: a borderless popup still minimizes (`show_pin_taskbar` asks `minimized_form`,
    // `SW_MINIMIZE` when visible); refusing to go iconic would leave the button over a put-away
    // pin.
    unsafe {
        let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(hwnd, SW_MINIMIZE);
    }
    assert!(
        unsafe { IsIconic(hwnd).as_bool() },
        "the stand-in goes down to the taskbar the way the Shell's own button expects"
    );

    forget_the_stand_in();
}

/// Regression test: a stand-in destroyed behind the app's back is remade on the next tick, in the
/// form the pin asks for.
///
/// The handle slot used to be cleared only by the app's own close, so a Shell-taken window left the
/// run with no taskbar button until restart. `keep_the_stand_in_up` calls `show_pin_taskbar`, whose
/// `pin_taskbar_window` recreates a dead handle.
#[test]
fn a_button_the_shell_has_taken_away_comes_back_on_the_tick() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let before = pin_always_on_top();

    // An on-screen stand-in pin (the stand-in wears the button under either `Always On Top`
    // setting); its window is then destroyed behind the app's back.
    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    PIN_BUBBLE_HWND.store(0, Ordering::SeqCst);

    forget_the_stand_in();
    let gone = the_stand_in();
    // SAFETY: this app's own stand-in, destroyed behind its back the way a Shell restart takes one.
    unsafe {
        DestroyWindow(gone).expect("the stand-in let go of");
    }

    keep_the_stand_in_up();

    let back = showing_taskbar_window().expect("the button the pin asks for");
    assert!(
        unsafe { IsWindow(back).as_bool() },
        "the tick makes a stand-in of its own rather than holding a handle to a window that is gone"
    );
    assert!(
        !unsafe { IsIconic(back).as_bool() },
        "and it is the form a pin on the screen wants: up and mirroring, because a minimized window          is one the Shell is not composing a hover from"
    );

    // Same pin collapsed into the taskbar: `show_pin_taskbar` asks `minimized_form`
    // (`SW_SHOWMINNOACTIVE` on the fresh, never-visible window) and forces the app's own still
    // (`the_buttons_still_is_the_apps_own`).
    if let Some(mut pin) = take_pin_for_a_test() {
        pin.collapsed = true;
        stand_pin(Some(pin));
    }
    forget_the_stand_in();
    let gone = the_stand_in();
    // SAFETY: same stand-in, destroyed behind the app's back again.
    unsafe {
        DestroyWindow(gone).expect("the stand-in let go of");
    }

    keep_the_stand_in_up();

    let back = showing_taskbar_window().expect("the button a put-away pin asks for");
    assert!(
        unsafe { IsIconic(back).as_bool() },
        "a pin put away into the taskbar wears the minimized form, which is the frozen frame"
    );

    // A pin put away into the *bubble* owes no taskbar button (`pin_taskbar::a_button_is_owed`
    // returns false while `showing_bubble_window()` is `Some`), so the tick makes none.
    //
    // Bubble stand-in: a suite window (layered alpha 0) shown unactivated; `showing_bubble_window`
    // reads only `IsWindowVisible`, and nothing here reads the desk (`a_window_of_the_suite`).
    let bubble = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (0, 0, 120, 120),
        )
    };
    PIN_BUBBLE_HWND.store(bubble.0 as isize, Ordering::SeqCst);
    forget_the_stand_in();
    keep_the_stand_in_up();
    assert!(
        showing_taskbar_window().is_none(),
        "a pin put away into its bubble wears the bubble and no taskbar button"
    );

    // SAFETY: the bubble window is this test's own; the stand-in is this app's own.
    unsafe {
        put_away_a_window_of_the_suite(bubble);
    }
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    forget_the_stand_in();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    stand_pin(previous_pin);
}

/// Regression test: `pin_taskbar_window` remakes a stored handle that is no longer a window.
///
/// The slot used to be cleared only by the app's own close, so a Shell-taken window left every
/// showing road with nothing: no taskbar button and no hover until restart.
#[test]
fn a_stand_in_the_shell_has_taken_is_made_again() {
    let _room = the_room_to_itself();

    let first = the_stand_in();

    // SAFETY: this app's own stand-in, destroyed behind its back; the slot keeps the dead handle,
    // which is the state the next ask must survive.
    unsafe {
        DestroyWindow(first).expect("the stand-in let go of");
    }
    assert!(
        !unsafe { IsWindow(first).as_bool() },
        "the window the app holds has gone"
    );

    let second = the_stand_in();
    assert!(
        unsafe { IsWindow(second).as_bool() },
        "and the next ask makes a window of its own rather than handing back the one that has gone"
    );
    assert_eq!(
        unsafe { the_frame_around(second) },
        (0, 0),
        "which is a stand-in like any other, down to what a hover shows of it"
    );

    forget_the_stand_in();
}

/// Regression test: `mirror_source` never picks the square bubble HWND, collapsed or up.
///
/// Test name is legacy: the bubble is never a picture source. While the pin is collapsed into a
/// showing bubble `mirror_source` refuses every source (`None`): the bubble is square/menu-tall and
/// would overwrite the pin's aspect and stored still (`pin_taskbar_mirror::mirror_source`). An up
/// pin's source is never the bubble either.
#[test]
fn the_picture_of_a_pin_put_away_into_a_bubble_is_the_bubble() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // Bubble on the screen, stood in by a suite window: `showing_bubble_window` reads
    // `IsWindowVisible`, which a layered alpha-0 window answers yes; nothing here reads the desk
    // (`a_window_of_the_suite`).
    let bubble = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (0, 0, 120, 120),
        )
    };
    PIN_BUBBLE_HWND.store(bubble.0 as isize, Ordering::SeqCst);

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }

    assert_eq!(
        mirror_source(Some(MediaType::Video)),
        None,
        "a pin collapsed into a bubble must never select the bubble HWND as its mirror source"
    );

    // An up pin is never pictured by the bubble: `mirror_source` does not answer `Some(bubble)`
    // (with `VIDEO_HWND` unset the Video kind answers `None`).
    if let Some(mut pin) = take_pin_for_a_test() {
        pin.collapsed = false;
        stand_pin(Some(pin));
    }
    assert_ne!(
        mirror_source(Some(MediaType::Video)),
        Some(bubble),
        "a pin that is up is not pictured by a bubble"
    );

    // SAFETY: the bubble window is this test's own and the stand-in is this app's own; app handles
    // are restored below.
    unsafe {
        put_away_a_window_of_the_suite(bubble);
    }
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Regression test: a taskbar-button restore keeps the pin's stored box.
///
/// `pin_taskbar::pin_taskbar_proc` `SC_RESTORE` queues `PinCommand::Restore` without hiding the
/// stand-in first: `restore_pin` reads `pin_taskbar_is_showing()` as `from_taskbar` (ORDER in
/// `handle_taskbar_restore`). Hiding first read `from_taskbar = false`, taking the bubble-restore
/// placement road instead of keeping the stored box (visible only with `Always On Top` on, the old
/// early take-down's gate).
#[test]
fn a_pin_restored_from_its_button_goes_back_where_it_stood() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let before = pin_always_on_top();
    let stand_in = the_stand_in();

    // Put-away pin at the box the user left it at; stand-in shown un-minimized
    // (`pin_taskbar_is_showing` asks only `IsWindowVisible`).
    let left_at = (100, 80, 420, 320);
    let mut pin = overlay_pin(left_at, PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    // SAFETY: the stand-in is this app's own; only shown, the state a button click finds it in.
    unsafe {
        let _ = ShowWindow(stand_in, SW_SHOWNOACTIVATE);
    }

    // The click: Shell-style `SC_RESTORE` to the stand-in; `pin_taskbar_proc` asks the pin for it.
    // SAFETY: a message to this app's own window with the numbers the Shell sends.
    unsafe {
        SendMessageW(
            stand_in,
            WM_SYSCOMMAND,
            WPARAM(SC_RESTORE as usize),
            LPARAM(0),
        );
    }
    assert!(
        pin_taskbar_is_showing(),
        "the click leaves the stand-in standing: the pin's own restore is what takes it down, and          what it reads the place to come back to from is whether there is one"
    );

    restore_pin(&a_restored_window(), PinRestore::Pressed);

    let restored =
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.collapsed, pin.content)));
    assert_eq!(
        restored,
        Some((false, left_at)),
        "a pin restored from the taskbar comes back where it stood, and a place taken from the \
         pointer on the taskbar would be a different one"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    forget_the_stand_in();
    stand_pin(previous_pin);
}

/// Regression test: a second minimize after a taskbar-button restore still puts the pin away.
///
/// `pin_taskbar_mirror::keep_the_pin_for_the_taskbar` shows the iconic stand-in
/// (`show_pin_taskbar_mirroring`) to take the picture; Windows sends `WM_QUERYOPEN` for that app's
/// own show, which used to be answered as the button's restore and queued a restore behind the
/// collapse. `pin_taskbar::ASKING_THE_STAND_IN_UP` marks the app's own show in `ask_the_stand_in`;
/// `pin_taskbar_proc` answers 1 while set.
#[test]
fn a_pin_minimized_again_after_a_button_restore_goes_away_again() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let before = pin_always_on_top();

    let left_at = (100, 80, 420, 320);
    let mut pin = overlay_pin(left_at, PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }

    forget_the_stand_in();
    register_the_stand_in_class();
    let _ = take_pin_command();

    // First minimize: collapse to the taskbar leaves the stand-in iconic.
    collapse_pin_to(PinMinimizeTo::Taskbar);
    let stand_in = showing_taskbar_window().expect("the button the first minimize leaves");
    assert!(
        unsafe { IsIconic(stand_in).as_bool() },
        "the first minimize puts the button down in the form a hover holds the frozen frame in"
    );

    // Click on that button: Shell `SC_RESTORE` reaches `pin_taskbar_proc` and queues the restore.
    // SAFETY: a message to this app's own window with the numbers the Shell sends.
    unsafe {
        SendMessageW(
            stand_in,
            WM_SYSCOMMAND,
            WPARAM(SC_RESTORE as usize),
            LPARAM(0),
        );
    }
    assert!(
        matches!(take_pin_command(), Some(PinCommand::Restore)),
        "the click on the button is the pin's own restore"
    );
    restore_pin(&a_restored_window(), PinRestore::Pressed);
    assert!(!pin_is_collapsed(), "the button brings the pin back");
    assert_eq!(
        take_pin_command(),
        None,
        "and the restore the click asked for is the last thing left in hand"
    );

    // The next minimize: the stand-in's show for the picture leaves no restore behind; the pin
    // stays put away and the stand-in goes back down.
    collapse_pin_to(PinMinimizeTo::Taskbar);
    assert_eq!(
        take_pin_command(),
        None,
        "the picture taken for the hover is not a reason to bring the pin back"
    );
    assert!(
        pin_is_collapsed(),
        "the second minimize puts the pin away rather than leaving it on the screen"
    );
    let stand_in = showing_taskbar_window().expect("the button the second minimize owes");
    assert!(
        unsafe { IsIconic(stand_in).as_bool() },
        "and the button goes down with it, in the form a hover holds the frozen frame in"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    forget_the_stand_in();
    stand_pin(previous_pin);
}

/// Regression test: an activation of a put-away (collapsed) stand-in is not a button click.
///
/// Taking the pin's window off screen makes Windows activate the stand-in clicked a moment before;
/// `pin_taskbar_proc` `WM_ACTIVATE` acts only on `WA_ACTIVE` while `!pin_is_collapsed()`. Reading
/// it as a click restored the pin right behind the collapse.
#[test]
fn a_put_away_stand_in_is_not_brought_back_by_an_activation() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let before = pin_always_on_top();

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    forget_the_stand_in();
    let _ = take_pin_command();

    // The minimize: the pin goes into the taskbar and the stand-in goes down iconic with it.
    collapse_pin_to(PinMinimizeTo::Taskbar);
    let stand_in = showing_taskbar_window().expect("the button the minimize leaves");
    let _ = take_pin_command();

    // What Windows sends that window as the pin's window leaves the screen: `WM_ACTIVATE` with
    // `WA_ACTIVE`, not a click.
    // SAFETY: a message to this app's own window with the numbers the Shell sends.
    unsafe {
        SendMessageW(stand_in, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0));
    }

    assert_eq!(
        take_pin_command(),
        None,
        "an activation of a stand-in whose pin is put away is not a click on its button, and the \
         pin it would bring back is the one the collapse has just put away"
    );
    assert!(
        pin_is_collapsed(),
        "and the pin is left where the minimize put it"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    forget_the_stand_in();
    stand_pin(previous_pin);
}

/// Whether `above` is over `below` in the live z-order (walks `GW_HWNDPREV` from `below`).
///
/// SAFETY: both handles are this test's or this app's own windows; read-only.
unsafe fn stands_over(above: HWND, below: HWND) -> bool {
    let mut walk = GetWindow(below, GW_HWNDPREV);
    while let Ok(window) = walk {
        if window == above {
            return true;
        }
        if window.is_invalid() {
            break;
        }
        walk = GetWindow(window, GW_HWNDPREV);
    }

    false
}

/// Regression test: a click on the film host's taskbar button puts the caret in the pin and leaves
/// the foreground on the host.
///
/// The host is the pair's Shell-listed window and wears the button under either `Always On Top`
/// setting (`pin_film_host::the_button_follows_the_setting`); a click on it delivers `WM_ACTIVATE`
/// (and `WM_SETFOCUS`) to the enabled host. `pin_film_host::answer_an_activation_of_the_host`
/// answers with `pin_model::pin_take_the_caret`: `SetFocusable(true)` + `SetFocus`, never
/// `SetForegroundWindow` — taking the foreground off the host would leave the Shell unable to
/// minimize it on the next click. `WM_SETFOCUS` is answered too (the caret must not stay on the
/// host); other windows, `WA_INACTIVE` and a non-host handle ask nothing.
///
/// The ask is read back through `RecordedPinWindow` (the `PinWindow` seam); the entry point is then
/// the real host proc, measured with `GetFocus`, `GetForegroundWindow` and `pin_holds_a_keyboard`.
#[test]
fn a_host_activation_hands_the_keyboard_to_the_pin() {
    let _room = the_room_to_itself();

    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let app_window = WS_EX_APPWINDOW.0 as isize;

    // The host wears the pair's button (`the_button_follows_the_setting`), is enabled (a disabled
    // window can be neither activated nor minimized — the bug), and passes presses on via its hit
    // test (`pin_film_host::answer_a_host`).
    assert_ne!(
        unsafe { GetWindowLongPtrW(host, GWL_EXSTYLE) } & app_window,
        0,
        "the host is the window the Shell lists for the pair, so the taskbar button is its own"
    );
    assert!(
        unsafe { IsWindowEnabled(host).as_bool() },
        "and it is enabled: a disabled window is one the Shell can neither activate nor minimize, \
         which is the bug a click on its button had"
    );

    // What the host's answer asks of the pin through the seam: focusable + caret, and not the
    // foreground (it stays on the host whose button was pressed).
    let recorder = RecordedPinWindow::new(film.pin_hwnd.0 as isize);
    assert!(
        unsafe {
            pin_film_host::answer_an_activation_of_the_host(
                host,
                WM_ACTIVATE,
                WPARAM(WA_ACTIVE as usize),
                &recorder,
            )
        }
        .is_some(),
        "an activation of the pin's host is answered"
    );
    assert_eq!(
        recorder.calls(),
        vec![
            PinWindowCall::SetFocusable { focusable: true },
            PinWindowCall::SetFocus,
        ],
        "the caret only: the press's own first and last asks, and the foreground left where the \
         Shell put it"
    );
    assert_eq!(
        recorder.handed_the_keyboard_to(),
        Vec::<isize>::new(),
        "so no `SetForegroundWindow` is asked for a window whose button the user pressed"
    );

    // `WM_SETFOCUS` brace: same caret-only answer; an activation that is not one asks nothing.
    let recorder = RecordedPinWindow::new(film.pin_hwnd.0 as isize);
    assert!(
        unsafe {
            pin_film_host::answer_an_activation_of_the_host(host, WM_SETFOCUS, WPARAM(0), &recorder)
        }
        .is_some(),
        "a focus that lands on the host is answered for the pin as well"
    );
    assert_eq!(
        recorder.calls(),
        vec![
            PinWindowCall::SetFocusable { focusable: true },
            PinWindowCall::SetFocus,
        ],
        "so the caret does not stay on the host, and the foreground is not asked for either"
    );

    let recorder = RecordedPinWindow::new(film.pin_hwnd.0 as isize);
    assert!(
        unsafe {
            pin_film_host::answer_an_activation_of_the_host(
                host,
                WM_ACTIVATE,
                WPARAM(WA_INACTIVE as usize),
                &recorder,
            )
        }
        .is_none(),
        "the host being deactivated is not a request for the pin"
    );
    assert!(
        recorder.calls().is_empty(),
        "and it asks nothing of the window it is told about"
    );

    // Only the pin's own host (`film_host() == Some(hwnd)`): a hover's host is the same class and
    // proc and nobody's button (`pin_film_host::answer_a_host`).
    let recorder = RecordedPinWindow::new(film.pin_hwnd.0 as isize);
    assert!(
        unsafe {
            pin_film_host::answer_an_activation_of_the_host(
                HWND(0x3000 as *mut _),
                WM_ACTIVATE,
                WPARAM(WA_ACTIVE as usize),
                &recorder,
            )
        }
        .is_none(),
        "an activation of a window that is not the pin's host is the hover road's, and asks no pin"
    );
    assert!(recorder.calls().is_empty());

    // Real entry point: `WM_ACTIVATE` through the host proc; the keyboard is measured where Windows
    // put it (the pin's own window of this test's).
    let _ = take_pin_command();
    unsafe {
        SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0));
    }
    assert_eq!(
        unsafe { GetFocus() },
        film.pin_hwnd,
        "a click on the host's button leaves the caret in the pin"
    );
    assert_ne!(
        unsafe { GetForegroundWindow() },
        film.pin_hwnd,
        "and the pin's own window is not made the foreground: a click on the pair's button has to \
         leave it on the window the button belongs to, or the next click cannot minimize it"
    );
    assert!(
        pin_holds_a_keyboard(),
        "and the pin holds the claim a press gives it, so its own keys are answered"
    );

    // `Always On Top` keeps the pair's button on the host (`the_button_follows_the_setting`): the
    // setting changes the band only. Host shown first: `the_button_follows_the_screen` gives the
    // button to the chrome while the host is hidden.
    unsafe { pin_film_host::set_the_pin_film_host_visible(true) };
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    // SAFETY: the pair is this test's own; the road only re-reads the setting.
    unsafe { pin_film_host::the_button_follows_the_setting() };
    assert_ne!(
        unsafe { GetWindowLongPtrW(host, GWL_EXSTYLE) } & app_window,
        0,
        "with `Always On Top` on the host keeps the pair's taskbar button"
    );
    assert_eq!(
        unsafe { GetWindowLongPtrW(film.pin_hwnd, GWL_EXSTYLE) } & app_window,
        0,
        "and the pin the host owns stays clear of the app-window bit, because its owner carries the button"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// Regression test: a pin restored from its taskbar button comes back above the windows opened over
/// it while it was down.
///
/// `show_pinned_window` places with `band_place()`: `HWND_NOTOPMOST` is a place, not a raise, and a
/// hidden window sits at the bottom of the z-order. Its `!on_the_screen` branch raises it
/// (`HWND_TOP` for a preview-window pin; an own-window pin takes the topmost band and gives it
/// back). User report: "should show up over/on top of all the other windows, this used the last
/// state instead".
///
/// GOTCHA: the stand-in pin window must be layered (`WS_EX_LAYERED`, as the app's preview window
/// is — `src/ui/preview_window/event_loop.rs::run_preview_window`): `show_pinned_window` paints
/// through `UpdateLayeredWindow`, which fails on a non-layered window, so the paint-failure guard
/// returns before the raise (`src/ui/preview_window/pin_lifecycle.rs::show_pinned_window`).
///
/// Every global written here (`PREVIEW_HWND`, `CONFIG.pin_always_on_top`, the pin, the windows,
/// the stand-in) is restored by a `Drop` guard, so a failing assertion cannot leak into the next
/// tests (`bf3-d` #9).
#[test]
fn a_pin_the_button_brings_back_comes_back_in_front_of_the_windows_it_left_behind() {
    let _room = the_room_to_itself();

    let _pin_put_back = PutBack(take_pin_for_a_test());
    let _stand_in_put_back = ForgetTheStandInGuard;
    let _always_on_top_put_back = PinAlwaysOnTopPutBack::take();
    let _preview_put_back = PreviewHwndPutBack::take();

    register_the_stand_in_class();
    forget_the_stand_in();
    let _ = take_pin_command();

    // Pin window and the window in front of it, both off every display (`TASKBAR_OFFSCREEN`); made
    // in that order so `in_front` starts above the pin. The pin window carries `WS_EX_LAYERED`
    // like the app's preview window, so `UpdateLayeredWindow` in `render_pinned_preview_at`
    // succeeds and `show_pinned_window` reaches its raise.
    let pin_hwnd = unsafe {
        CreateWindowExW(
            WS_EX_LAYERED,
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            TASKBAR_OFFSCREEN,
            TASKBAR_OFFSCREEN,
            320,
            240,
            None,
            None,
            None,
            None,
        )
        .expect("a window for the pin")
    };
    let _pin_window_put_back = DestroyWindowOnDrop(pin_hwnd);
    PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
    let in_front = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            TASKBAR_OFFSCREEN,
            TASKBAR_OFFSCREEN,
            320,
            240,
            None,
            None,
            None,
            None,
        )
        .expect("a window in front of the pin")
    };
    let _in_front_put_back = DestroyWindowOnDrop(in_front);
    // SAFETY: both windows are this test's own; shown unactivated — an offscreen window is still
    // one the Shell lists, which is what the z-order below reads.
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(in_front, SW_SHOWNOACTIVATE);
    }
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "the window this test opened after the pin's is the one in front of it"
    );

    // The setting the user's report is under: `Always On Top` off.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    let mut pin = overlay_pin(
        (
            TASKBAR_OFFSCREEN,
            TASKBAR_OFFSCREEN,
            TASKBAR_OFFSCREEN + 320,
            TASKBAR_OFFSCREEN + 240,
        ),
        PinChrome::always(),
    );
    pin.collapsed = false;
    stand_pin(Some(pin));

    // The minimize: the pin goes into the taskbar and its own window leaves the screen.
    collapse_pin_to(PinMinimizeTo::Taskbar);
    let stand_in = showing_taskbar_window().expect("the button the minimize leaves");
    assert!(
        !unsafe { IsWindowVisible(pin_hwnd).as_bool() },
        "the pin's own window comes off the screen with the pin, and a window that is not on the \
         screen is one the Shell has no place in the z-order for"
    );

    // The button click: Shell `SC_RESTORE` reaches the stand-in; `pin_taskbar_proc` ->
    // `handle_taskbar_restore` asks the pin for the restore.
    // SAFETY: a message to this app's own window with the numbers the Shell sends.
    unsafe {
        SendMessageW(
            stand_in,
            WM_SYSCOMMAND,
            WPARAM(SC_RESTORE as usize),
            LPARAM(0),
        );
    }
    assert!(
        matches!(take_pin_command(), Some(PinCommand::Restore)),
        "the click on the button is the pin's own restore"
    );
    restore_pin(&a_restored_window(), PinRestore::Pressed);

    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "a pin the button brought back is put above the windows the user had in front of it: what \
         `HWND_NOTOPMOST` does for a window that is already ordinary is nothing at all, so the pin \
         would be shown back into the place it went down in rather than over the other windows"
    );

    // The `Drop` guards above destroy both windows and restore `PREVIEW_HWND`, the setting, the
    // stand-in and the pin, in that order, even if an assertion above fails.
}

/// Regression test: the tick raises a stand-in the Shell left iconic under an on-screen pin.
///
/// `keep_the_stand_in_up` calls `show_pin_taskbar` when the stand-in's iconic state disagrees with
/// `pin_is_collapsed()`. Showing an iconic window sends `WM_QUERYOPEN`; answered as the button's
/// gesture it stayed iconic, with the pin's window raised on every tick. `ASKING_THE_STAND_IN_UP`
/// marks the app's own show.
#[test]
fn a_stand_in_left_iconic_under_a_pin_on_the_screen_comes_back_up_on_the_tick() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let before = pin_always_on_top();

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    forget_the_stand_in();
    let stand_in = the_stand_in();
    // SAFETY: this test's own stand-in, shown unactivated and then minimized the way the Shell
    // minimizes a button.
    unsafe {
        let _ = ShowWindow(stand_in, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(stand_in, SW_MINIMIZE);
    }
    assert!(unsafe { IsIconic(stand_in).as_bool() });
    let _ = take_pin_command();

    keep_the_stand_in_up();

    assert!(
        !unsafe { IsIconic(stand_in).as_bool() },
        "the tick puts a button a pin on the screen wears back up, which it cannot do while the \
         window's own question is answered as the user's click"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and a pin that is already on the screen holds nothing for the button to ask of it"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    forget_the_stand_in();
    stand_pin(previous_pin);
}

/// Regression test: a stand-in left behind by a pin that is gone goes down on the tick, leaving the
/// same state as a close that never had one.
///
/// `end_pin(Reason::Hung, ...)` returns `PinHide::OnItsOwnThread` (the watchdog road; nothing is
/// hidden on this thread), so a visible stand-in survives the end. `keep_the_stand_in_up` destroys
/// it when `!a_button_is_owed()` (`pin_taskbar::a_button_is_owed`).
#[test]
fn a_stand_in_left_for_a_pin_that_is_gone_leaves_what_a_close_without_one_leaves() {
    let _room = the_room_to_itself();

    // State a close leaves, with or without a stand-in:
    // `(pinned(), showing_taskbar_window().is_some())`.
    fn what_a_close_leaves(a_stand_in_is_up: bool) -> (bool, bool) {
        let previous_pin = take_pin_for_a_test();
        forget_the_stand_in();
        stand_pin(Some(overlay_pin((100, 80, 420, 320), PinChrome::always())));

        if a_stand_in_is_up {
            let stand_in = the_stand_in();
            // SAFETY: this app's own stand-in; only asked to be up.
            unsafe {
                let _ = ShowWindow(stand_in, SW_SHOWNOACTIVATE);
            }
            assert!(
                showing_taskbar_window().is_some(),
                "the stand-in is up before the pin goes"
            );
        }

        // `Reason::Hung`: watchdog end, not the loop's own; no pin window is hidden here, so a
        // visible stand-in stays standing until `keep_the_stand_in_up`.
        let _ = end_pin(Reason::Hung, &Win32PinWindow);

        keep_the_stand_in_up();

        let left = (pinned(), showing_taskbar_window().is_some());
        forget_the_stand_in();
        stand_pin(previous_pin);
        left
    }

    let with_no_stand_in = what_a_close_leaves(false);
    let with_a_stand_in = what_a_close_leaves(true);

    assert_eq!(
        with_a_stand_in, with_no_stand_in,
        "a stand-in left by a pin that is gone leaves what a pin that wore none leaves"
    );
    assert_eq!(
        with_a_stand_in,
        (false, false),
        "which is no pin up and no window of ours for the Shell to list"
    );
}

/// Client-area `(width, height)` of `hwnd` (`GetClientRect`) — the box the Shell draws a hover's
/// picture in.
///
/// SAFETY: `hwnd` is this app's or the test's own window; read-only.
unsafe fn the_client_box(hwnd: HWND) -> (i32, i32) {
    let mut client = RECT::default();
    let _ = GetClientRect(hwnd, &mut client);
    (client.right - client.left, client.bottom - client.top)
}

/// Regression test: a put-away pin keeps its collapse-time mirror box and is never pictured by a
/// window that is not on the screen.
///
/// `sync_pin_mirror` leaves the mirror, registration and box untouched when `mirror_source` answers
/// `None`, and `mirror_source` refuses every source while a bubble shows and skips hidden windows
/// (`on_the_screen`). Settling against a hidden player re-registered the mirror and re-sized the
/// stand-in to the wrong box, dropping the collapse's registration; the hover then showed the
/// stand-in's own (never painted) rows.
#[test]
fn a_pin_put_away_keeps_the_picture_its_collapse_took() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_video = VIDEO_HWND.load(Ordering::SeqCst);

    register_the_stand_in_class();

    // Bubble at the circle's own client size (44x44): `showing_bubble_window` reads
    // `IsWindowVisible`, which a layered alpha-0 suite window answers yes; no desk read
    // (`a_window_of_the_suite`).
    //
    // While this bubble shows, `mirror_source` refuses every source (`None`).
    let bubble = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (0, 0, 44, 44),
        )
    };
    PIN_BUBBLE_HWND.store(bubble.0 as isize, Ordering::SeqCst);
    let bubble_box = unsafe { the_client_box(bubble) };

    // Stand-in for the player window (mpv's, for the user's setting): shown for the up pin so the
    // stand-in takes its real box, hidden at the collapse (the pin's own windows while it is a
    // bubble).
    let player = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            0,
            0,
            320,
            240,
            None,
            None,
            None,
            None,
        )
        .expect("a player's window")
    };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);

    // Show the player first so `sync_pin_mirror` sizes the stand-in to its 320x240 (4:3) client
    // box.
    unsafe {
        let _ = ShowWindow(player, SW_SHOWNOACTIVATE);
    }
    let player_box = unsafe { the_client_box(player) };

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    forget_the_stand_in();
    let stand_in = the_stand_in();
    unsafe {
        let _ = ShowWindow(stand_in, SW_SHOWNOACTIVATE);
    }

    sync_pin_mirror(Some(MediaType::Video));
    assert_eq!(
        unsafe { the_client_box(stand_in) },
        player_box,
        "while the pin is up, the stand-in matches the preview's real aspect"
    );

    // Hand-rolled bubble collapse: hide the player while the bubble (`PIN_BUBBLE_HWND`) stays
    // visible.
    unsafe {
        let _ = ShowWindow(player, SW_HIDE);
    }
    if let Some(mut pin) = take_pin_for_a_test() {
        pin.collapsed = true;
        stand_pin(Some(pin));
    }

    // Even with the bubble visible, `mirror_source` refuses every source (never the square bubble).
    assert_eq!(mirror_source(Some(MediaType::Video)), None);
    sync_pin_mirror(Some(MediaType::Video));
    assert_eq!(
        unsafe { the_client_box(stand_in) },
        player_box,
        "stand-in keeps the preview's box and never adopts the square bubble's box"
    );
    assert_ne!(player_box, bubble_box);

    // Bubble hidden too: the player is hidden, so `mirror_source` is `None` again and the box
    // stays.
    hide_pin_bubble();
    assert_eq!(mirror_source(Some(MediaType::Video)), None);
    sync_pin_mirror(Some(MediaType::Video));
    assert_eq!(unsafe { the_client_box(stand_in) }, player_box);

    // SAFETY: both windows are this test's own and the stand-in is this app's own; app handles
    // restored below.
    unsafe {
        let _ = DestroyWindow(player);
        put_away_a_window_of_the_suite(bubble);
    }
    VIDEO_HWND.store(previous_video, Ordering::SeqCst);
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    forget_the_stand_in();
    stand_pin(previous_pin);
}
/// Regression test: a minimize into the taskbar sizes the stand-in for a window that is still
/// visible.
///
/// `pin_bubble::collapse_pin_to_at` asks `pin_taskbar_mirror::keep_the_pin_for_the_taskbar` before
/// `hide_pinned_windows`: the pin is marked collapsed first, its windows hidden after. Looking for
/// a source only after the hide would find none and leave the stand-in at its 1x1 creation box.
#[test]
fn a_pin_minimized_into_the_taskbar_is_pictured_before_its_windows_go() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_video = VIDEO_HWND.load(Ordering::SeqCst);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let _ = take_pin_command();

    register_the_stand_in_class();

    // Player stand-in (mpv's, for the user's setting) in the pin's band, on the screen: what the
    // mirror finds via `IsWindowVisible` (`mirror_source`). A suite window is layered alpha 0, so
    // it is visible without being drawn (`a_window_of_the_suite`).
    // SAFETY: the window is this test's own and destroyed below.
    let player = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (0, 0, 320, 240),
        )
    };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);
    let player_box = unsafe { the_client_box(player) };

    // The film the pin shows (`CURRENT_MEDIA`, Video) — what the collapse asks its picture of.
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    forget_the_stand_in();
    let stand_in = the_stand_in();

    // Collapse moment: the pin is already marked collapsed (every picture-taking road sets that
    // first) and its own window is still up (hidden after: `hide_pinned_windows`).
    if let Some(mut pin) = take_pin_for_a_test() {
        pin.collapsed = true;
        stand_pin(Some(pin));
    }
    unsafe {
        keep_the_pin_for_the_taskbar();
    }
    assert_eq!(
        unsafe { the_client_box(stand_in) },
        player_box,
        "a pin put away is pictured while its own window is still up, so the stand-in is left that \
         window's box"
    );

    // Once the window is hidden there is no source left; the mirror and its box are kept
    // (`sync_pin_mirror` returns early on a `None` `mirror_source`).
    unsafe {
        hide_pinned_windows();
    }
    assert!(
        !unsafe { IsWindowVisible(player).as_bool() },
        "the collapse puts the window the picture was taken of away"
    );
    assert_eq!(
        mirror_source(Some(MediaType::Video)),
        None,
        "and there is no window of the pin's left on the screen to picture"
    );
    sync_pin_mirror(Some(MediaType::Video));
    assert_eq!(
        unsafe { the_client_box(stand_in) },
        player_box,
        "so the stand-in is left the box the frame the hover holds was taken in"
    );

    // SAFETY: the window is this test's own and the stand-in is this app's own; app handles
    // restored below.
    unsafe {
        put_away_a_window_of_the_suite(player);
    }
    VIDEO_HWND.store(previous_video, Ordering::SeqCst);
    forget_the_stand_in();
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    stand_pin(previous_pin);
}

/// Regression test: `mirror_source` picks the picture a kind draws in — and nothing else.
///
/// With an own-window pin (`pin_stands_in_its_own_window(true)`), a hosted film (Video, route
/// Ffplay/Mpv) and a still do not draw in a window of their own
/// (`MediaType::draws_in_a_window_of_its_own`): the fallback list skips the hidden stale
/// `VIDEO_HWND` and answers `PREVIEW_HWND` (the pin's own window). An engine kind asks only
/// `webview_preview::showing_hwnd()` — `None` here, never falling back to the pin window — and a
/// handle that is no window (`on_the_screen`) answers `None`.
#[test]
fn a_pin_drawn_by_a_window_of_its_own_is_pictured_only_by_that_window() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_video = VIDEO_HWND.load(Ordering::SeqCst);
    let previous_own = pin_is_its_own_window();

    register_the_stand_in_class();
    forget_the_stand_in();
    // FFmpeg's player is the engine stood in (mpv false): route Ffplay. The pin is put in its own
    // window below, so the hosted film is drawn by the pin's own window, not by `VIDEO_HWND`.
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));

    // The pin's own window (`PREVIEW_HWND`), shown: where cards, pages and listings are drawn.
    let pin_hwnd = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            TASKBAR_OFFSCREEN,
            TASKBAR_OFFSCREEN,
            320,
            240,
            None,
            None,
            None,
            None,
        )
        .expect("a window for the pin")
    };
    // SAFETY: this test's own window, shown unactivated — `on_the_screen` needs `IsWindowVisible`.
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    }
    PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);

    // Stale player handle in `VIDEO_HWND`, never shown: `on_the_screen` rejects it.
    let player = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            TASKBAR_OFFSCREEN,
            TASKBAR_OFFSCREEN,
            640,
            480,
            None,
            None,
            None,
            None,
        )
        .expect("a player's window")
    };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);

    assert_eq!(
        mirror_source(Some(MediaType::Video)),
        Some(pin_hwnd),
        "a hosted film is drawn by the pin's own window, so the pin is its picture: a stale player \
         window that is not on the screen is no picture of a film"
    );
    assert_eq!(
        mirror_source(Some(MediaType::EngineSvg)),
        None,
        "and a document the engine draws is the same case"
    );
    assert_eq!(
        mirror_source(Some(MediaType::StaticImage)),
        Some(pin_hwnd),
        "while a picture is drawn by the pin's own window, which is up: that *is* the picture"
    );

    // SAFETY: both windows are this test's own; app handle slots restored below.
    unsafe {
        let _ = DestroyWindow(player);
        let _ = DestroyWindow(pin_hwnd);
    }
    VIDEO_HWND.store(previous_video, Ordering::SeqCst);
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    forget_the_stand_in();
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

/// Regression test: an audio pin's picture is its card in the pin's own window.
///
/// Audio is not `draws_in_a_window_of_its_own`: `mirror_source` falls through to the visible
/// `PREVIEW_HWND`, where the card is drawn (the hover's three transport buttons in
/// `pin_taskbar_buttons` sit beside it, never replace it). A sound used to answer nothing, leaving
/// the stand-in at its 1x1 creation box with no registration.
#[test]
fn a_sound_is_pictured_by_the_card_the_pin_draws_for_it() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    register_the_stand_in_class();
    forget_the_stand_in();

    // The card's window, shown: where a pin's own window holds the picture for kinds with no window
    // of their own.
    let card = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            TASKBAR_OFFSCREEN,
            TASKBAR_OFFSCREEN,
            320,
            240,
            None,
            None,
            None,
            None,
        )
        .expect("a window for the pin")
    };
    // SAFETY: this test's own window, shown unactivated — a picture's source must be a window the
    // Shell composes (`on_the_screen`).
    unsafe {
        let _ = ShowWindow(card, SW_SHOWNOACTIVATE);
    }
    PREVIEW_HWND.store(card.0 as isize, Ordering::SeqCst);
    let card_box = unsafe { the_client_box(card) };

    // The sound (`CURRENT_MEDIA`, Audio) and the pin collapsed into the taskbar — the road a
    // sound's hover is reached by.
    let mut sound = create_loading_media(320, 240);
    sound.media_type = MediaType::Audio;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(sound);
    }

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));
    let stand_in = the_stand_in();

    assert_eq!(
        mirror_source(Some(MediaType::Audio)),
        Some(card),
        "a sound's card is drawn in the pin's own window, so that window is the picture a hover is \
         given rather than nothing at all"
    );

    // The collapse's own picture-taking while the card window is still up
    // (`pin_taskbar_mirror::keep_the_pin_for_the_taskbar`).
    unsafe {
        keep_the_pin_for_the_taskbar();
    }
    assert_eq!(
        unsafe { the_client_box(stand_in) },
        card_box,
        "and the stand-in is left the card's own box, which is the box the hover's picture is drawn \
         in"
    );

    // SAFETY: the window is this test's own and the stand-in is this app's own; app handles
    // restored below.
    unsafe {
        let _ = DestroyWindow(card);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    forget_the_stand_in();
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    stand_pin(previous_pin);
}

/// Test paint colour: `COLORREF` `0x00BBGGRR` `0x0020_C040`, BGRA bytes `[0x20, 0xC0, 0x40, 0xFF]`.
/// Tells the button's picture from a window with nothing in it.
const A_COLOUR_OF_ITS_OWN: COLORREF = COLORREF(0x0020_C040);

/// Where a test stands the window a pin's picture is taken of: on the desk, away from its corner,
/// so a read off the wrong place is the wrong colour rather than a coincidence. UNIT: screen px.
const A_BOX_ON_THE_DESK: (i32, i32) = (30, 40);

/// Fill `hwnd`'s client area with `colour` and flush GDI (`GdiFlush`) so the fill is committed to
/// the window's surface before anything reads it back.
///
/// WHY: `FillRect` is batched; the capture/read that follows sees a frame without the fill
/// otherwise (whatever stood there before; see `FRAMES_A_FILL_IS_GIVEN`).
///
/// SAFETY: `hwnd` is the caller's own window; painting it is the change the caller asks for.
unsafe fn fill_the_window(hwnd: HWND, colour: COLORREF) {
    let mut client = RECT::default();
    let _ = GetClientRect(hwnd, &mut client);
    let dc = GetDC(hwnd);
    let brush = CreateSolidBrush(colour);
    FillRect(dc, &client, brush);
    let _ = windows::Win32::Graphics::Gdi::DeleteObject(brush);
    let _ = ReleaseDC(hwnd, dc);
    // Commit the batched fill: the redirection surface has it only once GDI says so.
    let _ = GdiFlush();
}

/// Frames a fill is given to reach the desktop before it is read back: one `DwmFlush` per pass
/// (8 frames ~ 0.13 s at 60 Hz; never a wait on the clock).
///
/// WHY short: the frame waited for is the host's own fill at its own corner, so a black band (the
/// rows a host erases to) or another window in that corner still fails the assertion.
const FRAMES_A_FILL_IS_GIVEN: usize = 8;

/// Composed desktop colour at `point` (`surfaces::screen_pixels`: desktop `BitBlt` of a 1x1 rect),
/// re-packed by `the_colour_in`.
///
/// WHY: the test's probe that a host's GDI fill has reached the compositor before the collapse's
/// `PrintWindow` capture (`surfaces::print_window_pixels`); the capture itself never reads the
/// desktop. `A_COLOUR_OF_ITS_OWN` is painted into nothing else under the room lock, so the colour
/// at the host's corner identifies the host's frame (see `FRAMES_A_FILL_IS_GIVEN`).
///
/// SAFETY: `point` is one screen pixel; the rect read is the pixel at it.
unsafe fn what_the_desktop_shows_at(point: POINT) -> Option<u32> {
    let one_pixel = RECT {
        left: point.x,
        top: point.y,
        right: point.x + 1,
        bottom: point.y + 1,
    };
    surfaces::screen_pixels(one_pixel).map(|(pixels, width, _)| the_colour_in(&pixels, width, 0, 0))
}

/// Pixel at `(x, y)` in top-down BGRA `pixels` (`width` px) as `COLORREF` `0x00BBGGRR`: R/G/B from
/// bytes 2/1/0.
fn the_colour_in(pixels: &[u8], width: u32, x: u32, y: u32) -> u32 {
    let at = ((y * width + x) * 4) as usize;
    pixels[at + 2] as u32 | (pixels[at + 1] as u32) << 8 | (pixels[at] as u32) << 16
}

/// Regression test: a put-away pin's taskbar button holds a picture of the pin, captured while its
/// windows are still visible, and hands it over on the Shell's ask.
///
/// A mirror thumbnail dies with the stand-in's window; a down window's iconic still is the app's
/// bitmap (`PIN_PICTURE`, forced via `pin_taskbar::the_buttons_still_is_the_apps_own`).
/// `pin_taskbar_mirror::take_the_pin_picture` (called from `keep_the_pin_for_the_taskbar`) captures
/// it; `answer_the_thumbnail_request` hands it back. User report: "a windows PE icon stretched like
/// crazy depending on the pin mode aspect ratio".
#[test]
#[ignore = "the capture reads the player window through `surfaces::print_window_pixels` \
            (PrintWindow via `pin_taskbar_mirror::capture_window_pixels`, not a thumbnail): the \
            window read must be opaque and on the screen — run with `cargo test -- --ignored`"]
fn a_pin_put_away_holds_the_picture_taken_while_its_windows_are_up() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_video = VIDEO_HWND.load(Ordering::SeqCst);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    register_the_stand_in_class();
    forget_the_stand_in();

    // The player window (mpv's, for the user's setting), shown at 64x48 in its own colour and
    // topmost: `mirror_source` needs a visible source, `capture_window_pixels` PrintWindows it.
    let player = unsafe {
        CreateWindowExW(
            WS_EX_TOPMOST | WS_EX_TOOLWINDOW,
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            A_BOX_ON_THE_DESK.0,
            A_BOX_ON_THE_DESK.1,
            64,
            48,
            None,
            None,
            None,
            None,
        )
        .expect("a player's window")
    };
    // SAFETY: this test's own window, shown unactivated and painted — visible for `mirror_source`,
    // non-black for `pixels_are_non_black`.
    unsafe {
        let _ = ShowWindow(player, SW_SHOWNOACTIVATE);
        fill_the_window(player, A_COLOUR_OF_ITS_OWN);
    }
    let _ = unsafe { DwmFlush() };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);
    let player_box = unsafe { the_client_box(player) };

    // A Video pin whose picture is the player's own window (`VIDEO_HWND`), put away with no bubble
    // (`PIN_BUBBLE_HWND` = 0).
    let mut video = create_loading_media(player_box.0 as u32, player_box.1 as u32);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }
    PIN_BUBBLE_HWND.store(0, Ordering::SeqCst);

    let mut pin = overlay_pin((100, 80, 164, 128), PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));
    let stand_in = the_stand_in();

    // The collapse's picture-taking while the player is still shown
    // (`pin_taskbar_mirror::keep_the_pin_for_the_taskbar`).
    unsafe {
        keep_the_pin_for_the_taskbar();
    }
    assert_eq!(
        unsafe { the_client_box(stand_in) },
        player_box,
        "the picture is the player's window, so the stand-in is left that window's own box"
    );

    let (pixels, width, height) =
        the_pin_picture().expect("a pin put away into the taskbar holds a picture of its own");
    assert_eq!(
        (width, height),
        (player_box.0 as u32, player_box.1 as u32),
        "and it is taken of the window the mirror is of, at that window's own size"
    );
    assert_eq!(
        the_colour_in(&pixels, width, 0, 0),
        A_COLOUR_OF_ITS_OWN.0,
        "and it is that window's own colour: what a put-away button's hover holds is the pin, rather \
         than the icon the Shell falls back on for a window with no still of its own"
    );

    // Hiding the window (the road every put-away pin leaves by: `hide_pinned_windows`) leaves no
    // source; the stored picture is kept (`take_the_pin_picture` has no `current_media_pin_picture`
    // for Video).
    unsafe {
        hide_pinned_windows();
        keep_the_pin_for_the_taskbar();
    }
    let (held, ..) = the_pin_picture().expect("the picture the button already holds");
    assert_eq!(
        held, pixels,
        "a picture once taken is the picture the button keeps: nothing of the pin is on the screen \
         any more to take another of"
    );

    // SAFETY: the window is this test's own and the stand-in is this app's own; app handles
    // restored below.
    unsafe {
        let _ = DestroyWindow(player);
    }
    forget_the_stand_in();
    VIDEO_HWND.store(previous_video, Ordering::SeqCst);
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    stand_pin(previous_pin);
}

/// Regression test: a stand-in made again holds no picture of the previous pin.
///
/// `PIN_PICTURE` is app state, not the window's: `pin_taskbar::close_pin_taskbar` (Shell Close,
/// dead handle) drops it with the window (`pin_taskbar_mirror::forget_the_pin_picture`). A picture
/// kept past its window would show the previous pin's file on the next pin's button.
///
/// A hosted film's picture is the pin's own window: `draws_in_a_window_of_its_own` is false for an
/// own-window pin's Video route Mpv/Ffplay, so `mirror_source` falls back to the visible
/// `PREVIEW_HWND` (the hidden stale player is skipped).
#[test]
#[ignore = "the capture reads the pin's own window through `surfaces::print_window_pixels` \
            (PrintWindow via `pin_taskbar_mirror::capture_window_pixels`, retried until \
            non-empty, not a thumbnail): the window read must be opaque and on the screen — run \
            with `cargo test -- --ignored`"]
fn a_button_made_again_holds_no_picture_of_the_pin_the_button_before_belonged_to() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_video = VIDEO_HWND.load(Ordering::SeqCst);
    let previous_own = pin_is_its_own_window();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    register_the_stand_in_class();
    forget_the_stand_in();

    // The pin's own window, shown and painted: what the picture is taken of. A hosted film's
    // picture is the pin's own window (`mirror_source`); the stale player window beside it is a
    // handle not on the screen and never the picture.
    let pin_window = unsafe {
        CreateWindowExW(
            WS_EX_TOPMOST | WS_EX_TOOLWINDOW,
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            A_BOX_ON_THE_DESK.0,
            A_BOX_ON_THE_DESK.1,
            64,
            48,
            None,
            None,
            None,
            None,
        )
        .expect("the pin's own window")
    };
    let previous_preview = PREVIEW_HWND.swap(pin_window.0 as isize, Ordering::SeqCst);
    let player = unsafe {
        CreateWindowExW(
            WS_EX_TOPMOST | WS_EX_TOOLWINDOW,
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            A_BOX_ON_THE_DESK.0,
            A_BOX_ON_THE_DESK.1,
            64,
            48,
            None,
            None,
            None,
            None,
        )
        .expect("a stale player's window")
    };
    // SAFETY: this test's own window, shown unactivated and painted — what makes it the film pin's
    // picture.
    unsafe {
        let _ = ShowWindow(pin_window, SW_SHOWNOACTIVATE);
        fill_the_window(pin_window, A_COLOUR_OF_ITS_OWN);
    }
    let _ = unsafe { DwmFlush() };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);

    let mut video = create_loading_media(64, 48);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }
    PIN_BUBBLE_HWND.store(0, Ordering::SeqCst);

    let mut pin = overlay_pin((100, 80, 164, 128), PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));
    // The pin stands in a window of its own (where a film's host is made): the picture is the pin's
    // window rather than the player's (`mirror_source`).
    pin_stands_in_its_own_window(true);
    the_stand_in();

    // The button's picture, taken the way a collapse takes it: asked again while still `None`
    // because the capture is a `PrintWindow` of the window's composed surface
    // (`surfaces::print_window_pixels`), which can fail or come back empty until the fill lands;
    // retried 40 x 5 ms.
    let mut picture = None;
    for _ in 0..40 {
        unsafe { keep_the_pin_for_the_taskbar() };
        picture = the_pin_picture();
        if picture.is_some() {
            break;
        }
        std::thread::sleep(Duration::from_millis(5));
    }
    assert!(
        picture.is_some(),
        "the button of a pin put away holds the pin's own picture"
    );

    // The Shell's own Close (`close_pin_taskbar`) takes the button down with the pin and clears
    // `PIN_PICTURE` with the window it was taken for.
    forget_the_stand_in();
    assert!(
        the_pin_picture().is_none(),
        "a button made again holds no picture of the pin the button before it belonged to"
    );

    // SAFETY: the windows are this test's own; app handles restored below.
    unsafe {
        let _ = DestroyWindow(player);
        let _ = DestroyWindow(pin_window);
    }
    VIDEO_HWND.store(previous_video, Ordering::SeqCst);
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

/// Regression test: a film host's button holds a picture of the host itself, handed over on the
/// Shell's iconic-thumbnail ask.
///
/// A minimized host's own rows are the black erase behind the DWM thumbnail
/// (`pin_film_host::paint_the_host_behind_the_film`), so the Shell's still of the host would be
/// blank. `pin_film_host::keep_the_pins_picture_for_the_taskbar` captures the host (thumbnail
/// source window via `PrintWindow`, else the host, else in-memory media) and forces the app's own
/// still; `pin_taskbar_mirror::answer_a_thumbnail_ask` hands it over.
#[test]
#[ignore = "the capture reads the host through `surfaces::print_window_pixels` \
            (PrintWindow via `pin_taskbar_mirror::capture_window_pixels`, not a thumbnail): the \
            host read must be opaque and on the screen — run with `cargo test -- --ignored`"]
fn a_film_hosts_button_holds_a_picture_of_the_host_itself() {
    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    film.drawn_in_the_host(unsafe { GetCurrentProcessId() });

    // Host shown at `A_BOX_ON_THE_DESK`, topmost and filled with `A_COLOUR_OF_ITS_OWN`: the capture
    // PrintWindows it and rejects non-black.
    unsafe {
        let _ = ShowWindow(host, SW_SHOWNOACTIVATE);
        let _ = SetWindowPos(
            host,
            HWND_TOPMOST,
            A_BOX_ON_THE_DESK.0,
            A_BOX_ON_THE_DESK.1,
            64,
            48,
            SWP_NOACTIVATE,
        );
        fill_the_window(host, A_COLOUR_OF_ITS_OWN);
    }
    let _ = unsafe { DwmFlush() };
    // The picture's box, read before the collapse: a minimized window has no client area.
    let host_box = unsafe { the_client_box(host) };

    collapse_pin_to(PinMinimizeTo::Taskbar);

    let (pixels, width, height) = the_pin_picture()
        .expect("a put-away pin whose film a player draws holds a picture of its host");
    assert_eq!(
        (width as i32, height as i32),
        host_box,
        "the picture is taken of the host's own client area, which is where the film and the chrome over \
         it stand"
    );
    assert_eq!(
        the_colour_in(&pixels, width, 0, 0),
        A_COLOUR_OF_ITS_OWN.0,
        "and it is the host's own colour rather than the black its rows are erased to"
    );

    // Shell-style thumbnail ask: high word of `lparam` = widest thumbnail, low word = tallest
    // (`pin_taskbar_mirror::answer_a_thumbnail_ask`).
    let handed_over = thumbnails_handed_over();
    unsafe { answer_a_thumbnail_ask(host, LPARAM((160 << 16) | 90)) };
    assert_eq!(
        thumbnails_handed_over(),
        handed_over + 1,
        "the ask is answered with a bitmap made in the box it asked in"
    );
}

/// Regression test: the bubble's own `To Taskbar` row keeps the still the bubble collapse took.
///
/// The collapse takes the host's picture on every target (`pin_bubble::collapse_pin_to_at` ->
/// `pin_film_host::take_the_pins_picture`; no-op once the host is down), and the bubble-to-taskbar
/// row still forces the app's still (`pin_film_host::keep_the_pins_picture_for_the_taskbar`) even
/// though the host has been off screen since the bubble showed.
#[test]
#[ignore = "the collapse's capture reads the host through `surfaces::print_window_pixels` \
            (PrintWindow via `pin_taskbar_mirror::capture_window_pixels`), and its wait probe \
            reads the composed desktop through `surfaces::screen_pixels` (a BitBlt, via \
            `what_the_desktop_shows_at`): the host read must be opaque and on the screen — run \
            with `cargo test -- --ignored`"]
fn a_film_host_moved_from_the_bubble_into_the_taskbar_holds_the_picture_its_bubble_collapse_took() {
    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    film.drawn_in_the_host(unsafe { GetCurrentProcessId() });
    unsafe {
        let _ = ShowWindow(host, SW_SHOWNOACTIVATE);
        let _ = SetWindowPos(
            host,
            HWND_TOPMOST,
            A_BOX_ON_THE_DESK.0,
            A_BOX_ON_THE_DESK.1,
            64,
            48,
            SWP_NOACTIVATE,
        );
        fill_the_window(host, A_COLOUR_OF_ITS_OWN);
    }
    let _ = unsafe { DwmFlush() };
    let host_box = unsafe { the_client_box(host) };

    // The collapse's capture (`PrintWindow` of the host via `surfaces::print_window_pixels`) reads
    // what the compositor has drawn, not just the GDI fill: ask the desktop
    // (`what_the_desktop_shows_at`, `surfaces::screen_pixels`) until the host's colour shows at its
    // own corner, refilling for any frame the host's own erase took. The assertion names what was
    // last shown.
    let host_corner = unsafe { pin_taskbar_mirror::client_area_on_the_screen(host) }
        .expect("the host's client on the screen while it is still up");
    let host_corner = POINT {
        x: host_corner.left,
        y: host_corner.top,
    };
    let mut shown = None;
    for _ in 0..FRAMES_A_FILL_IS_GIVEN {
        shown = unsafe { what_the_desktop_shows_at(host_corner) };
        if shown == Some(A_COLOUR_OF_ITS_OWN.0) {
            break;
        }
        // Next frame; refill in case the host's own erase took it.
        unsafe { fill_the_window(host, A_COLOUR_OF_ITS_OWN) };
        let _ = unsafe { DwmFlush() };
    }
    assert_eq!(
        shown,
        Some(A_COLOUR_OF_ITS_OWN.0),
        "the desktop shows the host's own fill at the corner the picture is taken of, so that the \
         picture is of this host rather than of what stood there before it. It kept showing {shown:x?}"
    );

    // User road: the pin goes into the round bubble first (`collapse_pin_to(Bubble)`).
    collapse_pin_to(PinMinimizeTo::Bubble);
    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool(),
        "the bubble's collapse is what takes the host off the screen"
    );

    let (pixels, width, height) = the_pin_picture().expect(
        "the bubble's collapse takes the picture the button of a pin moved from it into the taskbar \
         is to hold",
    );
    assert_eq!(
        (width as i32, height as i32),
        host_box,
        "and it is taken of the host's own client area, before the collapse takes it off the screen"
    );
    assert_eq!(
        the_colour_in(&pixels, width, 0, 0),
        A_COLOUR_OF_ITS_OWN.0,
        "and it is the host as the desktop showed it rather than the black its rows are erased to"
    );

    // The bubble's `To Taskbar` row moves the pin into the taskbar; the host wears the button.
    let forced = stills_forced();
    bubble_to_taskbar();
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool() && unsafe { IsIconic(host) }.as_bool(),
        "the host is the window the Shell's button belongs to, and it is put away visibly: a hidden \
         window wears no button at all"
    );
    assert_eq!(
        stills_forced(),
        forced + 1,
        "and the button is told to hold the app's own still for as long as the pin is away, whether or          not this row had a window of the pin's on the screen to picture"
    );
    let (pixels, width, _) =
        the_pin_picture().expect("and the picture taken at the collapse is kept");
    assert_eq!(
        the_colour_in(&pixels, width, 0, 0),
        A_COLOUR_OF_ITS_OWN.0,
        "a row that could take no picture of a window that is not there hands over no second one"
    );
}

/// Regression test: a film host restored from the taskbar after bubble -> taskbar comes back with
/// its film and its DWM thumbnail source.
///
/// A Shell restore (`WM_SIZE`/`SIZE_RESTORED` while collapsed -> `pin_lifecycle::the_pin_came_back`
/// queues `PinCommand::CameBack`) followed by `restore_pin` runs
/// `pin_film_host::bring_the_film_back` in the same pass: it un-iconics the host, shows host +
/// source, and the registration in the host still stands
/// (`pin_film_thumbnail::the_standing_source_process`).
#[test]
fn a_film_host_moved_from_the_bubble_into_the_taskbar_comes_back_with_its_film() {
    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    film.drawn_in_the_host(unsafe { GetCurrentProcessId() });
    let source = unsafe { super::pin_film_host_window::a_source_of_the_host(host) };
    unsafe {
        let _ = ShowWindow(host, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(source, SW_SHOWNOACTIVATE);
    }

    collapse_pin_to(PinMinimizeTo::Bubble);
    bubble_to_taskbar();
    super::pin_film_host_window::let_the_posted_shows_land();
    assert!(
        !unsafe { IsWindowVisible(source) }.as_bool(),
        "the source goes down with the host it is drawn in"
    );

    // What the Shell does on the host's button: restores the window it holds; no press of this
    // app's (`pin_lifecycle::the_pin_came_back` sees `WM_SIZE`/`SIZE_RESTORED` -> `CameBack`).
    unsafe {
        let _ = ShowWindow(host, SW_RESTORE);
    }
    assert!(
        matches!(take_pin_command(), Some(PinCommand::CameBack)),
        "the pin's state comes back with the window the Shell restored"
    );

    restore_pin(&a_restored_window(), PinRestore::TheShell);
    assert!(!pin_is_collapsed(), "the pin is up again");
    assert!(
        unsafe { IsWindowVisible(host) }.as_bool() && !unsafe { IsIconic(host) }.as_bool(),
        "and the film's host is on the screen with it"
    );
    super::pin_film_host_window::let_the_posted_shows_land();
    assert!(
        unsafe { IsWindowVisible(source) }.as_bool(),
        "and the source the Shell draws through the host is up again"
    );
    assert!(
        pin_film_thumbnail::the_standing_source_process(host).is_some(),
        "and the film's registration stands for that host again: a host with no registration in it \
         is the black it erases to behind the picture"
    );

    // SAFETY: the source is this test's own window.
    unsafe {
        put_away_a_window_of_the_suite(source);
    }
}

/// Regression test: a pin restored before its film's posted hide lands still brings the film back.
///
/// GOTCHA: `pin_film_thumbnail::set_the_source_visible` asks for a source hide/show with `ShowWindowAsync`
/// (posted cross-process), so at restore the source can still read visible while a hide is in flight.
/// It compares against the last remembered ask, not `IsWindowVisible`; reading the window would skip the
/// show and let the queued hide land last (host up, source down = black band, moving seekbar, dead seek).
#[test]
fn a_film_host_restored_before_its_films_hide_has_landed_brings_the_film_back() {
    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals written here are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    film.drawn_in_the_host(unsafe { GetCurrentProcessId() });
    let source = unsafe { super::pin_film_host_window::a_source_of_the_host(host) };
    unsafe {
        let _ = ShowWindow(host, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(source, SW_SHOWNOACTIVATE);
    }

    collapse_pin_to(PinMinimizeTo::Bubble);
    bubble_to_taskbar();
    // GOTCHA: posted hides are deliberately left undrained here (the queued hide must still be in flight
    // at restore); `let_the_posted_shows_land()` below drains them only after the restore has asked.
    assert!(
        unsafe { IsWindowVisible(source) }.as_bool(),
        "the hide the collapse asked for is still on its way to the player"
    );

    unsafe {
        let _ = ShowWindow(host, SW_RESTORE);
    }
    restore_pin(&a_restored_window(), PinRestore::TheShell);
    super::pin_film_host_window::let_the_posted_shows_land();
    assert!(
        unsafe { IsWindowVisible(source) }.as_bool(),
        "the hide that was in flight does not land last: the source is up with the pin that asked for it"
    );
    assert!(
        pin_film_thumbnail::the_standing_source_process(host).is_some(),
        "and the film's registration stands for that host"
    );

    // SAFETY: the source is this test's own window.
    unsafe {
        put_away_a_window_of_the_suite(source);
    }
}

/// Regression test: `WM_SIZE`/`SIZE_RESTORED` is the pin coming back even while its host is still iconic.
///
/// `the_pin_came_back` gates on `IsWindowVisible(hwnd)`, not `IsIconic`: the Shell restores the window a
/// message at a time, so `SIZE_RESTORED` can arrive before the iconic bit clears. Gating on iconic refused
/// that restore — pin on screen with a black band and dead seek, film back only on a later show
/// ("sometimes it recovers by itself").
#[test]
fn a_film_host_still_iconic_when_the_size_says_it_came_back_is_the_pins_restore() {
    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals written here are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    film.drawn_in_the_host(unsafe { GetCurrentProcessId() });

    collapse_pin_to(PinMinimizeTo::Bubble);
    bubble_to_taskbar();
    assert!(
        unsafe { IsIconic(host) }.as_bool() && unsafe { IsWindowVisible(host) }.as_bool(),
        "the host is the window the Shell's button put away, and it is visibly away"
    );

    // Pin state must follow a `WM_SIZE`/`SIZE_RESTORED` from the still-iconic host (see `the_pin_came_back`).
    unsafe {
        SendMessageW(host, WM_SIZE, WPARAM(SIZE_RESTORED as usize), LPARAM(0));
    }
    assert!(
        matches!(take_pin_command(), Some(PinCommand::CameBack)),
        "the pin comes back with the window the Shell is restoring"
    );
}

/// Regression test: a pin whose film host the Shell has not finished restoring comes up with its film anyway.
///
/// GOTCHA: the Shell can deliver `SIZE_RESTORED` before `IsIconic` clears, and
/// `pin_film_host::set_the_pin_film_host_visible` early-returns on an iconic host.
/// `pin_film_host::bring_the_film_back` un-iconics the host (no activation) before showing it, so the
/// restore does not wait for a later pass (otherwise black band / "sometimes it plays perfectly").
#[test]
fn a_film_host_still_iconic_when_its_pin_is_restored_comes_back_up_with_its_film() {
    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals written here are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    film.drawn_in_the_host(unsafe { GetCurrentProcessId() });
    let source = unsafe { super::pin_film_host_window::a_source_of_the_host(host) };
    unsafe {
        let _ = ShowWindow(host, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(source, SW_SHOWNOACTIVATE);
    }

    collapse_pin_to(PinMinimizeTo::Bubble);
    bubble_to_taskbar();
    super::pin_film_host_window::let_the_posted_shows_land();
    assert!(
        unsafe { IsIconic(host) }.as_bool(),
        "the host is the window the Shell's button put away"
    );

    // The pin's own restore while the host is still in the state the Shell's restore delivers.
    restore_pin(&a_restored_window(), PinRestore::TheShell);
    assert!(
        !unsafe { IsIconic(host) }.as_bool() && unsafe { IsWindowVisible(host) }.as_bool(),
        "the host is up with the pin the user asked for rather than left to a later pass"
    );
    super::pin_film_host_window::let_the_posted_shows_land();
    assert!(
        unsafe { IsWindowVisible(source) }.as_bool(),
        "and the source the Shell draws through it is up again"
    );

    // SAFETY: the source is this test's own window.
    unsafe {
        put_away_a_window_of_the_suite(source);
    }
}

/// Regression test: a taken pin picture is not torn down when its source window is gone.
///
/// Every road that ends the pin's picture window (film end, swap/display-change kill, relaunch) leaves a
/// dead HWND for a moment. INVARIANT (`pin_taskbar_mirror::sync_pin_mirror`,
/// `pin_taskbar_mirror::mirror_source`): no visible source or no client area leaves the existing mirror,
/// registration and box untouched. Settling against a dead handle unregistered the mirror and resized the
/// stand-in to its 1x1 creation box, so a later collapse captured the never-painted stand-in surface and
/// the button's peek stayed empty.
#[test]
fn a_picture_already_taken_is_not_taken_down_by_a_window_that_is_not_there() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_video = VIDEO_HWND.load(Ordering::SeqCst);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    register_the_stand_in_class();
    forget_the_stand_in();

    // The window the pin is drawn by: the pin's band and on the screen (visible).
    let player = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            TASKBAR_OFFSCREEN,
            TASKBAR_OFFSCREEN,
            320,
            240,
            None,
            None,
            None,
            None,
        )
        .expect("a player's window")
    };
    // SAFETY: the window is this test's own; shown so it is the film's picture rather than an uncomposed window.
    unsafe {
        let _ = ShowWindow(player, SW_SHOWNOACTIVATE);
    }
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);
    let player_box = unsafe { the_client_box(player) };

    // The film the pin shows, so asks below test the media kind they intend (see `current_media_type`).
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    let stand_in = the_stand_in();
    // SAFETY: the stand-in is this app's own; shown only — a hidden window wears no taskbar button and holds
    // no picture (see `showing_taskbar_window`).
    unsafe {
        let _ = ShowWindow(stand_in, SW_SHOWNOACTIVATE);
    }

    // The picture the tick takes while the film plays (player's box becomes the stand-in's).
    sync_pin_mirror(Some(MediaType::Video));
    assert_eq!(
        unsafe { the_client_box(stand_in) },
        player_box,
        "a film's picture is its player's window while that window is up"
    );

    // GOTCHA: the player is *destroyed* (not hidden) with this app still holding its HWND — the state a
    // film end, swap take-down and display change all pass through.
    // SAFETY: the window is this test's own and is only asked to go away.
    unsafe {
        let _ = DestroyWindow(player);
    }

    sync_pin_mirror(Some(MediaType::Video));

    assert_eq!(
        unsafe { the_client_box(stand_in) },
        player_box,
        "a picture once taken is the picture to hold: the stand-in is left the box the frame was \
         taken in rather than re-made for a window that is not there, which is what leaves the hover \
         with nothing in it"
    );

    // INVARIANT: a minimize mid-road keeps the picture — `keep_the_pin_for_the_taskbar` captures what stands
    // in the stand-in, so a stand-in stripped of it leaves the button's peek empty for the rest of the run.
    if let Some(mut pin) = take_pin_for_a_test() {
        pin.collapsed = true;
        stand_pin(Some(pin));
    }
    unsafe {
        keep_the_pin_for_the_taskbar();
    }
    assert_eq!(
        unsafe { the_client_box(stand_in) },
        player_box,
        "so a pin put away after the film's window went keeps the frame that was on the screen"
    );

    // SAFETY: the stand-in is the app's own; the handles it holds are restored afterwards.
    forget_the_stand_in();
    VIDEO_HWND.store(previous_video, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    stand_pin(previous_pin);
}

/// Regression test: no taskbar button is shown for a pin put away into its round bubble.
///
/// The `Pin Mode -> Always On Top` off road calls `show_pin_taskbar` -> `a_button_is_owed` without knowing
/// which collapse the pin had: a bubble-collapsed pin used to get a minimized stand-in at its 1x1 creation
/// box with no registration (two stand-ins over one pin; the taskbar one held no picture because every pin
/// window was off screen).
#[test]
fn a_button_is_not_shown_for_a_pin_put_away_into_its_bubble() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let before = pin_always_on_top();

    register_the_stand_in_class();
    forget_the_stand_in();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    // Visible stand-in for the round bubble window (the real bubble is painted by the loop's own thread).
    let bubble = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            TASKBAR_OFFSCREEN,
            TASKBAR_OFFSCREEN,
            120,
            120,
            None,
            None,
            None,
            None,
        )
        .expect("a window for the bubble")
    };
    // SAFETY: the bubble window is this test's own; visible is what makes `a_button_is_owed` read the pin
    // as bubble-reached rather than taskbar-reached.
    unsafe {
        let _ = ShowWindow(bubble, SW_SHOWNOACTIVATE);
    }
    PIN_BUBBLE_HWND.store(bubble.0 as isize, Ordering::SeqCst);

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));

    // SAFETY: the setting-toggle road that calls `show_pin_taskbar` unaware of which collapse the pin had
    // (`src/ui/preview_window/event_loop.rs::apply_pin_topmost_change`, `PreviewMessage::PinChanged` arm).
    unsafe {
        show_pin_taskbar();
    }

    assert!(
        showing_taskbar_window().is_none(),
        "a pin put away into the bubble is reached by the bubble and not by the taskbar, so no \
         button is owed it — and one shown anyway is a button with nothing in it, since every window \
         of the pin's is off the screen"
    );

    // SAFETY: the bubble window is this test's own and the stand-in is the app's; app-held handles restored.
    unsafe {
        let _ = DestroyWindow(bubble);
    }
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    forget_the_stand_in();
    stand_pin(previous_pin);
}

/// Regression test: a pin put away into its round bubble wears a taskbar button once the Shell has
/// minimized that bubble, so the window put down with the desktop stays reachable.
///
/// The bubble is a tool-window popup with no button, and the pin's windows are off screen; `Win`+`D` on
/// the bubble would leave nothing in the taskbar. `pin_bubble::bubble_is_minimized` (visible + iconic) is
/// checked before the own-window rejection in `a_button_is_owed`; the stand-in goes down minimized with it.
#[test]
fn a_minimized_bubble_is_shown_minimized_in_the_taskbar() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_own = pin_is_its_own_window();
    let before = pin_always_on_top();

    register_the_stand_in_class();
    forget_the_stand_in();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    // The bubble as the Shell minimizes it: visible + iconic — the one form that owes a taskbar button.
    let bubble = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            TASKBAR_OFFSCREEN,
            TASKBAR_OFFSCREEN,
            120,
            120,
            None,
            None,
            None,
            None,
        )
        .expect("a window for the bubble")
    };
    // SAFETY: the bubble window is this test's own, shown and minimized as the Shell would.
    unsafe {
        let _ = ShowWindow(bubble, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(bubble, SW_MINIMIZE);
    }
    assert!(
        unsafe { IsWindowVisible(bubble).as_bool() && IsIconic(bubble).as_bool() },
        "the bubble is on the screen and minimized, which is the state a minimized bubble is"
    );
    PIN_BUBBLE_HWND.store(bubble.0 as isize, Ordering::SeqCst);

    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));

    // Both a preview-window pin and an own-window pin owe the button: the Shell-minimized bubble is the
    // window the Shell put down.
    for own in [false, true] {
        pin_stands_in_its_own_window(own);
        forget_the_stand_in();

        // SAFETY: the tick's stand-in reconcile road (`pin_taskbar::keep_the_stand_in_up`) reading the
        // button back against the pin's state.
        keep_the_stand_in_up();

        let stand_in = showing_taskbar_window().unwrap_or_else(|| {
            panic!("a minimized bubble owes a taskbar button (pin in own window: {own})")
        });
        assert!(
            unsafe { IsIconic(stand_in).as_bool() },
            "and the stand-in stands minimized with it, in the form a hover holds the frozen frame \
             in (pin in own window: {own})"
        );
    }

    // SAFETY: the bubble is this test's own and the stand-in is the app's.
    unsafe {
        let _ = DestroyWindow(bubble);
    }
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    forget_the_stand_in();
    stand_pin(previous_pin);
}

/// Regression test: a pin standing in its own window is minimized *as a window* when put away into the
/// taskbar — its own window owns the button, and hiding it removes the button.
///
/// Fault: `Minimize -> To Taskbar` hid every pinned window and raised the app's stand-in, which
/// `a_button_is_owed` refuses for an own-window pin (its window brings its own button) — the pin left
/// screen and taskbar together with nothing to restore it. `pin_bubble::put_the_pins_window_in_the_taskbar`
/// minimizes the pin's window instead of hiding it, so Windows keeps the button and the Shell's button
/// restores it.
#[test]
fn a_pin_that_is_a_window_keeps_its_button_when_it_is_minimized_to_the_taskbar() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);

    /// Off every display, so the window is no user window; wide enough (320x240) for the pin's own chrome.
    const NO_MANS_LAND: i32 = -20000;
    let box_ = (
        NO_MANS_LAND,
        NO_MANS_LAND,
        NO_MANS_LAND + 320,
        NO_MANS_LAND + 240,
    );

    let mut pin = overlay_pin(box_, PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);

    // Stand-in class registered and no stand-in window exists, so an owed stand-in could really be made:
    // the assertion is that none is owed, not that none could be created.
    forget_the_stand_in();
    register_the_stand_in_class();
    pin_real_window::stand_real_pin_window_for_a_test(None);
    let pin_hwnd =
        unsafe { pin_real_window::real_pin_window_at(box_) }.expect("the pin's own window");
    // On screen (visible), off every display: the state in which the pin's own window is owed its button.
    // SAFETY: the window is this test's own.
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    }

    collapse_pin_to(PinMinimizeTo::Taskbar);

    assert!(
        pin_is_collapsed(),
        "the pin is put away, and what is playing behind its window is held by that"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and the minimize this app asked its own window for is no restore: the window is shown on its \
         way down to the button, and a `SIZE_RESTORED` read as the Shell's would bring the pin back in \
         the same breath it was put away in"
    );
    assert!(
        unsafe { IsWindowVisible(pin_hwnd) }.as_bool() && unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "the pin's own window is the one Windows minimizes: a window that is minimized keeps its \
         taskbar button, and a window that is hidden takes the button away with it"
    );
    assert!(
        showing_taskbar_window().is_none(),
        "and nothing stands in for it: one pin wears one button, and this one is the window's own"
    );

    // SAFETY: the window is this test's own; globals restored afterwards.
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
    forget_the_stand_in();
}

/// Regression test: a pin put away as a window comes back as one — the Shell restores the window and the
/// pin's own collapsed state follows.
///
/// A collapse into the taskbar is app state (held previews, parked playback, a minimize ignored while
/// collapsed); a real pin's window is restored by the Shell's button asking the app nothing.
/// `the_pin_came_back` queues `PinCommand::CameBack`; `restore_pin(.., PinRestore::TheShell)` clears the
/// collapse without taking focus.
#[test]
fn a_pins_own_window_brought_back_is_the_pins_own_restore() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);

    const NO_MANS_LAND: i32 = -20000;
    let box_ = (
        NO_MANS_LAND,
        NO_MANS_LAND,
        NO_MANS_LAND + 320,
        NO_MANS_LAND + 240,
    );

    let mut pin = overlay_pin(box_, PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);

    forget_the_stand_in();
    register_the_stand_in_class();
    pin_real_window::stand_real_pin_window_for_a_test(None);
    let pin_hwnd =
        unsafe { pin_real_window::real_pin_window_at(box_) }.expect("the pin's own window");
    // SAFETY: the window is this test's own.
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    }

    collapse_pin_to(PinMinimizeTo::Taskbar);
    assert!(
        pin_is_collapsed() && unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "the pin is put away as a window, which is the state this test is about"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and the ask this app made of its own window is no restore of the Shell's"
    );

    // What the button Windows draws for that window sends on click: the Shell's own restore, reaching the
    // window rather than any app stand-in.
    // SAFETY: a message to a window of this app's own with the numbers the Shell sends.
    unsafe {
        SendMessageW(
            pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_RESTORE as usize),
            LPARAM(0),
        );
    }

    assert!(
        !unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "the Shell's own call puts the window back on the screen"
    );
    assert!(
        matches!(take_pin_command(), Some(PinCommand::CameBack)),
        "and the pin's state comes back with the window: a pin left believing it is away holds \
         everything a collapse holds back, and answers no minimize with anything"
    );

    // The answer's road: `PinRestore::TheShell` takes no focus and puts no app window in front of the
    // Shell's choice.
    restore_pin(&a_restored_window(), PinRestore::TheShell);
    assert!(!pin_is_collapsed(), "the pin is up again");

    // SAFETY: the window is this test's own; globals restored afterwards.
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
    forget_the_stand_in();
}

/// Regression test: the bubble's own `To Taskbar` row is the same door — an own-window pin goes to the
/// taskbar as a window from either collapse road.
///
/// A pin in the round bubble has its window hidden; `pin_bubble::bubble_to_taskbar` used to raise the app
/// stand-in (refused for a real pin) instead of minimizing the pin's own window, so no button appeared.
#[test]
fn a_pin_that_is_a_window_goes_to_the_taskbar_from_its_bubble_as_a_window() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);

    const NO_MANS_LAND: i32 = -20000;
    let box_ = (
        NO_MANS_LAND,
        NO_MANS_LAND,
        NO_MANS_LAND + 320,
        NO_MANS_LAND + 240,
    );

    let mut pin = overlay_pin(box_, PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);

    forget_the_stand_in();
    register_the_stand_in_class();
    pin_real_window::stand_real_pin_window_for_a_test(None);
    let pin_hwnd =
        unsafe { pin_real_window::real_pin_window_at(box_) }.expect("the pin's own window");
    // SAFETY: the window is this test's own.
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    }

    // Bubble first: the state the row is asked from — the pin's window goes down with it.
    collapse_pin_to(PinMinimizeTo::Bubble);
    assert!(
        pin_is_collapsed() && !unsafe { IsWindowVisible(pin_hwnd) }.as_bool(),
        "a pin in the bubble has its window down, which is what the row has to undo"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "a pin hidden into the bubble is not one the Shell brought back: nothing of this app's asked the \
         window down there, so nothing of it is a restore"
    );

    bubble_to_taskbar();

    assert_eq!(
        take_pin_command(),
        None,
        "and the row's own minimize is no restore either, though the window is shown to become iconic"
    );
    assert!(
        pin_is_collapsed(),
        "the pin is still put away, only somewhere else"
    );
    assert!(
        unsafe { IsWindowVisible(pin_hwnd) }.as_bool() && unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "and it is the pin's own window that is minimized: a window that is hidden wears no button, so \
         the taskbar the row asks for is a taskbar with nothing in it"
    );
    assert!(
        showing_taskbar_window().is_none(),
        "and nothing stands in for it: one pin wears one button, and this one is the window's own"
    );

    // SAFETY: the window is this test's own; globals restored afterwards.
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
    hide_pin_bubble();
    forget_the_stand_in();
}

/// Regression test: an image pin moved from the bubble into the taskbar keeps the picture its bubble
/// collapse took.
///
/// A picture's taskbar button is the pin's own window, which has no composition for the Shell to freeze
/// once hidden. The still is captured at the collapse (last moment the window is on screen, see
/// `pin_bubble::collapse_pin_to`); `pin_bubble::put_the_pins_window_in_the_taskbar` forces the app still on
/// the button and `pin_taskbar_mirror::answer_a_thumbnail_ask` hands the held picture to the Shell.
///
/// Every global written here (`REAL_PIN_HWND`, `PIN_IS_ITS_OWN_WINDOW`, the pin, the bubble, the
/// stand-in, the window) is restored by a `Drop` guard, so a failing assertion cannot leak a stale
/// pin window handle into the next tests (`bf3-d` #10-#13).
#[test]
fn an_own_window_pin_moved_from_the_bubble_into_the_taskbar_holds_the_picture_its_collapse_took() {
    let _room = the_room_to_itself();

    let _forget_stand_in_put_back = ForgetTheStandInGuard;
    let _hide_bubble_put_back = HidePinBubbleGuard;
    let _pin_put_back = PutBack(take_pin_for_a_test());
    let _own_put_back = PinIsItsOwnWindowPutBack::take();
    let _real_pin_put_back = RealPinWindowPutBack::take();

    const NO_MANS_LAND: i32 = -20000;
    let box_ = (
        NO_MANS_LAND,
        NO_MANS_LAND,
        NO_MANS_LAND + 320,
        NO_MANS_LAND + 240,
    );

    let mut pin = overlay_pin(box_, PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);

    forget_the_stand_in();
    pin_real_window::stand_real_pin_window_for_a_test(None);
    let pin_hwnd =
        unsafe { pin_real_window::real_pin_window_at(box_) }.expect("the pin's own window");
    let _pin_window_put_back = DestroyWindowOnDrop(pin_hwnd);
    // SAFETY: the window is this test's own; visible so it is a picture rather than an uncomposed window.
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    }
    // Picture box read before collapse: the still is of the window as it stood on screen.
    let picture_box = unsafe { the_client_box(pin_hwnd) };
    forget_the_pin_picture();
    let forced = stills_forced();

    // The user's road first: the pin goes away into the round bubble.
    collapse_pin_to(PinMinimizeTo::Bubble);
    assert!(
        !unsafe { IsWindowVisible(pin_hwnd) }.as_bool(),
        "the bubble's collapse takes the pin's own window off the screen"
    );
    let (_, width, height) = the_pin_picture().expect(
        "the bubble's collapse takes the picture the button of a pin moved from it into the taskbar \
         is to hold",
    );
    assert_eq!(
        (width as i32, height as i32),
        picture_box,
        "and it is taken of the window's own client area, before the collapse takes it off the screen"
    );

    // The bubble's own row moves the pin to the taskbar, where its own window owns the button.
    bubble_to_taskbar();
    assert!(
        unsafe { IsWindowVisible(pin_hwnd) }.as_bool() && unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "the pin's own window is the one put away, and put away visibly: a hidden window wears no \
         button at all"
    );
    assert_eq!(
        stills_forced(),
        forced + 1,
        "and its button is told to hold the app's own still, because a window that has been off the \
         screen since the collapse has no composition for the Shell to freeze"
    );
    let (_, width, height) =
        the_pin_picture().expect("and the picture the collapse took is the one kept");
    assert_eq!(
        (width as i32, height as i32),
        picture_box,
        "a row with no window of the pin's on the screen takes no second picture"
    );

    // The Shell's still ask carries the max thumbnail size in `lparam`'s high word (width) and low word
    // (height). GOTCHA: DWM refuses a bitmap past the largest it asks for, so the box is a real desk-still
    // size (96x72).
    let handed_over = thumbnails_handed_over();
    unsafe { answer_a_thumbnail_ask(pin_hwnd, LPARAM((96 << 16) | 72)) };
    assert_eq!(
        thumbnails_handed_over(),
        handed_over + 1,
        "the ask is answered with a bitmap made in the box it asked in"
    );

    // A restored pin is drawn live: `restore_pin` hands the still back (`the_buttons_still_is_the_apps_own(false)`)
    // and forgets the picture, or the hover stays frozen.
    let given_back = stills_given_back();
    restore_pin(&a_restored_window(), PinRestore::Pressed);
    assert!(!pin_is_collapsed(), "the pin is up again");
    assert_eq!(
        stills_given_back(),
        given_back + 1,
        "the button is told its still is its window's own again"
    );
    assert!(
        the_pin_picture().is_none(),
        "and the picture it held is forgotten with it"
    );

    // The `Drop` guards above destroy the pin window and restore `REAL_PIN_HWND`,
    // `PIN_IS_ITS_OWN_WINDOW`, the pin, the bubble and the stand-in, even if an assertion above
    // fails.
}

/// Regression test: with `Pin Mode -> Update Preview -> Move to Top` on, an update brings a pin put
/// away into the taskbar back on top of the listing the file was picked in; with the row off it
/// stays away.
///
/// CONTRACT: `src/ui/preview_window/pin_lifecycle.rs::bring_a_put_away_pin_back` restores
/// (`restore_pin(.., PinRestore::Update)`) then raises (`raise_pinned_preview`); a put-away pin has
/// no window in any band before that, so the row alone would do nothing.
/// ORDER: raise after restore — an off-screen window has no z-order place, and a hidden window's
/// show lands behind everything opened over it since (see
/// `src/ui/preview_window/pin_lifecycle.rs::show_pinned_window`).
#[test]
fn an_update_brings_a_pin_put_away_into_the_taskbar_back_on_top() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);
    let updates = CONFIG
        .lock()
        .map(|config| config.pin_update_enabled)
        .unwrap_or(true);

    /// Off every display, so the windows are no user windows; wide enough (320x240) for the pin's own chrome.
    const NO_MANS_LAND: i32 = -20000;
    let box_ = (
        NO_MANS_LAND,
        NO_MANS_LAND,
        NO_MANS_LAND + 320,
        NO_MANS_LAND + 240,
    );

    let mut pin = overlay_pin(box_, PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);

    // Stand-in class registered and no stand-in window exists, so an owed stand-in could really be made:
    // the assertion is that none is owed.
    forget_the_stand_in();
    register_the_stand_in_class();
    pin_real_window::stand_real_pin_window_for_a_test(None);
    let pin_hwnd =
        unsafe { pin_real_window::real_pin_window_at(box_) }.expect("the pin's own window");

    // PREVIEW_HWND is what `restore_pin` reads for the window to show; store the pin's own window here.
    PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
    // SAFETY: the window is this test's own.
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    }

    // The listing the file is picked in: opened after the pin's window so it starts in front — the
    // arrangement an update is answered from.
    let listing = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            NO_MANS_LAND,
            NO_MANS_LAND,
            320,
            240,
            None,
            None,
            None,
            None,
        )
        .expect("a window for the listing")
    };
    // SAFETY: the window is this test's own; shown (an offscreen window still counts as Shell-listed for
    // the z-order assertion below).
    unsafe {
        let _ = ShowWindow(listing, SW_SHOWNOACTIVATE);
    }
    assert!(
        unsafe { stands_over(listing, pin_hwnd) },
        "the window this test opened after the pin's is the one in front of it"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_enabled = true;
        config.pin_update_move_to_top = true;
    }

    // Minimize road: the pin goes away as a window — the state the update below answers from.
    collapse_pin_to(PinMinimizeTo::Taskbar);
    assert!(
        pin_is_collapsed() && unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "the pin is put away, and the window it stands in is the one Windows minimized"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and the ask this app made of its own window is no restore of the Shell's"
    );

    // The update: `an_update_brings_a_put_away_pin_back` (Move to Top on), then the named-file door brings
    // the window back in front of the listing.
    assert!(
        an_update_brings_a_put_away_pin_back(),
        "with `Move to Top` on, an update is the pin coming forward — and a pin that is away has nothing
         to bring forward but itself"
    );
    // The pin's current file (the door gates on `pinned_path()`): an update's pick names an unread file, and
    // the window is not put up until that file is on it (see `pin_lifecycle::bring_a_put_away_pin_back`).
    let on_the_pin = pinned_path().expect("the file the pin is showing");
    assert!(
        bring_a_put_away_pin_back(&on_the_pin),
        "so the pin the update names a file for is the pin that comes back up"
    );

    assert!(
        !pin_is_collapsed(),
        "the pin is up again, and what the collapse held back is the tick's to give back"
    );
    assert!(
        unsafe { IsWindowVisible(pin_hwnd) }.as_bool() && !unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "and it is the window Windows minimized that comes back, rather than a stand-in for it: a pin
         put away as a window is the window minimized, and the window is what the update brings up"
    );
    assert!(
        unsafe { stands_over(pin_hwnd, listing) },
        "the pin is put in front of the window the file was picked in, which is the one thing an
         update owes a pin it brings forward"
    );
    assert_eq!(
        unsafe { GetWindowLongPtrW(pin_hwnd, GWL_EXSTYLE) } as u32 & WS_EX_TOPMOST.0,
        0,
        "and no band is kept for it: `Pin Mode → Always On Top` is the only thing that keeps a pin over
         other programs, and the next click on another window puts this one behind it"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and the restore this road asked for is no restore of the Shell's to answer as well"
    );

    // Row off: an update swaps the file into the put-away pin where it stands; it stays away until the user
    // restores it.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_update_move_to_top = false;
    }
    collapse_pin_to(PinMinimizeTo::Taskbar);
    let _ = take_pin_command();
    assert!(
        pin_is_collapsed() && unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "the pin is put away again, which is the state this half is about"
    );
    assert!(
        !an_update_brings_a_put_away_pin_back(),
        "with the row off an update does not bring a put-away pin back"
    );
    assert!(
        !bring_a_put_away_pin_back(&on_the_pin),
        "and the road answers that there was nothing to bring back"
    );
    assert!(
        pin_is_collapsed() && unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "so the file is swapped into the pin where the minimize put it, behind the button that stands
         for it, until the user brings it back themselves"
    );

    // SAFETY: both windows are this test's own; globals restored afterwards.
    unsafe {
        let _ = DestroyWindow(listing);
    }
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
    forget_the_stand_in();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_enabled = updates;
        config.pin_update_move_to_top = move_to_top;
    }
}

/// Regression test: a put-away pin comes back on the file an update names, not a tick before that file is
/// on its window (no flash of the previous image while the read/decode runs).
///
/// `pin_lifecycle::bring_a_put_away_pin_back` gates on `pinned_path().as_deref() == Some(named)` rather
/// than the caller's word: `pin_install::install_pinned_media` writes path + media together, so a pin
/// naming the file is a pin showing it; before that there is nothing to come back on.
#[test]
fn a_put_away_pin_comes_back_on_the_file_the_update_names_rather_than_before_it() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);
    let updates = CONFIG
        .lock()
        .map(|config| config.pin_update_enabled)
        .unwrap_or(true);

    /// Off every display, so the window is no user window; wide enough (320x240) for the pin's own chrome.
    const NO_MANS_LAND: i32 = -20000;
    let box_ = (
        NO_MANS_LAND,
        NO_MANS_LAND,
        NO_MANS_LAND + 320,
        NO_MANS_LAND + 240,
    );

    let mut pin = overlay_pin(box_, PinChrome::always());
    pin.collapsed = false;
    let showing_before = pin.path.clone();
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);

    // Stand-in class registered and no stand-in window exists, so an owed stand-in could really be made:
    // the assertion is that the pin stays away.
    forget_the_stand_in();
    register_the_stand_in_class();
    pin_real_window::stand_real_pin_window_for_a_test(None);
    let pin_hwnd =
        unsafe { pin_real_window::real_pin_window_at(box_) }.expect("the pin's own window");
    // PREVIEW_HWND is what `restore_pin` reads for the window to show; here the pin's own window.
    PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
    // SAFETY: the window is this test's own.
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    }

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_enabled = true;
        config.pin_update_move_to_top = true;
    }

    // Minimize road: the pin goes away as a window — the state the update below answers from.
    collapse_pin_to(PinMinimizeTo::Taskbar);
    assert!(
        pin_is_collapsed() && unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "the pin is put away, and the window it stands in is the one Windows minimized"
    );

    // The update's file, nothing read yet: the pin still shows the previous file, so there is nothing to come
    // back on; a show here would flash that file while read/decode runs.
    let update = PathBuf::from("picture-after-it.png");
    assert_ne!(
        update, showing_before,
        "the update names another file than the one the pin is showing"
    );
    assert!(
        !bring_a_put_away_pin_back(&update),
        "a restore answered before the file is on the window is no restore: the pin is not showing the file it names"
    );
    assert!(
        pin_is_collapsed() && unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "so the pin stays where the collapse left it rather than coming up on the file before it, \
         which is the flash the user sees between the two images"
    );

    // Stands the install's write (`pin_install::install_pinned_media` sets path + media together): only the
    // path is needed for the door's gate. `show_pinned_window` paints before showing, so the window comes up
    // on this file and no other.
    if let Some(mut state) = pin_state() {
        if let Some(pin) = state.pin_mut() {
            pin.path = update.clone();
        }
    }

    assert!(
        bring_a_put_away_pin_back(&update),
        "and the pin comes back where the file it was brought back for is the file on it"
    );
    assert!(!pin_is_collapsed(), "the pin is up again");
    assert!(
        unsafe { IsWindowVisible(pin_hwnd) }.as_bool() && !unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "and the window Windows minimized is the one that comes back"
    );

    // SAFETY: the window is this test's own; globals restored afterwards.
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
    forget_the_stand_in();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_enabled = updates;
        config.pin_update_move_to_top = move_to_top;
    }
}

/// Regression test: the pair's taskbar button is a window the Shell has a system menu for — a window
/// without one gets a button with no icon and no `SC_MINIMIZE`/`SIZE_MINIMIZED` on its button menu (see
/// `pin_taskbar::stand_in_style`, `pin_real_window::real_pin_style`).
///
/// Traced fault: a click on the pair's button delivered the film host nothing (no activation,
/// `SC_MINIMIZE`, `SIZE_MINIMIZED`) and drew the default exe rectangle — the host was the one buttoned
/// window lacking `WS_SYSMENU | WS_MINIMIZEBOX`, which
/// `pin_film_host::the_button_shells_reads_its_gestures_from` now gives both hosts.
///
/// Both host roads covered: `pin_film_host::create_raw_host` (fresh host) and
/// `pin_film_host::promote_the_hover_film_host` (a hover host never went through it). Both hosts are
/// enabled (presses are kept off by `WM_NCHITTEST` -> `HTTRANSPARENT`, not `WS_DISABLED`) and captionless
/// (`WS_CAPTION` absent, so the system menu is never drawn).
#[test]
fn the_hosts_button_is_a_window_the_shell_has_a_system_menu_for() {
    let _room = the_room_to_itself();
    let previous = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    // The two style words and the icon read from the window itself (words: `pin_taskbar::stand_in_style`,
    // `pin_real_window::real_pin_style`; icon via `WM_GETICON`).
    let system_menu = (WS_SYSMENU | WS_MINIMIZEBOX).0 as isize;
    let style_of = |hwnd: HWND| unsafe { GetWindowLongPtrW(hwnd, GWL_STYLE) };
    let holds_the_system_menu = |hwnd: HWND| style_of(hwnd) & system_menu == system_menu;
    let the_icon = |hwnd: HWND| unsafe {
        SendMessageW(hwnd, WM_GETICON, WPARAM(ICON_BIG as usize), LPARAM(0)).0
    };

    // The host the pin makes for its film (`pin_film_host::create_raw_host`).
    {
        let film = super::pin_film_host_window::StandingFilm::new();
        // SAFETY: the pin and its host are this test's own; globals written here are restored when the
        // stand is dropped.
        unsafe { show_pinned_window(film.pin_hwnd) };
        let host = pin_film_host::film_host().expect("the film's host");

        assert!(
            holds_the_system_menu(host),
            "the window the pair's button belongs to wears the two words the Shell reads it for: \
             {:x}",
            style_of(host)
        );
        assert_eq!(
            style_of(host) & WS_CAPTION.0 as isize,
            0,
            "and no caption, because the words are the Shell's read of a button rather than a frame \
             to be drawn around the film"
        );
        assert!(
            unsafe { IsWindowEnabled(host).as_bool() },
            "and it is an ordinary enabled window, so the Shell can activate it and put it down: the \
             presses are kept for the pin by the host's hit test rather than by `WS_DISABLED`"
        );
        assert_ne!(
            the_icon(host),
            0,
            "and it carries the app's own icon, rather than being the button with no icon on it \
             that a window without a system menu is given"
        );
    }

    // The host a hover's was promoted into, which the pin never made
    // (`pin_film_host::promote_the_hover_film_host`).
    {
        let film = super::pin_film_host_window::StandingFilm::new();
        let path = PathBuf::from("a-film.mkv");
        let hover = unsafe { super::pin_film_host_window::HostedHover::up(&film, &path, 3.0) };
        assert!(
            !holds_the_system_menu(hover.host),
            "a hover's host is nobody's button, so it is made without the two words: {:x}",
            style_of(hover.host)
        );

        pin_stands_in_its_own_window(true);
        // SAFETY: a take-up on the hover this test stood, with every global restored by the stands' own
        // drops.
        unsafe { show_pinned_window(film.pin_hwnd) };
        assert_eq!(
            pin_film_host::film_host(),
            Some(hover.host),
            "the hover's host is the pin's host"
        );
        assert!(
            holds_the_system_menu(hover.host),
            "and the promotion gives it the two words the Shell reads its button for: {:x}",
            style_of(hover.host)
        );
        assert_eq!(
            style_of(hover.host) & WS_CAPTION.0 as isize,
            0,
            "with no caption drawn around the film"
        );
        assert!(
            unsafe { IsWindowEnabled(hover.host).as_bool() },
            "and the host it was is an ordinary window now, enabled like the host the pin makes: a \
             disabled window is one the Shell can neither activate nor put down"
        );
        assert_ne!(
            the_icon(hover.host),
            0,
            "and the app's icon on the window itself, because the class it was made from is the \
             hover's and carries none"
        );

        drop(hover);
    }

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = previous;
    }
}

/// Regression test: the pair's taskbar button belongs to the pair under either `Pin Mode -> Always On Top`
/// setting — worn by the host that owns the pin's chrome, never a second one on the pin's own window;
/// while the host is down the chrome carries it so the pin stays reachable from the taskbar.
///
/// `pin_film_host::the_button_follows_the_screen` is the live bit writer
/// (`pin_real_window::write_the_pin_window_appwindow`: ex-style write + `SWP_FRAMECHANGED` +
/// `ITaskbarList` AddTab/DeleteTab when visible), called on every host show/hide; the setting row
/// (`pin_film_host::the_button_follows_the_setting`) keeps the host's bit on either setting.
#[test]
fn the_pairs_taskbar_button_is_the_settings() {
    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    let pin = pin_real_window::real_pin_window().expect("the pin's own window");
    let previous = pin_always_on_top();
    let wears_a_button = |hwnd: HWND| unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) } & WS_EX_APPWINDOW.0 as isize != 0;

    // Setting off: before the film draws the host is still hidden, so `show_pinned_window` puts the pair's
    // button on the pin's own chrome.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool(),
        "a host with no picture in it is not on the screen yet"
    );
    assert!(
        wears_a_button(pin),
        "so the pair's button is on the chrome from the pin's own show: it is the only window of \
         the pair the Shell has, and a pin that is on the screen with no button at all is a pin the \
         taskbar cannot bring back"
    );

    // The film draws and `set_the_pin_film_host_visible(true)` shows the host: the button moves to the
    // window the Shell lists.
    let pid = unsafe { GetCurrentProcessId() };
    film.drawn_in_the_host(pid);
    let picture = unsafe { super::pin_film_host_window::a_source_of_the_host(host) };
    unsafe { pin_film_host::set_the_pin_film_host_visible(true) };
    assert!(
        wears_a_button(host),
        "a pin that is not Always On Top wears a taskbar button, on the host that owns its chrome"
    );
    assert!(
        !wears_a_button(pin),
        "and the pin's own window is listed with the host that owns it rather than beside it"
    );

    // A host that goes down hands the pair's button to the chrome: a swap hides the host while the next
    // player loads (`pin_film_host::take_the_film_off_the_band`), and an owned window of a hidden owner
    // wears no button — the pin would be unreachable from the taskbar.
    unsafe { pin_film_host::set_the_pin_film_host_visible(false) };
    assert!(
        !unsafe { IsWindowVisible(host) }.as_bool() && unsafe { IsWindowVisible(pin) }.as_bool(),
        "the host is down and the chrome it owns is still the window the user has"
    );
    assert!(
        wears_a_button(pin),
        "so the chrome wears the pair's button while its host is down"
    );

    // And back: the host is the Shell-listed window again, and the chrome is not listed beside it.
    unsafe { pin_film_host::set_the_pin_film_host_visible(true) };
    assert!(
        wears_a_button(host) && !wears_a_button(pin),
        "and a host that comes back takes the button back with it, once"
    );

    // Always On Top turned on with the pin standing: the button stays on the host
    // (`the_button_follows_the_setting`).
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    unsafe { pin_film_host::the_button_follows_the_setting() };
    assert!(
        wears_a_button(host) && !wears_a_button(pin),
        "a pin that is Always On Top keeps its taskbar button on the host that owns its chrome"
    );

    // Hidden host of an Always On Top pin: the host's bit stays set and the chrome is handed the pair's
    // button.
    unsafe { pin_film_host::set_the_pin_film_host_visible(false) };
    assert!(
        wears_a_button(host) && wears_a_button(pin),
        "a hidden host of a pin that is Always On Top hands the button to the chrome"
    );
    unsafe { pin_film_host::set_the_pin_film_host_visible(true) };
    assert!(
        wears_a_button(host) && !wears_a_button(pin),
        "and the show of it takes the button back"
    );

    // And off again: the same button comes back, on the same window.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    unsafe { pin_film_host::the_button_follows_the_setting() };
    assert!(
        wears_a_button(host) && !wears_a_button(pin),
        "and a setting turned off gives the pair its button back, once"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = previous;
    }
    unsafe { put_away_a_window_of_the_suite(picture) };
}

/// Regression test: a pair promoted out of a hover wears its taskbar button while the setting says the pin
/// is on top, worn by the host that owns its chrome rather than the pin's own window.
///
/// `pin_film_host::promote_the_hover_film_host` writes the bit live via
/// `pin_film_host::the_button_follows_the_screen` -> `pin_real_window::write_the_pin_window_appwindow`;
/// `pin_film_host::the_button_follows_the_setting` keeps it on the host with `Always On Top` off too.
#[test]
fn a_promoted_pair_wears_its_button_with_always_on_top() {
    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let hover = unsafe { super::pin_film_host_window::HostedHover::up(&film, &path, 3.0) };
    let previous = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    pin_stands_in_its_own_window(true);
    unsafe { show_pinned_window(film.pin_hwnd) };
    assert_eq!(
        pin_film_host::film_host(),
        Some(hover.host),
        "the hover's host is the pin's host"
    );
    assert!(
        unsafe { GetWindowLongPtrW(hover.host, GWL_EXSTYLE) } & WS_EX_APPWINDOW.0 as isize != 0,
        "a pair promoted out of a hover with Always On Top on wears its taskbar button on the host"
    );

    // Setting off keeps the button on that same host — it is the window the Shell lists.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    unsafe { pin_film_host::the_button_follows_the_setting() };
    assert!(
        unsafe { GetWindowLongPtrW(hover.host, GWL_EXSTYLE) } & WS_EX_APPWINDOW.0 as isize != 0,
        "and a setting turned off keeps the promoted pair's button on the host"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = previous;
    }
    drop(hover);
}

/// Regression test: a pair promoted out of a hover asks for its button through the live bit road, never
/// through a hide/show of the host.
///
/// Promotion turns a hover host (topmost, tool, non-activating, no button) into the Shell-listed pin
/// window. GOTCHA: never hide/re-show a visible window to make the Shell re-read `WS_EX_APPWINDOW` — that
/// unmap/flashes a live film host. `pin_real_window::write_the_pin_window_appwindow` updates the ex style
/// live + `SWP_FRAMECHANGED`, and syncs the Shell tab (`ITaskbarList` AddTab/DeleteTab) when visible;
/// `pin_real_window::the_appwindow_shows()` stays empty.
///
/// Setting off here: the host wears the button and the chrome is not listed beside it.
#[test]
fn a_promoted_pair_asks_for_its_button_on_the_show_that_reads_it() {
    let _room = the_room_to_itself();

    let film = super::pin_film_host_window::StandingFilm::new();
    let path = PathBuf::from("a-film.mkv");
    let hover = unsafe { super::pin_film_host_window::HostedHover::up(&film, &path, 3.0) };
    let previous = pin_always_on_top();
    let wears_a_button = |hwnd: HWND| unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) }
        & WS_EX_APPWINDOW.0 as isize
        != 0;
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    pin_stands_in_its_own_window(true);

    pin_real_window::forget_the_appwindow_shows();
    unsafe { show_pinned_window(film.pin_hwnd) };
    let pin = pin_real_window::real_pin_window().expect("the pin's own window");
    assert_eq!(
        pin_film_host::film_host(),
        Some(hover.host),
        "the hover's host is the pin's host"
    );

    assert!(
        wears_a_button(hover.host),
        "a promoted pair that is not Always On Top wears its button on the host the Shell lists"
    );
    assert!(
        !wears_a_button(pin),
        "and the chrome it owns is not listed beside it"
    );
    assert!(
        pin_real_window::the_appwindow_shows().is_empty(),
        "and no hide was bought for it: the appwindow bit is written on the live window \
         (`write_the_pin_window_appwindow` sets the style, has the window re-read it and syncs the \
         Shell tab) rather than by hiding and re-showing the pair, which would unmap and flash the \
         film: {:?}",
        pin_real_window::the_appwindow_shows()
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = previous;
    }
    drop(hover);
}

/// Test stand-in for the taskbar thread (`Shell_TrayWnd`'s own on the measured desktop): the tests below
/// cannot take one from their desktop (see `pin_film_host::stand_the_taskbars_thread_at`).
const THE_TASKBARS_THREAD: u32 = 7_448;

/// Another program's thread from that measurement: what an Alt-Tab away from the pin names as the side that
/// took it, and what a button take-away must never name.
const ANOTHER_PROGRAMS_THREAD: u32 = 8_940;

/// Delivers the blink a click on the pair's button produces when the Shell cannot put the window down:
/// `WM_ACTIVATEAPP(0)` while the caret is in the pin (trace `.682`, `focus=pin`), focus loss (`.685`
/// `WM_KILLFOCUS`), `WM_ACTIVATEAPP(1)` with no caret anywhere (`.696`), the chrome's `WA_ACTIVE`
/// (`.698`), caret back in the pin (`.698`).
///
/// ORDER: the caret is gone before the activation arrives, so the press fact must be noted at the take-away
/// (`pin_film_host::note_the_app_was_taken_away_while_the_pin_held_the_keyboard`), not read at the
/// activation (`pin_film_host::answer_a_click_on_the_chromes_button`).
///
/// UNIT: both `lParam`s are the switch's other side — the take-away names `taskbars_thread` (the stood
/// taskbar thread, `pin_film_host::the_taskbars_thread`), the come-back this app's own thread.
///
/// SAFETY: messages go to the pin's own window with the numbers the Shell sends; the caret is moved on
/// this thread's own windows.
unsafe fn the_shell_blinks_the_app_away_and_back(chrome: HWND, taskbars_thread: u32) {
    unsafe {
        // The take-away: caret still in the pin, taskbar named as the side that took it — the instant the
        // fact is read at.
        SendMessageW(
            chrome,
            WM_ACTIVATEAPP,
            WPARAM(0),
            LPARAM(taskbars_thread as isize),
        );
        // Windows takes the caret with the app (trace `.685` `WM_KILLFOCUS`); `GetFocus()` is empty until
        // the blink's end.
        let _ = SetFocus(None);
        // App given back with no caret anywhere, by this app's own thread.
        SendMessageW(
            chrome,
            WM_ACTIVATEAPP,
            WPARAM(1),
            LPARAM(GetCurrentThreadId() as isize),
        );
        // The chrome's own activation: the click all of the above is read by.
        SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0));
        // Caret back in the pin, where the click's own activation leaves it.
        let _ = SetFocus(chrome);
    }
}

/// Regression test: a click on the pair's button while the pin is in front reaches the chrome and is the
/// pin's minimize.
///
/// The button is the film host's, but a real click has been traced activating/deactivating the pin's chrome
/// and handing the host nothing: the Shell falls back to the window already in front, which it cannot put
/// down; what arrives is the blink, read as the press by
/// `pin_film_host::answer_a_click_on_the_chromes_button`.
///
/// The first click from behind is still the handover: it puts the caret in the pin and notes the app moved
/// it (`pin_film_host::the_app_moved_the_caret_just_now`), so its activation is not read as a press. The
/// next click is past that note's settle, stood here rather than waited out.
#[test]
fn a_click_on_the_pairs_button_at_the_chrome_is_the_pins_minimize() {
    let _room = the_room_to_itself();

    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals written here are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let chrome = film.pin_hwnd;
    let _ = take_pin_command();

    // Click from behind = handover: the pin holds the caret from here on.
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert!(
        pin_is_focused(),
        "the first click on the button leaves the caret in the pin, which is the state the second is \
         read in"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and a click that only hands the keyboard over asks for nothing else"
    );

    // The hand's next click is hundreds of ms away: stand the caret-moved note's settle in the past instead
    // of waiting it out.
    pin_film_host::stand_the_caret_moved_at(Some(Instant::now() - Duration::from_millis(300)));

    // The taskbar's thread stood in place of the Shell's (a test cannot take one from its desktop; see
    // `pin_film_host::stand_the_taskbars_thread_at`).
    pin_film_host::stand_the_taskbars_thread_at(Some(THE_TASKBARS_THREAD));

    // The click as the Shell delivers it at the chrome.
    unsafe { the_shell_blinks_the_app_away_and_back(chrome, THE_TASKBARS_THREAD) };

    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "the blink is the button's press, and the pin is put away by its own taskbar road"
    );
    assert!(
        pin_is_focused(),
        "and the caret is back in the pin, which is where the blink's last message left it — the \
         activation the press was read at came with no caret in the pin at all"
    );
    assert!(
        !pin_is_collapsed(),
        "and the chrome answers with the command rather than putting anything down itself: the \
         collapse is the loop's"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// Regression test: a pin that simply comes back (e.g. Alt-Tab into it) is not a click on the pair's button.
///
/// The press signature is the app taken away while the pin held the keyboard
/// (`pin_film_host::the_app_was_taken_away_while_the_pin_held_the_keyboard`); an app never taken away has
/// no note, however the chrome is activated. A note older than the settle is cleared on read and is no part
/// of this click either.
#[test]
fn a_pin_that_simply_comes_back_is_not_a_click_on_the_chromes_button() {
    let _room = the_room_to_itself();

    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals written here are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let chrome = film.pin_hwnd;
    let _ = take_pin_command();

    // Caret in the pin, where a click from behind leaves it.
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert!(pin_is_focused(), "the pin is the window the user is in");
    let _ = take_pin_command();
    pin_film_host::stand_the_caret_moved_at(Some(Instant::now() - Duration::from_millis(300)));

    // Alt-Tab shape: the app is given back by its own thread with no take-away behind it.
    unsafe {
        SendMessageW(
            chrome,
            WM_ACTIVATEAPP,
            WPARAM(1),
            LPARAM(GetCurrentThreadId() as isize),
        )
    };
    unsafe { SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        None,
        "an app that simply comes back was not taken away, so the activation is not the button's"
    );

    // A take-away whose settle has run out is a blink long finished, not this click.
    pin_film_host::stand_the_app_taken_away_with_the_caret_at(Some(
        Instant::now() - Duration::from_millis(300),
    ));
    unsafe { SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        None,
        "and neither is an activation that comes long after the note the Shell left"
    );

    // Same activation with a take-away inside its settle is the press — proving the note is the check that
    // refused the cases above.
    pin_film_host::stand_the_app_taken_away_with_the_caret_at(Some(Instant::now()));
    unsafe { SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "a pin the Shell took away and gave back inside the settle is the button's press"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// Regression test: a take-away the pin held no keyboard for is not a click on the pair's button.
///
/// A press requires the taskbar to take the app away with the caret in the pin; the caret is read at the
/// take-away because the activation arrives with none
/// (`pin_film_host::note_the_app_was_taken_away_while_the_pin_held_the_keyboard`). Same blink messages and
/// taskbar thread as a click, only the caret absent — the refusal must come from the take-away check
/// (asserted via the trace line), not from an activation-time caret read.
#[test]
fn a_take_away_while_the_pin_holds_no_keyboard_is_not_a_click_on_the_chromes_button() {
    let _room = the_room_to_itself();

    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals written here are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let chrome = film.pin_hwnd;
    let _ = take_pin_command();
    pin_film_host::stand_the_caret_moved_at(Some(Instant::now() - Duration::from_millis(300)));
    pin_film_host::stand_the_app_taken_away_with_the_caret_at(None);
    assert!(
        !pin_is_focused(),
        "the pin holds no keyboard: this is a click that arrives while the user is in another program"
    );

    // The click's blink from the taskbar, with no caret in the pin at its take-away.
    pin_film_host::stand_the_taskbars_thread_at(Some(THE_TASKBARS_THREAD));
    pin_trace::clear_noted();
    unsafe {
        SendMessageW(
            chrome,
            WM_ACTIVATEAPP,
            WPARAM(0),
            LPARAM(THE_TASKBARS_THREAD as isize),
        )
    };
    unsafe {
        SendMessageW(
            chrome,
            WM_ACTIVATEAPP,
            WPARAM(1),
            LPARAM(GetCurrentThreadId() as isize),
        )
    };
    unsafe { SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    let noted = pin_trace::noted_lines();

    assert_eq!(
        take_pin_command(),
        None,
        "a taking away the pin held no keyboard for is no part of a click on the button"
    );
    assert!(
        noted.iter().any(|line| line
            == "pin decision a click on the chrome's button: refused, the taskbar did not take the app \
                away while the pin held the keyboard"),
        "and the taking is the check that answered rather than the caret read at the activation: {noted:?}"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// Regression test: a take-away by another program is not a click on the pair's button.
///
/// `WM_ACTIVATEAPP`'s `lParam` is the other side's thread id: the taskbar's button names the taskbar's
/// thread, an Alt-Tab away/back names another program's (`pin_film_host::the_taskbars_thread`). Measured
/// on this desktop: taskbar blink `7448` (`Shell_TrayWnd`'s thread, `THE_TASKBARS_THREAD`), deactivation
/// to another program `8940` (`ANOTHER_PROGRAMS_THREAD`). The same blink with the taskbar thread is the
/// press, proving the thread is the check that refused the first.
#[test]
fn a_take_away_by_another_program_is_not_a_click_on_the_chromes_button() {
    let _room = the_room_to_itself();

    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals written here are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let chrome = film.pin_hwnd;
    let _ = take_pin_command();

    // Caret in the pin and the next click beyond the caret note's settle: the state a second click is read in.
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert!(pin_is_focused(), "the pin is the window the user is in");
    let _ = take_pin_command();
    pin_film_host::stand_the_caret_moved_at(Some(Instant::now() - Duration::from_millis(300)));

    // Taskbar thread stood; another program's thread (`ANOTHER_PROGRAMS_THREAD`) is the side that took
    // the app away: the Alt-Tab shape, away and back inside a settle.
    pin_film_host::stand_the_taskbars_thread_at(Some(THE_TASKBARS_THREAD));
    pin_trace::clear_noted();
    unsafe {
        SendMessageW(
            chrome,
            WM_ACTIVATEAPP,
            WPARAM(0),
            LPARAM(ANOTHER_PROGRAMS_THREAD as isize),
        )
    };
    unsafe {
        SendMessageW(
            chrome,
            WM_ACTIVATEAPP,
            WPARAM(1),
            LPARAM(GetCurrentThreadId() as isize),
        )
    };
    unsafe { SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    let noted = pin_trace::noted_lines();
    assert_eq!(
        take_pin_command(),
        None,
        "an app another program took away and gave back is not a click on the taskbar's button"
    );
    assert!(
        noted.iter().any(|line| line
            == "pin decision a click on the chrome's button: refused, the taskbar did not take the app \
                away while the pin held the keyboard"),
        "and the thread that took the app is the check that answered: {noted:?}"
    );

    // The same blink from the taskbar is the press the refusal above is told from: proves the thread (not the
    // caret, button or settle) was the check.
    unsafe { the_shell_blinks_the_app_away_and_back(chrome, THE_TASKBARS_THREAD) };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "a taking the taskbar made while the pin held the keyboard is the button's press"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// Regression test: an activation caused by this app moving its own caret is not a click on the pair's
/// button.
///
/// Both caret roads — a press on the pin (`pin_model::pin_take_focus`) and the host-from-behind handover
/// (`pin_model::pin_take_the_caret`) — note the app moved the caret, so the following activation is the
/// app's own (`pin_film_host::the_app_moved_the_caret_just_now`); read as a click, a press on the pin would
/// put it away.
///
/// The asks go through the `RecordedPinWindow` seam (no `SetForegroundWindow` on the user's desktop); the
/// caret is the real one the click from behind handed the pin.
#[test]
fn a_click_the_app_moved_its_own_caret_for_is_not_a_click_on_the_chromes_button() {
    let _room = the_room_to_itself();

    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals written here are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let chrome = film.pin_hwnd;
    let _ = take_pin_command();
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert!(
        pin_is_focused(),
        "the click from behind leaves the caret in the pin"
    );
    let _ = take_pin_command();

    // Press on the pin: `pin_take_focus` asks for the foreground (activating the chrome) and notes the
    // caret move; the take-away note is set as the Shell leaves it, so only the caret note can refuse.
    pin_film_host::stand_the_caret_moved_at(None);
    pin_film_host::stand_the_app_taken_away_with_the_caret_at(Some(Instant::now()));
    let recorder = RecordedPinWindow::new(film.pin_hwnd.0 as isize);
    // SAFETY: the ask is recorded through the seam, not made on the user's desktop.
    unsafe { pin_take_focus(film.pin_hwnd, &recorder) };
    unsafe { SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        None,
        "the activation a press on the pin causes is not a click on the pair's button"
    );
    assert!(
        pin_is_focused(),
        "and the pin holds the caret still, so the refusal is the caret's own note rather than a taking \
         the note never made"
    );

    // Host-from-behind handover: `pin_take_the_caret` moves the caret the other road's way and is
    // read by the same note.
    pin_film_host::stand_the_caret_moved_at(None);
    let recorder = RecordedPinWindow::new(film.pin_hwnd.0 as isize);
    // SAFETY: the ask is recorded through the seam, not made on the user's desktop.
    unsafe { pin_take_the_caret(film.pin_hwnd, &recorder) };
    pin_film_host::stand_the_app_taken_away_with_the_caret_at(Some(Instant::now()));
    unsafe { SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        None,
        "and the activation the handover causes is not the button's second click"
    );

    // Caret note cleared: the same activation is a press — proving the note (not the pin, button or blink)
    // refused both above.
    pin_film_host::stand_the_caret_moved_at(None);
    pin_film_host::stand_the_app_taken_away_with_the_caret_at(Some(Instant::now()));
    unsafe { SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "an activation no caret of the app's is behind is a press on the pair's button"
    );

    // Release the keyboard claim one of the presses took; no user window is held.
    pin_release_focus();

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

/// Regression test: the click that restored the pin is not a click on the chrome's button either.
///
/// The Shell's restore of the pair is an activation storm that can reach the chrome
/// (`pin_film_host::the_restore_is_settling`): the press blink alone is not enough because a press on the
/// button that brought the pin back IS the restore's own. Past the settle the same click is a click again,
/// proving the note is the one refusal.
#[test]
fn the_click_that_restored_the_pin_is_not_a_click_on_the_chromes_button() {
    let _room = the_room_to_itself();

    let before = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let film = super::pin_film_host_window::StandingFilm::new();
    // SAFETY: the pin and host are this test's own; globals written here are restored when the stand drops.
    unsafe { show_pinned_window(film.pin_hwnd) };
    let host = pin_film_host::film_host().expect("the film's host");
    let chrome = film.pin_hwnd;
    let _ = take_pin_command();

    // Caret in the pin; the click-from-behind caret note is beyond its settle.
    unsafe { SendMessageW(host, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert!(pin_is_focused(), "the pin is the window the user is in");
    let _ = take_pin_command();
    pin_film_host::stand_the_caret_moved_at(Some(Instant::now() - Duration::from_millis(300)));

    // A press on the button with a Shell restore of the pair settling behind it.
    pin_film_host::stand_the_app_taken_away_with_the_caret_at(Some(Instant::now()));
    pin_film_host::stand_the_restore_noted_at(Some(Instant::now()));
    unsafe { SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        None,
        "the restore's own storm is not the user's next click, and it puts nothing away"
    );

    // Past the settle the restore is no longer settling: the same activation is a click.
    pin_film_host::stand_the_restore_noted_at(Some(Instant::now() - Duration::from_millis(300)));
    unsafe { SendMessageW(chrome, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        "and a press that comes after the restore is a press: it is the button's own minimize"
    );

    pin_film_host::stand_the_restore_noted_at(None);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
}

#[test]
fn bubble_to_taskbar_preserves_preview_aspect_and_never_adopts_bubble_rect() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_own = pin_is_its_own_window();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut m| m.take());

    register_the_stand_in_class();
    forget_the_stand_in();
    forget_the_pin_picture();

    // 320x180 (16:9) solid blue BGRA [220, 40, 10, 255] in CURRENT_MEDIA.
    let mut pixels = vec![0u8; 320 * 180 * 4];
    for px in pixels.as_chunks_mut::<4>().0 {
        px.copy_from_slice(&[220, 40, 10, 255]);
    }
    let media = static_image_media(
        Arc::new(ImageFrame::new(pixels, 320, 180, 0)),
        MediaType::StaticImage,
    );
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    let preview = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (0, 0, 320, 180),
        )
    };
    PREVIEW_HWND.store(preview.0 as isize, Ordering::SeqCst);

    let mut pin = overlay_pin((100, 80, 420, 260), PinChrome::always());
    pin.collapsed = false;
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(false);

    collapse_pin_to(PinMinimizeTo::Bubble);
    let (_, w_before, h_before) =
        the_pin_picture().expect("collapse to bubble captures the 16:9 preview picture");
    assert_eq!((w_before, h_before), (320, 180));

    bubble_to_taskbar();
    let (_, w_after, h_after) =
        the_pin_picture().expect("bubble_to_taskbar preserves the 16:9 preview picture");
    assert_eq!((w_after, h_after), (320, 180));

    let stand_in = showing_taskbar_window().expect("stand-in is showing in taskbar");
    let mut placement = windows::Win32::UI::WindowsAndMessaging::WINDOWPLACEMENT {
        length: std::mem::size_of::<windows::Win32::UI::WindowsAndMessaging::WINDOWPLACEMENT>()
            as u32,
        ..Default::default()
    };
    assert!(
        unsafe {
            windows::Win32::UI::WindowsAndMessaging::GetWindowPlacement(stand_in, &mut placement)
        }
        .is_ok(),
        "stand-in window placement is readable"
    );
    let normal = placement.rcNormalPosition;
    assert_eq!(
        (normal.right - normal.left, normal.bottom - normal.top),
        (320, 180),
        "stand-in keeps 16:9 aspect ratio, never adopting the square bubble rect"
    );

    unsafe {
        put_away_a_window_of_the_suite(preview);
    }
    hide_pin_bubble();
    forget_the_stand_in();
    forget_the_pin_picture();
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

#[test]
fn swapping_file_while_collapsed_invalidates_and_refreshes_pin_picture() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_own = pin_is_its_own_window();
    let previous_window = pin_real_window::real_pin_window();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut m| m.take());

    forget_the_pin_picture();

    const NO_MANS_LAND: i32 = -20000;
    let box_ = (
        NO_MANS_LAND,
        NO_MANS_LAND,
        NO_MANS_LAND + 320,
        NO_MANS_LAND + 180,
    );
    let mut pin = overlay_pin(box_, PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);
    pin_real_window::stand_real_pin_window_for_a_test(None);
    let pin_hwnd =
        unsafe { pin_real_window::real_pin_window_at(box_) }.expect("the pin's own window");

    // First file: 320x180 landscape green BGRA [20, 200, 30, 255].
    let mut landscape = vec![0u8; 320 * 180 * 4];
    for px in landscape.as_chunks_mut::<4>().0 {
        px.copy_from_slice(&[20, 200, 30, 255]);
    }
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(static_image_media(
            Arc::new(ImageFrame::new(landscape, 320, 180, 0)),
            MediaType::StaticImage,
        ));
    }
    pin_taskbar_mirror::take_the_picture_of(pin_hwnd);
    let (_, w1, h1) = the_pin_picture().expect("initial landscape picture");
    assert_eq!((w1, h1), (320, 180));

    // Swap while collapsed to a 120x240 portrait red BGRA [10, 20, 230, 255].
    let mut portrait = vec![0u8; 120 * 240 * 4];
    for px in portrait.as_chunks_mut::<4>().0 {
        px.copy_from_slice(&[10, 20, 230, 255]);
    }
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(static_image_media(
            Arc::new(ImageFrame::new(portrait, 120, 240, 0)),
            MediaType::StaticImage,
        ));
    }
    let invalidated_before = pin_taskbar_mirror::iconic_bitmaps_invalidated();
    pin_taskbar_mirror::invalidate_or_refresh_pin_picture();

    assert!(
        pin_taskbar_mirror::iconic_bitmaps_invalidated() > invalidated_before,
        "DwmInvalidateIconicBitmaps must be called when swapping files while collapsed"
    );
    let (pixels, w2, h2) = the_pin_picture().expect("refreshed portrait picture");
    assert_eq!((w2, h2), (120, 240));
    assert_eq!(&pixels[..4], &[10, 20, 230, 255]);

    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    forget_the_pin_picture();
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

#[test]
fn take_the_picture_of_captures_own_media_and_ignores_overlapping_window() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut m| m.take());

    forget_the_pin_picture();

    // Preview suite window at (0,0,80,40) (visible, layered alpha 0): the still must come from own media,
    // not the desktop DC.
    let preview = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (0, 0, 80, 40),
        )
    };
    PREVIEW_HWND.store(preview.0 as isize, Ordering::SeqCst);

    // Overlapping topmost suite window directly over the preview rect.
    let overlap =
        unsafe { a_window_of_the_suite(WS_EX_TOPMOST, w!("STATIC"), WS_POPUP, (0, 0, 80, 40)) };

    // Own in-memory media: distinct magenta BGRA [200, 10, 240, 255].
    let mut magenta = vec![0u8; 80 * 40 * 4];
    for px in magenta.as_chunks_mut::<4>().0 {
        px.copy_from_slice(&[200, 10, 240, 255]);
    }
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(static_image_media(
            Arc::new(ImageFrame::new(magenta, 80, 40, 0)),
            MediaType::StaticImage,
        ));
    }

    pin_taskbar_mirror::take_the_picture_of(preview);
    let (pixels, w, h) = the_pin_picture().expect("captured from own media without GetDC(NULL)");
    assert_eq!((w, h), (80, 40));
    assert_eq!(
        &pixels[..4],
        &[200, 10, 240, 255],
        "captured pixels come from our own media buffer, never an overlapping window"
    );

    unsafe {
        put_away_a_window_of_the_suite(overlap);
        put_away_a_window_of_the_suite(preview);
    }
    forget_the_pin_picture();
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
    stand_pin(previous_pin);
}
