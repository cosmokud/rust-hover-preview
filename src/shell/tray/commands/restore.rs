//! Tray row `Restore Pin Mode Window` (`ID_TRAY_PIN_RESTORE`): the one row that asks the
//! standing pin for something instead of writing a setting.
//!
//! CONTRACT: the pin window, its band and its caret belong to the preview thread, so this row
//! only sends `PreviewMessage::PinRestore` across the seam; the preview loop runs
//! `src/ui/preview_window/pin_lifecycle.rs::restore_the_pin_from_the_tray`.
//! XREF: appended by `src/shell/tray/menus.rs` only while `seam::the_pin_is_up()` is true, under
//! the separator above `System` rather than inside `Pin Mode`; dispatched from `tray_window_proc`
//! in `src/shell/tray/event_loop.rs` behind the same catch as every other row.

use windows::Win32::UI::WindowsAndMessaging::{AllowSetForegroundWindow, ASFW_ANY};

use crate::app::seam::{send_preview, PreviewMessage};

/// Bring the standing pin back over everything it can (bubble/taskbar stand-in -> restore; up
/// behind or down -> show, front, keyboard); a command, writes no setting.
///
/// ORDER: `AllowSetForegroundWindow(ASFW_ANY)` is called before `send_preview(PinRestore)`: the
/// click landed in the tray process, while the preview runs in a viewer process of its own when
/// this run has one (`src/app/viewer.rs`), and a process that did not receive the click is
/// refused the foreground for asking (`src/ui/preview_window/pin_model.rs::pin_take_focus`). The
/// grant lets any process take the foreground that the press earned; a refusal is still ordinary
/// (the tray window can lose the foreground between the menu closing and the message landing)
/// and `restore_the_pin_from_the_tray` answers it with the band instead.
pub(in super::super) fn restore_pin_mode() {
    // SAFETY: asks the desktop to allow a process of this run to take the foreground — the grant
    // the press that opened the menu earned; touches no memory.
    unsafe {
        let _ = AllowSetForegroundWindow(ASFW_ANY);
    }

    send_preview(PreviewMessage::PinRestore);
}
