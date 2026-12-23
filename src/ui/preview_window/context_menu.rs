//! The shell's own popup menu, for the right-clicks the preview windows answer with a short
//! list of commands rather than the pin's drawn menu (`pin_chrome::menu`).
//!
//! A text preview's `Select All` / `Copy` menu and the persistent `Info Panel`'s `Copy Details`
//! are the same call to the system menu: both build the rows they name, place the menu at the
//! point in their own coordinates, and answer the command it returns.

use super::*;
use windows::Win32::UI::WindowsAndMessaging::{MF_ENABLED, MF_GRAYED};

/// One command a native popup menu offers: its command id, its written label and whether the
/// row is offered or faded.
pub(super) struct PopupMenuEntry<'a> {
    pub(super) id: usize,
    pub(super) label: &'a str,
    pub(super) enabled: bool,
}

/// Show the shell's popup menu at a point in `hwnd`'s client coordinates and answer the command
/// chosen, or nothing where the menu was dismissed or built for nothing.
///
/// The menu is asked for its command rather than posting one, so it needs no message loop of its
/// own and the window never has to take focus to be worked with. A menu belongs to the window in
/// front of it, and the windows here are never in front: asking for the foreground is what lets
/// the menu see the click that chooses from it.
pub(super) unsafe fn show_popup_menu(
    hwnd: HWND,
    x: i32,
    y: i32,
    entries: &[PopupMenuEntry<'_>],
) -> Option<usize> {
    if entries.is_empty() {
        return None;
    }
    let menu = CreatePopupMenu().ok()?;
    for entry in entries {
        let wide: Vec<u16> = entry
            .label
            .encode_utf16()
            .chain(std::iter::once(0))
            .collect();
        let flags = MF_STRING | if entry.enabled { MF_ENABLED } else { MF_GRAYED };
        let _ = AppendMenuW(menu, flags, entry.id, PCWSTR(wide.as_ptr()));
    }

    let mut point = POINT { x, y };
    let _ = ClientToScreen(hwnd, &mut point);
    let _ = SetForegroundWindow(hwnd);

    let command = TrackPopupMenu(
        menu,
        TPM_RETURNCMD | TPM_NONOTIFY | TPM_LEFTALIGN | TPM_TOPALIGN,
        point.x,
        point.y,
        0,
        hwnd,
        None,
    );
    let _ = DestroyMenu(menu);

    let chosen = command.0 as usize;
    (chosen != 0).then_some(chosen)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_popup_menu_with_no_entries_builds_nothing_and_answers_nothing() {
        let command = unsafe { show_popup_menu(HWND(std::ptr::null_mut()), 0, 0, &[]) };
        assert_eq!(command, None);
    }
}
