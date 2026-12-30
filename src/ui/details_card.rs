//! Details card: one modal plain-Win32 window over the pin, listing a file's facts and enabled
//! metadata sections.
//!
//! Content: `crate::formats::metadata::FileFacts::read` rows (`Name`, `Folder`, `Size`, `Modified`,
//! `Type`, plus `Resolution` when `picture_size` answers, oriented by
//! `crate::formats::metadata::Metadata::orientation` and
//! `crate::formats::metadata::oriented_size`), then the sections
//! `crate::formats::metadata::Metadata::details` returns for the `Settings::current()` snapshot
//! taken at open (`EXIF`, `IPTC`, `XMP`, `C2PA`, `ICC Profile`, `MakerNotes`). A family switched
//! off in the tray is absent from the list.
//!
//! Deliberately plain Win32, not a hand-painted card like `src/ui/ask_card.rs`: a read-only
//! multiline `EDIT` gives scrolling, selection and copy for free. Never touches the pin's paint.
//! `show` disables the owner and runs its own modal loop until the card is destroyed; Escape,
//! Enter, the Close button and `WM_CLOSE` close it. XREF: opened from the pin's right-click menu
//! (`src/ui/preview_window/pin_menu.rs::card_menu_press`,
//! `src/ui/preview_window/pin_menu.rs::PinMenuRow::Details`).

use std::path::Path;
use std::sync::Once;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HINSTANCE, HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::Graphics::Gdi::{CreateFontIndirectW, DeleteObject, HGDIOBJ};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::Input::KeyboardAndMouse::{EnableWindow, SetFocus};
use windows::Win32::UI::WindowsAndMessaging::{
    AdjustWindowRect, CreateWindowExW, DefWindowProcW, DestroyWindow, DispatchMessageW,
    GetClientRect, GetDlgItem, GetMessageW, IsDialogMessageW, IsWindow, MoveWindow,
    PostQuitMessage, RegisterClassExW, SendMessageW, SetForegroundWindow, SetWindowTextW,
    SystemParametersInfoW, TranslateMessage, BS_PUSHBUTTON, CW_USEDEFAULT, ES_AUTOVSCROLL,
    ES_MULTILINE, ES_READONLY, HMENU, MSG, NONCLIENTMETRICSW, SPI_GETNONCLIENTMETRICS,
    WINDOW_EX_STYLE, WINDOW_STYLE, WM_CLOSE, WM_COMMAND, WM_DESTROY, WM_KEYDOWN, WM_SETFONT,
    WM_SIZE, WNDCLASSEXW, WS_CAPTION, WS_CHILD, WS_EX_CLIENTEDGE, WS_OVERLAPPED, WS_SYSMENU,
    WS_TABSTOP, WS_VISIBLE, WS_VSCROLL,
};

/// Control ids of the `EDIT` (`DETAILS_TEXT`) and Close `BUTTON` (`DETAILS_CLOSE`): `layout` looks
/// both up with `GetDlgItem`, and `details_proc` matches `DETAILS_CLOSE` in `WM_COMMAND`.
const DETAILS_TEXT: i32 = 100;
const DETAILS_CLOSE: i32 = 101;

static REGISTER: Once = Once::new();

/// Open the details card for `path` over `owner` and wait until it is closed.
///
/// SAFETY: `owner` must be a live `HWND` (the pin's window; called on the preview thread from
/// `src/ui/preview_window/pin_menu.rs::card_menu_press`). Runs a nested modal `GetMessageW` loop
/// that dispatches every message of the calling thread until `WM_QUIT`, so the caller must hold
/// no lock across this call.
///
/// CONTRACT: disables `owner` for the card's lifetime and re-enables and foregrounds it on exit;
/// if `owner` was destroyed meanwhile, re-posts `WM_QUIT` so the owner's outer loop still exits.
/// Returns without a card when `CreateWindowExW` fails; the font handle is deleted on exit.
pub(crate) unsafe fn show(owner: HWND, path: &Path) {
    unsafe {
        register();
    }

    let text = details_text(path);
    let title = crate::lang::trf!(
        "card.details.title",
        name => path.file_name().map(|name| name.to_string_lossy().to_string()).unwrap_or_default()
    );
    let title: Vec<u16> = title.encode_utf16().chain(std::iter::once(0)).collect();
    let class: Vec<u16> = "RhpDetails"
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();

    // UNIT: pixels. Card = 3/4 of the owner's client width clamped to 420..=1100, 4/5 of its
    // client height clamped to 320..=900 (failed GetClientRect leaves a zero rect -> 420x320);
    // outer size via AdjustWindowRect for WS_OVERLAPPED|WS_CAPTION|WS_SYSMENU, no menu.
    let mut owner_box = Default::default();
    unsafe {
        let _ = GetClientRect(owner, &mut owner_box);
    }
    let width = ((owner_box.right - owner_box.left) * 3 / 4).clamp(420, 1100);
    let height = ((owner_box.bottom - owner_box.top) * 4 / 5).clamp(320, 900);

    let mut frame = windows::Win32::Foundation::RECT {
        left: 0,
        top: 0,
        right: width,
        bottom: height,
    };
    let style = WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU;
    unsafe {
        let _ = AdjustWindowRect(&mut frame, style, false);
    }
    let frame_width = frame.right - frame.left;
    let frame_height = frame.bottom - frame.top;

    let instance = unsafe { GetModuleHandleW(None) }.unwrap_or_default();
    let hwnd = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            PCWSTR(class.as_ptr()),
            PCWSTR(title.as_ptr()),
            style | WS_VISIBLE,
            CW_USEDEFAULT,
            CW_USEDEFAULT,
            frame_width,
            frame_height,
            owner,
            HMENU::default(),
            HINSTANCE(instance.0),
            None,
        )
    }
    .unwrap_or_default();

    if hwnd.0.is_null() {
        return;
    }

    // GOTCHA: SPI_GETNONCLIENTMETRICS returns the system-DPI message font, not this window's
    // monitor DPI (process is per-monitor-v2; XREF: `src/main.rs::configure_dpi_awareness`).
    // Both children get it below via WM_SETFONT with redraw (LPARAM(1)); deleted after the loop.
    let mut metrics = NONCLIENTMETRICSW {
        cbSize: std::mem::size_of::<NONCLIENTMETRICSW>() as u32,
        ..Default::default()
    };
    unsafe {
        let _ = SystemParametersInfoW(
            SPI_GETNONCLIENTMETRICS,
            metrics.cbSize,
            Some(&mut metrics as *mut _ as *mut _),
            Default::default(),
        );
    }
    let font = unsafe { CreateFontIndirectW(&metrics.lfMessageFont) };

    let instance = unsafe { GetModuleHandleW(None) }.unwrap_or_default();
    let edit = unsafe {
        CreateWindowExW(
            WS_EX_CLIENTEDGE,
            w!("EDIT"),
            PCWSTR::null(),
            WINDOW_STYLE(
                WS_CHILD.0
                    | WS_VISIBLE.0
                    | WS_VSCROLL.0
                    | WS_TABSTOP.0
                    | ES_MULTILINE as u32
                    | ES_READONLY as u32
                    | ES_AUTOVSCROLL as u32,
            ),
            0,
            0,
            10,
            10,
            hwnd,
            HMENU(DETAILS_TEXT as isize as *mut _),
            HINSTANCE(instance.0),
            None,
        )
    }
    .unwrap_or_default();

    // CONTRACT: `close_label` buffer must outlive the button's `CreateWindowExW`: Win32 copies the
    // text during that call but reads this buffer there. Label: `crate::lang::tr!("dialog.close")`.
    let close_label: Vec<u16> = crate::lang::tr!("dialog.close")
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();

    let button = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("BUTTON"),
            PCWSTR(close_label.as_ptr()),
            WINDOW_STYLE(WS_CHILD.0 | WS_VISIBLE.0 | WS_TABSTOP.0 | BS_PUSHBUTTON as u32),
            0,
            0,
            10,
            10,
            hwnd,
            HMENU(DETAILS_CLOSE as isize as *mut _),
            HINSTANCE(instance.0),
            None,
        )
    }
    .unwrap_or_default();

    if !edit.0.is_null() {
        let wide: Vec<u16> = text.encode_utf16().chain(std::iter::once(0)).collect();
        unsafe {
            let _ = SetWindowTextW(edit, PCWSTR(wide.as_ptr()));
            let _ = SendMessageW(edit, WM_SETFONT, WPARAM(font.0 as usize), LPARAM(1));
        }
    }
    if !button.0.is_null() {
        unsafe {
            let _ = SendMessageW(button, WM_SETFONT, WPARAM(font.0 as usize), LPARAM(1));
        }
    }

    unsafe {
        layout(hwnd);
        let _ = EnableWindow(owner, false);
        let _ = SetForegroundWindow(hwnd);
        let _ = SetFocus(if !edit.0.is_null() { edit } else { button });
    }

    let mut message = MSG::default();
    while unsafe { GetMessageW(&mut message, HWND::default(), 0, 0) }.as_bool() {
        unsafe {
            // Dialog navigation: `IsDialogMessageW` moves Tab between the edit and the button,
            // translates Escape/Enter into WM_COMMAND IDCANCEL(2)/IDOK(1), leaves arrows to the
            // focused edit, and returns true when it consumed the message.
            if IsDialogMessageW(hwnd, &message).as_bool() {
                continue;
            }
            let _ = TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    unsafe {
        let _ = EnableWindow(owner, true);
        let _ = SetForegroundWindow(owner);
        if !IsWindow(owner).as_bool() {
            // GOTCHA: owner died while the modal loop ran; re-post WM_QUIT so the owner's outer
            // loop still exits.
            PostQuitMessage(0);
        }
        let _ = DeleteObject(HGDIOBJ(font.0));
    }
}

/// Lay out the `EDIT` and Close button in the card's client area: `EDIT` at `(12, 12)` sized
/// `(width - 24) x (height - 66)`; button 100x30 at `(width - 112, height - 42)`. Called once
/// before the modal loop and on every `WM_SIZE`; `MoveWindow(..., true)` repaints.
unsafe fn layout(hwnd: HWND) {
    let mut client = windows::Win32::Foundation::RECT::default();
    if unsafe { GetClientRect(hwnd, &mut client) }.is_err() {
        return;
    }
    let width = client.right - client.left;
    let height = client.bottom - client.top;
    let pad = 12;
    let button_height = 30;
    let button_width = 100;

    if let Ok(edit) = unsafe { GetDlgItem(hwnd, DETAILS_TEXT) } {
        if !edit.0.is_null() {
            unsafe {
                let _ = MoveWindow(
                    edit,
                    pad,
                    pad,
                    width - pad * 2,
                    height - pad * 3 - button_height,
                    true,
                );
            }
        }
    }
    if let Ok(button) = unsafe { GetDlgItem(hwnd, DETAILS_CLOSE) } {
        if !button.0.is_null() {
            unsafe {
                let _ = MoveWindow(
                    button,
                    width - pad - button_width,
                    height - pad - button_height,
                    button_width,
                    button_height,
                    true,
                );
            }
        }
    }
}

unsafe extern "system" fn details_proc(
    hwnd: HWND,
    message: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match message {
        WM_SIZE => {
            unsafe { layout(hwnd) };
            LRESULT(0)
        }
        WM_COMMAND => {
            let id = (wparam.0 & 0xFFFF) as i32;
            // Close button id, plus the two ids `IsDialogMessageW` sends for Enter/Escape:
            // IDOK = 1, IDCANCEL = 2.
            if id == DETAILS_CLOSE || id == 1 || id == 2 {
                unsafe {
                    let _ = DestroyWindow(hwnd);
                }
                return LRESULT(0);
            }
            unsafe { DefWindowProcW(hwnd, message, wparam, lparam) }
        }
        WM_KEYDOWN => {
            // Fallback for Escape (0x1B) / Enter (0x0D) when `IsDialogMessageW` passed them
            // through instead of translating them to WM_COMMAND.
            let key = wparam.0 as u32;
            if key == 0x1B || key == 0x0D {
                unsafe {
                    let _ = DestroyWindow(hwnd);
                }
                return LRESULT(0);
            }
            unsafe { DefWindowProcW(hwnd, message, wparam, lparam) }
        }
        WM_CLOSE => {
            unsafe {
                let _ = DestroyWindow(hwnd);
            }
            LRESULT(0)
        }
        WM_DESTROY => {
            unsafe { PostQuitMessage(0) };
            LRESULT(0)
        }
        _ => unsafe { DefWindowProcW(hwnd, message, wparam, lparam) },
    }
}

/// Register the `"RhpDetails"` window class once per process.
///
/// INVARIANT: the class name must equal the one `show` passes to `CreateWindowExW`.
/// GOTCHA: `RegisterClassExW`'s error is ignored under `call_once`, so a failed registration is
/// permanent and `show` returns with no card (`hwnd` null).
unsafe fn register() {
    REGISTER.call_once(|| {
        let instance = unsafe { GetModuleHandleW(None) }.unwrap_or_default();
        let class: Vec<u16> = "RhpDetails"
            .encode_utf16()
            .chain(std::iter::once(0))
            .collect();
        let class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(details_proc),
            hInstance: HINSTANCE(instance.0),
            lpszClassName: PCWSTR(class.as_ptr()),
            ..Default::default()
        };
        let _ = unsafe { RegisterClassExW(&class) };
    });
}

/// The whole card as one string: `FileFacts` rows as `Name: value` lines, then each enabled
/// metadata section as a blank line, its title, and rows padded `  {name:<widest}  {value}`;
/// joined with `\r\n` for the `EDIT` (empty-card fallback `card.details.none`).
/// `Settings::current()` is snapshotted here at open; `picture_size` is oriented through
/// `Metadata::orientation`/`oriented_size` for the `Resolution` row.
fn details_text(path: &Path) -> String {
    let settings = crate::formats::metadata::Settings::current();
    let metadata = crate::formats::metadata::read(path);
    let orientation = metadata.orientation(&settings);
    let size = picture_size(path)
        .map(|(width, height)| crate::formats::metadata::oriented_size(width, height, orientation));

    let mut lines: Vec<String> = Vec::new();
    for (name, value) in crate::formats::metadata::FileFacts::read(path)
        .with_picture_size(size)
        .rows
    {
        lines.push(format!("{name}: {value}"));
    }

    for section in metadata.details(&settings) {
        lines.push(String::new());
        lines.push(section.title.to_string());
        let widest = section
            .rows
            .iter()
            .map(|(name, _)| name.chars().count())
            .max()
            .unwrap_or(0);
        for (name, value) in section.rows {
            lines.push(format!("  {name:<widest$}  {value}"));
        }
    }

    if lines.is_empty() {
        lines.push(crate::lang::tr!("card.details.none"));
    }
    lines.join("\r\n")
}

/// Raw stored pixel size (pre-orientation) for `Resolution`, header-only: `image`'s
/// `ImageReader::into_dimensions`, else `crate::readers::wic_image::dimensions` (WIC frame size;
/// largest entry for `.ico`/`.cur`). Caller applies orientation via `metadata::oriented_size`.
fn picture_size(path: &Path) -> Option<(u32, u32)> {
    image::ImageReader::open(path)
        .ok()
        .and_then(|reader| reader.with_guessed_format().ok())
        .and_then(|reader| reader.into_dimensions().ok())
        .or_else(|| crate::readers::wic_image::dimensions(path))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_card_is_the_facts_then_the_enabled_sections() {
        let folder = std::env::temp_dir().join("rhp-details-card");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let path = folder.join("picture.unknown");
        std::fs::write(&path, b"not a picture").expect("a written file");

        let text = details_text(&path);
        assert!(text.contains("Name: picture.unknown"));
        assert!(text.contains("Type: UNKNOWN"));
        assert!(!text.contains("EXIF"));
    }
}
