//! The details card: what a file is, and what it says about itself.
//!
//! One modal window over the pin, opened from its right-click menu. It is deliberately the
//! plain Win32 shape rather than the hand-painted card `ask_card` is: the content is a long
//! list of text, and a read-only multiline edit gives it scrolling, selection and copy for
//! nothing, which is exactly what a user does with a metadata list.
//!
//! What it holds is two answers glued together: [`FileFacts`], which is the same for every
//! file (name, folder, size, date, type), and the metadata sections [`Metadata::details`]
//! returns for the families the user has switched on. The settings are read when the card is
//! opened, so a family turned off in the tray is simply not in the list.
//!
//! The window is modal in the ordinary Win32 sense: the owner is disabled while it is up and
//! the loop here runs until the card is closed. It never touches the pin's own paint, and it
//! closes on Escape, on Enter and on its button.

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

/// The two children, by the ids the window procedure reads their messages from.
const DETAILS_TEXT: i32 = 100;
const DETAILS_CLOSE: i32 = 101;

static REGISTER: Once = Once::new();

/// Open the details card for `path` over `owner`, and wait until it is closed.
///
/// It is `unsafe` for the reason every function in this app that makes a window is: the
/// handles are raw and the caller owns the thread's message loop.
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

    // The card takes most of the owner, so a long metadata list is read rather than scrolled
    // through in a slot, and never more than the screen it stands on.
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

    // The message font, at this window's own DPI, for both children.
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

    // The button's word, read before the window is made: `CreateWindowExW` takes a pointer that
    // lives for the call, and what the card closes with is the language's own word for it.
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
            // The dialog keyboard: Escape closes, Tab moves between the list and the
            // button, and the arrow keys are the edit's own.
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
            PostQuitMessage(0);
        }
        let _ = DeleteObject(HGDIOBJ(font.0));
    }
}

/// Put the text and the button where they belong in the card's client area.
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
            // The button's own id, and the two a dialog's Escape and Enter arrive as.
            if id == DETAILS_CLOSE || id == 1 || id == 2 {
                unsafe {
                    let _ = DestroyWindow(hwnd);
                }
                return LRESULT(0);
            }
            unsafe { DefWindowProcW(hwnd, message, wparam, lparam) }
        }
        WM_KEYDOWN => {
            // Escape and Enter both close, the way a dialog's do.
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

/// Register the window class once for the process.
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

/// The whole card as one string: the file's facts, then each enabled metadata section.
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

/// The picture's stored size, by whichever decoder can answer without decoding it.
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
