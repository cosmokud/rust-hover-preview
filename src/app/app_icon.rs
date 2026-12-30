//! The app's own icon, loaded from the executable's embedded resource at runtime.
//!
//! The icon is compiled into the executable by `build.rs` (`winres::set_icon("assets/icon.ico")`)
//! under resource ID `1` (`tests/executable_icon.rs::ITS_OWN`) because the Shell draws an exe's
//! embedded icon itself; nothing in this app paints one. Callers hand the returned `HICON` to a
//! window class's `hIcon`/`hIconSm` at registration (`src/ui/preview_window/event_loop.rs`,
//! `src/ui/preview_window/pin_real_window.rs`, `src/ui/preview_window/pin_film_host.rs`), to
//! `WM_SETICON` (`pin_real_window.rs`, `pin_film_host.rs`, `pin_taskbar.rs`), or to the tray's
//! `NOTIFYICONDATAW.hIcon` (`src/shell/tray/event_loop.rs::add_tray_icon`).

use windows::core::PCWSTR;
use windows::Win32::Foundation::HINSTANCE;
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::WindowsAndMessaging::{
    LoadImageW, HICON, IMAGE_ICON, LR_DEFAULTSIZE, LR_SHARED,
};

/// Load the app icon from this executable's resource ID `1`; fall back to the system application
/// icon (`IDI_APPLICATION`, ordinal `32512`) where the resource cannot be loaded.
///
/// `LR_DEFAULTSIZE` asks for the Shell's default icon size rather than a pixel size fixed here.
/// `LR_SHARED` borrows the module's shared copy, so the returned `HICON` must never be destroyed
/// by a caller — that is what lets every caller (classes registered once, `WM_SETICON`, tray) call
/// this without owning an icon.
/// CONTRACT: `HICON::default()` (null) only if `GetModuleHandleW` fails or the fallback load
/// fails; the fallback is the generic system icon, so it only ever answers a broken build.
/// SAFETY: no preconditions; both `PCWSTR` values are `MAKEINTRESOURCE` ordinals (high word zero),
/// never dereferenced.
pub(crate) unsafe fn app_icon() -> HICON {
    let Ok(hmodule) = GetModuleHandleW(None) else {
        return HICON::default();
    };

    match LoadImageW(
        HINSTANCE(hmodule.0),
        // GOTCHA: `MAKEINTRESOURCEW(1)` — with the high word zero, `LoadImageW` reads this value as
        // the integer resource ID to load rather than the address of a name string. Value `1` is
        // the ID `build.rs`/winres compiles the icon group under (`tests/executable_icon.rs::ITS_OWN`).
        PCWSTR(std::ptr::without_provenance(1)),
        IMAGE_ICON,
        0,
        0,
        LR_DEFAULTSIZE | LR_SHARED,
    ) {
        Ok(icon) if !icon.0.is_null() => HICON(icon.0),
        _ => {
            // SAFETY: no preconditions; `hinst = None` resolves against the system's icons and
            // `32512` is `IDI_APPLICATION` as `MAKEINTRESOURCEW` (high word zero -> ordinal, never
            // dereferenced).
            match LoadImageW(
                None,
                PCWSTR(32512 as *const u16),
                IMAGE_ICON,
                0,
                0,
                LR_DEFAULTSIZE | LR_SHARED,
            ) {
                Ok(icon) => HICON(icon.0),
                Err(_) => HICON::default(),
            }
        }
    }
}
