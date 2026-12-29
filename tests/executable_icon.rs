//! Executable-resource tests: the icon, version block and manifest must be linked into the
//! test-built binary (`CARGO_BIN_EXE_rust-hover-preview`).
//!
//! WHY: `build.rs` compiles the resources with winres and hands them to the link as a separate
//! archive (`cargo:rustc-link-arg-bin`); that step can silently drop all three while every exit
//! code stays zero. The Shell reads the icon resource for taskbar buttons and preview headers,
//! and the app loads the same icon at runtime for the tray (`src/app/app_icon.rs::app_icon`).
//! Without the manifest, Windows applies pre-Win8 compatibility (`GetVersionExW` version lie;
//! `WS_CHILD` + `WS_EX_LAYERED` fails with error 87 — see `build.rs`).

use windows::core::{HSTRING, PCWSTR};
use windows::Win32::Foundation::{FreeLibrary, HANDLE, HMODULE};
use windows::Win32::System::LibraryLoader::{
    FindResourceW, LoadLibraryExW, LoadResource, LockResource, SizeofResource,
    LOAD_LIBRARY_AS_DATAFILE,
};
use windows::Win32::UI::WindowsAndMessaging::{RT_GROUP_ICON, RT_MANIFEST, RT_VERSION};

/// Resource ID `build.rs`/winres compiles all three resources under: `1 ICON`, `1 VERSIONINFO`,
/// and manifest `1 24` (the `RT_MANIFEST` type). Also the ID `src/app/app_icon.rs::app_icon`
/// loads the runtime icon by (`LoadImageW` with `MAKEINTRESOURCEW(1)`).
const ITS_OWN: usize = 1;

/// Rust form of `MAKEINTRESOURCEW`: with the high bits zero (small integer), the resource APIs
/// read this `PCWSTR` as an integer resource ID rather than as a pointer to a string name.
fn ordinal(id: usize) -> PCWSTR {
    PCWSTR(id as *const u16)
}

/// Whether the executable at `path` has resource `kind` under integer ID `id`.
/// Loaded with `LOAD_LIBRARY_AS_DATAFILE` (resources only; no code mapped or run) and released
/// with `FreeLibrary`; panics if `path` cannot be loaded.
fn carries(path: &str, id: usize, kind: PCWSTR) -> bool {
    unsafe {
        let image: HMODULE = LoadLibraryExW(
            &HSTRING::from(path),
            HANDLE(std::ptr::null_mut()),
            LOAD_LIBRARY_AS_DATAFILE,
        )
        .expect("the executable cargo built");
        let found = FindResourceW(image, ordinal(id), kind);
        let _ = FreeLibrary(image);
        !found.0.is_null()
    }
}

#[test]
fn the_executable_carries_its_own_icon_and_its_own_version_block() {
    let the_exe = env!("CARGO_BIN_EXE_rust-hover-preview");

    assert!(
        carries(the_exe, ITS_OWN, RT_GROUP_ICON),
        "the executable has no icon in it, so the tray and a preview's header have none to draw \
         (the resources compiled by `build.rs` did not reach the link: see the link argument it \
         prints, and any `src/lib.rs` that would take it away from the binary)"
    );
    assert!(
        carries(the_exe, ITS_OWN, RT_VERSION),
        "the executable has no version block in it: properties and the task manager would show it \
         as a file with no name"
    );
}

/// supportedOS GUIDs the manifest must declare, in `build.rs` order: Windows 8, 8.1, 10/11.
/// WHY: without them Windows applies pre-Win8 compatibility (`GetVersionExW` version lie, and a
/// `WS_CHILD` window cannot be `WS_EX_LAYERED` — `CreateWindowExW` fails with error 87). The
/// pin's chrome strips create layered children
/// (`src/ui/preview_window/pin_chrome_strips.rs::take_the_strips_up`).
const SUPPORTED_OS: [&str; 3] = [
    "4a2f28c8-2506-4483-a6d7-18b95a9b46ea",
    "1f676c76-80e1-4239-95bb-83d0f6d0da78",
    "8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a",
];

/// UTF-8-lossy text of the executable's own `RT_MANIFEST` resource under `ITS_OWN`, or `None`
/// when absent, `LoadResource` fails, or the size is zero/null. Loaded as a data file like
/// `carries`; bytes are copied out before `FreeLibrary`.
fn the_manifest(path: &str) -> Option<String> {
    unsafe {
        let image: HMODULE = LoadLibraryExW(
            &HSTRING::from(path),
            HANDLE(std::ptr::null_mut()),
            LOAD_LIBRARY_AS_DATAFILE,
        )
        .expect("the executable cargo built");
        let found = FindResourceW(image, ordinal(ITS_OWN), RT_MANIFEST);
        let bytes = (!found.is_invalid())
            .then_some(found)
            .and_then(|found| LoadResource(image, found).ok())
            .and_then(|held| {
                let address = LockResource(held);
                let size = SizeofResource(image, found);
                (size > 0 && !address.is_null()).then(|| {
                    std::slice::from_raw_parts(address.cast::<u8>(), size as usize).to_vec()
                })
            })
            .map(|bytes| String::from_utf8_lossy(&bytes).into_owned());
        let _ = FreeLibrary(image);
        bytes
    }
}

#[test]
fn the_executable_declares_the_windows_it_supports() {
    let the_exe = env!("CARGO_BIN_EXE_rust-hover-preview");

    let manifest = the_manifest(the_exe).expect("the executable has no manifest in it");
    for guid in SUPPORTED_OS {
        assert!(
            manifest.contains(guid),
            "the manifest does not declare {guid}, so the process is version-lied into \
             pre-Win8 semantics"
        );
    }
}
