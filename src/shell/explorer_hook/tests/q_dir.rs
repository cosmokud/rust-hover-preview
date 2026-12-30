use super::everything::{a_folder_of_our_own, a_picture};
use super::*;
use windows::Win32::Foundation::{LRESULT, WPARAM};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, RegisterClassW, WINDOW_EX_STYLE, WNDCLASSW,
    WS_CHILD, WS_POPUP, WS_VISIBLE,
};

/// Cells of one Q-Dir row as `src/shell/explorer_hook/list_view.rs::row_of_list` returns them: cell 0 the display name, then the date and kind of the pane's default columns. Later cells are never a folder: the pane shows one folder, read from its address bar.
fn a_row(name: &str) -> Vec<String> {
    vec![
        name.to_string(),
        "7/5/2026 9:25 PM".to_string(),
        "PNG File".to_string(),
    ]
}

/// The pane's folder is the whole of what a row is joined onto, and the file's own entry vouches for it (`src/shell/explorer_hook/locations.rs::normalize_media_path` reads the file): `row_file_in_folder(&row, folder)` == `normalize_media_path(folder.join(name))` for a relative cell 0.
/// XREF: `src/shell/explorer_hook/q_dir.rs::row_file_in_folder`, `src/shell/explorer_hook/file_dialog.rs::item_path_in_folder`.
#[test]
fn a_name_joined_onto_the_panes_folder_is_the_file() {
    let folder = a_folder_of_our_own("q-dir-joined");
    let picture = a_picture(&folder, "holiday.png");

    assert_eq!(
        row_file_in_folder(&a_row("holiday.png"), &folder),
        normalize_media_path(picture),
        "a name and the folder the pane is showing is the file the row stands for"
    );
}

/// A folder row and a name with no file both answer `None` via `item_path_in_folder`: `folder.join(name).is_dir()` refuses the folder before any stem fallback; a missing file fails `normalize_media_path`, and its explicit extension refuses the stem search.
/// XREF: `src/shell/explorer_hook/file_dialog.rs::item_path_in_folder`; `src/shell/explorer_hook/q_dir.rs::row_file_in_folder`.
#[test]
fn a_folder_row_and_a_name_no_file_has_answer_nothing() {
    let folder = a_folder_of_our_own("q-dir-refused");
    let inside = folder.join("album");
    std::fs::create_dir_all(&inside).expect("a folder of the test's own");
    a_picture(&inside, "holiday.png");

    assert_eq!(
        row_file_in_folder(&a_row("album"), &folder),
        None,
        "a folder is not a file this app previews"
    );
    assert_eq!(
        row_file_in_folder(&a_row("gone.png"), &folder),
        None,
        "a name with no file behind it is no file"
    );
}

/// An extensionless cell 0 is the shell display name of a row drawn with hidden extensions: `item_path_in_folder` answers it with the sole previewable file whose stem matches ASCII-case-insensitively, and `None` when two previewable files share that stem (a name that belongs to two files belongs to neither).
/// XREF: `src/shell/explorer_hook/file_dialog.rs::sole_media_file_of_stem`, `item_path_in_folder`; `src/shell/explorer_hook/q_dir.rs::row_file_in_folder`.
#[test]
fn an_extensionless_name_answers_through_the_one_file_of_that_stem() {
    let folder = a_folder_of_our_own("q-dir-stem");
    let picture = a_picture(&folder, "holiday.png");

    assert_eq!(
        row_file_in_folder(&a_row("holiday"), &folder),
        normalize_media_path(picture),
        "a name the pane draws without an extension is the sole file of that stem"
    );

    a_picture(&folder, "holiday.jpg");
    assert_eq!(
        row_file_in_folder(&a_row("holiday"), &folder),
        None,
        "a second file of one stem is a name that belongs to neither"
    );
}

/// A cell 0 that is a whole path goes through `normalize_media_path` directly (`Path::new(name).is_absolute()` in `row_file_in_folder`): the pane's folder is not joined onto it. The test passes an unrelated folder and a canonicalized picture, so the answer can only be the absolute cell.
#[test]
fn a_cell_that_is_a_whole_path_is_the_file_it_names() {
    let folder = a_folder_of_our_own("q-dir-rooted");
    let picture = a_picture(&folder, "a-picture.png");
    let picture = std::fs::canonicalize(&picture).expect("the file the test made");

    // Unrelated folder: the answer cannot have come from joining onto it.
    let other = a_folder_of_our_own("q-dir-rooted-elsewhere");
    assert_eq!(
        row_file_in_folder(&a_row(&picture.to_string_lossy()), &other),
        Some(picture.clone()),
        "an absolute name is the path it names, whatever folder the pane shows"
    );
}

/// A Unicode display name round-trips: `row_file_in_folder` takes cell 0 as drawn (trimmed, not escaped or decoded) and joins it onto the pane folder on the filesystem; `normalize_media_path` canonicalizes the real file.
#[test]
fn a_unicode_name_resolves() {
    let folder = a_folder_of_our_own("q-dir-unicode");
    let picture = a_picture(&folder, "naïve — 日本語 (.png");

    assert_eq!(
        row_file_in_folder(&a_row("naïve — 日本語 (.png"), &folder),
        normalize_media_path(picture),
        "the name is taken as the pane draws it, and nothing is escaped or decoded"
    );
}

/// `pane_folder_from_edit_text(text)`: `Some(path)` iff the trimmed text is an absolute existing directory (`Path::is_absolute()` && `Path::is_dir()`); the result is the trimmed path as typed, not canonicalized.
/// CONTRACT: whitespace-trimmed; a trailing separator compares equal as `Path`; `&Abbrechen` placeholder, empty/whitespace, URLs, relative names, drive-relative `C:`, and nonexistent absolute paths answer `None`.
/// XREF: `src/shell/explorer_hook/q_dir.rs::pane_folder_from_edit_text` (fed by `the_address_edit`'s `WM_GETTEXT` read of the pane's address bar Edit).
#[test]
fn only_an_absolute_folder_that_is_there_is_the_panes_folder() {
    let folder = a_folder_of_our_own("q-dir-address");

    assert_eq!(
        pane_folder_from_edit_text(&folder.to_string_lossy()),
        Some(folder.clone()),
        "an absolute folder is the folder the pane is showing"
    );
    assert_eq!(
        pane_folder_from_edit_text(&format!("  {}  ", folder.to_string_lossy())),
        Some(folder.clone()),
        "and its whitespace is the field's, not the path's"
    );
    assert_eq!(
        pane_folder_from_edit_text(&format!("{}\\", folder.to_string_lossy())),
        Some(folder.clone()),
        "a trailing separator is where the shell puts one, and the folder is the same folder"
    );

    for not_a_folder in [
        &*folder.join("nothing-here").to_string_lossy(),
        "&Abbrechen",
        "",
        "   ",
        "https://example.test/a",
        "holiday.png",
        "C:",
    ] {
        assert_eq!(
            pane_folder_from_edit_text(not_a_folder),
            None,
            "{not_a_folder:?} is not a folder a row could be joined onto"
        );
    }

    let _ = std::fs::remove_dir_all(&folder);
}

/// Test-owned window in `class`, created off-screen at `(-32000, -32000)` 320x240 with `WS_VISIBLE`.
/// CONTRACT: `WS_CHILD` when `parent` is `Some`, else `WS_POPUP`; `WS_VISIBLE` is required because `src/shell/explorer_hook/list_view.rs::is_a_list_to_read` rejects an invisible list (`IsWindowVisible`); `visible` is only `debug_assert!`ed true. Off-screen placement keeps these windows off every display.
/// SAFETY: caller must `DestroyWindow` the returned HWND (children die with their parent); `DefWindowProcW` answers messages this class never handles.
fn a_window(class: windows::core::PCWSTR, parent: Option<HWND>, visible: bool) -> HWND {
    unsafe extern "system" fn an_empty_window(
        hwnd: HWND,
        msg: u32,
        wparam: WPARAM,
        lparam: LPARAM,
    ) -> LRESULT {
        // SAFETY: the default procedure answers a message this window's own class never handles.
        unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
    }

    let instance = unsafe { GetModuleHandleW(None) }.expect("this module");
    let wc = WNDCLASSW {
        lpfnWndProc: Some(an_empty_window),
        hInstance: instance.into(),
        lpszClassName: class,
        ..Default::default()
    };
    let _ = unsafe { RegisterClassW(&wc) };

    let style = if parent.is_some() {
        WS_CHILD | WS_VISIBLE
    } else {
        WS_POPUP | WS_VISIBLE
    };
    debug_assert!(visible, "a list with no room drawn in it is no pane");
    unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            class,
            w!(""),
            style,
            -32000,
            -32000,
            320,
            240,
            parent.unwrap_or_default(),
            None,
            None,
            None,
        )
    }
    .expect("a window of the test's own")
}

/// Builds one synthetic Q-Dir pane chain under `frame`: `WTL_XSplitterWindow` -> `#32770` -> two `ATL:` hosts -> `SHELLDLL_DefView` -> `SysListView32`; returns `(splitter, list)`.
/// The chain matches `src/shell/explorer_hook/q_dir.rs`: `the_pane_container` finds `#32770` within `THE_PANE_ANCESTOR_LIMIT` parent hops above the list, and `a_list_under` finds the direct `SHELLDLL_DefView` child and its `SysListView32` child (the second `ATL:` host is the ancestor holding them).
/// SAFETY: caller owns every HWND created under `frame` and must destroy them (the test destroys each list and pane splitter, then the frame); all are created off-screen with `WS_VISIBLE` and never appear on a display.
fn a_pane_of(frame: HWND) -> (HWND, HWND) {
    let splitter = a_window(w!("WTL_XSplitterWindow"), Some(frame), true);
    let dialog = a_window(w!("#32770"), Some(splitter), true);
    let host = a_window(w!("ATL:00000001401C3970"), Some(dialog), true);
    let inner = a_window(w!("ATL:00000001401C7BB0"), Some(host), true);
    let def_view = a_window(w!("SHELLDLL_DefView"), Some(inner), true);
    let list = a_window(w!("SysListView32"), Some(def_view), true);

    (splitter, list)
}

/// `q_dir::focused_list` answers the list of the pane whose `SysListView32` is Q-Dir's thread focus (`GUITHREADINFO::hwndFocus` via `GetGUIThreadInfo`; `GetFocus` only answers the calling thread's queue). Other panes keep their last selected row, so focus — not selection — identifies the keyboard's pane.
/// The test builds a two-pane synthetic `ATL:` frame (`publish_q_dir_previews(true)` is required by the `a_q_dir_is_previewed` gate; `q_dir_class_matches` needs `ATL:` + at least 8 hex digits) and moves `SetFocus` between the panes' lists, which is Q-Dir's arrangement (the last-walked pane's list holds the keyboard).
/// CONTRACT: `focused_list(frame)` and `focused_list(that pane)` answer the focused list; an unfocused pane answers `None`; focus on the pane splitter (no list chain) answers `None`; the published `Q_DIR_PREVIEWS` value is restored.
/// XREF: `src/shell/explorer_hook/q_dir.rs::focused_list`, `the_q_dir_list_of`, `a_list_under`; `src/app/seam.rs::publish_q_dir_previews`.
#[test]
fn the_pane_holding_the_focus_is_the_one_the_keyboard_is_on() {
    use windows::Win32::UI::Input::KeyboardAndMouse::SetFocus;

    let was = crate::app::seam::q_dir_previews();
    crate::app::seam::publish_q_dir_previews(true);

    // SAFETY: this test's own windows, created off-screen with `WS_VISIBLE` (never on a display).
    let frame = a_window(w!("ATL:00000001401C5A80"), None, true);
    let (left_pane, left_list) = a_pane_of(frame);
    let (right_pane, right_list) = a_pane_of(frame);

    // The keyboard in the left pane: the frame answers that pane's list and nothing of the right
    // pane's.
    let _ = unsafe { SetFocus(left_list) };
    assert_eq!(
        focused_list(frame),
        Some(left_list),
        "the pane holding the keyboard is the one the frame answers with"
    );
    assert_eq!(
        focused_list(left_pane),
        Some(left_list),
        "and a window of the pane is answered the same way as the frame it stands in"
    );
    assert_eq!(
        focused_list(right_pane),
        None,
        "a pane that holds no keyboard is no listing: its rows are the rows it was last left on"
    );

    // The keyboard moving to the right pane answers the right pane, never the pane it came from.
    let _ = unsafe { SetFocus(right_list) };
    assert_eq!(
        focused_list(frame),
        Some(right_list),
        "the pane the keyboard has moved to is the one it is in"
    );

    // Focus on the pane splitter (no list chain): no rows are answered, nothing is guessed at.
    let _ = unsafe { SetFocus(right_pane) };
    assert_eq!(
        focused_list(frame),
        None,
        "chrome holding the keyboard names no pane's rows, and nothing is guessed at"
    );

    for window in [left_list, right_list, left_pane, right_pane, frame] {
        // SAFETY: the windows are this test's own; list first, then its pane splitter (children
        // cascade), then the frame.
        let _ = unsafe { DestroyWindow(window) };
    }

    crate::app::seam::publish_q_dir_previews(was);
}
