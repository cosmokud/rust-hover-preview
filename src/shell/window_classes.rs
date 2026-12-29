//! Which windows are Explorer's, and which of them is in front: the two answers the preview loop
//! and the Explorer hook both have to give the same way.
//!
//! Both sides ask these, and they are asked here rather than in the hook for that reason: a pin key
//! or a bubble restored only where Explorer is in front, and a pin taken as the window under the
//! hand only where the window beside it is an Explorer frame, are decisions the preview thread makes
//! on its own, out of facts about the desktop it reads for itself. Nothing of the hook's state is
//! here — no cache of views, no item under the pointer — so this is a module both sides own, and it
//! kept the hook's name only because the classes it names are the shell's.
//!
//! **And a tooltip is taken off the point's own reading here, for the same reason.** `WindowFromPoint`
//! names the `tooltips_class32` popup that stands over the row it describes, and the press the user
//! made went to the row beneath it: read through the tooltip, a press on a row's *text* is a press in
//! nobody's listing, and the pin goes behind that program only to be raised again by the pick the same
//! press made (see `the_window_under_the_point`). Both sides ask it — the hook's pointer tick and the
//! wheel hook's press road — so it is asked here, beside the classes it is told apart by.
//!
//! **Only the class**, and never the process behind a window: explorer.exe also owns the desktop, the
//! taskbar, the Start menu and the search box, so the process answers yes for every one of them. The
//! desktop's icon view is a listing of its own (`desktop_class_matches`, recognised by its own tree);
//! Explorer's folder windows stay the two browser frame classes (`explorer_class_matches`), and the
//! rest of the shell is no listing at all.

use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{CloseHandle, HWND, POINT, RECT};
use windows::Win32::Graphics::Gdi::ScreenToClient;
use windows::Win32::System::Threading::{
    OpenProcess, QueryFullProcessImageNameW, PROCESS_NAME_WIN32, PROCESS_QUERY_LIMITED_INFORMATION,
};
use windows::Win32::UI::WindowsAndMessaging::{
    ChildWindowFromPointEx, FindWindowExW, GetAncestor, GetClassNameW, GetDlgItem,
    GetForegroundWindow, GetWindow, GetWindowRect, GetWindowThreadProcessId, IsWindowVisible,
    WindowFromPoint, CWP_SKIPDISABLED, CWP_SKIPINVISIBLE, CWP_SKIPTRANSPARENT, GA_ROOT,
    GW_HWNDNEXT,
};

/// The frame a window stands in: the top-level window whose band every part of it is drawn in.
///
/// **A press inside a listing is a press on one of the frame's children.** The window the desktop
/// names for a press made in a folder view — the window under the point, the one a placement is
/// asked to put another window behind — is the tree, the view's own `DirectUIHWND`, the list's rows,
/// a toolbar or the status bar, as often as it is the `CabinetWClass` frame. Every question this app
/// asks of such a window (is this Explorer, is this the listing a pin goes behind) is a question
/// about the frame, so the frame is what they are asked about (see `explorer_class_matches`).
///
/// One `GetAncestor`, no lock and no allocation, so a low-level hook may ask it. A window that is
/// already top-level, or one the desktop no longer keeps, answers itself.
pub(crate) fn the_frame_of(hwnd: HWND) -> HWND {
    if hwnd.is_invalid() {
        return hwnd;
    }

    // Safety: asks the desktop for the ancestor of a handle it gave out; dereferences nothing.
    let frame = unsafe { GetAncestor(hwnd, GA_ROOT) };
    if frame.is_invalid() {
        hwnd
    } else {
        frame
    }
}

/// The window a point is really over: what the desktop names under it, with a **tooltip** taken off
/// the answer.
///
/// **A tooltip is no window the point is over, and the desktop's hit test names one anyway.** A
/// `tooltips_class32` popup is a top-level window of the program whose row it describes, drawn
/// without `WS_EX_TRANSPARENT` often enough — measured on both Everything's list tooltips and
/// Explorer's own — that `WindowFromPoint` answers it, while the press itself goes through to the
/// window beneath it, because a tooltip takes no clicks. Read as the answer, the window under a
/// press on the *text* of a row is a window of nobody's listing: `a_listing_is_previewed` says no
/// for it, `a_press_puts_us_behind` puts the pin behind it exactly as it would for any other
/// program's window, and the pick that press made raises the pin again a tick later — the listing
/// flashing over the pin for the length of one click, which is the fault this is written against.
/// The same answer is what keeps a hover of that row from being read at all, and what leaves `the
/// frame of the item` unplaceable while the tooltip is up.
///
/// **The window below it is found in the z-order rather than through the tooltip's owner**, because
/// Everything's own tooltips carry no owner at all — measured — and one that has an owner is owned
/// by whichever window put it up rather than by the row it stands over.
///
/// One `WindowFromPoint` and, where it named a tooltip, the walk below and the descent into the
/// window it finds: the classes and boxes of the windows the walk passes, which is what a low-level
/// hook and a tick that reads the pointer thirty times a second can both pay (see `PointerTick::of`
/// and `note_a_press`). Nothing of it is paid where no tooltip is up.
pub(crate) fn the_window_under_the_point(point: POINT) -> HWND {
    // Safety: a question about the desktop's own z-order, asked of a point on it; nothing is
    // dereferenced.
    let named = unsafe { WindowFromPoint(point) };
    if named.is_invalid() || !tooltip_class_matches(named) {
        return named;
    }

    // The tooltip itself where nothing below it holds the point: the answer the desktop gave is no
    // worse than none, and a tooltip with no window under it is a reading this app cannot improve.
    let Some(below) = (unsafe { the_window_below_a_tooltip(named, point) }) else {
        return named;
    };

    // **The window below it is answered as the hit test would have: the leaf, not the frame.**
    // A listing's rows are children of its frame, and the frame answers no item the rows draw — the
    // window an item is resolved in is the one it is drawn in (see `ItemWindow`).
    unsafe { the_leaf_at(below, point) }
}

/// Whether a window is one the desktop draws **over** a listing rather than part of it: a tooltip,
/// or a menu's own `#32768`.
///
/// **These are asked about before any frame is**, because both are their own roots: a popup's frame
/// is the popup, so every question about a listing answers no for it, and a press read as that
/// program's is a press the pin is lowered behind (see `window_state::the_pick_road_answers` and
/// `a_press_puts_us_behind`). Everything puts a `tooltips_class32` up over the text of a result row
/// with no delay at all, which is why the same press flashed the pin for one click on a row's text
/// and never on the empty part of that row.
///
/// Allocation-free and one class read, because a `WH_MOUSE_LL` callback reaches this through
/// `window_state::the_pick_road_answers`.
pub(crate) fn popup_class_matches(hwnd: HWND) -> bool {
    if hwnd.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(hwnd, &mut class_name);
        len > 0
            && (utf16_contains_ascii_ignore_case(&class_name[..len as usize], b"tooltips_class32")
                || utf16_contains_ascii_ignore_case(&class_name[..len as usize], b"#32768"))
    }
}

/// The window a point is really over, inside a window the desktop has already named: the deepest
/// visible, enabled, non-transparent child holding the point, or the window itself where it has
/// none (see `the_window_under_the_point`).
///
/// It is the descent `WindowFromPoint` makes, done on a window the tooltip stands over rather than on
/// the tooltip's own answer.
///
/// Safety: a question about the desktop's own window tree, asked of a window it gave out.
unsafe fn the_leaf_at(window: HWND, point: POINT) -> HWND {
    /// How far down one window's tree the descent goes: a listing's rows are a handful of windows
    /// below its frame, and a bound keeps a tree this app cannot walk a walk that ends.
    const THE_DESCENT_LIMIT: usize = 16;

    let mut at = window;
    for _ in 0..THE_DESCENT_LIMIT {
        let mut inside = point;
        if !unsafe { ScreenToClient(at, &mut inside) }.as_bool() {
            return at;
        }

        // Safety: the desktop is asked for the child of a window it gave out, at a point in that
        // window's own client coordinates.
        let child = unsafe {
            ChildWindowFromPointEx(
                at,
                inside,
                CWP_SKIPINVISIBLE | CWP_SKIPDISABLED | CWP_SKIPTRANSPARENT,
            )
        };
        if child.is_invalid() || child == at {
            return at;
        }

        at = child;
    }

    at
}

/// The first window below a tooltip in the z-order that is showing and holds a point, or nothing
/// where the walk found none (see `the_window_under_the_point`).
///
/// Safety: the window handed in is one the desktop named, and the walk is of top-level windows.
unsafe fn the_window_below_a_tooltip(tooltip: HWND, point: POINT) -> Option<HWND> {
    /// How far below a tooltip the walk looks: more windows than any desktop stacks, and a bound so
    /// that a z-order this app cannot walk is a walk that ends rather than one that never does.
    const THE_WALK_LIMIT: usize = 300;

    let mut below = unsafe { GetWindow(tooltip, GW_HWNDNEXT) }.ok()?;
    for _ in 0..THE_WALK_LIMIT {
        if below.is_invalid() {
            return None;
        }

        if unsafe { IsWindowVisible(below) }.as_bool()
            && !tooltip_class_matches(below)
            && unsafe { holds_the_point(below, point) }
        {
            return Some(below);
        }

        below = unsafe { GetWindow(below, GW_HWNDNEXT) }.ok()?;
    }

    None
}

/// Whether a window's own box holds a point on the screen, read the way every box here is: the
/// right and bottom edges are outside it.
///
/// Safety: asks the desktop for the rectangle of a window it gave out; nothing is dereferenced.
unsafe fn holds_the_point(window: HWND, point: POINT) -> bool {
    let mut box_of = RECT::default();
    if unsafe { GetWindowRect(window, &mut box_of) }.is_err() {
        return false;
    }

    point.x >= box_of.left
        && point.x < box_of.right
        && point.y >= box_of.top
        && point.y < box_of.bottom
}

/// Whether a window is one of the desktop's tooltips — a `tooltips_class32` popup, asked of the
/// window itself rather than of its frame, since a tooltip is its own root.
///
/// Allocation-free and one class read, because a `WH_MOUSE_LL` callback reaches this through
/// `the_window_under_the_point` (see `press_is_inside_ours`).
pub(crate) fn tooltip_class_matches(hwnd: HWND) -> bool {
    if hwnd.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(hwnd, &mut class_name);
        len > 0
            && utf16_contains_ascii_ignore_case(&class_name[..len as usize], b"tooltips_class32")
    }
}

/// Whether the window in front is a file listing — Explorer's own, or a Common Item Dialog.
///
/// This is the form the low-level hooks use, because a `WH_KEYBOARD_LL` callback may not take a lock
/// and the hook's own cached form of the question does. It is also the form the preview thread asks:
/// the class of a window is not something that changes under the answer, so the cache the hook keeps
/// is a memo of the lookup rather than a reading of the desktop.
///
/// **Both kinds of listing are answers here, because every caller means "the user is in a listing"** —
/// a pin key pressed over a dialog is a press about the dialog, the bubble's key has a listing to come
/// back in, and the state machine's active path is the one that asks where the pointer is. Explorer's
/// own class alone read a dialog as somebody else's program: the state dropped to
/// `VisibleNotFocused`, the pointer was never probed, and a file the user was looking at in Chrome's
/// `Ctrl`+`O` had no preview at all (see `app::seam::a_listing_is_previewed`, which is where the
/// four kinds of listing are told apart).
///
/// **The dialog half of that is the setting's**, and it is asked of the published fact rather than of
/// the configuration for the reason everything here is: this is called from the keyboard hook, which
/// may take no lock. Off, the answer is the one every caller had before a dialog was a listing at all —
/// a dialog is no listing, and the roads that answer here stay quiet in it (see
/// `app::seam::a_listing_is_previewed`).
pub(crate) fn the_foreground_is_explorer() -> bool {
    unsafe {
        let foreground = GetForegroundWindow();
        if foreground.is_invalid() {
            return false;
        }
        crate::app::seam::a_listing_is_previewed(foreground)
    }
}

/// Whether a window is part of one of Explorer's folder windows, by the class of the frame it stands
/// in.
///
/// The class is the whole of the test, and both of Explorer's are matched: the browser frame a folder
/// is drawn in (`CabinetWClass`), and the older frame (`ExploreWClass`) a shell that still has one
/// puts up. The rest of the shell is explorer.exe as well — `Progman` and `WorkerW` are the desktop,
/// the taskbar and the Start menu are windows of its own — which is why the process is not asked
/// instead: it answers yes for every one of them.
///
/// **Asked of the frame rather than of the window handed in, because a click inside a listing lands
/// on a child of it** (see `the_frame_of`). Asked of the child alone this answered no for the whole
/// of a window the user was working in: a press in the file view was never read as a press in a
/// listing, so the pin raised over that listing was never put back behind it, and one answered as a
/// press on the child left a placement asked to put a window behind a child — a call the desktop
/// does nothing with.
pub(crate) fn explorer_class_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(frame, &mut class_name);
        if len <= 0 {
            return false;
        }

        let class_name = &class_name[..len as usize];
        utf16_contains_ascii_ignore_case(class_name, b"cabinetwclass")
            || utf16_contains_ascii_ignore_case(class_name, b"explorerwclass")
    }
}

/// Whether a window is the desktop's own icon view — the Shell's `SHELLDLL_DefView`/`SysListView32`
/// under `Progman` (or under the `WorkerW` an animated wallpaper moves it to).
///
/// It is a listing of its own and never one of Explorer's folder windows: `explorer_class_matches`
/// stays folder-only, because the window counts, the pace and the covered-window rule are read from
/// those, while the desktop is always on screen. Its rows are the desktop icons, which the desktop's
/// Shell view answers with the same filesystem paths a folder view does (see `explorer_hook::desktop`).
///
/// Asked of the root frame's class and then of the two children that draw the icons, so a `WorkerW`
/// that only draws a wallpaper is no listing: only the frame holding a `SHELLDLL_DefView` with a
/// `SysListView32` inside it is. One class lookup and two child lookups, with no lock and no
/// allocation: a `WH_MOUSE_LL` callback reaches this through `app::seam::a_listing_is_previewed`.
pub(crate) fn desktop_class_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);
    !frame.is_invalid() && desktop_frame_class_matches(frame) && desktop_icon_view(frame).is_some()
}

/// Whether a window is the desktop's icon view **and its icons are showing**: the same tree as
/// `desktop_class_matches` with the icon list visible (`View → Show desktop icons` on).
///
/// This is the question every road that may act on the desktop asks through
/// `app::seam::a_listing_is_previewed` and the window counts: with the icons hidden the desktop is
/// no listing to keep the loop awake for or to resolve an invisible row in, and the app behaves as
/// it did before the desktop was one.
pub(crate) fn desktop_listing_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);
    !frame.is_invalid()
        && unsafe { IsWindowVisible(frame).as_bool() }
        && desktop_frame_class_matches(frame)
        && desktop_icon_view(frame).is_some_and(|list| unsafe { IsWindowVisible(list).as_bool() })
}

/// Whether `frame` is one of the two top-level classes the desktop's icon view stands under:
/// `Progman`, or the `WorkerW` an animated wallpaper moves it to.
fn desktop_frame_class_matches(frame: HWND) -> bool {
    unsafe {
        let mut class_name = [0u16; 32];
        let len = GetClassNameW(frame, &mut class_name);
        if len <= 0 {
            return false;
        }
        let class_name = &class_name[..len as usize];
        (class_name.len() == b"Progman".len()
            && starts_with_ascii_ignore_case(class_name, b"Progman"))
            || (class_name.len() == b"WorkerW".len()
                && starts_with_ascii_ignore_case(class_name, b"WorkerW"))
    }
}

/// The `SysListView32` (`FolderView`) the Shell draws the desktop icons in, under `frame`.
fn desktop_icon_view(frame: HWND) -> Option<HWND> {
    unsafe {
        let def_view = FindWindowExW(frame, None, w!("SHELLDLL_DefView"), PCWSTR::null()).ok()?;
        if def_view.is_invalid() {
            return None;
        }
        let list = FindWindowExW(def_view, None, w!("SysListView32"), PCWSTR::null()).ok()?;
        (!list.is_invalid()).then_some(list)
    }
}

/// The control id of the name field every Common Item Dialog carries — `File name:` on an Open or
/// a Save As, `Folder:` on a folder pick. It is what tells a file dialog from the other windows drawn
/// in the same class: a message box has a `Static` and buttons and no name field at all, and a
/// property sheet is a `SysTabControl32` over nested `#32770`s with none either (see
/// `file_dialog_class_matches`).
pub(crate) const THE_NAME_EDIT_CONTROL_ID: i32 = 1148;

/// Whether a window is part of a **Common Item Dialog** — every Vista+ file dialog the machine
/// draws for another program: Chrome's or Notepad's `Ctrl`+`O`, a `Save As`, a folder pick.
///
/// They are listings and are nothing like Explorer's frame. Each is an owned `#32770` in the process
/// that asked for it, and its contents are the shell's own: a `DUIViewWndClassName` holding a
/// `DirectUIHWND`, the rows inside that, the navigation pane and an address breadcrumb. So the folder
/// it is showing is read from the dialog (see `explorer_hook::file_dialog`) and its items are named
/// by the shell the same way a folder view's are — which is why it is a listing the hook has to
/// recognize rather than a window of no interest.
///
/// **The three facts are asked of the frame, and each of them alone would be wrong.** The class
/// `#32770` is the dialog class as a whole — a message box, a property sheet and a print dialog are
/// all of it — so the name field's control id is what narrows it to a *file* dialog, and the
/// `DUIViewWndClassName` is what says the shell is drawing rows in it rather than a message or a page
/// of tabs. A `#32770` without either is one this app has no listing in, and answering yes for it
/// would put a hover over anything a program asks the user.
///
/// One class compare and two window lookups, with no lock and no allocation: a `WH_MOUSE_LL` callback
/// reaches this through `app::seam::a_listing_is_previewed`, so nothing here may wait on anything. It is not memoized
/// here for the same reason the Explorer classes are not: the ask is cheap enough that a hook call
/// paying for a lock to save it would cost more than the lookups, and the hook's own cached form of
/// the question is the memo (`is_explorer_window`).
pub(crate) fn file_dialog_class_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(frame, &mut class_name);
        if len <= 0 || !utf16_contains_ascii_ignore_case(&class_name[..len as usize], b"#32770") {
            return false;
        }

        // The name field: a message box or a property sheet has none, and a dialog that has one is
        // a dialog asking for a file.
        if GetDlgItem(frame, THE_NAME_EDIT_CONTROL_ID).is_err() {
            return false;
        }

        // And the shell's own row host inside it, which a `#32770` that is a window of its own
        // process's (a message box, a settings page) does not have.
        FindWindowExW(frame, None, w!("DUIViewWndClassName"), PCWSTR::null()).is_ok()
    }
}

// A listing is Explorer's folder window, a Common Item Dialog, Everything's results, a Q-Dir pane, or
// a GPU-drawn file manager (Arke, rustyfiles, another GPUI application) — one predicate per kind rather
// than one union, because each is a setting of its own where a preview is decided
// (`app::seam::a_listing_is_previewed`).
// Anything that means "is this Explorer's own folder window" asks `explorer_class_matches`, which stays
// narrow: none of the others is an Explorer window, and counting one as one would move the window
// counts the pace and the covered-window rule are read from.

/// The class of voidtools Everything's frame, and of the frames of a second instance beside it.
///
/// The bare name is 1.5.0.1423b's own; an instance that is not the first is reported to carry the
/// instance in brackets after it (`EVERYTHING_(1.5a)`), which is read here as the same class because
/// a frame is a frame — and the bracket is what keeps the rest of that program's windows out, since
/// every one of them puts something plainer after the same letters: `EVERYTHING_TASKBAR_NOTIFICATION`
/// is its IPC window and `EVERYTHING_RESULT_LIST_FOCUS` a hidden stand-in for the rows' focus, and
/// neither of them is a window a listing is drawn in.
pub(crate) fn everything_class_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(frame, &mut class_name);
        len > 0 && a_frame_class_of_everything(&class_name[..len as usize])
    }
}

/// Whether a window class is Everything's frame — see `everything_class_matches` for why the two
/// forms are read as one class and why the bracket is what tells them from the program's others.
///
/// Allocation-free and one pass, because a `WH_MOUSE_LL` callback reaches this through
/// `app::seam::a_listing_is_previewed` and may wait on nothing.
pub(crate) fn a_frame_class_of_everything(class_name: &[u16]) -> bool {
    const THE_FRAME: &[u8] = b"everything";
    const AN_INSTANCE: &[u8] = b"everything_(";

    if class_name.len() < THE_FRAME.len() {
        return false;
    }

    class_name.len() == THE_FRAME.len() && starts_with_ascii_ignore_case(class_name, THE_FRAME)
        || starts_with_ascii_ignore_case(class_name, AN_INSTANCE)
}

/// The class prefix of **Q-Dir**'s frame, and nothing after it.
///
/// Q-Dir draws one frame holding four panes, and its class is an ATL host's own: `ATL:` followed by the
/// **address** of the window procedure that draws it. That address moves with ASLR and with every
/// update, so the prefix is the whole of the class that is a fact — matching any part of the suffix
/// would answer for one build of one program on one boot, and for nothing afterwards.
pub(crate) fn q_dir_class_matches(hwnd: HWND) -> bool {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 256];
        let len = GetClassNameW(frame, &mut class_name);
        len > 0 && a_frame_class_of_q_dir(&class_name[..len as usize])
    }
}

/// Whether a window class is Q-Dir's frame — the `ATL:` prefix and an address after it, for the reason
/// `q_dir_class_matches` gives.
///
/// The part after the colon is the address itself, so it is read as one: hex digits and long enough to
/// be an address rather than the prefix a class of some other program's happens to start with.
/// Allocation-free and one pass, because a `WH_MOUSE_LL` callback reaches this through
/// `app::seam::a_listing_is_previewed` and may wait on nothing.
pub(crate) fn a_frame_class_of_q_dir(class_name: &[u16]) -> bool {
    const THE_PREFIX: &[u8] = b"atl:";
    const THE_SHORTEST_ADDRESS: usize = 8;

    class_name.len() >= THE_PREFIX.len() + THE_SHORTEST_ADDRESS
        && starts_with_ascii_ignore_case(class_name, THE_PREFIX)
        && class_name[THE_PREFIX.len()..]
            .iter()
            .all(|ch| *ch < 0x80 && (*ch as u8).is_ascii_hexdigit())
}

/// Whether a window is an **Arke** frame (`github.com/Koimsurai/Arke`): the class `ArkeWindow`, which
/// the program registers itself. Popups, menus and tooltips carry a different class
/// (`ArkeWindow.Popup`), so the class is matched whole and a popup is never a frame.
///
/// Allocation-free and one class lookup, because a low-level hook callback reaches this through
/// `app::seam::a_listing_is_previewed` and may wait on nothing (see `the_frame_of`).
pub(crate) fn arke_class_matches(hwnd: HWND) -> bool {
    a_frame_class_is_one_of(hwnd, &[b"arkewindow"])
}

/// Whether a window is a **GPUI** window: the class stock GPUI registers (`Zed::Window`) or the one
/// rf-gpui registers (`GPUI::Window`, rustyfiles 1.3 and later).
///
/// **The class is every GPUI program's**, so it is not by itself a listing: the caller asks the process
/// image beside it (`window_process_image_matches`) and the setting that belongs to that program (see
/// `app::seam::a_listing_is_previewed`). Allocation-free and one class lookup, so a low-level hook may
/// ask it.
///
/// `GPUI::PlatformWindow` is deliberately not matched: that class is GPUI's hidden platform message
/// window (created with no size and never shown), not a window in which a program draws its files.
pub(crate) fn gpui_class_matches(hwnd: HWND) -> bool {
    a_frame_class_is_one_of(hwnd, &[b"zed::window", b"gpui::window"])
}

/// Whether a window's frame class is one of `classes`, compared whole and case-insensitively against
/// ASCII class names. The frame is what is asked (see `the_frame_of`), so a window of a popup or a
/// child is answered by the frame it stands in.
fn a_frame_class_is_one_of(hwnd: HWND, classes: &[&[u8]]) -> bool {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return false;
    }

    unsafe {
        let mut class_name = [0u16; 128];
        let len = GetClassNameW(frame, &mut class_name);
        if len <= 0 {
            return false;
        }

        let class_name = &class_name[..len as usize];
        classes.iter().any(|class| {
            class_name.len() == class.len()
                && class_name
                    .iter()
                    .zip(class.iter())
                    .all(|(ch, byte)| *ch < 0x80 && (*ch as u8).eq_ignore_ascii_case(byte))
        })
    }
}

/// Whether the program behind `hwnd` has the image name `exe` (`rustyfiles.exe`), compared against the
/// last path component of its full image path.
///
/// **The window class is not the program.** A stock GPUI class is shared by every GPUI application and
/// a WinUI class by every WinUI 3 one, so the executable name is what tells one program from another.
/// It is one `GetWindowThreadProcessId`, one `OpenProcess`, one `QueryFullProcessImageNameW` into this
/// function's own stack buffer and one `CloseHandle`: no lock and no heap allocation, so a low-level
/// hook callback may ask it. A process that cannot be opened (another user's, an elevated program's
/// from a non-elevated caller) answers no rather than a wrong name.
pub(crate) fn window_process_image_matches(hwnd: HWND, exe: &[u8]) -> bool {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return false;
    }

    let mut pid = 0u32;
    // Safety: asks the desktop for the process of a handle it gave out; dereferences nothing.
    unsafe { GetWindowThreadProcessId(frame, Some(&mut pid)) };
    if pid == 0 {
        return false;
    }

    let mut name = [0u16; 1024];
    let mut length = name.len() as u32;
    // Safety: the buffer is this call's own and its length is handed over with it; a process that
    // cannot be opened answers `false` rather than a name.
    unsafe {
        let Ok(process) = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) else {
            return false;
        };
        let asked = QueryFullProcessImageNameW(
            process,
            PROCESS_NAME_WIN32,
            windows::core::PWSTR(name.as_mut_ptr()),
            &mut length,
        );
        let _ = CloseHandle(process);
        if asked.is_err() {
            return false;
        }
    }

    let path = &name[..length as usize];
    let leaf_start = path
        .iter()
        .rposition(|ch| *ch == '\\' as u16 || *ch == '/' as u16)
        .map_or(0, |at| at + 1);
    let leaf = &path[leaf_start..];
    leaf.len() == exe.len()
        && leaf
            .iter()
            .zip(exe)
            .all(|(ch, byte)| *ch < 0x80 && (*ch as u8).eq_ignore_ascii_case(byte))
}

/// The full image path of the program behind `hwnd`, for the roads that need to start it again (Arke's
/// own `--api` command line, see `explorer_hook::arke`). Allocation is fine here: it is read once per
/// frame when an answer is due, never from a hook callback.
pub(crate) fn the_image_path_of(hwnd: HWND) -> Option<std::path::PathBuf> {
    let frame = the_frame_of(hwnd);
    if frame.is_invalid() {
        return None;
    }

    let mut pid = 0u32;
    // Safety: asks the desktop for the process of a handle it gave out; dereferences nothing.
    unsafe { GetWindowThreadProcessId(frame, Some(&mut pid)) };
    if pid == 0 {
        return None;
    }

    let mut name = [0u16; 1024];
    let mut length = name.len() as u32;
    // Safety: the buffer is this call's own and its length is handed over with it; a process that
    // cannot be opened answers `None` rather than a path.
    unsafe {
        let process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid).ok()?;
        let asked = QueryFullProcessImageNameW(
            process,
            PROCESS_NAME_WIN32,
            windows::core::PWSTR(name.as_mut_ptr()),
            &mut length,
        );
        let _ = CloseHandle(process);
        asked.ok()?;
    }

    Some(std::path::PathBuf::from(String::from_utf16_lossy(
        &name[..length as usize],
    )))
}

/// Whether a class name begins with an ASCII needle, compared one code unit at a time and without
/// allocating: a `u16` outside ASCII can never match a byte of it.
pub(crate) fn starts_with_ascii_ignore_case(haystack: &[u16], needle: &[u8]) -> bool {
    haystack.len() >= needle.len()
        && haystack
            .iter()
            .zip(needle)
            .all(|(ch, byte)| *ch < 0x80 && (*ch as u8).eq_ignore_ascii_case(byte))
}

/// Allocation-free equivalent of lowercasing the class name and searching for an ASCII needle. A
/// `u16` outside ASCII becomes U+FFFD under `to_string_lossy` and can never match, so it is skipped.
pub(crate) fn utf16_contains_ascii_ignore_case(haystack: &[u16], needle: &[u8]) -> bool {
    if needle.is_empty() || haystack.len() < needle.len() {
        return false;
    }

    haystack.windows(needle.len()).any(|window| {
        window
            .iter()
            .zip(needle)
            .all(|(ch, byte)| *ch < 0x80 && (*ch as u8).eq_ignore_ascii_case(byte))
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows::core::{w, PCWSTR};
    use windows::Win32::Foundation::{LPARAM, LRESULT, WPARAM};
    use windows::Win32::System::LibraryLoader::GetModuleHandleW;
    use windows::Win32::UI::WindowsAndMessaging::{
        CreateWindowExW, DefWindowProcW, DestroyWindow, RegisterClassW, HMENU, WINDOW_EX_STYLE,
        WNDCLASSW, WS_CHILD, WS_POPUP,
    };

    unsafe extern "system" fn an_empty_window(
        hwnd: HWND,
        msg: u32,
        wparam: WPARAM,
        lparam: LPARAM,
    ) -> LRESULT {
        // Safety: the default procedure answers a message this window's own class never handles.
        unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
    }

    /// The windows one of these tests makes, put away when the test ends: a panic in an assertion
    /// leaves none of them on the desktop for the suite running beside it to count as an Explorer
    /// window.
    #[derive(Default)]
    struct WindowsOfTheTest {
        made: Vec<HWND>,
    }

    impl WindowsOfTheTest {
        /// A window of this process's own named as the Shell names one of its own: class names are
        /// per process, so a name Explorer holds is free here.
        ///
        /// Safety: the window is made where no display is and is never shown, and the test puts it
        /// away with the rest of the set.
        unsafe fn a_window_named(&mut self, class: PCWSTR, parent: Option<HWND>) -> HWND {
            self.a_child_named(class, parent, None)
        }

        /// The same window with a **control id**, which is what a dialog's own controls are named by
        /// and what `GetDlgItem` reads them back through: a `#32770` is a real dialog to the desktop
        /// only where its controls carry ids, and the name field's is what tells a file dialog from
        /// a message box (see `file_dialog_class_matches`).
        ///
        /// Safety: as above.
        unsafe fn a_child_named(
            &mut self,
            class: PCWSTR,
            parent: Option<HWND>,
            control_id: Option<i32>,
        ) -> HWND {
            let instance = GetModuleHandleW(None).expect("this module");
            let wc = WNDCLASSW {
                lpfnWndProc: Some(an_empty_window),
                hInstance: instance.into(),
                lpszClassName: class,
                ..Default::default()
            };
            // Already registered by an earlier window of this test: the same class, once.
            let _ = unsafe { RegisterClassW(&wc) };

            let style = if parent.is_some() { WS_CHILD } else { WS_POPUP };
            // Safety: the class is registered above, and the window is made where no display is.
            let hwnd = unsafe {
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
                    control_id
                        .map(|id| HMENU(id as *mut core::ffi::c_void))
                        .unwrap_or_default(),
                    None,
                    None,
                )
            }
            .expect("a window of the test's own");

            self.made.push(hwnd);
            hwnd
        }
    }

    impl Drop for WindowsOfTheTest {
        fn drop(&mut self) {
            // Safety: every handle is a window this test made, and each is destroyed once here.
            unsafe {
                for window in self.made.drain(..) {
                    let _ = DestroyWindow(window);
                }
            }
        }
    }

    /// **A press anywhere inside a folder window is a press in Explorer, whatever part of it the
    /// click landed on.** Every child class the Shell draws a listing with is the window the desktop
    /// names for that press — the view, its rows, the tree, the toolbars, the status bar — so the
    /// answer is the frame's and not the window's own (see `explorer_class_matches` and
    /// `the_frame_of`).
    ///
    /// It is one answer for every question the app asks about a window: the pin's demotion, the
    /// engine's keyboard, a hover's admission, and whether the bubble's key has a listing to come
    /// back in.
    #[test]
    fn a_click_inside_a_listing_is_a_click_on_explorer() {
        let mut windows = WindowsOfTheTest::default();

        // Safety: every window is this test's own, made where no display is and shown never, and the
        // set puts them away when the test ends.
        let (frame, children, another_program) = unsafe {
            let frame = windows.a_window_named(w!("CabinetWClass"), None);
            let view = windows.a_window_named(w!("SHELLDLL_DefView"), Some(frame));
            let rows_drawn_by_the_view = windows.a_window_named(w!("DirectUIHWND"), Some(view));
            let rows = windows.a_window_named(w!("SysListView32"), Some(view));
            let inside_the_views_rows =
                windows.a_window_named(w!("SysListView32"), Some(rows_drawn_by_the_view));
            let tree = windows.a_window_named(w!("SysTreeView32"), Some(frame));
            let toolbar = windows.a_window_named(w!("ToolbarWindow32"), Some(frame));
            let status_bar = windows.a_window_named(w!("msctls_statusbar32"), Some(frame));
            let another_program = windows.a_window_named(w!("RustHoverPreviewWindow"), None);

            (
                frame,
                [
                    view,
                    rows_drawn_by_the_view,
                    rows,
                    inside_the_views_rows,
                    tree,
                    toolbar,
                    status_bar,
                ],
                another_program,
            )
        };

        assert!(
            explorer_class_matches(frame),
            "the frame a folder is drawn in"
        );
        for child in children {
            assert!(
                explorer_class_matches(child),
                "a click inside the listing lands on a child of the frame it is drawn in"
            );
            assert_eq!(
                the_frame_of(child),
                frame,
                "every part of the listing answers the frame it stands in"
            );
        }

        assert!(
            !explorer_class_matches(another_program),
            "a window of another program is not Explorer's, whatever it stands over"
        );
        assert!(
            !explorer_class_matches(HWND::default()),
            "no window is no window"
        );
    }

    /// **A `#32770` is a listing only where it is a file dialog**, and the three windows below are
    /// the ones that prove it: a file dialog's frame carries the name field and the shell's row host,
    /// a message box carries neither, and a property sheet is a page of tabs over the same class. Read
    /// by the class alone, every one of them would be a listing — which is what a hover over a
    /// program's own message would have been, and what the control id and the row host are here to
    /// stop.
    ///
    /// What a dialog is *for* is the other half: it is a listing, and never an Explorer window.
    /// Explorer's own class is what the window counts, the pace and the covered-window rule are read
    /// from, and a dialog counted as one would make the count depend on how many programs happen to
    /// have a file dialog open.
    #[test]
    fn a_file_dialog_is_a_listing_and_never_an_explorer_window() {
        let mut windows = WindowsOfTheTest::default();

        // Safety: every window is this test's own, made where no display is and shown never, and
        // the set puts them away when the test ends.
        let (dialog, rows_host, name_edit, message_box, property_sheet) = unsafe {
            let dialog = windows.a_window_named(w!("#32770"), None);
            let rows_host = windows.a_window_named(w!("DUIViewWndClassName"), Some(dialog));
            let name_edit =
                windows.a_child_named(w!("Edit"), Some(dialog), Some(THE_NAME_EDIT_CONTROL_ID));
            let rows = windows.a_window_named(w!("DirectUIHWND"), Some(rows_host));
            let _ = windows.a_window_named(w!("CtrlNotifySink"), Some(rows));

            // A message box: `Static` and a button, and no name field at all.
            let message_box = windows.a_window_named(w!("#32770"), None);
            let _ = windows.a_child_named(w!("Static"), Some(message_box), Some(0xFFFF));
            let _ = windows.a_child_named(w!("Button"), Some(message_box), Some(1));

            // A property sheet: a tab control over nested pages, and the row host none of them has.
            let property_sheet = windows.a_window_named(w!("#32770"), None);
            let _ = windows.a_child_named(w!("SysTabControl32"), Some(property_sheet), None);

            (dialog, rows_host, name_edit, message_box, property_sheet)
        };

        assert!(
            file_dialog_class_matches(dialog),
            "a dialog with a name field and the shell's rows in it is a file listing"
        );
        for child in [rows_host, name_edit] {
            assert!(
                file_dialog_class_matches(child),
                "a click inside a dialog lands on a child of the frame it is drawn in"
            );
            assert_eq!(
                the_frame_of(child),
                dialog,
                "every part of the dialog answers the frame it stands in"
            );
        }

        assert!(
            !file_dialog_class_matches(message_box),
            "a message box is the same class and no file dialog"
        );
        assert!(
            !file_dialog_class_matches(property_sheet),
            "and a property sheet is tabs rather than rows"
        );
        assert!(
            !everything_class_matches(message_box) && !everything_class_matches(property_sheet),
            "and neither is any other kind of listing either: a hover there would be a hover over a program's own window"
        );

        // **A dialog is a listing and never an Explorer window.** The window counts, the pace and
        // the covered-window rule are Explorer's own, and a dialog is neither counted nor hidden —
        // a dialog in front of a folder window is what that folder window is still visible behind.
        assert!(
            !explorer_class_matches(dialog) && !explorer_class_matches(rows_host),
            "Explorer's own class stays Explorer's"
        );
    }

    /// A bare `Progman` is no folder window, dialog or Everything frame: the desktop is a listing of
    /// its own kind only through the icon view under it, and the folder classes keep their own
    /// answers (see `the_desktop_icon_view_is_a_listing_of_its_own_kind`).
    #[test]
    fn the_desktop_frame_is_no_folder_window_or_dialog() {
        let mut windows = WindowsOfTheTest::default();

        // Safety: this test's own windows, made where no display is and shown never.
        let (folder, desktop, taskbar) = unsafe {
            (
                windows.a_window_named(w!("CabinetWClass"), None),
                windows.a_window_named(w!("Progman"), None),
                windows.a_window_named(w!("Shell_TrayWnd"), None),
            )
        };

        assert!(
            explorer_class_matches(folder),
            "Explorer's own frame is a listing, as it always was"
        );
        assert!(
            !file_dialog_class_matches(folder) && !everything_class_matches(folder),
            "and it is only that kind of listing"
        );
        for window in [desktop, taskbar] {
            assert!(
                !explorer_class_matches(window)
                    && !file_dialog_class_matches(window)
                    && !everything_class_matches(window),
                "the rest of explorer.exe is no folder window or dialog, whatever its children draw"
            );
        }
        assert!(
            !desktop_class_matches(desktop),
            "a bare Progman with no icon view is no listing"
        );
    }

    /// **The desktop's icon view is a listing of its own kind**: its frame is `Progman` or the
    /// `WorkerW` an animated wallpaper moves the icon view under, and what makes it a listing is the
    /// `SHELLDLL_DefView` → `SysListView32` that draws the icons. A `WorkerW` that only draws a
    /// wallpaper holds no such tree and is no listing, and the desktop is still no Explorer folder
    /// window (`explorer_class_matches` stays folder-only).
    #[test]
    fn the_desktop_icon_view_is_a_listing_of_its_own_kind() {
        let mut windows = WindowsOfTheTest::default();

        // Safety: this test's own windows, made where no display is and shown never.
        let (desktop, taskbar) = unsafe {
            (
                windows.a_window_named(w!("Progman"), None),
                windows.a_window_named(w!("Shell_TrayWnd"), None),
            )
        };
        assert!(
            !desktop_class_matches(desktop),
            "a Progman with no icon view is not the desktop listing"
        );
        let def_view = unsafe { windows.a_window_named(w!("SHELLDLL_DefView"), Some(desktop)) };
        let list = unsafe { windows.a_window_named(w!("SysListView32"), Some(def_view)) };
        assert!(
            desktop_class_matches(desktop)
                && desktop_class_matches(def_view)
                && desktop_class_matches(list),
            "the desktop frame, its view and its icon list are one listing"
        );
        assert!(
            !explorer_class_matches(desktop)
                && !explorer_class_matches(list)
                && !file_dialog_class_matches(list),
            "and it is never counted as an Explorer folder window or a dialog"
        );
        assert!(
            !desktop_listing_matches(list),
            "a hidden icon view — the window this test made, never shown — is no active listing"
        );
        assert!(!desktop_class_matches(taskbar), "the taskbar is no listing");

        // Safety: this test's own windows, made where no display is and shown never.
        let (worker, bare_worker) = unsafe {
            (
                windows.a_window_named(w!("WorkerW"), None),
                windows.a_window_named(w!("WorkerW"), None),
            )
        };
        let worker_view = unsafe { windows.a_window_named(w!("SHELLDLL_DefView"), Some(worker)) };
        let worker_list = unsafe { windows.a_window_named(w!("SysListView32"), Some(worker_view)) };
        assert!(
            desktop_class_matches(worker) && desktop_class_matches(worker_list),
            "a WorkerW holding the icon view is the desktop too"
        );
        assert!(
            !desktop_class_matches(bare_worker),
            "a WorkerW that only draws a wallpaper is no listing"
        );
    }

    /// **Everything's frame is a listing and never an Explorer window**, and the frames around it in
    /// that program's own process are neither: its IPC window and the hidden stand-in its rows take
    /// their focus from carry the same letters, and reading either as a listing would put a hover over
    /// a window no row is ever drawn in.
    #[test]
    fn an_everything_frame_is_a_listing_of_its_own_kind() {
        let mut windows = WindowsOfTheTest::default();

        // Safety: this test's own windows, made where no display is and shown never.
        let (frame, list, ipc, focus_stand_in) = unsafe {
            let frame = windows.a_window_named(w!("EVERYTHING"), None);
            let list = windows.a_window_named(w!("SysListView32"), Some(frame));
            (
                frame,
                list,
                windows.a_window_named(w!("EVERYTHING_TASKBAR_NOTIFICATION"), None),
                windows.a_window_named(w!("EVERYTHING_RESULT_LIST_FOCUS"), Some(frame)),
            )
        };

        assert!(
            everything_class_matches(frame),
            "Everything's frame is the window its rows are drawn in"
        );
        assert!(
            everything_class_matches(list) && the_frame_of(list) == frame,
            "and a click inside its rows lands on a child of that frame"
        );
        assert!(
            everything_class_matches(focus_stand_in),
            "a hidden stand-in drawn in the frame is part of it, as any child of a listing is"
        );
        assert!(
            !everything_class_matches(ipc),
            "and the program's own IPC window carries the same letters and is nobody's frame"
        );
        assert!(
            !explorer_class_matches(frame) && !file_dialog_class_matches(frame),
            "and it is no Explorer window and no dialog: the counts and the pace stay Explorer's own"
        );

        // A second instance's frame, which is the same name with the instance in brackets after it.
        assert!(a_frame_class_of_everything(
            &"EVERYTHING_(1.5a)".encode_utf16().collect::<Vec<_>>()
        ));
        assert!(a_frame_class_of_everything(
            &"everything".encode_utf16().collect::<Vec<_>>()
        ));
        for not_the_frame in [
            "EVERYTHING_TASKBAR_NOTIFICATION",
            "EVERYTHING_RESULT_LIST_FOCUS",
            "EVERYTHIN",
            "CabinetWClass",
            "",
        ] {
            assert!(
                !a_frame_class_of_everything(&not_the_frame.encode_utf16().collect::<Vec<_>>()),
                "{not_the_frame:?} is not the frame a listing is drawn in"
            );
        }
    }

    /// **Q-Dir's frame is matched by the `ATL:` prefix alone**, because the rest of its class is the
    /// address of the procedure that draws it — which moves with ASLR and with every update. Two
    /// different addresses are therefore one program's frame, and the windows around a pane are not.
    #[test]
    fn a_q_dir_frame_is_a_listing_of_its_own_kind() {
        let mut windows = WindowsOfTheTest::default();

        // Safety: this test's own windows, made where no display is and shown never.
        let (frame, list) = unsafe {
            let frame = windows.a_window_named(w!("ATL:00000001401C5A80"), None);
            let list = windows.a_window_named(w!("SysListView32"), Some(frame));
            (frame, list)
        };

        assert!(q_dir_class_matches(frame), "Q-Dir's frame is a listing");
        assert!(
            q_dir_class_matches(list) && the_frame_of(list) == frame,
            "and a click inside a pane's rows lands on a child of that frame"
        );
        assert!(
            !explorer_class_matches(frame) && !file_dialog_class_matches(frame),
            "and it is no Explorer window and no dialog: the counts and the pace stay Explorer's own"
        );
    }

    /// The window classes that are Q-Dir's frame and the ones that are not, as the class name alone
    /// answers it: two addresses of one program's procedure are both the frame, and a bare prefix, a
    /// truncated address and every other listing's class are none.
    #[test]
    fn a_q_dir_frame_is_the_atl_prefix_of_its_class() {
        for the_frame in [
            "ATL:00000001401C5A80",
            "ATL:0000000140999999",
            "atl:00000001401c5a80",
        ] {
            assert!(
                a_frame_class_of_q_dir(&the_frame.encode_utf16().collect::<Vec<_>>()),
                "{the_frame:?} is the frame a pane is drawn in"
            );
        }

        for not_the_frame in [
            "ATL:",
            "ATL:0000",
            "CabinetWClass",
            "EVERYTHING",
            "#32770",
            "WTL_XSplitterWindow",
            "",
        ] {
            assert!(
                !a_frame_class_of_q_dir(&not_the_frame.encode_utf16().collect::<Vec<_>>()),
                "{not_the_frame:?} is not the frame a pane is drawn in"
            );
        }
    }

    /// **Arke and the GPUI windows are listings of their own kinds, and each has its own published
    /// switch.** Arke's class is its own and the class is the whole of the test; the GPUI classes are
    /// every GPUI program's, so the process image is asked beside them — this test's own process is not
    /// `rustyfiles.exe`, which is exactly what the generic GPUI switch is for.
    #[test]
    fn arke_and_gpui_windows_are_listings_with_their_own_switches() {
        let mut windows = WindowsOfTheTest::default();
        let was_arke = crate::app::seam::arke_previews();
        let was_rustyfiles = crate::app::seam::rustyfiles_previews();
        let was_gpui = crate::app::seam::gpui_app_previews();

        // Safety: this test's own windows, made where no display is and shown never.
        let (arke, popup, zed, gpui, platform, folder) = unsafe {
            (
                windows.a_window_named(w!("ArkeWindow"), None),
                windows.a_window_named(w!("ArkeWindow.Popup"), None),
                windows.a_window_named(w!("Zed::Window"), None),
                windows.a_window_named(w!("GPUI::Window"), None),
                windows.a_window_named(w!("GPUI::PlatformWindow"), None),
                windows.a_window_named(w!("CabinetWClass"), None),
            )
        };

        assert!(arke_class_matches(arke), "Arke's own frame class is Arke's");
        assert!(
            !arke_class_matches(popup),
            "a popup of Arke's is a different class and never the frame"
        );
        assert!(
            gpui_class_matches(zed) && gpui_class_matches(gpui),
            "stock GPUI's class and rf-gpui's drawn window class are both GPUI windows"
        );
        assert!(
            !gpui_class_matches(platform),
            "GPUI's hidden platform message window is not a drawn window"
        );
        assert!(
            !gpui_class_matches(arke) && !gpui_class_matches(folder),
            "and no other program's frame is one"
        );

        crate::app::seam::publish_arke_previews(true);
        assert!(
            crate::app::seam::a_listing_is_previewed(arke),
            "on, an Arke frame is a listing a file is previewed in"
        );
        crate::app::seam::publish_arke_previews(false);
        assert!(
            !crate::app::seam::a_listing_is_previewed(arke),
            "off, it is no listing at all"
        );
        assert!(
            arke_class_matches(arke),
            "and the class still answers for it: a hook callback may take no lock"
        );

        // This test's own process is not `rustyfiles.exe`, so a GPUI window here is the generic kind.
        let own_exe = std::env::current_exe()
            .ok()
            .and_then(|path| {
                path.file_name()
                    .map(|name| name.to_string_lossy().into_owned())
            })
            .expect("the test's own executable name");
        assert!(
            window_process_image_matches(gpui, own_exe.as_bytes()),
            "the process image of a window is its executable's own name"
        );
        assert!(
            !window_process_image_matches(gpui, b"rustyfiles.exe"),
            "and not another program's"
        );
        assert!(
            !crate::app::seam::a_rustyfiles_is_previewed(gpui),
            "no rustyfiles is behind this window"
        );

        crate::app::seam::publish_rustyfiles_previews(true);
        crate::app::seam::publish_gpui_app_previews(false);
        assert!(
            !crate::app::seam::a_listing_is_previewed(gpui),
            "rustyfiles' switch does not answer for another program's GPUI window"
        );
        crate::app::seam::publish_gpui_app_previews(true);
        assert!(
            crate::app::seam::a_listing_is_previewed(gpui),
            "the generic GPUI switch is the one that answers for it"
        );
        assert!(
            crate::app::seam::a_listing_is_previewed(folder),
            "and a folder view is Explorer's own whatever the switches say"
        );

        crate::app::seam::publish_arke_previews(was_arke);
        crate::app::seam::publish_rustyfiles_previews(was_rustyfiles);
        crate::app::seam::publish_gpui_app_previews(was_gpui);
    }

    /// **The class of a Q-Dir frame is not the setting either**, and the setting is what decides
    /// whether a preview is made in it: `q_dir_class_matches` keeps answering whatever the switch says,
    /// because it is asked from a `WH_MOUSE_LL` callback, which may take no lock.
    #[test]
    fn the_q_dir_gate_follows_the_published_fact_and_the_class_does_not() {
        let mut windows = WindowsOfTheTest::default();
        let was = crate::app::seam::q_dir_previews();

        // Safety: this test's own windows, made where no display is and shown never.
        let (frame, folder) = unsafe {
            (
                windows.a_window_named(w!("ATL:00000001401C5A80"), None),
                windows.a_window_named(w!("CabinetWClass"), None),
            )
        };

        crate::app::seam::publish_q_dir_previews(true);
        assert!(
            crate::app::seam::a_listing_is_previewed(frame),
            "on, a Q-Dir pane is a listing a file is previewed in"
        );

        crate::app::seam::publish_q_dir_previews(false);
        assert!(
            !crate::app::seam::a_listing_is_previewed(frame),
            "off, it is no listing at all — exactly as it was before Q-Dir was one"
        );
        assert!(
            q_dir_class_matches(frame),
            "and the class still answers for it: a hook callback may take no lock, and the class is \
             the desktop's fact rather than the setting's"
        );
        assert!(
            crate::app::seam::a_listing_is_previewed(folder),
            "a folder view is Explorer's own and the switch is not about it"
        );

        crate::app::seam::publish_q_dir_previews(was);
    }

    /// **The class of a dialog is not the setting, and the setting is what decides whether a preview
    /// is made in one.** `file_dialog_class_matches` keeps answering for a `#32770` file dialog whatever the
    /// switch says — it is asked from a `WH_MOUSE_LL` callback, which may take no lock, and Explorer's
    /// own reading of the desktop must not change under a setting — so the gate is `a_listing_is_previewed`,
    /// which reads the published fact beside the class (see `app::seam::BROWSE_DIALOG_PREVIEWS`).
    ///
    /// Off, a dialog is the window it was before the feature: not a listing, and a folder view is
    /// untouched by the switch — it is Explorer's own class, which the fact is never asked about.
    #[test]
    fn the_dialog_gate_follows_the_published_fact_and_the_class_does_not() {
        let mut windows = WindowsOfTheTest::default();
        let was = crate::app::seam::browse_dialog_previews();

        // Safety: this test's own windows, made where no display is and shown never.
        let (dialog, folder) = unsafe {
            let dialog = windows.a_window_named(w!("#32770"), None);
            let _ = windows.a_window_named(w!("DUIViewWndClassName"), Some(dialog));
            let _ = windows.a_child_named(w!("Edit"), Some(dialog), Some(THE_NAME_EDIT_CONTROL_ID));
            (dialog, windows.a_window_named(w!("CabinetWClass"), None))
        };

        crate::app::seam::publish_browse_dialog_previews(true);
        assert!(
            crate::app::seam::a_listing_is_previewed(dialog),
            "on, a dialog is a listing a file is previewed in"
        );

        crate::app::seam::publish_browse_dialog_previews(false);
        assert!(
            !crate::app::seam::a_listing_is_previewed(dialog),
            "off, it is no listing at all — exactly as it was before the dialog was one"
        );
        assert!(
            file_dialog_class_matches(dialog),
            "and the class still answers for it: a hook callback may take no lock, and the class is \
             the desktop's fact rather than the setting's"
        );
        assert!(
            crate::app::seam::a_listing_is_previewed(folder),
            "a folder view is Explorer's own and the switch is not about it"
        );

        crate::app::seam::publish_browse_dialog_previews(was);
    }

    /// **A tooltip is a class of its own and no listing's frame**, which is what lets the point's own
    /// reading take it off an answer: it is a top-level popup of the program whose row it describes,
    /// and `the_window_under_the_point` walks below it where the desktop's hit test named one
    /// (measured on Everything's list tooltips, which often carry no `WS_EX_TRANSPARENT` and are named
    /// by `WindowFromPoint` while the press itself goes to the row beneath — see `the_window_under_the_point`).
    ///
    /// The two facts the reading is made of are asserted here, on windows made where no display is:
    /// the class a tooltip is read by, and the frame it has to be told apart from.
    #[test]
    fn a_tooltip_is_a_class_of_its_own_and_no_listing() {
        let mut windows = WindowsOfTheTest::default();

        // Safety: this test's own windows, made where no display is and shown never. The tooltip is
        // made last so that it stands above the frame in the desktop's own order.
        let (tooltip, frame) = unsafe {
            let frame = windows.a_window_named(w!("EVERYTHING"), None);
            let _ = windows.a_window_named(w!("SysListView32"), Some(frame));
            let tooltip = windows.a_window_named(w!("tooltips_class32"), None);
            (tooltip, frame)
        };

        assert!(
            tooltip_class_matches(tooltip),
            "a `tooltips_class32` popup is the class a tooltip is read by"
        );
        assert!(
            !tooltip_class_matches(frame) && !tooltip_class_matches(HWND::default()),
            "and nothing else is one: a listing's frame and no window at all answer no"
        );
        assert!(
            !everything_class_matches(tooltip),
            "which is what the tooltip's own class was already refused by: a tooltip is no listing, \
             and reading one as a program's window is the pin put behind it"
        );
        assert!(
            everything_class_matches(frame),
            "while the frame the tooltip stands over is the listing the press did land in"
        );
    }
}
