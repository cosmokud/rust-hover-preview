//! The hover hook: the thread that watches Explorer's listing and puts a preview of
//! whatever the pointer comes to rest on in front of it.
//!
//! It is one loop over one pointer. Everything here exists to answer a question that loop
//! asks, and the parts are split by what each one is asked for:
//!
//! - `views` — the shapes a look comes back in: the view that answered, the item the
//!   pointer is over, the file that item names.
//! - `file_dialog` — the same two questions asked of a Common Item Dialog, which has no
//!   Shell view to ask: the folder it is showing, and the file an item of it stands for.
//! - `everything` — the item question again, asked of voidtools Everything's result list: a
//!   `SysListView32` of another process, whose rows are read out of Everything's own address
//!   space because reading them through UI Automation is what must not be done.
//! - `q_dir` — the same question asked of a Q-Dir pane: four lists per frame, each with its own
//!   address bar for the folder a row is joined onto.
//! - `list_view` — the reader both of those rows come through: one `SysListView32` of another
//!   process, whose messages carry structs through a page in that process.
//! - `resolver` — the UI Automation client, the Shell window collection, and the view that
//!   answered last. What holds a COM object for the rest of this.
//! - `view_sort` — how long the hook waits between looks, and the order a folder is listed
//!   in.
//! - `probe_trace` — what a run cost, when `RHP_HOOK_TRACE` asks for it, and whether a
//!   probe is worth making at all.
//! - `locations` — an Explorer URL turned into a path, and the place a view describes.
//! - `ui_elements` — the UI Automation walks: the item under a point, and the boxes its
//!   text is drawn in.
//! - `shell_views` — the same question asked of the Shell instead: the views a window
//!   holds.
//! - `window_state` — how many Explorer windows there are, and what they are doing.
//! - `input` — the keys and the buttons, read once per tick.
//! - `hover_location` — where the pointer is, and which listing it is over.
//! - `pin_watch` — what a pinned preview watches while it waits to be given the next file.
//! - `selection_events` — the listing's own selection changes, witnessed by a WinEvent hook.
//! - `pin_front` — where a standing pin's front stands: whether Explorer has just taken it back.
//! - `focus_items` — the item the keyboard is on rather than the one under the pointer.
//! - `main_loop` — `run_explorer_hook` itself.
//!
//! The order a hover goes through is the order of that list: the pointer is read, the
//! state of Explorer's windows decides whether a look is worth making, the look produces a
//! view and an item, the item names a file, and the loop decides what to do with it.
//! `main_loop` is last because it is the only part that drives the rest: it holds the
//! state between ticks and asks each of them the one question it is for.
//!
//! The parts share one namespace through this module — each reads the others as one set of
//! items rather than naming them through their own — so that moving one question across a
//! boundary is not a change to it.

mod arke;
mod desktop;
mod everything;
mod file_dialog;
mod focus_items;
mod hook_session;
mod hover_location;
mod input;
mod list_view;
mod locations;
mod main_loop;
mod other_manager;
mod pin_front;
mod pin_watch;
mod probe_trace;
mod q_dir;
mod resolver;
mod selection_events;
mod shell_views;
mod ui_elements;
mod view_sort;
mod views;
mod window_state;

use crate::app::engine_processes;
use crate::app::seam::{
    a_cold_pin_promotion_is_owed, a_pin_press_is_undrained, cursor_preview_hover, hide_preview,
    monitor_dpi_from_point, note_engine_page_drag, pin_button_covers, pin_press_was_not_a_pick,
    pointer_item_box, pointer_item_holds, press_pinned_preview, preview_pointer_hold,
    preview_screen_rect, preview_stall_ms, preview_window_rect, publish_pin_media_press,
    publish_pointer_item_box, request_pin_end, request_pin_menu_dismiss, send_preview,
    show_preview, show_preview_keyboard, take_pin_handed_off, take_pin_menu_pressed,
    take_pin_resumed, update_pinned_preview, PreviewCursorHover, PreviewMessage,
};
use crate::config::config::{AvoidMode, TriggerKeyMode};
use crate::engines::webview_preview;
use crate::formats::video_formats::is_video_file;
use crate::shell::wheel_input;
use crate::{CONFIG, RUNNING};
use once_cell::sync::Lazy;
use std::collections::HashMap;
use std::os::windows::ffi::OsStrExt;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, AtomicU64, AtomicU8, Ordering};
use std::sync::Mutex;
use std::time::{Duration, Instant};
use windows::core::{w, IUnknown, Interface, GUID, VARIANT};
use windows::Win32::Foundation::{BOOL, HWND, LPARAM, POINT, RECT, SIZE};
use windows::Win32::Graphics::Gdi::{
    CreateCompatibleDC, CreateFontIndirectW, DeleteDC, DeleteObject, EnumDisplayMonitors,
    GetMonitorInfoW, GetTextExtentPoint32W, MonitorFromWindow, SelectObject, HDC, HMONITOR,
    LOGFONTW, MONITORINFO, MONITOR_DEFAULTTONEAREST,
};
use windows::Win32::System::Com::{
    CoCreateInstance, CoInitializeEx, CoTaskMemFree, CoUninitialize, IServiceProvider, CLSCTX_ALL,
    CLSCTX_INPROC_SERVER, COINIT_APARTMENTTHREADED,
};
use windows::Win32::System::Variant::VT_I4;
use windows::Win32::UI::Accessibility::{
    CUIAutomation, CUIAutomation8, CUIAutomationRegistrar, IUIAutomation, IUIAutomation2,
    IUIAutomationCacheRequest, IUIAutomationElement, IUIAutomationLegacyIAccessiblePattern,
    IUIAutomationRegistrar, IUIAutomationSelectionPattern, IUIAutomationTreeWalker,
    TreeScope_Children, TreeScope_Element, TreeScope_Subtree, UIA_AriaRolePropertyId,
    UIA_AutomationIdPropertyId, UIA_BoundingRectanglePropertyId, UIA_ButtonControlTypeId,
    UIA_ControlTypePropertyId, UIA_DataItemControlTypeId, UIA_DocumentControlTypeId,
    UIA_EditControlTypeId, UIA_FullDescriptionPropertyId, UIA_GroupControlTypeId,
    UIA_HyperlinkControlTypeId, UIA_LegacyIAccessiblePatternId, UIA_ListControlTypeId,
    UIA_ListItemControlTypeId, UIA_NamePropertyId, UIA_NativeWindowHandlePropertyId,
    UIA_SelectionPatternId, UIA_TextControlTypeId, UIA_TreeItemControlTypeId, UIA_ValuePatternId,
    UIA_WindowControlTypeId, UIAutomationPropertyInfo, UIAutomationType_Int, UIA_CONTROLTYPE_ID,
    UIA_PROPERTY_ID,
};
use windows::Win32::UI::HiDpi::{GetDpiForMonitor, GetDpiForSystem, MDT_EFFECTIVE_DPI};
use windows::Win32::UI::Input::KeyboardAndMouse::{
    GetAsyncKeyState, GetDoubleClickTime, VK_DELETE, VK_DOWN, VK_END, VK_HOME, VK_LBUTTON, VK_LEFT,
    VK_MBUTTON, VK_NEXT, VK_PRIOR, VK_RBUTTON, VK_RETURN, VK_RIGHT, VK_SHIFT, VK_TAB, VK_UP,
    VK_XBUTTON1, VK_XBUTTON2,
};
use windows::Win32::UI::Shell::PropertiesSystem::PROPERTYKEY;
use windows::Win32::UI::Shell::{
    IFolderView, IFolderView2, IPersistFolder2, IShellBrowser, IShellItem, IShellView,
    IShellWindows, IWebBrowser2, ItemIndex_Property_GUID, SHCreateItemFromIDList,
    SID_STopLevelBrowser, ShellWindows, CSIDL_DESKTOP, FWF_AUTOARRANGE,
    SIGDN_DESKTOPABSOLUTEPARSING, SIGDN_FILESYSPATH, SIGDN_NORMALDISPLAY, SORTCOLUMN,
    SORTDIRECTION, SORT_DESCENDING, SWC_DESKTOP, SWFO_NEEDDISPATCH,
};
use windows::Win32::UI::WindowsAndMessaging::{
    EnumWindows, GetAncestor, GetClassNameW, GetCursorPos, GetForegroundWindow, GetWindow,
    GetWindowPlacement, GetWindowRect, GetWindowThreadProcessId, IsChild, IsIconic, IsWindow,
    IsWindowVisible, SystemParametersInfoW, GA_ROOT, GA_ROOTOWNER, GW_HWNDPREV,
    SPI_GETICONTITLELOGFONT, SW_SHOWMAXIMIZED, SYSTEM_PARAMETERS_INFO_UPDATE_FLAGS,
    WINDOWPLACEMENT,
};

// What the rest of the crate asks for by name.
#[cfg(test)]
use main_loop::a_hold_back_hide_is_taken;
#[cfg(test)]
use main_loop::a_pin_may_stand;
#[cfg(test)]
use main_loop::a_standing_pin_is_followed;
/// What a ui test drives when it presses a button of the pin's own: the queue the loop drains, answered
/// by the side that owns the setting. Nothing in this side's own code calls it by that path — the loop is
/// its caller (see `answer_what_the_preview_side_asked`).
#[cfg(test)]
pub(crate) use main_loop::answer_what_the_preview_side_asked;
#[cfg(test)]
use main_loop::held_back_sleep_ms;
#[cfg(test)]
use main_loop::previews_are_held_back;
pub use main_loop::run_explorer_hook;
#[cfg(test)]
use main_loop::{
    cold_pin_choice, cold_pin_press_plan, pin_update_follows_hover, ColdPinChoice,
    ColdPinPressPlan, ColdPinRead,
};
pub(crate) use probe_trace::window_class_of;
pub use view_sort::note_explorer_restart;

/// Whether the display layout must be re-read (see `current_display_signature`).
///
/// The tray window procedure sets this on `WM_DISPLAYCHANGE` and work-area changes
/// (`WM_SETTINGCHANGE` for `SPI_SETWORKAREA`); the hook loop consumes it once on its
/// next turn. It starts true so the first tick records the desktop's baseline.
static DISPLAY_CHANGE_PENDING: AtomicBool = AtomicBool::new(true);

/// Note that the display layout may have changed (see `DISPLAY_CHANGE_PENDING`).
pub(crate) fn note_display_change() {
    DISPLAY_CHANGE_PENDING.store(true, Ordering::Release);
}

/// Take the pending display-change note, answering whether the desktop must be re-read.
pub(super) fn take_display_change() -> bool {
    DISPLAY_CHANGE_PENDING.swap(false, Ordering::AcqRel)
}

pub(crate) use view_sort::{
    view_sort_of, SortKey, ViewSort, KEYBOARD_POINTER_MOVE_TOLERANCE_PIXELS,
};
pub(crate) use window_state::{
    a_press_puts_us_behind, a_window_of_ours_stands, is_foreground_explorer,
    our_window_stands_over_everything, press_counts_elsewhere, press_is_inside_ours,
    the_front_is_a_listing, the_pick_road_answers,
};

/// Whether one of the two Win keys is held, and whether either Shift is: the two modifiers a Win chord
/// is made of, read through the key reader above rather than by a second `GetAsyncKeyState` of its own
/// (see `key_input::pin_win_chord`).
pub(crate) fn a_win_key_is_down() -> bool {
    is_key_down(VK_LWIN_CODE) || is_key_down(VK_RWIN_CODE)
}

pub(crate) fn the_shift_key_is_down() -> bool {
    is_key_down(VK_SHIFT.0 as i32)
}

// The parts, in one namespace (see the note above). The macro is named rather than globbed:
// it is written from two parts and lives with the counter it is written beside.
use everything::*;
use file_dialog::*;
use focus_items::*;
use hover_location::*;
use input::*;
use list_view::*;
use locations::*;
use other_manager::*;
use pin_front::*;
use pin_watch::*;
pub(crate) use probe_trace::note_pin_click;
use probe_trace::*;
use q_dir::*;
use resolver::*;
use selection_events::*;
use shell_views::*;
use ui_elements::*;
use view_sort::*;
use views::*;
use window_state::*;

/// Whether a window is a GPU-drawn file manager whose switch is on (see `other_manager`), for the
/// places outside the hook that ask the same question the loop does (`Listing::of`).
pub(crate) use other_manager::a_manager_frame_is_previewed;

#[cfg(test)]
mod tests;
