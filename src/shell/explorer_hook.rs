//! Explorer hover hook: the background thread (`run_explorer_hook`) that watches Explorer's
//! listing and puts a preview of the file under the pointer or keyboard focus in front of it.
//!
//! Every submodule does `use super::*` and this module glob-imports each part into one flat
//! namespace, so cross-module items are called unqualified and moving an item between parts does
//! not change call sites.
//!
//! - `views` — answer shapes: the view that answered (`AnsweredView`), the hovered item
//!   (`HoveredItem`), the file it names, and the `ItemResolver` fields.
//! - `file_dialog` — Common Item Dialog (no Shell view): the folder it shows and the file an item
//!   stands for.
//! - `everything` — voidtools Everything result list: a foreign `SysListView32` read out of
//!   Everything's address space (UI Automation on it must not be used).
//! - `q_dir` — Q-Dir panes: four lists per frame, each joined to its own address bar's folder.
//! - `list_view` — reader for foreign `SysListView32` lists (Everything, Q-Dir, desktop icons):
//!   cross-process messages with a scratch page in the target process.
//! - `resolver` — the Shell objects and their only holder: UI Automation client, Shell window
//!   collection, last-answered views, per-point memo.
//! - `view_sort` — wait/probe timing constants, Explorer window/restart caches, and folder sort
//!   order (`view_sort_of`).
//! - `probe_trace` — `RHP_HOOK_TRACE`/`RHP_PIN_TRACE` counters and logs, probe gates, and the
//!   `note_pin_click!` macro.
//! - `locations` — Explorer URL/path conversion, shell-item paths, and the place a view describes
//!   (`anchored_view_context`).
//! - `ui_elements` — UI Automation walks: item under a point/focus and its text boxes.
//! - `shell_views` — Shell side: views a window holds and the file at an item index.
//! - `window_state` — Explorer window counts, foreground/covered state, press routing.
//! - `input` — keyboard/mouse state read once per tick (`GetAsyncKeyState`).
//! - `hover_location` — pointer reading per tick (`PointerTick`) and place comparison
//!   (`HoverLocation`).
//! - `pin_watch` — what a pinned preview watches while waiting for the next picked file.
//! - `selection_events` — listing selection/focus changes via WinEvent hook.
//! - `pin_front` — pinned-tick front/foreground-change tracking for cache drops.
//! - `focus_items` — keyboard-focused item resolution.
//! - `other_manager` — GPU-drawn file managers (Arke, rustyfiles, other GPUI): UI Automation rows,
//!   folder candidates, per-manager switches.
//! - `arke` — Arke integration API (`arke.exe --api -`) for the active pane folder / search
//!   selection.
//! - `desktop` — desktop icon list (`SHELLDLL_DefView`/`SysListView32`) rows and desktop Shell view.
//! - `hook_session` — per-loop session state (`HookSession`), STA COM guard (`ComGuard`), cached
//!   config snapshot (`CachedHookConfig`).
//! - `main_loop` — `run_explorer_hook` tick loop holding the state; drives every part above.
//!
//! ORDER: every part is driven by `main_loop::run_explorer_hook`. `shell_views::item_file_path`
//! branches on `views::Listing::of`: `file_dialog`, `q_dir`, `everything`, `other_manager`, and
//! `desktop` answer before any Shell view position is asked; `shell_views` answers Explorer folder
//! views through their `IFolderView2`. `hook_session::ComGuard` is created before the
//! `ItemResolver` so COM interfaces drop before `CoUninitialize`.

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

// Re-exports: names other modules and tests reach through this module.
#[cfg(test)]
use main_loop::a_hold_back_hide_is_taken;
#[cfg(test)]
use main_loop::a_pin_may_stand;
#[cfg(test)]
use main_loop::a_standing_pin_is_followed;
/// Test-only re-export of `main_loop::answer_what_the_preview_side_asked`: drains
/// `app::seam::take_tray_messages` (pin-button setting flips, pin-click trace line, viewer detached)
/// so UI tests can drive preview-side asks without the hook loop; the production call site is
/// `main_loop::run_explorer_hook`.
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

/// Whether the display layout must be re-read (`probe_trace::current_display_signature`).
///
/// Set by the tray window procedure on `WM_DISPLAYCHANGE`, `WM_DPICHANGED`, and `WM_SETTINGCHANGE`
/// with `SPI_SETWORKAREA` (`src/shell/tray/event_loop.rs`); the hook loop takes and clears it on its
/// next tick (`main_loop::run_explorer_hook`). Starts `true` so the first tick records the baseline
/// (previous signature `None` sets `last_display_signature` without firing a reset).
static DISPLAY_CHANGE_PENDING: AtomicBool = AtomicBool::new(true);

/// Mark the display layout dirty; consumed once by `take_display_change`.
/// XREF: callers in `src/shell/tray/event_loop.rs`.
pub(crate) fn note_display_change() {
    DISPLAY_CHANGE_PENDING.store(true, Ordering::Release);
}

/// CONTRACT: atomically takes and clears `DISPLAY_CHANGE_PENDING` (`AcqRel` swap); returns whether
/// a re-read is due. Single consumer: `main_loop::run_explorer_hook`.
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

/// Whether either Win key is held (`VK_LWIN_CODE`/`VK_RWIN_CODE`), read through
/// `src/shell/explorer_hook/input.rs::is_key_down` (one `GetAsyncKeyState` reader per key).
/// XREF: consumed by `src/shell/key_input.rs::pin_win_chord` and
/// `src/ui/preview_window/window_proc.rs`.
pub(crate) fn a_win_key_is_down() -> bool {
    is_key_down(VK_LWIN_CODE) || is_key_down(VK_RWIN_CODE)
}

/// Whether either Shift key is held (`VK_SHIFT`), same reader as `a_win_key_is_down`.
/// XREF: `src/shell/key_input.rs::pin_win_chord`.
pub(crate) fn the_shift_key_is_down() -> bool {
    is_key_down(VK_SHIFT.0 as i32)
}

// Shared flat namespace: submodules `use super::*` and the globs below expose every part
// unqualified. `note_pin_click` is re-exported explicitly (not left to the `probe_trace::*` glob)
// so the macro defined beside the click trace in `probe_trace` is visible through this module.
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

/// Re-export of `other_manager::a_manager_frame_is_previewed`: whether a GPU-drawn file manager
/// frame (Arke/rustyfiles/other GPUI) has its switch on, classification cached per frame.
/// XREF: asked unqualified by `src/shell/explorer_hook/views.rs::Listing::of` and
/// `src/shell/explorer_hook/ui_elements.rs`.
pub(crate) use other_manager::a_manager_frame_is_previewed;

#[cfg(test)]
mod tests;
