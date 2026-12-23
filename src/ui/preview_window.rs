//! The preview window: the thread that shows a file, and everything a pin is.
//!
//! **Start in the family the question belongs to.** Each names the one symbol to open first:
//!
//! - **The window and the paint path** - `window_proc`, `paint`, `surfaces`, `pixels`, `layout`,
//!   `dimensions`, `loading_paint`, `image_cache`, `animated`, `preview_scale`, `displays`:
//!   `paint::compose_media_into_band`, a frame put into the band it is drawn in.
//! - **The loop, its channel and its cadence** - `event_loop`, `requests`, `tick`:
//!   `event_loop::run_preview_window`, which registers the classes, holds the channel and dispatches
//!   every message the window is sent.
//! - **A pin's life and what it holds** - `pin_window`, `pin_model`, `pin_lifecycle`,
//!   `pin_real_window`, `pin_install`, `pin_swap`, `pin_walk`, `pin_zoom`, `pin_playback`,
//!   `pin_drag`, `pin_input`, `pin_bubble`, `pin_trace`: `pin_window::pin_state`, the lifecycle in
//!   one value behind one lock.
//! - **A pin's chrome and the box it is laid out in** - `pin_chrome_layout`, `pin_chrome_strips`,
//!   `pin_geometry`, `pin_menu`, `pin_menu_window`, `pin_taskbar`, `pin_taskbar_buttons`,
//!   `pin_taskbar_mirror`, `pin_resize_probe`: `pin_chrome_layout::refresh_pin_chrome`, which asks
//!   the pointer which strips are called for.
//! - **The hosts a player of somebody else's is drawn in** - `pin_film_host`, `hover_film_host`,
//!   `ffplay_window`, `pin_film_thumbnail`, `bubble_stream`:
//!   `ffplay_window::host_for_a_hosted_player`, the host recorded against a player's pid.
//! - **Loads, probes and playback** - `media_types`, `media_data`, `load`, `load_dispatch`,
//!   `engine_render`, `still_probe`, `video_probe`, `video_playback`, `video_launch`, `video_hw`,
//!   `video_retire`, `mpv_ipc`, `mpv_resident`, `subtitle_files`, `audio_engine`, `audio_meter`:
//!   `load_dispatch::load_media`, the one call that answers a file with a frame.
//! - **The suite** - `tests` and the files under `tests/`: `tests::a_window_of_the_suite`, the
//!   layered window a test puts up, at no alpha and shown unactivated.
//!
//! It is one window and one message loop. Everything here exists to answer a question that loop
//! asks, and the parts are split by what each one is asked for:
//!
//! - `requests` - what the rest of the crate asks of this window, and the notices a render sends
//!   back when it has an answer.
//! - `tick` - how long the loop waits, and what it waits on.
//! - `media_types` - the shapes a preview arrives in: a message, a kind of file, a frame, a
//!   subtitle stream.
//! - `media_data` - one media, and the geometry cache the films were probed into.
//! - `hover_facts` - what the pointer is over, and the measurements a hover has had taken.
//! - `preview_scale` - the scale a preview is drawn at.
//! - `dimensions` - how big each kind of file wants to be, and the room it has to fit into.
//! - `pixels` - decoded pixels turned into the pixels a window is painted with.
//! - `image_cache` - decoded pictures kept by the version they came from.
//! - `animated` - the animated decoders, played as a stream of frames.
//! - `load` - one loader per kind of file.
//! - `load_dispatch` - how a load is asked for and dispatched, and the answer it comes back with.
//! - `engine_render` - the renderers a file this app cannot draw itself is asked at.
//! - `loading_paint` - what is drawn while a file is still being read.
//! - `surfaces` - the layered surfaces a preview is painted onto.
//! - `paint` - how a media is composed into a window's bands.
//! - `pointer` - what the pointer's own questions are answered from.
//! - `text_selection` - a selection made in a text preview.
//! - `text_find` - the find bar over a pinned page of text.
//! - `message_utils` - the small helpers this window and the Explorer hook share.
//! - `window_proc` - the window procedure, and the keys it answers.
//! - `layout` - where a preview is put.
//! - `pin_model` - what a pin is.
//! - `pin_playback` - what the pin plays.
//! - `pin_chrome_layout` - the pin's chrome, and the level it is at.
//! - `pin_chrome_strips` - the windows a hosted film's chrome is carried over it in.
//! - `pin_geometry` - the box of a pinned window.
//! - `pin_info` - the facts a pin's caption says after the file's name, and how they are read.
//! - `pin_lifecycle` - a pin's own lifetime, and the window it stands in.
//! - `pin_resize_probe` - the temporary diagnostics a resize step's film and timings are read by.
//! - `pin_film_thumbnail` - the prototype road a pinned film is drawn on by the Shell's own thumbnail
//!   of a window of mpv's, rather than by a child of the pin's host.
//! - `pin_swap` - what a pin should show next, and what is waited for.
//! - `pin_install` - putting a loaded media into a pin.
//! - `pin_walk` - the walk a pin takes through a folder.
//! - `pin_bubble` - the bubble that stands beside a collapsed pin.
//! - `pin_input` - a hand on a pinned window.
//! - `pin_drag` - carrying a pinned window with the pointer.
//! - `pin_drop` - files dragged onto a pinned window, and the one pick a drop becomes.
//! - `video_probe` - what a film is asked of FFprobe.
//! - `subtitle_files` - a film's own subtitle tracks copied out once, into the small files a
//!   hover draws them from.
//! - `ffplay_window` - the window and the process FFmpeg draws a film into.
//! - `video_playback` - starting and stopping a film.
//! - `mpv_ipc` - telling a running mpv what to do, over its own JSON IPC.
//! - `mpv_resident` - the one mpv a hover's film is loaded into, kept warm between hovers.
//! - `video_retire` - handing one film over to the next.
//! - `video_hw` - what a film is decoded on, and how it loops.
//! - `audio_engine` - a sound, its loudness, its player and its clock.
//! - `audio_meter` - the level the sound on screen is being heard at, off the mixer's own meter.
//! - `bubble_stream` - the frames read out of a film a player of somebody else's is drawing.
//! - `event_loop` - `run_preview_window` itself.
//!
//! The parts share one namespace through this module - each reads the others as one set of items
//! rather than naming them through their own - so that moving one question across a boundary is
//! not a change to it. `event_loop` is the exception and is the reason the loop reads the rest
//! through the same namespace rather than through this file: it is the only part that drives the
//! others, and splitting it is not a move that can be made without deciding something.

mod animated;
mod audio_engine;
mod audio_guard;
mod audio_meter;
mod audio_session;
mod bubble_stream;
// A window handed to a process of its own: what that process opens with, and the pin's road out to
// one (see `crate::app::detach`).
mod custom_preview;
pub(crate) use custom_preview::{hook_dll_present, resolved as custom_preview_resolved_exe};
mod detach_open;
mod dimensions;
mod displays;
mod engine_render;
mod event_loop;
mod f3d_load;
mod f3d_player;
mod ffplay_window;
mod film_surface;
mod hover_chrome;
mod hover_facts;
mod hover_film_host;
mod hover_session;
mod image_cache;
mod layout;
mod load;
mod load_dispatch;
mod loading_paint;
mod media_data;
mod media_types;
mod message_utils;
mod mpv_ipc;
mod mpv_resident;
mod never_shown;
mod paint;
mod pin_bubble;
mod pin_chrome_layout;
mod pin_chrome_strips;
mod pin_detach;
mod pin_drag;
// Files dragged onto a pinned window: what a drop of them is, and the one message it becomes (see
// `pin_drop`).
mod picture_resize;
mod pin_drop;
mod pin_film_host;
mod pin_film_thumbnail;
mod pin_geometry;
mod pin_index;
mod pin_info;
mod pin_info_panel;
mod pin_input;
mod pin_install;
mod pin_lifecycle;
mod pin_menu;
mod pin_menu_window;
mod pin_model;
mod pin_page_thumbnail;
mod pin_playback;
mod pin_playlist;
mod pin_real_window;
mod pin_resize_probe;
mod pin_scrub;
mod pin_swap;
mod pin_taskbar;
mod pin_taskbar_buttons;
mod pin_taskbar_mirror;
mod pin_trace;
mod pin_walk;
mod pin_window;
mod pin_zoom;
mod pixels;
mod playback_trace;
mod player_logs;
mod pointer;
mod preview_scale;
mod requests;
mod still_probe;
mod subtitle_files;
mod surfaces;
mod text_caret;
mod text_find;
mod text_find_field;
mod text_selection;
mod tick;
mod video_hw;
mod video_launch;
mod video_playback;
mod video_probe;
mod video_retire;
mod window_proc;

use crate::app::engine_processes;
use crate::config::config::{
    frame_bytes_within_budget, image_decode_limits, read_within_budget, sanitize_animated_fps_max,
    sanitize_general_disk_cache_mb, sanitize_image_cache_mb, sanitize_spinner_delay_ms,
    sanitize_webp_playback_fps, AppConfig, AudioSeek, HoverChromeBar, HoverInfoMode,
    InfoPanelStyle, MarkdownMode, OfficeEngine, PinEndOfFile, PinMinimizeTo, PinOutOfFocus,
    PinScalingMode, PinShortcutsMode, PreviewScale, PreviewType, TextTheme, TransparentBackground,
    VideoEngine, DEFAULT_ANIMATED_FPS_MAX, DEFAULT_ANIMATED_SCALE_PERCENT, DEFAULT_AUDIO_LOOP,
    DEFAULT_AUDIO_SCALE, DEFAULT_AUDIO_SCALE_PERCENT, DEFAULT_AUDIO_SEEK, DEFAULT_BEAT_HZ,
    DEFAULT_DDS_BACKGROUND, DEFAULT_DESIGN_BACKGROUND, DEFAULT_DESIGN_SCALE,
    DEFAULT_DOCUMENT_SCALE, DEFAULT_EBOOK_SCALE, DEFAULT_FONT_BACKGROUND, DEFAULT_FONT_SCALE,
    DEFAULT_GENERAL_DISK_CACHE_MB, DEFAULT_HOVER_CHROME_BAR, DEFAULT_HOVER_CHROME_TRANSPARENCY,
    DEFAULT_HOVER_INFO_MODE, DEFAULT_HTML_BACKGROUND, DEFAULT_IMAGE_BACKGROUND,
    DEFAULT_IMAGE_CACHE_MB, DEFAULT_INFO_PANEL_HORIZONTAL, DEFAULT_INFO_PANEL_POSITION,
    DEFAULT_INFO_PANEL_VERTICAL, DEFAULT_MODEL_SCALE, DEFAULT_NORMALIZE_VIDEO_VOLUME,
    DEFAULT_NORMALIZE_VOLUME, DEFAULT_PIN_ALWAYS_ON_TOP,
    DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW, DEFAULT_PIN_CTRL_RIGHT_CLICK_MENU,
    DEFAULT_PIN_DOUBLE_CLICK_CENTER, DEFAULT_PIN_DOUBLE_CLICK_RESET_SIZE, DEFAULT_PIN_MINIMIZE_TO,
    DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS, DEFAULT_PIN_MODE_AUDIO_END_OF_FILE,
    DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN, DEFAULT_PIN_MODE_AUDIO_SEEK,
    DEFAULT_PIN_MODE_AUDIO_SHUFFLE, DEFAULT_PIN_MODE_VIDEO_END_OF_FILE, DEFAULT_PIN_OUT_OF_FOCUS,
    DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP, DEFAULT_PIN_PAUSE_AUDIO,
    DEFAULT_PIN_PAUSE_VIDEO, DEFAULT_PIN_SCALING_MODE, DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY,
    DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE, DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP,
    DEFAULT_PIN_SHORTCUTS_MODE, DEFAULT_PIN_SHORTCUTS_PRIORITIZE, DEFAULT_PIN_UPDATE_ENABLED,
    DEFAULT_PIN_UPDATE_MOVE_TO_TOP, DEFAULT_PREVIEW_SCALE_PERCENT, DEFAULT_SPINNER_DELAY_MS,
    DEFAULT_TEXT_FONT_SCALE_PERCENT, DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS,
    DEFAULT_VECTOR_BACKGROUND, DEFAULT_VECTOR_SCALE, DEFAULT_VIDEO_HW_ACCEL, DEFAULT_VIDEO_LOOP,
    DEFAULT_VIDEO_SCALE_PERCENT, DEFAULT_VIDEO_SUBTITLES, DEFAULT_WEBP_PLAYBACK_FPS,
    DEFAULT_ZOOM_BACKGROUND, MIN_BEAT_HZ, VIDEO_FFMPEG_ABOVE_PIXELS,
};
use crate::engines::calibre_render;
use crate::engines::cli_office_render;
use crate::engines::imagemagick_render;
use crate::engines::libreoffice_render;
use crate::engines::office_render;
use crate::engines::peazip_render;
use crate::engines::webview_preview;
use crate::formats::audio_formats;
use crate::formats::calibre_formats;
use crate::formats::codecs;
use crate::formats::f3d_render;
use crate::formats::libre_formats;
use crate::formats::magick_formats;
use crate::formats::native_formats;
use crate::formats::office_formats;
use crate::formats::peazip_formats;
use crate::formats::video_formats;
use crate::paths::plain_path;
use crate::readers::aac_stream;
use crate::readers::audio_seek;
use crate::readers::audio_track::{self, Player, Probed};
use crate::readers::comic_preview;
use crate::readers::dds_image;
use crate::readers::eps_image;
use crate::readers::font_preview;
use crate::readers::heif_sequence;
use crate::readers::jxl_image;
use crate::readers::metafile_image;
use crate::readers::office_preview;
use crate::readers::pdf_preview;
use crate::readers::project_image;
use crate::readers::psd_image;
use crate::readers::svg_preview;
use crate::readers::tone_map;
use crate::readers::video_player;
use crate::readers::webp_image;
use crate::readers::wic_image;
mod pin_navigation;
use crate::text::archive_preview::{self, ArchivePreviewOptions};
use crate::text::audio_preview::{self, AudioPreviewOptions, Card, CardChrome, CardControl};
use crate::text::pin_chrome;
use crate::text::text_paint::DibSurface;
use crate::text::text_preview::{self, TextPreviewOptions};
use crate::{CONFIG, RUNNING};
use gif::DecodeOptions;
use image::{AnimationDecoder, GenericImageView};
use once_cell::sync::Lazy;
use std::cell::RefCell;
use std::collections::{HashMap, VecDeque};
use std::fs::File;
use std::io::BufReader;
use std::os::windows::ffi::OsStrExt;
use std::os::windows::io::AsRawHandle;
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::{Child, Output, Stdio};
use std::ptr;
use std::sync::atomic::{
    AtomicBool, AtomicI32, AtomicIsize, AtomicU32, AtomicU64, AtomicUsize, Ordering,
};
use std::sync::mpsc::{channel, Receiver, Sender, TryRecvError};
use std::sync::{Arc, Condvar, Mutex, MutexGuard};
use std::time::{Duration, Instant, SystemTime};
use windows::core::{w, PCWSTR, PWSTR};
use windows::Win32::Foundation::{
    CloseHandle, GlobalFree, COLORREF, HANDLE, HGLOBAL, HWND, LPARAM, LRESULT, POINT, RECT, SIZE,
    WAIT_OBJECT_0, WAIT_TIMEOUT, WPARAM,
};
use windows::Win32::Graphics::Dwm::DwmFlush;
use windows::Win32::Graphics::Gdi::{
    BeginPaint, ClientToScreen, CreateCompatibleDC, CreateDIBSection, DeleteDC, DeleteObject,
    EndPaint, GdiFlush, MonitorFromWindow, SelectObject, AC_SRC_ALPHA, AC_SRC_OVER, BITMAPINFO,
    BITMAPINFOHEADER, BI_RGB, BLENDFUNCTION, DIB_RGB_COLORS, HBITMAP, HDC, HGDIOBJ,
    MONITOR_DEFAULTTONEAREST, PAINTSTRUCT, SRCCOPY,
};
use windows::Win32::System::Com::{CoInitializeEx, CoUninitialize, COINIT_APARTMENTTHREADED};
use windows::Win32::System::DataExchange::{
    CloseClipboard, EmptyClipboard, GetClipboardData, IsClipboardFormatAvailable, OpenClipboard,
    SetClipboardData,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Memory::{GlobalAlloc, GlobalLock, GlobalUnlock, GMEM_MOVEABLE};
use windows::Win32::System::Ole::CF_UNICODETEXT;
#[cfg(test)]
use windows::Win32::System::Threading::ResetEvent;
use windows::Win32::System::Threading::{
    CreateEventW, GetCurrentProcess, GetCurrentProcessId, OpenProcess, QueryFullProcessImageNameW,
    SetEvent, SetProcessWorkingSetSize, TerminateProcess, WaitForSingleObject, PROCESS_NAME_WIN32,
    PROCESS_QUERY_LIMITED_INFORMATION, PROCESS_TERMINATE,
};
use windows::Win32::UI::Input::KeyboardAndMouse::{
    GetAsyncKeyState, GetCapture, GetDoubleClickTime, GetFocus, ReleaseCapture, SetCapture,
    SetFocus, VK_A, VK_BACK, VK_C, VK_CONTROL, VK_DELETE, VK_DOWN, VK_END, VK_ESCAPE, VK_F, VK_F3,
    VK_HOME, VK_LCONTROL, VK_LEFT, VK_LMENU, VK_LSHIFT, VK_MENU, VK_NEXT, VK_PRIOR, VK_RCONTROL,
    VK_RETURN, VK_RIGHT, VK_RMENU, VK_RSHIFT, VK_SHIFT, VK_SPACE, VK_UP, VK_V, VK_X, VK_Y, VK_Z,
};
// **The button asked of this thread's own message state, and only where there is a machine to ask.**
// A test run stands its answer in (see `tests::probes::the_button_is_pressed_now`), so the call
// itself is compiled out rather than made and ignored.
#[cfg(not(test))]
use windows::Win32::UI::Input::KeyboardAndMouse::{GetKeyState, VK_LBUTTON};
use windows::Win32::UI::Shell::Common::ITEMIDLIST;
use windows::Win32::UI::Shell::{
    AssocQueryStringW, DragAcceptFiles, DragFinish, DragQueryFileW, ILCreateFromPathW,
    ILFindLastID, ILFree, SHOpenFolderAndSelectItems, ShellExecuteExW, ASSOCF_NONE, ASSOCSTR,
    ASSOCSTR_FRIENDLYAPPNAME, HDROP, SEE_MASK_ASYNCOK, SEE_MASK_HMONITOR, SHELLEXECUTEINFOW,
    SHELLEXECUTEINFOW_0,
};
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, ChangeWindowMessageFilterEx, CreatePopupMenu, CreateWindowExW, DefWindowProcW,
    DestroyMenu, DispatchMessageW, EnumWindows, FindWindowExW, GetAncestor, GetCaretBlinkTime,
    GetClassNameW, GetCursorPos, GetForegroundWindow, GetSystemMetrics, GetTopWindow, GetWindow,
    GetWindowLongPtrW, GetWindowRect, GetWindowThreadProcessId, IsIconic, IsWindow,
    IsWindowVisible, IsZoomed, LoadCursorW, MoveWindow, MsgWaitForMultipleObjectsEx, PeekMessageW,
    PostMessageW, RegisterClassExW, SetCursor, SetForegroundWindow, SetWindowLongPtrW,
    SetWindowPos, ShowWindow, ShowWindowAsync, TrackPopupMenu, TranslateMessage,
    UpdateLayeredWindow, CS_HREDRAW, CS_VREDRAW, GA_ROOT, GWL_EXSTYLE, GW_HWNDNEXT, GW_HWNDPREV,
    GW_OWNER, HWND_NOTOPMOST, HWND_TOP, HWND_TOPMOST, IDC_ARROW, IDC_SIZEALL, IDC_SIZENESW,
    IDC_SIZENS, IDC_SIZENWSE, IDC_SIZEWE, MF_STRING, MSG, MSGFLT_ALLOW, MWMO_INPUTAVAILABLE,
    PBT_APMRESUMEAUTOMATIC, PBT_APMRESUMESUSPEND, PBT_APMSTANDBY, PBT_APMSUSPEND, PM_REMOVE,
    QS_ALLINPUT, SC_CLOSE, SC_MAXIMIZE, SC_RESTORE, SET_WINDOW_POS_FLAGS, SIZE_RESTORED,
    SM_CXDOUBLECLK, SM_CYDOUBLECLK, SM_XVIRTUALSCREEN, SWP_FRAMECHANGED, SWP_NOACTIVATE,
    SWP_NOMOVE, SWP_NOSIZE, SWP_NOZORDER, SWP_SHOWWINDOW, SW_HIDE, SW_SHOWNOACTIVATE,
    SW_SHOWNORMAL, TPM_LEFTALIGN, TPM_NONOTIFY, TPM_RETURNCMD, TPM_TOPALIGN, ULW_ALPHA, WA_ACTIVE,
    WA_CLICKACTIVE, WA_INACTIVE, WM_ACTIVATE, WM_CHAR, WM_CLOSE, WM_DISPLAYCHANGE, WM_DPICHANGED,
    WM_DROPFILES, WM_KEYDOWN, WM_KEYUP, WM_LBUTTONDOWN, WM_LBUTTONUP, WM_MBUTTONDOWN, WM_MBUTTONUP,
    WM_MOUSEMOVE, WM_MOVE, WM_POWERBROADCAST, WM_RBUTTONDOWN, WM_RBUTTONUP, WM_SETCURSOR, WM_SIZE,
    WM_SYSCOMMAND, WM_SYSKEYDOWN, WM_WINDOWPOSCHANGED, WNDCLASSEXW, WS_EX_LAYERED,
    WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_EX_TOPMOST, WS_EX_TRANSPARENT, WS_POPUP,
};

#[cfg(test)]
use displays::RecordedDisplays;
use displays::{dpi_at, screen_height_at, work_area_at, Displays, DESKTOPS};

use pin_window::{
    ask_pin, end_pin, give_the_keyboard_back, install, note_pin_handed_off, pin_state,
    release_keyboard, return_pin_commands, take_keyboard, take_pin_commands, PinHide, PinWindow,
    Reason, WM_PIN_RELEASE_POINTER,
};
#[cfg(test)]
use pin_window::{
    pin_holds_a_keyboard, stand_pin, stand_pin_walk, take_pin_command, take_pin_for_a_test,
    PinWindowCall, RecordedPinWindow,
};

// What the rest of the crate asks for by name.
pub(crate) use dimensions::monitor_dpi_from_point;
pub(crate) use event_loop::run_preview_window;
pub(crate) use ffplay_window::kill_stray_video_process;
/// Take the hover's chrome bar down from any thread, used by the Explorer hook's
/// `hide_preview` so the bar does not outlive the preview it belongs to.
pub(crate) fn hide_hover_chrome() {
    hover_chrome::hide_from_any_thread();
}

pub(crate) use hover_facts::clear_measured_boxes;
pub(crate) use hover_facts::cursor_preview_hover;
pub(crate) use hover_facts::PreviewCursorHover;
pub(crate) use image_cache::clear_image_cache;
pub(crate) use image_cache::trim_image_cache;
pub(crate) use media_data::clear_video_geometry_cache;
pub(crate) use media_types::PreviewMessage;
pub(crate) use mpv_resident::shut_down_the_resident;
pub(crate) use picture_resize::{
    resize_bgra_pixels, resize_picture_oriented_to_bgra, resize_picture_to_bgra, resize_rgba_image,
};
pub(crate) use pin_chrome_layout::note_the_pointer_near_a_pin;
pub(crate) use pin_drag::publish_pin_media_press;
pub(crate) use pin_lifecycle::band_place;
pub(crate) use pin_lifecycle::pin_always_on_top;
pub(crate) use pin_lifecycle::pin_always_on_top_for;
pub(crate) use pin_lifecycle::pin_holds_the_front;
pub(crate) use pin_lifecycle::PinCommand;
pub(crate) use pin_lifecycle::PinSide;
pub(crate) use pin_model::pin_is_focused;
pub(crate) use pin_walk::PinPlanned;
pub(crate) use pin_walk::PinStep;
#[cfg(test)]
pub(crate) use pixels::rgba_to_bgra;
pub(crate) use pixels::rgba_to_bgra_in_place;
pub(crate) use pointer::note_engine_page_drag;
pub(crate) use pointer::pointer_item_box;
pub(crate) use pointer::pointer_item_holds;
pub(crate) use pointer::preview_pointer_hold;
pub(crate) use pointer::publish_pointer_item_box;
pub(crate) use pointer::AvoidRegion;
pub(crate) use pointer::ScreenRegion;

// The three facts a hold is answered from cross the seam now that the hook and the loop are two
// processes: they are the seam's, re-exported where the loop has always named them.
/// Give back every cache the `Performance → Memory` budgets bound and that is *held* rather than
/// being drawn — which is what the away timer asks for once nobody is at the keyboard to hover
/// anything (see `app::away_flush`).
///
/// It is the whole of the memory half of that flush rather than a trim to a smaller figure: what is
/// being answered is a machine left alone, and a cache trimmed to a budget is still memory held for
/// a hover nobody is there to make. The three caches under `Others` are beside this one rather than
/// in it — they live where their owners do and are emptied by `others_cache::flush`.
///
/// Nothing on screen is taken by it. A window paints from the frames it holds through its media,
/// and every one of these is a *second* reference to a frame rather than the last: the run a pin is
/// drawn from, the frame a still was decoded into and the frame a drag left behind all stay with
/// the picture that is on screen, and what goes is the room the next hover would have found them
/// in. The preview thread's own idle GDI surfaces and unbudgeted caches go with the frames (see
/// `release_idle_surfaces` and `clear_idle_caches`).
pub(crate) fn flush_the_memory_caches() {
    clear_image_cache();
    pin_index::forget();
    pin_scrub::forget();
    pin_model::clear_app_names();
    release_idle_surfaces();
    clear_idle_caches();
}

/// Whether nothing of this preview window — a pin, a hover, a page, a hosted player or a custom
/// preview — is on screen, so what the preview thread keeps between paints may be given back.
///
/// The tick's own `nothing_is_on_screen` is the loop's fuller question; this is the same answer
/// asked where the surfaces and caches are given back, so a `TrimCaches` from the tray cannot
/// take a surface out from under a preview, a pin, a menu or a tooltip that is still showing.
pub(super) fn nothing_is_on_screen_here() -> bool {
    !pinned()
        && !pin_window::pin_take_up_in_flight()
        && !pin_lifecycle::is_deferred_preview_hide_pending()
        && !custom_preview::has_live_preview()
        && webview_preview::showing_path().is_none()
        && VIDEO_HWND.load(Ordering::SeqCst) == 0
        && VIDEO_PID.load(Ordering::SeqCst) == 0
        && {
            let preview = PREVIEW_HWND.load(Ordering::SeqCst);
            preview == 0 || !unsafe { IsWindowVisible(HWND(preview as *mut _)).as_bool() }
        }
}

/// Give back the layered-window and GDI surfaces the preview thread keeps between paints, once
/// nothing of this app's is on screen. Answers whether the preview was idle and they were taken.
///
/// A surface that is on screen is the pixels a window is drawn from, so this is asked only on
/// the preview thread between ticks and only once `nothing_is_on_screen_here` holds. Every paint
/// creates the surface it needs lazily (see `ensure_layered_surface` and the `DibSurface`
/// strips), so the next preview reallocates its own rather than finding an empty one.
pub(crate) fn release_idle_surfaces() -> bool {
    if !nothing_is_on_screen_here() {
        return false;
    }

    // A hidden preview window shrinks to a 1×1 layered box first, so the composition surface
    // the display kept for its last size goes back with the DIBs (see
    // `paint::shrink_the_hidden_preview_window`).
    unsafe { paint::shrink_the_hidden_preview_window() };
    surfaces::release_layered_surfaces();
    paint::release_painted_surfaces();
    crate::text::text_paint::release_measure_surface();
    crate::text::pin_chrome::release_scratch_measure_surface();
    crate::text::pin_chrome::release_caption_surface();
    hover_chrome::release_surface();
    pin_info_panel::release_surface();
    true
}

/// Give back the unbudgeted caches the preview thread keeps beside the budgeted ones, once
/// nothing of this app's is on screen. Answers whether the preview was idle and they were taken.
fn clear_idle_caches() -> bool {
    if !nothing_is_on_screen_here() {
        return false;
    }

    crate::text::text_paint::clear_character_advances();
    crate::text::pin_chrome::clear_clock_widths();
    crate::text::pin_chrome::clear_read_only_pill_widths();
    crate::readers::wic_image::release_factory();
    crate::text::text_preview::clear_document_workspace();
    pin_navigation::clear_folders();
    pin_playlist::clear_playlist();
    true
}

/// Ask Windows to trim this process's working set once the caches it was holding have been given
/// back, which is the away flush's and an idle budget trim's last step (see `app::away_flush`
/// and `trim_caches`).
pub(crate) fn trim_the_working_set() {
    // SAFETY: `GetCurrentProcess` is this process's own pseudo-handle, and asking for both
    // working-set sizes at `usize::MAX` is the documented way to let the system trim the pages
    // it can give back now.
    unsafe {
        let _ = SetProcessWorkingSetSize(GetCurrentProcess(), usize::MAX, usize::MAX);
    }
}

pub(crate) use crate::app::seam::{
    ENGINE_PAGE_DRAG, ENGINE_PAGE_RUNS, TEXT_PREVIEW_HOLDING, WAITING_PREVIEW_HOLDING,
};
pub(crate) use requests::hide_html_page;
pub(crate) use requests::hide_preview;

/// Whether a screen point is on one of a standing pin's own buttons — the caption's, or a sound's
/// card's, which carries its buttons in place of a caption's.
///
/// The hook reads a press on this app's own window as a press on the listing the window stands
/// over — the pin passes a click through to the file behind it — but a press on the caption's
/// Minimize or Close, or on one of the card's own controls, is the pin's own button, and the file
/// drawn under it is not one the user picked (see `PinUpdateWatch::follow`). Asked of the same
/// geometry the window procedure's own press is, so the hook and the button cannot disagree (see
/// `pinned_press_on` and `pin_audio_control_at`).
///
/// A collapsed pin's window is hidden rather than moved, so the answer holds on the tick after a
/// minimize has already taken the window off screen (see `collapse_pin_to`).
///
/// The hook asks the seam's own function by this name now that the two are two processes; this one is
/// the same question asked from inside, where the boxes are published (see `publish_pin_button_boxes`).
#[cfg(test)]
pub(crate) fn pin_button_covers(point: (i32, i32)) -> bool {
    crate::app::seam::pin_button_covers(point)
}

/// Publish the boxes a standing pin's own buttons answer a press in, from the tick that settles the
/// pin's chrome (see `pin_button_covers`).
///
/// **The boxes, because the hook's question is about a point.** The hook is on the other side of the
/// seam and cannot lay this geometry out — it would need the pin's content box, its band rows, its
/// display scale and its display options, and an answer rebuilt from those can disagree with the one
/// the window procedure gives the same press. What crosses instead is what this side has already
/// worked out: the card's controls' boxes and, as one box, the room the caption's buttons take (they
/// sit against the window's right edge, side by side and with no gap between them, so the room they
/// take is a rectangle). Every slot is written on every publish — no box where this pin has no button
/// there — so there is no count to be stale and the hook intersects all of them.
pub(super) fn publish_pin_button_boxes() {
    let mut boxes = [None; crate::app::seam::PIN_BUTTONS];
    let full_mode_offered = full_mode_button_offered();

    if let Some(pinned) = pin_state() {
        if let Some(pin) = pinned.pin() {
            let (width, _) = pin.window_size();
            let (left, top, _, _) = pin.window_box();
            let framed = pin.frame != PinFrame::None;

            for (slot, control) in boxes
                .iter_mut()
                .zip(pin_lifecycle::pin_audio_control_rects(pin))
            {
                *slot = control;
            }

            if pin.caption > 0
                && pin.chrome.caption
                && pin_chrome::caption_fits(width, pin.dpi, framed)
            {
                boxes[crate::app::seam::PIN_BUTTONS - 1] = pin_chrome::button_strip(
                    width,
                    pin.caption,
                    pin.dpi,
                    framed,
                    full_mode_offered,
                )
                .map(|strip| {
                    (
                        left + strip.left,
                        top,
                        left + strip.right,
                        top + strip.bottom,
                    )
                });
            }
        }
    }

    crate::app::seam::publish_pin_buttons(boxes);
}

/// Whether `RHP_PLAYBACK_TRACE` asks for a launch's sound to be written out — asked by the one module
/// outside this one that ends a process, so that a run without the variable pays a read of an atomic
/// and builds no line at all (see `playback_trace`).
pub(crate) fn playback_trace_asked() -> bool {
    playback_trace::asked()
}

/// Write one line of that log from outside this module: the kill `app::engine_processes` makes of a
/// process it verified, which is one of the two roads a player is ended by.
pub(crate) fn note_a_playback_trace_line(line: &str) {
    if playback_trace::asked() {
        playback_trace::write(line);
    }
    #[cfg(test)]
    playback_trace::note_a_line_for_a_test(line.to_string());
}
pub(crate) use engine_render::libreoffice_draws;
pub(crate) use pin_window::take_pin_handed_off;
pub(crate) use requests::a_local_preview_shows;
pub(crate) use requests::is_preview_window;
pub(crate) use requests::note_the_shown_hover;
pub(crate) use requests::notify_magick_ready;
pub(crate) use requests::notify_office_render;
pub(crate) use requests::notify_peazip_ready;
pub(crate) use requests::pin_press_was_not_a_pick;
pub(crate) use requests::pinned;
pub(crate) use requests::pinned_path;
pub(crate) use requests::press_pinned_preview;
pub(crate) use requests::preview_screen_rect;
pub(crate) use requests::preview_window_rect;
pub(crate) use requests::publish_tray_volume;
pub(crate) use requests::refresh_pin;
pub(crate) use requests::refresh_preview;
pub(crate) use requests::refresh_preview_types;
pub(crate) use requests::refresh_render_html;
pub(crate) use requests::request_pin_end;
pub(crate) use requests::request_pin_menu_dismiss;
pub(crate) use requests::show_preview;
pub(crate) use requests::show_preview_keyboard;
pub(crate) use requests::take_pin_menu_pressed;
pub(crate) use requests::take_pin_resumed;
pub(crate) use requests::trim_caches;
pub(crate) use requests::update_pinned_preview;
pub(crate) use subtitle_files::general_folder;
pub(crate) use subtitle_files::keep_extraction_for;
pub(crate) use subtitle_files::trim_now as trim_subtitle_cache;
pub(crate) use tick::wake_preview_loop;
pub(crate) use tick::PREVIEW_SENDER;
// What the tray's `Engine -> Select Engine -> Video` submenu reads: what the choice moving costs
// the probe cache (see `set_video_engine`). Which engines this machine has is
// `VideoEngine::installed`, asked of the setting itself.
pub(crate) use video_probe::forget_video_geometry;

// The parts, in one namespace (see the note above).
use animated::*;
use audio_engine::*;
use dimensions::*;
use engine_render::*;
use ffplay_window::*;
use hover_facts::*;
use hover_session::*;
use image_cache::*;
use layout::*;
use load::*;
use load_dispatch::*;
use loading_paint::*;
use media_data::*;
use media_types::*;
use message_utils::*;
use paint::*;
use pin_bubble::*;
use pin_chrome_layout::*;
use pin_drag::*;
use pin_geometry::*;
use pin_info::*;
use pin_input::*;
use pin_install::*;
use pin_lifecycle::*;
use pin_menu::*;
use pin_menu_window::*;
use pin_model::*;
use pin_playback::*;
use pin_swap::*;
use pin_taskbar::*;
use pin_taskbar_buttons::*;
use pin_taskbar_mirror::*;
use pin_walk::*;
use pin_zoom::*;
use pixels::*;
use pointer::*;
use preview_scale::*;
use requests::*;
use surfaces::*;
use text_selection::*;
use tick::*;
use video_hw::*;
use video_playback::*;
use video_probe::*;
use video_retire::*;
use window_proc::*;

#[cfg(test)]
pub(crate) mod tests;
