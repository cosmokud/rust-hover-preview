//! Preview window: the preview thread's tick loop and every window, painter and player a hover or a
//! pin uses.
//!
//! One preview thread runs one tick loop (`event_loop::run_preview_window`). Parts are grouped by
//! the question they answer; each family names its entry symbol first.
//!
//! Window, pointer and paint path — entry `paint::compose_media_into_band` (composes one frame
//! into the band it is drawn in):
//!
//! - `window_proc` — preview window procedure and the keys it answers.
//! - `paint` — compose a media into a window's bands; `compose_media_into_band`,
//!   `shrink_the_hidden_preview_window`, `release_painted_surfaces`.
//! - `surfaces` — layered surfaces and DCs a preview is painted onto (`ensure_layered_surface`,
//!   `release_layered_surfaces`).
//! - `pixels` — decoded pixels to painted pixels (header-sniffing decode, HDR tone map, BGRA).
//! - `layout` — where a preview is put.
//! - `dimensions` — size each kind wants and the room it fits; `monitor_dpi_from_point`.
//! - `displays` — display a point is on, work area, DPI (`dpi_at`, `work_area_at`, `DESKTOPS`).
//! - `preview_scale` — scale a preview is drawn at.
//! - `picture_resize` — picture resampler without `image`'s float intermediate.
//! - `loading_paint` — spinner drawn while a file loads.
//! - `image_cache` — decoded stills keyed by path, file version, size and `Settings::pixel_key`
//!   (`ImageCacheKey`).
//! - `animated` — GIF/APNG/WebP/HEIF/JXL frame-stream decoders.
//! - `hover_facts` — what the pointer is over and the measurements a hover has taken.
//! - `hover_session` — hover/preview session state machine.
//! - `pointer` — pointer item box, hold regions, scrollbar drag.
//! - `hover_chrome` — chrome bar / info panel a hovered preview wears (own layered window).
//! - `custom_preview` — custom preview hover drawn by a user-preset program's window.
//! - `text_selection` — selection in a text preview.
//! - `text_caret` — caret and keys in a pinned text page.
//! - `text_find` — find bar over a pinned text page.
//! - `text_find_field` — find query field model (text, caret, selection, edits).
//! - `still_probe` — desktop read of what a pin shows during a relaunch with no own drawing source.
//!
//! Loop, channel and cadence — entry `event_loop::run_preview_window` (registers the preview,
//! bubble, taskbar and menu window classes, installs `tick::PREVIEW_SENDER`, runs the tick loop):
//!
//! - `event_loop` — `run_preview_window` itself.
//! - `requests` — what the rest of the crate asks of this window and the notices a render sends
//!   back (`PreviewMessage` handlers such as `trim_caches`, `hide_preview`).
//! - `tick` — wait durations, watchdogs, `PREVIEW_SENDER`/`PREVIEW_HWND`, `pump_window_messages`.
//! - `message_utils` — small helpers shared by this window and the Explorer hook.
//!
//! A pin's life and state — entry `pin_window::pin_state` (`Mutex<PinState>`: `Down` /
//! `Up(PinUp)` / `Ending(Reason)`; poisoned lock read as no pin):
//!
//! - `pin_window` — pin lifecycle in one locked value plus the window work roads act on.
//! - `pin_model` — `PinnedPreview`: what a pin is.
//! - `pin_lifecycle` — pin install/end lifetime and the window it stands in.
//! - `pin_real_window` — the pin's own top-level window.
//! - `pin_install` — putting a loaded media into a pin.
//! - `pin_swap` — what a pin shows next and what is waited for.
//! - `pin_walk` — folder walk (next/prev, planner).
//! - `pin_navigation` — folder list order a pin's Previous/Next buttons step through.
//! - `pin_playback` — playhead, seek, play/pause, subtitle step, player handover.
//! - `pin_zoom` — wheel zoom view of a pinned picture.
//! - `pin_drag` — carrying a pinned window with the pointer.
//! - `pin_input` — presses on a pinned window (move, drag, caption, transport, volume).
//! - `pin_bubble` — bubble standing beside a collapsed pin.
//! - `pin_detach` — Detach Window road (`detach_the_pinned_window`).
//! - `detach_open` — detached viewer exit latch (`settle`).
//! - `pin_drop` — files dropped onto a pinned window.
//! - `pin_trace` — `RHP_PIN_TRACE` pin road log.
//! - `pin_index` — every frame of a playing picture decoded once at one size.
//! - `pin_scrub` — decoded frames held for a scrub-bar drag.
//! - `pin_playlist` — playlist band under a pinned sound card.
//! - `pin_info` — caption facts after the file name, gathered once at take-up.
//! - `pin_info_panel` — Info Panel persisted in Pin Mode.
//! - `pin_page_thumbnail` — page a pin frames, via a DWM thumbnail of the page's window.
//!
//! Pin chrome, geometry, menus and taskbar — entry `pin_chrome_layout::refresh_pin_chrome` (asks
//! the pointer which chrome strips are called for):
//!
//! - `pin_chrome_layout` — chrome heights/near-misses, level, `refresh_pin_chrome`.
//! - `pin_chrome_strips` — windows the pin's chrome and overlays are carried in.
//! - `pin_geometry` — pin box bounds, edge resize, maximize restore.
//! - `pin_menu` — pin right-click menu state, rows, press (`PinMenuRow::Details` opens
//!   `crate::ui::details_card::show`).
//! - `pin_menu_window` — window the card's menu floats in.
//! - `pin_resize_probe` — `RHP_RESIZE_TRACE` resize-step diagnostics.
//! - `pin_taskbar` — pin's taskbar stand-in window.
//! - `pin_taskbar_buttons` — Previous / Play-Pause / Next in a taskbar button's hover.
//! - `pin_taskbar_mirror` — what a taskbar button's hover shows of the pin itself.
//!
//! Hosts for a player of somebody else's — entry `ffplay_window::host_for_a_hosted_player` (the
//! host recorded against a player's pid):
//!
//! - `pin_film_host` — window a pinned film is drawn in; owns the pin's chrome, DWM thumbnail of
//!   the player's own window.
//! - `hover_film_host` — top-level host a hovered film is drawn in.
//! - `pin_film_thumbnail` — DWM thumbnail road drawing a pin's film from the player's window (the
//!   only road; `DwmRegisterThumbnail` / `DwmUpdateThumbnailProperties`).
//! - `ffplay_window` — FFmpeg player window and process (find, keep out of foreground, key, kill).
//! - `bubble_stream` — frames a bubble shows of a film a foreign player is drawing.
//! - `f3d_player` — installed f3d viewer launch, window wait and frame.
//! - `f3d_load` — f3d loading report read off its pipe.
//! - `film_surface` — `FilmSurface` seam and `FilmHostSession` state machine.
//! - `never_shown` — starting a viewer window never shown (`STARTUPINFO`) and its report pipe.
//! - `player_logs` — pipe and drain thread for a player's own output lines (mpv stdout, ffplay
//!   stderr; see module doc).
//!
//! Loads, probes and playback — entry `load_dispatch::load_media` (answers a file with a loaded
//! frame; engine SVG comes back as kind only):
//!
//! - `load` — one loader per kind of file.
//! - `load_dispatch` — load request/answer/dispatch (`load_media`, `load_media_of_kind`,
//!   `HoverPlacement`).
//! - `engine_render` — external-engine renderers and the route a file takes to one
//!   (`libreoffice_draws`).
//! - `media_types` — shapes a preview arrives in: `PreviewMessage`, `MediaType`, `ImageFrame`,
//!   `VideoGeometry`, `SubtitleStreams`, text/find state.
//! - `media_data` — `MediaData`: the media on screen, its frames, probed film geometry cache.
//! - `video_probe` — FFprobe questions (size, length, subtitle streams, crop);
//!   `forget_video_geometry`.
//! - `video_playback` — starting and stopping a film; wait for its window and first frame.
//! - `video_launch` — FFmpeg player arguments (pure, no process).
//! - `video_hw` — decode switch, film loop, engine resolution, `latch_engines_for_the_preview`.
//! - `video_retire` — retiring a player while its replacement launches.
//! - `mpv_ipc` — telling a running mpv what to do over its JSON IPC.
//! - `mpv_resident` — the one warm mpv kept between hovers.
//! - `subtitle_files` — film subtitle tracks copied out once into small files.
//! - `audio_engine` — a sound's track, loudness, gain, player and clock.
//! - `audio_meter` — sound level bands and beat, mixer peak fallback.
//! - `audio_session` — Windows audio session state and endpoint for a player.
//! - `audio_guard` — ladder for a film begun with a level that plays with no sound.
//! - `playback_trace` — `RHP_PLAYBACK_TRACE` log: launch level/form, player answers, stderr, kill
//!   confirmation.
//!
//! Suite — entry `tests::a_window_of_the_suite` (layered alpha-0 window shown unactivated; asserts
//! the caller holds `tests::the_room_to_itself`):
//!
//! - `tests` and the files under `src/ui/preview_window/tests/`; the repo-root scan
//!   `tests/no_window_reaches_the_desktop.rs` reads these test modules' raw source for visible
//!   creates and activating shows (comments count too).
//!
//! Namespace: this file glob-imports the shared parts at the bottom (`use X::*;`) and re-exports
//! selected items `pub(crate)`; child parts reach siblings through `super::` (most with
//! `use super::*`, some selectively). `event_loop` drives the other parts from that same namespace.

mod animated;
mod audio_engine;
mod audio_guard;
mod audio_meter;
mod audio_session;
mod bubble_stream;
mod custom_preview;
pub(crate) use custom_preview::{hook_dll_present, resolved as custom_preview_resolved_exe};
// Detached viewer exit latch: ends a detached viewer process once its pin closes (see
// `crate::app::detach::the_process_may_go`); process startup modes live in `src/app/detach.rs`.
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
// Still-picture resampling into the preview box without `image`'s float intermediate (see
// `src/ui/preview_window/picture_resize.rs`).
mod picture_resize;
// Files dragged onto a pinned window: what a drop of them is, and the one message it becomes (see
// `src/ui/preview_window/pin_drop.rs`).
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
// Supplies `GetKeyState`/`VK_LBUTTON` to child modules via their `use super::*`:
// `pin_drag::the_left_button_is_down_now` asks this thread's message state only in non-test
// builds; tests substitute `tests::probes::the_button_is_pressed_now` (a test has no desktop hand).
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

// Re-exports: the names the rest of the crate asks for (`crate::ui::preview_window::...`).
pub(crate) use dimensions::monitor_dpi_from_point;
pub(crate) use event_loop::run_preview_window;
pub(crate) use ffplay_window::kill_stray_video_process;
/// Take the hover's chrome bar down from any thread; called by `requests::show_preview` before a
/// new hover so the previous bar does not outlive its preview. Skips while a pin handover owns the
/// strip (`INFO_PANEL_HANDOVER`) and hides asynchronously (`ShowWindowAsync(SW_HIDE)`).
/// XREF: `hover_chrome::hide_from_any_thread`.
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

/// Give back the budgeted caches and held frames for the away flush (`Performance → Memory →
/// Respect Away Timer`): empties the image cache, the pin scrub/index frame caches and the
/// default-app-name table, then calls `release_idle_surfaces` and `clear_idle_caches` (both
/// re-check `nothing_is_on_screen_here` and skip when something is showing).
///
/// Called only by `app::away_flush::flush_the_caches`, once the loop sees nothing on screen; it
/// empties caches rather than trimming to budget (WHY: a cache at its budget still holds memory
/// for a hover nobody is there to make). The three `Others` cache groups live with their owners
/// and are flushed beside this by `app::away_flush::flush_the_caches` -> `others_cache::flush`.
///
/// INVARIANT: nothing on screen is taken: the frame caches cleared here hold second `Arc`
/// references (the window paints from the media's own), so the picture on screen stays alive; app
/// names are re-asked from the Shell lazily.
pub(crate) fn flush_the_memory_caches() {
    clear_image_cache();
    pin_index::forget();
    pin_scrub::forget();
    pin_model::clear_app_names();
    release_idle_surfaces();
    clear_idle_caches();
}

/// Whether nothing of this preview process's is on screen: no pin of this process (`pinned()`),
/// no pin take-up in flight, no deferred preview hide pending, no live custom preview, no WebView
/// page showing, no hosted player (`VIDEO_HWND` and `VIDEO_PID` both 0), and `PREVIEW_HWND` absent
/// or invisible.
///
/// CONTRACT: `release_idle_surfaces`, `clear_idle_caches` and `requests::trim_caches` (from the
/// tray) call this before freeing surfaces/caches, so an idle trim cannot free a surface under a
/// preview, pin, pin menu or pin tooltip still showing (menus/tooltips exist only while a pin is
/// up, already excluded by `pinned()`). The away-flush gate ANDs this with the loop's narrower
/// local `nothing_is_on_screen` (`src/ui/preview_window/event_loop.rs::run_preview_window`).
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

/// Give back the layered-window and GDI surfaces the preview thread keeps between paints once
/// nothing of this app's is on screen; returns false (freeing nothing) unless
/// `nothing_is_on_screen_here` holds, true after freeing.
///
/// CONTRACT: preview-thread only, between ticks (callers: the loop's idle-surface release,
/// `app::away_flush::flush_the_caches`, `requests::trim_caches`); a surface on screen is the
/// pixels a window is drawn from. Every paint makes its surface lazily (see
/// `surfaces::ensure_layered_surface` and the `DibSurface` caches in `paint`, `hover_chrome`,
/// `pin_bubble`), so the next preview reallocates its own rather than finding an empty one.
pub(crate) fn release_idle_surfaces() -> bool {
    if !nothing_is_on_screen_here() {
        return false;
    }

    // GOTCHA: shrink the hidden preview window to a 1x1 layered box first (no-op while a pin is up
    // or the window is visible; see `paint::shrink_the_hidden_preview_window`) so the composition
    // surface the display kept for its old size goes back with the DIBs.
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

/// Give back the unbudgeted caches the preview thread keeps beside the budgeted ones once nothing
/// of this app's is on screen; returns false (freeing nothing) unless `nothing_is_on_screen_here`
/// holds, true after freeing.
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

/// Ask Windows to trim this process's working set; last step of `app::away_flush::flush_the_caches`
/// and of `requests::trim_caches` when `clear_idle_caches` freed something.
pub(crate) fn trim_the_working_set() {
    // SAFETY: `GetCurrentProcess()` is this process's pseudo-handle; `(SIZE_T)-1` for both sizes
    // (`usize::MAX`) tells Windows to trim as many pages as it can from the working set.
    unsafe {
        let _ = SetProcessWorkingSetSize(GetCurrentProcess(), usize::MAX, usize::MAX);
    }
}

// Hold facts shared across the seam, the Explorer hook and the preview loop being two processes
// (XREF: `src/app/seam.rs`): `ENGINE_PAGE_RUNS`/`ENGINE_PAGE_DRAG` (engine HTML page running /
// drag began on it) and `TEXT_PREVIEW_HOLDING`/`WAITING_PREVIEW_HOLDING` (full-mode text preview /
// loading spinner). Re-exported where the loop has always named them.
pub(crate) use crate::app::seam::{
    ENGINE_PAGE_DRAG, ENGINE_PAGE_RUNS, TEXT_PREVIEW_HOLDING, WAITING_PREVIEW_HOLDING,
};
pub(crate) use requests::hide_html_page;
pub(crate) use requests::hide_preview;

/// Test-only alias for `crate::app::seam::pin_button_covers` (`#[cfg(test)]`).
///
/// CONTRACT: true when `point` (screen coordinates) lies in any half-open box published by
/// `publish_pin_button_boxes`: a sound card's controls (`pin_lifecycle::pin_audio_control_rects`)
/// or the caption button strip (`pin_chrome::button_strip`). Only the block whose `PIN_UP` is set
/// answers (`src/app/seam.rs::the_pin_block`), so stale boxes after a pin ends are ignored; the
/// Explorer hook calls the seam function directly on its own thread
/// (`src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::follow`, `press_is_the_pins_chrome`):
/// a press on one of these is the pin's own button, not a pick of the listing underneath.
/// XREF: `src/ui/preview_window/pin_input.rs::pinned_press_on`,
/// `src/ui/preview_window/pin_lifecycle.rs::pin_audio_control_at`,
/// `src/shell/explorer_hook/tests/picks.rs`.
#[cfg(test)]
pub(crate) fn pin_button_covers(point: (i32, i32)) -> bool {
    crate::app::seam::pin_button_covers(point)
}

/// Publish the standing pin's own button boxes for the Explorer hook; called each tick from
/// `event_loop::run_preview_window` (see `pin_button_covers`).
///
/// CONTRACT: writes all `PIN_BUTTONS` slots on every publish (`[None; PIN_BUTTONS]` default, so no
/// stale count): slots `0..CARD_CONTROL_BOXES` are the sound card's controls in screen coordinates
/// (`pin_lifecycle::pin_audio_control_rects`, None unless a sound card shows), slot `PIN_BUTTONS-1`
/// is the caption button strip (`pin_chrome::button_strip` -> caption-local rect offset by the
/// window box), published only when `pin.caption > 0 && pin.chrome.caption &&
/// pin_chrome::caption_fits(...)`.
///
/// WHY boxes: the hook asks about a point and cannot lay this geometry out across the seam; a
/// re-laid answer could disagree with the window procedure's own press. `pin_window::end_pin`
/// clears all slots. GOTCHA: a collapsed pin's window is hidden rather than moved
/// (`pin_bubble::collapse_pin_to`), so the caption strip box stays over the hidden window's old
/// place while `pin.chrome.caption` holds.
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

/// Whether `RHP_PLAYBACK_TRACE` is present (env read once into an atomic by
/// `playback_trace::asked`); asked by `src/app/engine_processes.rs` before formatting a kill line,
/// so a run without the variable pays one atomic load and builds no string.
pub(crate) fn playback_trace_asked() -> bool {
    playback_trace::asked()
}

/// Write one playback-trace line from outside this module: the kill `terminate_verified` in
/// `src/app/engine_processes.rs` makes of a verified process (one of the two kill roads, the other
/// being a held `PlayerProcess` handle; see `playback_trace::a_kill`). Writes only when
/// `playback_trace::asked()`; test builds also record the line via `note_a_line_for_a_test`.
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
// Engine choice re-export: the tray's `Engine → Video Engine` submenu (`set_video_engine` in
// `src/shell/tray/commands/setters.rs` writes `config.video_engine`; machine support is
// `src/config/config/setting_types.rs::VideoEngine::installed`/`installed_in`). The probe cache
// is not dropped by `set_video_engine`: `video_hw::latch_engines_for_the_preview` calls
// `forget_video_geometry` when the latched choice moves, and the subtitles toggle sends
// `PreviewMessage::ForgetVideoGeometry`.
pub(crate) use video_probe::forget_video_geometry;

// Glob imports: shared parts in this namespace (see the module doc); child modules resolve
// sibling items through `super::`.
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
