//! The film road: a pin's or hover's film is a top-level player window (mpv, ffplay or the f3d
//! viewer) drawn into the host by `DwmRegisterThumbnail`, not parented or embedded.
//!
//! XREF: `ARCHITECTURE.md` section `The film road` (under `Pin mode`); launch flags in
//! `video_launch::mpv_args`.
//!
//! WHY a top-level window: a thumbnail is taken of a window's own composition surface, and a
//! `WS_CHILD` has none (it draws into its parent's). So mpv launches without `--wid`
//! (`video_launch::mpv_args`), and ffplay is no longer `SetParent`ed.
//!
//! INVARIANT (one placement): the source is sized and positioned once, at the film's own picture
//! size (`place_the_source` -> `size_the_source`); every later frame -- resize, maximize, restore,
//! zoom, walk, press, release, settle -- is one `DwmUpdateThumbnailProperties` (destination = host's
//! whole client, crop = picture rect). Per-step resizing reproduced the measured flash: a 19.4 s
//! trace had 326 of 2,821 thumbnail frames whose crop window disagreed with the source's live client,
//! each within 1-2 frames of a re-place -- 1 frame (7 ms) at press with the crop 2.1-2.4x too small,
//! 72-130 frames (145 ms) at release with the crop 2.9-3.3x past the live client (zoom-out with
//! black). GOTCHA: steady state makes no cross-process call, but `settle_the_registration` may post
//! `move_the_source` (`SWP_NOSIZE`; crop would leave the work area) and synchronously read
//! `osd-dimensions` (`the_pictures_area`, bounded by `mpv_ipc::READ_WAIT`, paced and settled) when
//! the client changed or the cached answer is behind it.
//!
//! UNIT/size: the film's own picture size, never the pin's box -- `video-params` `dw`/`dh` (display
//! size, pixel aspect counted; else coded `w`/`h`; `rotate` mod 180 == 90 swaps), or the probe's
//! measurement where the player answers nothing (`the_films_native_size` -> `the_films_own_size`;
//! FFmpeg's player answers nothing). The source is born at the placement size when the probe measured
//! the film (`the_box_a_source_is_born_at`), so nothing is resized under the Shell after its first
//! frame; a pin at/under that size is the Shell's sharp downscale, over it the Shell stretches the
//! whole picture. The old `RHP_THUMBNAIL_SOURCE=box` arm is gone: the adopted pin box is unmeasured
//! and unwanted.
//!
//! UNIT/crop: destination is the host's whole client and the source is the picture cropped to the
//! box's shape (`the_thumbnail_box`, `the_pictures_crop`), so no pillar or letterbox is possible.
//! Measured `client 916x515 ... picture 2595x1460 margins l311t0r311b0`: stretching the whole client
//! (margins included) into the box read as a zoomed-out pin; the old `RHP_THUMBNAIL_PICTURE=client`
//! arm is gone.
//!
//! INVARIANT (one source, one registration): one source per live film and one registration in the
//! host showing it (the hover's while hovered; promoted into the pin's host on take-up). A take-up
//! begins no player and places nothing: `pin_film_host::promote_the_hover_film_host` reuses the same
//! host window, and the pin's box is one re-crop of the same picture. An unpinned hover drops its
//! registration and source through `forget_the_thumbnail_of`.
//!
//! INVARIANT (shape belongs to one film): teardown forgets the shape, adoption of another window
//! resets it, and every frame checks the record still belongs to the drawn source
//! (`forget_the_shape_of_another_film`); the probe answers only for the film the player was begun for
//! (`the_films_own_size` -> `the_film_the_player_plays`). No frame of a new film is cropped by the
//! shape of the one that ended.
//!
//! INVARIANT (composition): destination = the host's whole client, and the host's own erase
//! (`InvalidateRect`) paints that client under it -- what shows instead of desktop before the Shell
//! composes. The film's shape is constant; the crop area is not the placed client: an external resize
//! (Windows rescales mpv's window on a DPI carry; `video_launch::mpv_box_size`) changes the live
//! client. The crop fits the player's reported output area (`osd-dimensions` via `the_pictures_area`;
//! a player that answers nothing, FFmpeg's, uses the live client), not the placed box. Measured
//! failures: a 1920x1080 crop of a 3840x2160 surface (`cli 3840x2160 pic 1920x1080 asked 1920x1080`,
//! top-left quarter read as zoomed in) and a 1280x720 picture in a 2560x1440 window (film in a field
//! of black). After a DPI carry `osd-dimensions` can name the old display for 1-6 ms (6 of 10 carries
//! measured on mpv 0.41.0); `the_pictures_area` re-reads a behind-client answer at most every
//! `PICTURE_AREA_EVERY` (8 ms) until `PICTURE_AREA_SETTLE` (100 ms) from the first answer
//! (`PictureArea::since`), never while `pin_film_host::a_resize_drag_is_live`, and returns a
//! client-sized answer without a read; `a_picture_is_owed_its_answer` keeps the monitor on start
//! cadence while the answer is owed.
//!
//! INVARIANT (geometry calls): only three calls name source geometry -- `size_the_source` (the one
//! placement, reached only through `place_the_source`), `move_the_source` (`SWP_NOSIZE`), and
//! `lower_the_source` (`SWP_NOMOVE | SWP_NOSIZE`, z-order only). A second placement is refused out
//! loud (`source re-placed`) and counted test-only (`SOURCE_REPLACEMENTS`).
//!
//! Placement: the source stands at the pin's corner under the host. It is launched at
//! `OFF_THE_SCREEN` (-32000,-32000; `the_source_launch_origin`) and placed once by the adoption pass
//! (`adopt_the_source` -> `place_the_source`), before any registration draws. `keep_the_crop_on_the_screen`
//! slides it only when the sampled crop would leave the pin monitor's work area, shortest way back on
//! a 64 px grid (`SOURCE_STEP`) so a slow drag at an edge moves it once per 64 px; a source that
//! already fits is untouched (every ordinary centred drag). WHY: the Shell does not keep a thumbnail
//! live for a window the user cannot see (composition surface not composed -> empty thumbnail) -- the
//! dead `offscreen` and `edge` placement knobs traced `source adopted ... 1920x1080+-4440+3880` and
//! `...+3438+1438` with registration succeeding and the pin empty.
//!
//! Upscale: a box larger than the picture on either axis returns the picture whole
//! (`the_crop_filling`), and the Shell stretches it into the box -- cropping an already-magnified
//! picture only discards pixels. No trace field prints `clamped`; `ThumbnailBox::clamped` is read by
//! tests only.
//!
//! XREF size vs output: `the_players_picture_size` reads `video-params` `dw`/`dh` (measured
//! `1920x1080` whatever box the source is in); `osd-dimensions` is the player's configured *output*
//! plus letterbox -- mpv 0.41.0 answers a 1920x1080 film in a 640x300 window with
//! `{"w":640,"h":300,"par":1.000000,"aspect":2.133333,"mt":0,"mb":0,"ml":53,"mr":54}`.
//! Adoption asks `NATIVE_SIZE_ASKS` (4) reads, sleeping `NATIVE_SIZE_WAIT` (3 ms) only while
//! `mpv_ipc::answers_properties`; an unsized film is placed by
//! `place_the_source_when_the_player_answers` (`LATE_NATIVE_EVERY` 64 ms, `LATE_NATIVE_WAIT` 1 s, then
//! `NativeSize::Unobtainable` placed once at `the_largest_source_box`).
//!
//! GOTCHA (visibility): never hide the source while its host stays up, and never resize it after the
//! one placement. Hidden, the Shell stops drawing it: the thumbnail goes black 18-71 ms after
//! `SW_HIDE` and stays black until something draws over it (measured on glass, five seeks, gaps of
//! 415, 500, 520, 555 and 700 ms; `still_probe`, `ARCHITECTURE.md` seek-road table). The old claim
//! that a hidden window's thumbnail freezes at its last frame is false and cost four cover roads; a
//! DWM thumbnail cannot outlive its source's drawing, so a relaunch cover is an app-painted picture
//! (`stand_the_outgoing_picture_from_its_dc`). The source is shown/hidden with its host only
//! (`set_the_source_visible`; callers `pin_film_host::set_the_pin_film_host_visible`,
//! `pin_film_host::take_down_the_pin_film_host`).
//!
//! Invisible road: `RHP_THUMBNAIL_INVISIBLE` (on unless exactly `0`) makes the source wear
//! `WS_EX_LAYERED` + `SetLayeredWindowAttributes(..., INVISIBLE_ALPHA = 1, LWA_ALPHA)`
//! (`source_ex_style`, `make_the_source_invisible`), so the compositor still draws it for the Shell
//! to thumbnail while nothing reaches the screen; this is what lets it stand at the film's own size
//! rather than the pin's. `=0` is the visible covered window (covered only where the pin is bigger
//! than the film). Put on in the adoption pass and re-asserted by the style monitor if a VO reinit
//! strips it (`keep_the_source_invisible`).
//!
//! WHY the bet: the Shell's thumbnail of a layered window is the window's own content at full opacity.
//! Two ways to lose, told apart by whether the player survives a black pin: player alive = Shell
//! sampled the blended 1/255 result; player gone = the presenter cannot target a layered window.
//! Never hide the window to fake invisibility: a hidden source would answer that question with
//! itself.
//!
//! Flip knob: `RHP_THUMBNAIL_FLIP=1` passes `--d3d11-flip=yes` to a hosted mpv launch on this road
//! only (`video_playback::start_mpv_video_playback` -> `video_launch::mpv_args`; the resident passes
//! `false`), so the compositor scales the buffer to the client by construction instead of relying on
//! mpv catching `WM_SIZE`. A layered source cannot have a flip-model swapchain:
//! `video_launch::the_thumbnail_swapchain_flip` returns `asked && !invisible`, and the launch traces
//! the knob as read-and-overruled.
//!
//! shortcut: on `RHP_THUMBNAIL_INVISIBLE=0`, a pin carried across the screen leaves its film behind
//! and a pin smaller than its film has the film standing around it; that road is only the
//! invisibility A/B. Upgrade by clipping the source in a window of this app's, not by following the
//! pin with a window of mpv's.

use std::sync::atomic::{AtomicIsize, AtomicU32, Ordering};
use std::sync::Mutex;
use std::time::{Duration, Instant};

use windows::Win32::Foundation::{COLORREF, HWND, POINT, RECT};
use windows::Win32::Graphics::Dwm::{
    DwmFlush, DwmRegisterThumbnail, DwmUnregisterThumbnail, DwmUpdateThumbnailProperties,
    DWM_THUMBNAIL_PROPERTIES, DWM_TNP_RECTDESTINATION, DWM_TNP_RECTSOURCE,
    DWM_TNP_SOURCECLIENTAREAONLY, DWM_TNP_VISIBLE,
};
use windows::Win32::Graphics::Gdi::{
    BitBlt, ClientToScreen, GetDC, GetPixel, InvalidateRect, ReleaseDC, UpdateWindow, CLR_INVALID,
};
use windows::Win32::UI::WindowsAndMessaging::{
    GetClientRect, GetLayeredWindowAttributes, GetSystemMetrics, GetWindowLongPtrW, GetWindowRect,
    IsWindow, IsWindowVisible, SetLayeredWindowAttributes, SetWindowLongPtrW, SetWindowPos,
    ShowWindowAsync, GWL_EXSTYLE, HWND_BOTTOM, LAYERED_WINDOW_ATTRIBUTES_FLAGS, LWA_ALPHA,
    SM_CXMAXTRACK, SM_CYMAXTRACK, SWP_ASYNCWINDOWPOS, SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE,
    SWP_NOZORDER, SW_HIDE, SW_SHOWNOACTIVATE, WS_EX_APPWINDOW, WS_EX_LAYERED, WS_EX_NOACTIVATE,
    WS_EX_TOOLWINDOW, WS_EX_TOPMOST, WS_EX_TRANSPARENT,
};
// Only the non-test binary asks a window who owns it; the test suite runs in one process (see
// `the_source_is_up`).
#[cfg(not(test))]
use windows::Win32::UI::WindowsAndMessaging::GetWindowThreadProcessId;

use super::pin_trace::note_pin_trace;
use super::*;

// WHY no `RHP_THUMBNAIL_SOURCE` knob: it named `native` (one placement at the film's own picture
// size) or `box` (one placement at the adopted pin box, which nothing measures or wants). The film's
// own size is the only placement size (see `the_one_placement`).

/// Prototype env knob `RHP_THUMBNAIL_INVISIBLE`, not a config setting: on unless the value is
/// exactly `0` (`source_is_invisible_from`; absent, empty, non-UTF-8 or any other value reads as
/// on). On: source wears `WS_EX_LAYERED` at `INVISIBLE_ALPHA`, so the compositor still draws it while
/// nothing reaches the screen, letting it stand at the film's own size rather than the pin's (see
/// module note). Off: visible covered window, covered only where the pin is larger than the film.
/// Traces: `video_playback::start_mpv_video_playback` (`thumbnail source launched ... invisible ...`)
/// and `make_the_source_invisible` (`source invisible ...`).
const INVISIBLE_VARIABLE: &str = "RHP_THUMBNAIL_INVISIBLE";
/// Alpha the invisible source is drawn at (`UNIT: 8-bit alpha 1..=255`): 1, the lowest step that is
/// still composited rather than absent (0 would stop the Shell drawing it; see module note).
const INVISIBLE_ALPHA: u8 = 1;

// WHY no `RHP_THUMBNAIL_PICTURE` knob: it named `picture` (film cropped to the box shape) or `client`
// (whole source client, margins stretched into the box -- the pillar of black the module note
// measures). The picture is the only thing a thumbnail of the source shows (see `the_thumbnail_box`).

/// Whether this machine asked the road to make its source invisible (see `INVISIBLE_VARIABLE`).
/// `#[cfg(test)]` reads thread-local `INVISIBLE_STAND_IN` (default `true`, set by
/// `stand_the_invisible_road_in`); otherwise `source_is_invisible_from(env RHP_THUMBNAIL_INVISIBLE)`.
/// Callers: `make_the_source_invisible`, `keep_the_source_invisible`,
/// `the_picture_is_composed_in`, `video_playback::start_mpv_video_playback` (flip overrule + trace).
pub(super) fn the_source_is_invisible() -> bool {
    #[cfg(test)]
    {
        INVISIBLE_STAND_IN.with(|held| held.get())
    }
    #[cfg(not(test))]
    {
        source_is_invisible_from(std::env::var_os(INVISIBLE_VARIABLE).as_deref())
    }
}

/// Knob parser: on for everything except exactly `Some("0")` (absent, empty, non-UTF-8 or other
/// values read as on).
fn source_is_invisible_from(value: Option<&std::ffi::OsStr>) -> bool {
    value.and_then(|value| value.to_str()) != Some("0")
}

/// Test-only: set this thread's stand-in for `the_source_is_invisible` (`INVISIBLE_STAND_IN`,
/// default `true`). Not reset between tests on the same thread.
#[cfg(test)]
pub(super) fn stand_the_invisible_road_in(invisible: bool) {
    INVISIBLE_STAND_IN.with(|held| held.set(invisible));
}

#[cfg(test)]
thread_local! {
    static INVISIBLE_STAND_IN: std::cell::Cell<bool> = const { std::cell::Cell::new(true) };
}

/// Extended style this road puts on a player's own window (`make_the_source_invisible`,
/// `keep_the_source_invisible`; the style half of `adopt_the_source`).
///
/// Sets `WS_EX_TOOLWINDOW` (off taskbar/Alt+Tab), `WS_EX_NOACTIVATE` (never steals the keyboard from
/// the file being renamed), `WS_EX_TRANSPARENT` (presses fall through), and `WS_EX_LAYERED` only
/// while `invisible`. Clears `WS_EX_APPWINDOW` and `WS_EX_TOPMOST`: the source stands behind its
/// host; mpv gets `--ontop` only when not behind a host (`video_launch::mpv_args`'s `ontop =
/// !behind_the_host`, `video_playback::start_mpv_video_playback`).
fn source_ex_style(current: isize, invisible: bool) -> isize {
    let style = (current & !(WS_EX_APPWINDOW.0 as isize) & !(WS_EX_TOPMOST.0 as isize))
        | WS_EX_TOOLWINDOW.0 as isize
        | WS_EX_NOACTIVATE.0 as isize
        | WS_EX_TRANSPARENT.0 as isize;
    if invisible {
        style | WS_EX_LAYERED.0 as isize
    } else {
        style & !(WS_EX_LAYERED.0 as isize)
    }
}

/// Reads of the film's own picture size tried in the adoption pass (`the_films_native_size`): up to
/// this many `the_players_picture_size` reads; when all miss, the road falls back to the probe
/// (`the_films_own_size`) and, if still unsized, hands the wait to
/// `place_the_source_when_the_player_answers`.
const NATIVE_SIZE_ASKS: u8 = 4;
/// UNIT: 3 ms. Sleep between two of the `NATIVE_SIZE_ASKS` reads in `the_films_native_size`, only
/// while `mpv_ipc::answers_properties(pid)` (a pipe exists). The only sleep in non-test code; runs on
/// the adoption pass only (`adopt_the_source`, before the `THUMBNAIL` lock), never per frame/drag.
const NATIVE_SIZE_WAIT: Duration = Duration::from_millis(3);

/// UNIT: 1 s from `LatePlacement.since` (adoption). Bound on asking a player that had no size at
/// adoption: at/after it `a_late_placement_is_due` authorises the final ask, and if that still
/// answers nothing, `place_the_source_when_the_player_answers` places once with
/// `NativeSize::Unobtainable` at `the_largest_source_box` rather than guessing the player's own box.
const LATE_NATIVE_WAIT: Duration = Duration::from_secs(1);
/// UNIT: 64 ms. Pacing between late size asks before `LATE_NATIVE_WAIT` (`a_late_placement_is_due`,
/// measured from `LatePlacement.asked`), so a monitor passing every few ms does not read the pipe on
/// every pass.
const LATE_NATIVE_EVERY: Duration = Duration::from_millis(64);

/// UNIT: 64 ms. Pace of the `the_source_drew` pixel sample (`PendingSource.sampled`): one DC + five
/// `GetPixel` probes (`the_source_has_lit_pixels`), only while `a_models_loading` says `Unreported`
/// (pipe-less player or silent/unreported viewer); driven by the swap/host-show pass, never per frame
/// (see `the_source_drew`). Same pace as `LATE_NATIVE_EVERY` because it is the same kind of wait.
const SOURCE_DREW_EVERY: Duration = Duration::from_millis(64);

/// UNIT: 100 ms (three 30 Hz / six 60 Hz frames). Grace a model viewer's `100%` marker is given
/// before its scene counts as drawn: `a_models_loading` returns `Loaded` only once this has elapsed
/// from both the marker (`ModelLoad.loaded`) and the source's placement (`PendingSource.since`),
/// leaving the renderer a frame to put the scene in.
const MODEL_LOAD_GRACE: Duration = Duration::from_millis(100);

/// UNIT: 1500 ms from `ModelLoad.begun`. Cap for a viewer that has reported nothing (`!reported`),
/// after which `a_models_loading` returns `Unreported` and pixels are asked instead. f3d 4.0.1's
/// first loading line is measured at 150-200 ms from a cold start (about eight times the slowest
/// seen): a silent build falls back to pixels rather than never showing, and a reporting viewer is
/// judged by `MODEL_LOAD_CAP` instead.
const MODEL_REPORT_WAIT: Duration = Duration::from_millis(1500);

/// UNIT: 8 s from `ModelLoad.begun`. Cap for a viewer that is reporting (`reported == true`) but never
/// reaches its `100%` marker -- e.g. a warning or failed-load line on the same stream with no
/// progress after it -- after which `a_models_loading` returns `Unreported` and pixels are asked
/// instead (see `a_models_loading`).
///
/// INVARIANT: must stay < `video_playback::VIDEO_START_WAIT_SECS` (10 s; asserted in tests):
/// `hand_the_picture_over` swaps anyway at that bound, so a cap at/past it would never answer and
/// the pixel fallback would never run. It is past every load this road can argue for (the viewer's
/// own `100%` is 150-200 ms out on a small model) while leaving ~2 s of the bound to sample pixels.
const MODEL_LOAD_CAP: Duration = Duration::from_secs(8);

/// Test stand-in for whether a pipe-less source has drawn (`the_source_sample`): `Some(true)` /
/// `Some(false)` short-circuit `the_source_has_lit_pixels`, `None` reads the real pixels. Default
/// `Some(true)`: swap tests are about the swap, and sampled-road tests call `stand_the_drawn_probe_in`
/// with their own answer.
#[cfg(test)]
static DREW_STAND_IN: Mutex<Option<bool>> = Mutex::new(Some(true));

/// Test-only: set `DREW_STAND_IN` to `answer` and clear `PendingSource.sampled` so the next pass
/// takes the stood-in answer without waiting out `SOURCE_DREW_EVERY`.
#[cfg(test)]
pub(super) fn stand_the_drawn_probe_in(answer: Option<bool>) {
    if let Ok(mut held) = DREW_STAND_IN.lock() {
        *held = answer;
    }
    // WHY reset `sampled`: the pace is a cost paid on the machine's own sample; a test changing the
    // answer must not wait it out -- the new answer is the next sample the pass would have taken.
    if let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() {
        if let Some(waiting) = adoption.pending_source.as_mut() {
            waiting.sampled = None;
        }
    }
}

/// Test-only: override the matching `pending_source`'s `since` (the `VIDEO_START_WAIT_SECS` bound
/// clock) to `since`, or `Instant::now()` for `None`; no-op when no pending record exists. Lets a
/// test reach the bound (`hand_the_picture_over`) without waiting out `VIDEO_START_WAIT_SECS`.
#[cfg(test)]
pub(super) fn stand_the_pending_source_since(since: Option<Instant>) {
    if let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() {
        if let Some(waiting) = adoption.pending_source.as_mut() {
            waiting.since = since.unwrap_or_else(Instant::now);
        }
    }
}

/// Launch origin for a hosted source: off every display, so the window its player makes is on no
/// display until this app's one placement moves it.
///
/// WHY a place, not a style: FFmpeg's player shows its own window as soon as it has configured its
/// output (measured 250-340 ms into a launch, at the film's own size, whatever the launch asked for).
/// `STARTUPINFO` `SW_HIDE` is ignored by SDL, and `WS_EX_LAYERED` alpha 1 asked before a window is
/// first shown is taken and reads back as nothing (full opacity; `make_the_source_invisible`'s
/// frame-change-and-ask-again is the other half of that fact). Launched at `OFF_THE_SCREEN`, the
/// window is on no display's screen until `adopt_the_source` -> `place_the_source` ->
/// `size_the_source` posts the one placement (size + position), before any registration draws; draw
/// readiness gates the swap and host show separately (`hand_the_picture_over`,
/// `the_picture_is_composed_in`).
///
/// INVARIANT: parking touches position only. Size is chosen at launch
/// (`the_box_a_source_is_born_at`: probe-measured placement size when known, else the drawn box) and
/// then fixed by the one placement; a film drawn smaller than its picture is pixelated.
///
/// GOTCHA: mpv adds its own work-area origin to the geometry it is given (`options/m_option.c`'s
/// `m_geometry_apply`, `video/out/win_state.c`), (0, 0) unless the taskbar is docked on the primary's
/// left/top edge; at -32000 that offset is immaterial, so the work area is not consulted.
///
/// `at` (the film's target corner, passed by `video_playback`) is ignored: every caller gets the same
/// parked origin. Kept in the signature so call sites still state where the film belongs.
const OFF_THE_SCREEN: i32 = -32000;
pub(super) fn the_source_launch_origin(_at: (i32, i32)) -> (i32, i32) {
    (OFF_THE_SCREEN, OFF_THE_SCREEN)
}

/// Adopted source window handle (0 = none). Atomic/lock-free for the tick's frequent checks
/// (`the_source_is_up`, `the_source_window`); paired with `SOURCE_PROCESS`.
static SOURCE: AtomicIsize = AtomicIsize::new(0);
/// Process owning `SOURCE`. Guards against a reused HWND (`the_source_is_up` checks the owner outside
/// tests) and tells this source from a predecessor with the same handle (`note_the_source`).
static SOURCE_PROCESS: AtomicU32 = AtomicU32::new(0);
/// Lock-free mirror of `Thumbnail.host`; read only by `forget_the_thumbnail_of` to match a dying
/// host. Written by `settle_the_registration`; cleared (0) on register/update failure, teardown,
/// still-cover release, and adoption with no standing picture; a refused swap restores `old.host`
/// (`hand_the_picture_over`).
static REGISTERED_HOST: AtomicIsize = AtomicIsize::new(0);

/// The one thumbnail record (`Thumbnail`), guarded by this mutex.
///
/// ORDER: lock order is `THUMBNAIL` -> (`THUMBNAIL_ADOPTION`, `THUMBNAIL_TRACKING`), never reverse.
/// The style monitor thread holds `THUMBNAIL` across `settle_the_registration` (host-window calls),
/// so tick readers use `try_lock` (`the_source_is_standing_try`, `the_picture_is_composed_in`).
static THUMBNAIL: Mutex<Thumbnail> = Mutex::new(Thumbnail::NOTHING);

/// Test seam (`#[cfg(test)]` increment in `place_the_source`): placements made since clear; a take-up
/// re-crops the one picture, it does not place again.
#[cfg(test)]
static SOURCE_PLACEMENTS: AtomicU32 = AtomicU32::new(0);
/// Test seam: second placements refused (`source re-placed` in `place_the_source`) since clear --
/// proves no path reaches a second placement silently.
#[cfg(test)]
static SOURCE_REPLACEMENTS: AtomicU32 = AtomicU32::new(0);

/// Test seam: `DwmRegisterThumbnail` attempts since clear (`settle_the_registration`, counted before
/// the call, so a refused attempt counts too). A replacement source is a second registration, never a
/// second thumbnail over the first.
#[cfg(test)]
static REGISTRATIONS: AtomicU32 = AtomicU32::new(0);

/// Test seam: nonzero `let_the_registration_go` calls since clear (incremented after the Shell call,
/// even if it failed). A handover releases the old registration only after the new one exists
/// (`hand_the_picture_over`).
#[cfg(test)]
static UNREGISTRATIONS: AtomicU32 = AtomicU32::new(0);

/// Test-only: `Some(THUMBNAIL.host)` while the record names a host (`settle_the_registration` sets it
/// even when registration fails), `None` on zero or poison. A promoted hover host keeps the same HWND
/// (`pin_film_host::promote_the_hover_film_host`).
#[cfg(test)]
pub(super) fn the_registration_host() -> Option<isize> {
    THUMBNAIL
        .lock()
        .ok()
        .and_then(|held| (held.host != 0).then_some(held.host))
}

/// Test-only: count of placements made since clear (`SOURCE_PLACEMENTS`; see `place_the_source`).
#[cfg(test)]
pub(super) fn the_source_placements() -> u32 {
    SOURCE_PLACEMENTS.load(Ordering::SeqCst)
}

/// Test-only: count of refused second placements since clear (`SOURCE_REPLACEMENTS`; see
/// `place_the_source`).
#[cfg(test)]
pub(super) fn the_source_replacements() -> u32 {
    SOURCE_REPLACEMENTS.load(Ordering::SeqCst)
}

/// Test-only: count of registration attempts since clear (`REGISTRATIONS`; see
/// `settle_the_registration`).
#[cfg(test)]
pub(super) fn the_registrations() -> u32 {
    REGISTRATIONS.load(Ordering::SeqCst)
}

/// Test-only: zero `REGISTRATIONS`.
#[cfg(test)]
pub(super) fn clear_the_registrations() {
    REGISTRATIONS.store(0, Ordering::SeqCst);
}

/// Test-only: zero both `SOURCE_PLACEMENTS` and `SOURCE_REPLACEMENTS`.
#[cfg(test)]
pub(super) fn clear_the_source_placements() {
    SOURCE_PLACEMENTS.store(0, Ordering::SeqCst);
    SOURCE_REPLACEMENTS.store(0, Ordering::SeqCst);
}

/// Test-only: count of nonzero releases since clear (`UNREGISTRATIONS`; see
/// `let_the_registration_go`).
#[cfg(test)]
pub(super) fn the_unregistrations() -> u32 {
    UNREGISTRATIONS.load(Ordering::SeqCst)
}

/// Test-only: zero `UNREGISTRATIONS`.
#[cfg(test)]
pub(super) fn clear_the_unregistrations() {
    UNREGISTRATIONS.store(0, Ordering::SeqCst);
}

/// Test-only: `SOURCE != 0 && THUMBNAIL.registration != 0 && THUMBNAIL.registered == SOURCE` --
/// whether the standing registration draws the currently adopted source (`the_registration_draws`
/// without `the_source_is_up`; `false` on poison).
#[cfg(test)]
pub(super) fn the_standing_source_is_the_current_one() -> bool {
    let number = SOURCE.load(Ordering::SeqCst);
    THUMBNAIL
        .lock()
        .ok()
        .is_some_and(|held| held.registration != 0 && held.registered == number && number != 0)
}

/// Test-only: `THUMBNAIL_ADOPTION.pending_source.is_some()` -- any pending wait, a first source's
/// included (every adoption arms one, `note_the_source`).
#[cfg(test)]
pub(super) fn a_source_is_waiting_to_take_the_picture() -> bool {
    THUMBNAIL_ADOPTION
        .lock()
        .ok()
        .is_some_and(|adoption| adoption.pending_source.is_some())
}

/// Test-only: `THUMBNAIL.source.map(|shape| shape.client)` -- the client the one placement asked for,
/// also the crop fallback when `GetClientRect(source)` fails (`settle_the_registration`). Not the
/// crop itself: the crop is fitted to the live/reported area (`the_pictures_area`).
/// `note_the_seek_picture` reads the same `held.source.client` as `asked`.
#[cfg(test)]
pub(super) fn the_cropped_client() -> Option<(i32, i32)> {
    THUMBNAIL
        .lock()
        .ok()
        .and_then(|held| held.source)
        .map(|shape| shape.client)
}

/// `(x, y, width, height)` in screen pixels as a placement (`the_one_placement`) and its traces carry
/// it.
type SourceBox = (i32, i32, i32, i32);

/// What a placed source shows: the window/player it was placed for, the client the placement asked
/// for, and the film's own aspect fitted into it (`the_one_placement`, `the_thumbnail_box`).
/// INVARIANT: one shape per film; dropped when the drawn window changes
/// (`forget_the_shape_of_another_film`).
#[derive(Clone, Copy, PartialEq, Debug)]
struct SourceShape {
    /// The window and the player the shape was placed for, checked together by `belongs_to` on every
    /// frame (`forget_the_shape_of_another_film`), so no film is cropped by the shape of the one that
    /// ended.
    source: isize,
    /// Process of `source`; a reused HWND from another process is not this shape's film.
    process: u32,
    /// `(width, height)` the one placement asked for. Never asked for again: this module does not
    /// resize the source after placement, so an external resize (Windows DPI-changing a player) is
    /// cropped where it now stands (`settle_the_registration`). Fallback client for the crop when
    /// `GetClientRect(source)` fails (`the_source_client`).
    client: (i32, i32),
    /// Film shape `width / height` from the film's own size (`NativeSize::aspect`); `None` when the
    /// size was unobtainable, which crops the whole client into the whole box (`the_thumbnail_box`).
    aspect: Option<f64>,
}

impl SourceShape {
    /// Whether this shape was placed for `source` and `process`: both must match.
    fn belongs_to(self, source: HWND, process: u32) -> bool {
        self.source == source.0 as isize && self.process == process
    }
}

/// The film's own size when a placement is asked for, and which road supplied it.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum NativeSize {
    /// Picture's own size read at adoption (`the_films_native_size`, or `f3d_player::the_box_of_a_model`).
    Known((i32, i32)),
    /// Size answered by `place_the_source_when_the_player_answers` after adoption gave up waiting; the
    /// same one placement, made late.
    Late((i32, i32)),
    /// No size yet: `place_the_source` returns `None` and waits rather than guessing a box that would
    /// have to be corrected later; the late wait places it.
    NotYet,
    /// Neither player nor probe answers by `LATE_NATIVE_WAIT`: placed once at
    /// `the_largest_source_box` with aspect `None` (whole client into box), and never asked again.
    Unobtainable,
}

impl NativeSize {
    /// Placement size asked for: `Known`/`Late` -> picture size; `Unobtainable` -> `fallback`;
    /// `NotYet` -> `None` (still waiting).
    fn box_size(self, fallback: (i32, i32)) -> Option<(i32, i32)> {
        match self {
            NativeSize::Known(size) | NativeSize::Late(size) => Some(size),
            NativeSize::Unobtainable => Some(fallback),
            NativeSize::NotYet => None,
        }
    }

    /// `Some(width / height)` (`height.max(1)`) for picture sizes, `None` for `Unobtainable` (a guessed
    /// box, not a shape) and `NotYet`.
    fn aspect(self) -> Option<f64> {
        match self {
            NativeSize::Known((width, height)) | NativeSize::Late((width, height)) => {
                Some(width as f64 / height.max(1) as f64)
            }
            NativeSize::NotYet | NativeSize::Unobtainable => None,
        }
    }
}

/// One thumbnail record (guard: `THUMBNAIL`): host, registration handle, drawn window/player, last
/// applied pair, and the placed shape.
#[derive(Clone, Copy)]
struct Thumbnail {
    /// Host the record was last settled for (`settle_the_registration`); nonzero even if the
    /// registration was refused. `REGISTERED_HOST` mirrors it; reset by `let_the_picture_go`.
    host: isize,
    /// `DwmRegisterThumbnail` handle; 0 while none stands.
    registration: isize,
    /// Window the registration draws. Not always the current `SOURCE`: a source adopted to take the
    /// picture over draws nothing until it is ready, and the previous picture keeps drawing until
    /// `hand_the_picture_over`.
    registered: isize,
    /// Player whose window `registered` is. Kept beside the window rather than read from `source`,
    /// because a source can be registered before its placement (unsized, or a pending swap's shape), so
    /// `held.source` may be absent or the old film's.
    registered_process: u32,
    /// Last pair handed to `DwmUpdateThumbnailProperties` (`the_thumbnail_box`: destination = host's
    /// whole client, crop in source-client coordinates, fitted area); `None` until a pair is applied.
    /// `the_registration_wants` re-points whenever `shown != Some(wanted)`.
    shown: Option<ThumbnailBox>,
    /// Shape the registered source shows: `None` until its one placement, then constant until a
    /// different film's drawn window drops it (`forget_the_shape_of_another_film`).
    source: Option<SourceShape>,
}

impl Thumbnail {
    const NOTHING: Self = Self {
        host: 0,
        registration: 0,
        registered: 0,
        registered_process: 0,
        shown: None,
        source: None,
    };
}

/// Wait state for a source adopted without its own size (`arm_the_late_placement`): the size asks it
/// still owes the player (`place_the_source_when_the_player_answers`).
#[derive(Clone, Copy)]
struct LatePlacement {
    source: isize,
    process: u32,
    /// Clock `LATE_NATIVE_WAIT` is measured from: when adoption found the source unsized.
    since: Instant,
    /// Last late size ask (`LATE_NATIVE_EVERY` pacing); `None` before the first ask.
    asked: Option<Instant>,
}

/// Adoption waits: the late placement for an unsized film, and the pending source awaiting its swap
/// (`PendingSource`).
#[derive(Default)]
struct ThumbnailAdoption {
    late_placement: Option<LatePlacement>,
    pending_source: Option<PendingSource>,
}

/// Guards `ThumbnailAdoption`. ORDER: may be locked while `THUMBNAIL` is held; never locks
/// `THUMBNAIL` itself.
static THUMBNAIL_ADOPTION: Mutex<ThumbnailAdoption> = Mutex::new(ThumbnailAdoption {
    late_placement: None,
    pending_source: None,
});

/// Per-thumbnail caches: last show ask (`set_the_source_visible`), cached `PictureArea`, last logged
/// `CropState`, and held-frame counters (`HeldFrames`).
#[derive(Default)]
struct ThumbnailTracking {
    source_show: Option<(isize, bool)>,
    picture_area: Option<PictureArea>,
    last_crop_area: Option<CropState>,
    held_frames: HeldFrames,
}

/// Guards `ThumbnailTracking`. ORDER: may be locked while `THUMBNAIL` is held
/// (`settle_the_registration` -> `the_pictures_area`, `note_the_crop_area`, `note_a_held_frame`);
/// never locks `THUMBNAIL` itself.
static THUMBNAIL_TRACKING: Mutex<ThumbnailTracking> = Mutex::new(ThumbnailTracking {
    source_show: None,
    picture_area: None,
    last_crop_area: None,
    held_frames: HeldFrames {
        heartbeat: None,
        in_the_second: 0,
        since_summary: 0,
        disagrees: false,
    },
});

/// Test-only deterministic reset: the atomics `SOURCE`, `SOURCE_PROCESS`, `REGISTERED_HOST`,
/// `STILL_HOST`, `STILL_PID`, `SOURCE_PLACEMENTS`, `SOURCE_REPLACEMENTS`, `REGISTRATIONS`,
/// `UNREGISTRATIONS`, and the records `THUMBNAIL` -> `NOTHING`, `THUMBNAIL_ADOPTION` /
/// `THUMBNAIL_TRACKING` -> default. Does not reset the test stand-ins (`DREW_STAND_IN`,
/// `COMPOSED_STAND_IN`, `INVISIBLE_STAND_IN`).
#[cfg(test)]
#[allow(dead_code)]
pub(super) fn reset_thumbnail_state() {
    SOURCE.store(0, Ordering::SeqCst);
    SOURCE_PROCESS.store(0, Ordering::SeqCst);
    REGISTERED_HOST.store(0, Ordering::SeqCst);
    STILL_HOST.store(0, Ordering::SeqCst);
    STILL_PID.store(0, Ordering::SeqCst);
    SOURCE_PLACEMENTS.store(0, Ordering::SeqCst);
    SOURCE_REPLACEMENTS.store(0, Ordering::SeqCst);
    REGISTRATIONS.store(0, Ordering::SeqCst);
    UNREGISTRATIONS.store(0, Ordering::SeqCst);
    if let Ok(mut thumb) = THUMBNAIL.lock() {
        *thumb = Thumbnail::NOTHING;
    }
    if let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() {
        *adoption = ThumbnailAdoption::default();
    }
    if let Ok(mut tracking) = THUMBNAIL_TRACKING.lock() {
        *tracking = ThumbnailTracking::default();
    }
}

/// Arm (or replace) the late-placement wait for `(source, process)` with `since = now`; called by
/// `adopt_the_source` when the source is still unsized.
fn arm_the_late_placement(source: HWND, process: u32) {
    if let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() {
        adoption.late_placement = Some(LatePlacement {
            source: source.0 as isize,
            process,
            since: Instant::now(),
            asked: None,
        });
    }
}

/// Clear the late-placement wait unconditionally (film placed, teardown, or source cleared).
fn forget_the_late_placement() {
    if let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() {
        adoption.late_placement = None;
    }
}

/// A source adopted by `note_the_source` that is not yet the picture the host draws; armed for every
/// new source, the first included (a registration proves the Shell has a window, never that a frame
/// is in it).
///
/// INVARIANT: a new source never takes over before it can draw. A relaunch -- FFmpeg's player on a
/// seek, a late subtitle copy, mpv's window made again -- is another window; registering it as soon
/// as it exists would crop by a client the one placement did not ask for over the host's black. The
/// standing registration (or painted still) keeps drawing until `hand_the_picture_over` swaps in one
/// step.
///
/// Readiness for the swap: `placed` is `Some(shape)`, `the_source_can_draw(live, shape, process)`
/// (live client == `shape.client`; a piped player also needs `vo-configured == "true"`), and
/// `the_source_drew(pending, ...)`. Bound: `video_playback::VIDEO_START_WAIT_SECS` (10 s) from
/// `since`; at that bound `hand_the_picture_over` swaps anyway with a `never drew` / `still not
/// ready` trace.
#[derive(Clone, Copy)]
struct PendingSource {
    source: isize,
    process: u32,
    /// The one placement this source was given (`place_the_source`), once the film's own size is
    /// known; kept here, not in `Thumbnail.source`, so the standing picture's shape keeps cropping
    /// until the swap.
    placed: Option<SourceShape>,
    /// Adoption time (`arm_the_pending_source`): clock for the `VIDEO_START_WAIT_SECS` bound and the
    /// `a_models_loading` placement grace; tests override via `stand_the_pending_source_since`.
    since: Instant,
    /// Last `not ready` answer written: `(live client, at)`, deduping the trace to first value, `live`
    /// change, or once a second (`note_the_source_not_ready`).
    not_ready: Option<((i32, i32), Instant)>,
    /// When `the_source_drew` last spent a pixel sample (`SOURCE_DREW_EVERY` pacing); `None` until the
    /// first sample, reset by `stand_the_drawn_probe_in`.
    sampled: Option<Instant>,
    /// Latched true once the source is known drawn (`the_source_drew`); gates both the swap
    /// (`hand_the_picture_over`) and host show (`the_picture_is_composed_in`).
    drew: bool,
}

/// Arm (or replace) the pending wait for `(source, process)`; called by `note_the_source` for every
/// newly recorded source.
fn arm_the_pending_source(source: HWND, process: u32) {
    if let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() {
        adoption.pending_source = Some(PendingSource {
            source: source.0 as isize,
            process,
            placed: None,
            since: Instant::now(),
            not_ready: None,
            sampled: None,
            drew: false,
        });
    }
}

/// Copy of `THUMBNAIL_ADOPTION.pending_source` iff it matches both `source` and `process`; `None`
/// when absent, mismatched or poisoned.
fn the_pending_source_for(source: isize, process: u32) -> Option<PendingSource> {
    THUMBNAIL_ADOPTION
        .lock()
        .ok()
        .and_then(|adoption| adoption.pending_source)
        .filter(|pending| pending.source == source && pending.process == process)
}

/// Clear the pending wait unconditionally; callers: `note_the_source` (a new source replaces it)
/// and `let_the_picture_go` (teardown).
fn forget_the_pending_source() {
    if let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() {
        adoption.pending_source = None;
    }
}

/// Clear the pending wait only when it is still `(source, process)`'s: a newer adoption's wait is not
/// this call's to drop. Caller: `hand_the_picture_over`.
fn forget_the_pending_source_of(source: isize, process: u32) {
    if let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() {
        if adoption
            .pending_source
            .is_some_and(|pending| pending.source == source && pending.process == process)
        {
            adoption.pending_source = None;
        }
    }
}

/// Store the one placement on the matching pending wait (`source` + `process`); no-op when absent or
/// mismatched. Callers: `adopt_the_source` (pending swap placement) and
/// `place_the_source_when_the_player_answers` (late placement).
fn note_the_placement_of_a_pending_source(source: isize, process: u32, placed: SourceShape) {
    if let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() {
        if let Some(waiting) = adoption
            .pending_source
            .as_mut()
            .filter(|waiting| waiting.source == source && waiting.process == process)
        {
            waiting.placed = Some(placed);
        }
    }
}

/// Whether any picture stands: `a_still_stands() || (THUMBNAIL.registration != 0 &&
/// THUMBNAIL.registered != 0)` (`false` on poison). A painted still counts: a source adopted over the
/// relaunch cover (`stand_the_outgoing_picture_from_its_dc`) waits its turn like one behind a
/// registration, rather than being registered before it can draw.
///
/// Callers: `note_the_source` (decides whether the old picture is let go) and
/// `the_source_is_taking_the_picture_over`. GOTCHA: blocks on `THUMBNAIL`; callers must not hold it
/// (`place_the_source_when_the_player_answers` reads it before locking).
fn the_picture_is_standing() -> bool {
    a_still_stands()
        || THUMBNAIL
            .lock()
            .ok()
            .is_some_and(|held| held.registration != 0 && held.registered != 0)
}

/// Whether `(source, process)` has a pending wait and a picture is standing
/// (`the_pending_source_for(source, process).is_some() && the_picture_is_standing()`): this source is
/// a swap-in, not the first picture. Decides where a placement is stored -- `pending.placed` when
/// true, `held.source` otherwise (`adopt_the_source`, `place_the_source_when_the_player_answers`).
///
/// Not the same as having a pending record: every source gets one (`note_the_source`), but a first
/// source has nothing standing and is registered at adoption. GOTCHA: locks `THUMBNAIL_ADOPTION` and
/// `THUMBNAIL`; callers must not hold `THUMBNAIL` already.
fn the_source_is_taking_the_picture_over(source: isize, process: u32) -> bool {
    the_pending_source_for(source, process).is_some() && the_picture_is_standing()
}

/// Whether the pin owes `process` a handover wait: a pending record for `process` that is still the
/// current `SOURCE` (both nonzero) while `THUMBNAIL` has a registration drawing a different window
/// (`registration != 0 && registered != pending.source`). `false` on `process == 0`, absent or
/// mismatched record, or poison.
///
/// Callers: `video_retire::settle_video_retirement` (keeps the outgoing player alive while the
/// replacement waits instead of timing it out) and
/// `pin_playback::begin_the_pinned_film_again_for_its_sound` (refuses to restart a player under a
/// handover). A record nothing waits on any more -- source moved off, or already drawn -- answers no.
pub(super) fn a_handover_is_pending_for(process: u32) -> bool {
    let Some(pending) = THUMBNAIL_ADOPTION
        .lock()
        .ok()
        .and_then(|adoption| adoption.pending_source)
    else {
        return false;
    };
    process != 0
        && pending.process == process
        && pending.source != 0
        && SOURCE.load(Ordering::SeqCst) == pending.source
        && THUMBNAIL
            .lock()
            .ok()
            .is_some_and(|held| held.registration != 0 && held.registered != pending.source)
}

/// Whether `pid`'s adopted source is the window the standing registration draws:
/// `the_source_is_up(pid) && the_registration_draws(&held, SOURCE)` (`registration != 0 && registered
/// == SOURCE && SOURCE != 0`). The handover's one step, and the retired player's answer that nothing
/// of its is on screen any more.
///
/// Callers: `pin_film_host::set_the_pin_film_host_visible` (diagnostic),
/// `pin_playback::reap_superseded_relaunch`, `video_retire::retire_replaced_player`,
/// `video_retire::note_an_end_while_standing`. Blocks on `THUMBNAIL`; tick readers use
/// `the_source_is_standing_try`.
pub(super) fn the_source_is_standing(pid: u32) -> bool {
    if !the_source_is_up(pid) {
        return false;
    }
    let number = SOURCE.load(Ordering::SeqCst);
    THUMBNAIL
        .lock()
        .ok()
        .is_some_and(|held| the_registration_draws(&held, number))
}

/// `the_source_is_standing`, asked without blocking: the tick's reader (`PinSwapHold::settle`).
///
/// GOTCHA: the monitor thread (`ffplay_window::try_apply_noactivate_style`) holds `THUMBNAIL` across
/// `settle_the_registration`, which calls `client_origin(host)`/`client_size(host)`/`window_box(host)`
/// on this app's own UI-thread window; a blocking lock from that thread would deadlock it. Contention
/// or poison answers `false` (no handover yet): `PinSwapHold::settle` ->
/// `video_playback::player_swap_wait` waits another tick; `VIDEO_START_WAIT_SECS` or a dead player
/// (`!alive`) abandons the wait.
pub(super) fn the_source_is_standing_try(pid: u32) -> bool {
    if !the_source_is_up(pid) {
        return false;
    }
    let number = SOURCE.load(Ordering::SeqCst);
    THUMBNAIL
        .try_lock()
        .ok()
        .is_some_and(|held| the_registration_draws(&held, number))
}

/// `held.registration != 0 && held.registered == number && number != 0`: the one handover test,
/// shared by `the_source_is_standing` and `the_source_is_standing_try`.
fn the_registration_draws(held: &Thumbnail, number: isize) -> bool {
    held.registration != 0 && held.registered == number && number != 0
}

/// Whether any registration stands (`THUMBNAIL.registration != 0`, any host/player): read by
/// `still_probe::run` for its `thumb=registered|unregistered` field, half of proving the still road.
pub(super) fn a_registration_stands() -> bool {
    THUMBNAIL
        .lock()
        .ok()
        .is_some_and(|held| held.registration != 0)
}

/// Trace the covering registration as this app's record believes it, one line written at a relaunch
/// release by `still_probe::start`: `covering registration: source HWND pid PID dest=WxH+X+Y|none
/// visible=0|1 standing=0|1`.
///
/// CONTRACT: dest = `held.shown.destination` (`(x, y, w, h)`, always `(0, 0, w, h)`, so the code's
/// `(c-a)x(d-b)+a+b` format is `WxH+0+0` only while `x == y == 0`) or `none`; visible =
/// `IsWindowVisible(registered)`; standing = `registration != 0 && registered != 0` (the record's
/// answer, not the Shell's). Black pin + `standing=1 visible=1` = nothing drew in the box;
/// `standing=0` = no registration this app ever had.
pub(super) fn note_the_covering_registration() {
    let (registered, process, destination, standing) = THUMBNAIL
        .lock()
        .ok()
        .map(|held| {
            (
                held.registered,
                held.registered_process,
                held.shown.map(|shown| shown.destination),
                held.registration != 0 && held.registered != 0,
            )
        })
        .unwrap_or((0, 0, None, false));
    // Safety: the handle is the source this module adopted from a player's own window, and the
    // question is about the window rather than a change to it.
    let visible =
        registered != 0 && unsafe { IsWindowVisible(HWND(registered as *mut _)) }.as_bool();
    let destination = match destination {
        Some((left, top, right, bottom)) => {
            format!("{}x{}+{}+{}", right - left, bottom - top, left, top)
        }
        None => "none".to_string(),
    };
    note_pin_trace!(
        "covering registration: source {:?} pid {process} dest={destination} visible={} standing={}",
        HWND(registered as *mut _),
        u8::from(visible),
        u8::from(standing),
    );
}

/// The player whose window the registration standing in `host` draws: `Some(registered_process)` when
/// `registration != 0 && registered != 0 && held.host == host && IsWindow(registered) &&
/// registered_process != 0`; else `None`.
///
/// WHY not the newest pid (`VIDEO_PID`): a relaunch records its replacement before that player has a
/// window, while the standing registration still draws the outgoing player (frozen or parked; see
/// `hand_the_picture_over`, `pin_playback::relaunch_pinned_player`); reading the newest pid sees a
/// still frame and declares the host empty — a seek's instant declared a hole, taking the z-order
/// re-assert off the pin for the wait (see `pin_film_host::the_host_is_drawing`). Callers:
/// `pin_film_host::{the_host_is_drawing, the_player_on_the_band}`, `still_probe::run`.
pub(super) fn the_standing_source_process(host: HWND) -> Option<u32> {
    THUMBNAIL.lock().ok().and_then(|held| {
        let standing = held.registration != 0
            && held.registered != 0
            && held.host == host.0 as isize
            // GOTCHA: a registration outlives the window it draws. `pin_film_host::the_host_is_drawing`
            // asks this whether the host has a picture; an ended player under a standing registration
            // leaves it naming a dead window — the Shell composes nothing, and a band painted as if a
            // picture stood shows the desktop until the next registration.
            && unsafe { IsWindow(HWND(held.registered as *mut _)) }.as_bool();
        standing
            .then_some(held.registered_process)
            .filter(|pid| *pid != 0)
    })
}

/// Put the invisibility on a player's own window and nothing else: the style half of
/// `adopt_the_source` for a source kept off screen before a host exists to draw it through (see
/// `f3d_player::show_the_window`).
///
/// INVARIANT: writes `source_ex_style(current, the_source_is_invisible())` (`WS_EX_TOOLWINDOW |
/// WS_EX_NOACTIVATE | WS_EX_TRANSPARENT`, `WS_EX_LAYERED` only while invisible; clears
/// `WS_EX_APPWINDOW | WS_EX_TOPMOST`); never hides (`WS_VISIBLE` never cleared: a hidden source is a
/// thumbnail the Shell stops drawing) and never moves, resizes or re-orders.
///
/// GOTCHA: with invisibility on, `SetLayeredWindowAttributes(..., INVISIBLE_ALPHA = 1, LWA_ALPHA)` is
/// retried after a `SWP_FRAMECHANGED` no-op `SetWindowPos` when the first ask fails: a style written
/// behind a window's back is not effective until the window reads it, and until then the alpha ask is
/// refused (`WS_EX_LAYERED` with no alpha draws nothing -> a black band). Measured on f3d 4.0.1: the
/// first ask is refused about as often as taken; the frame change makes it effective. Traces
/// `source invisible ... layered alpha 1 applied ok 0|1` or `source invisible ... off`.
///
/// Safety: `source` is a window of a player this app began; the calls only read/set its extended
/// style and layered attributes, plus a no-move/no-size/no-z-order/no-activate frame change.
pub(super) unsafe fn make_the_source_invisible(source: HWND) {
    let ex = unsafe { GetWindowLongPtrW(source, GWL_EXSTYLE) };
    let invisible = the_source_is_invisible();
    let _ = unsafe { SetWindowLongPtrW(source, GWL_EXSTYLE, source_ex_style(ex, invisible)) };
    if invisible {
        // Safety: as above; the alpha is this app's own to give a window of another process's.
        // `LWA_ALPHA` at alpha 1 (one step from nothing) keeps the window drawn, and therefore
        // thumbnailable, while nothing of it reaches the screen.
        //
        // GOTCHA: `SetLayeredWindowAttributes` is refused until the window has read its new style
        // (a style written behind a window's back is not one it presents with). `WS_EX_LAYERED` with
        // no alpha draws nothing -> a black band in the Shell. Measured on f3d 4.0.1: the first ask
        // is refused about as often as taken; the `SWP_FRAMECHANGED` `SetWindowPos` makes the style
        // effective and the retry is the one that holds.
        let ask = || unsafe {
            SetLayeredWindowAttributes(source, COLORREF(0), INVISIBLE_ALPHA, LWA_ALPHA)
        };
        let first = ask();
        let applied = if first.is_ok() {
            first
        } else {
            let _ = unsafe {
                SetWindowPos(
                    source,
                    HWND::default(),
                    0,
                    0,
                    0,
                    0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
                )
            };
            ask()
        };
        note_pin_trace!(
            "source invisible {:?} layered alpha {} applied ok {} (RHP_THUMBNAIL_INVISIBLE)",
            source,
            INVISIBLE_ALPHA,
            applied.is_ok() as u8,
        );
    } else {
        note_pin_trace!(
            "source invisible {:?} off: the source is a covered window (RHP_THUMBNAIL_INVISIBLE=0)",
            source,
        );
    }
}

/// Take a player's own window as the film the pin's host shows: styled, lowered, recorded
/// (`note_the_source`), placed once (`place_the_source`), registered in `host`
/// (`settle_the_registration`) unless it is a replacement over a standing picture. `host` is the pin's
/// or the hover's film host (`hover_film_host`); one source per live film, box independent of host.
///
/// ORDER: `make_the_source_invisible` -> `lower_the_source` ->
/// `pin_lifecycle::give_the_step_band_back` -> `pin_lifecycle::give_the_foreground_back_from` ->
/// `note_the_source` -> `the_films_native_size` / `f3d_player::the_box_of_a_model` ->
/// `place_the_source` -> `settle_the_registration`.
///
/// GOTCHA: `lower_the_source` posts (`HWND_BOTTOM | SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE |
/// SWP_ASYNCWINDOWPOS`): a synchronous `SetWindowPos` on the player's window would park this thread on
/// it (the child-road deadlock this app hit once). The `source adopted` line's `player` is
/// `ffplay_window::video_process_image()`, the image of the player last begun.
///
/// INVARIANT: the placement wait (`the_films_native_size`: `NATIVE_SIZE_ASKS` reads, `NATIVE_SIZE_WAIT`
/// sleeps only while `mpv_ipc::answers_properties(pid)`) runs before the `THUMBNAIL` lock that writes
/// the placement.
///
/// CONTRACT: early return when `STILL_PID == pid` (player ended once the still is painted). A placement
/// over a standing picture goes to `THUMBNAIL_ADOPTION.pending_source`
/// (`note_the_placement_of_a_pending_source`), not `held.source`, and is not registered here: the
/// standing picture keeps drawing until `hand_the_picture_over`. `arm_the_late_placement` when still
/// unsized, `forget_the_late_placement` when sized. A pending replacement over a still (`a_still_stands`)
/// skips `settle_the_registration`: a window that has drawn nothing over the still is the blank the
/// cover exists to keep out (`stand_the_outgoing_picture_from_its_dc`).
///
/// Safety: `source` is a player's own top-level window found by `pid` (not a window of this app's);
/// `pid` is its process; `host` is a host window of this app's.
pub(super) unsafe fn adopt_the_source(source: HWND, pid: u32, host: HWND) {
    // INVARIANT: a window the still was taken of is never adopted again — its player is ended once
    // the still is painted and this pass can arrive before the window is gone (see `STILL_PID`).
    if STILL_PID.load(Ordering::SeqCst) == pid {
        return;
    }
    unsafe { make_the_source_invisible(source) };
    lower_the_source(source);
    // The new source has taken the picture, so a step's `PIN_STEP_BAND_HELD` hold is given back:
    // the outgoing film is behind this one, and a pin that is not Always On Top returns to
    // `band_place()` (see `pin_lifecycle::give_the_step_band_back`).
    unsafe { pin_lifecycle::give_the_step_band_back() };

    // A player that made itself the foreground gives it back: mpv shows its own window once it has
    // opened the file (after the pin's click); the style above stops it taking the keyboard but not
    // from having taken it already. `pin_lifecycle::a_players_foreground_goes_to` picks the window
    // the launch recorded (the pin's own, the listing, or the ordinary window behind); a window of
    // this app's was the foreground a moment ago, so Windows grants the ask.
    unsafe { pin_lifecycle::give_the_foreground_back_from(source) };

    note_the_source(source, pid);

    // Where the player put the window it made for itself, before this app asks anything of it: the
    // source is launched off every display (`the_source_launch_origin`), and this line says where
    // it was born and which engine made it. `player` is `ffplay_window::video_process_image()`, the
    // image name of the player this app last began — how FFmpeg's player and mpv are told apart in
    // the trace.
    let mut created = RECT::default();
    if unsafe { GetWindowRect(source, &mut created) }.is_ok() {
        note_pin_trace!(
            "source adopted {:?} pid {} player {} born {}x{}+{}+{}",
            source,
            pid,
            video_process_image(),
            created.right - created.left,
            created.bottom - created.top,
            created.left,
            created.top,
        );
    }

    // The one placement the source ever takes is made here, before any registration draws: the
    // film's own picture size at the destination host's corner, asked once and never again (see
    // `place_the_source`).
    //
    // A film whose own size the player has not answered is waited for, not guessed at: the road that
    // watches the player asks again and makes the same one placement when the player answers (see
    // `place_the_source_when_the_player_answers`). The wait runs before the `THUMBNAIL` lock below,
    // so neither a read nor a sleep holds the record the pin's resize steps want.
    let placed = THUMBNAIL
        .lock()
        .ok()
        .and_then(|held| held.source)
        // A shape recorded for another film is not this one's: this film's placement is its first.
        .filter(|shape| shape.belongs_to(source, pid));
    // A model viewer's window is the whole of what its renderer draws: there is no picture size to
    // ask the player for, so `f3d_player::the_box_of_a_model` answers its launch box.
    let native = the_films_native_size(pid)
        .or_else(|| f3d_player::the_box_of_a_model(pid))
        .map_or(NativeSize::NotYet, NativeSize::Known);
    let placed = place_the_source(source, host, pid, placed, native);
    let pending = the_source_is_taking_the_picture_over(source.0 as isize, pid);
    if let Some(placed) = placed.filter(|_| pending) {
        // Pending replacement: the standing picture keeps drawing; this placement is kept for the
        // swap (see `hand_the_picture_over`).
        note_the_placement_of_a_pending_source(source.0 as isize, pid, placed);
    }
    if let Ok(mut held) = THUMBNAIL.lock() {
        if !pending {
            if let Some(placed) = placed {
                held.source = Some(placed);
            }
        }
        // Unsized film: the pass that watches the player goes on waiting (`arm_the_late_placement`)
        // rather than a second placement here; a sized film forgets the late wait.
        let sized = if pending {
            the_pending_source_for(source.0 as isize, pid)
                .is_some_and(|pending| pending.placed.is_some())
        } else {
            held.source
                .is_some_and(|shape| shape.belongs_to(source, pid))
        };
        if sized {
            forget_the_late_placement();
        } else {
            arm_the_late_placement(source, pid);
        }
        // A pending replacement over a painted still is not registered: a window that has drawn
        // nothing composed over the still is the blank that cover exists to keep out (see
        // `stand_the_outgoing_picture_from_its_dc`, `a_still_stands`).
        if !(pending && a_still_stands()) {
            settle_the_registration(&mut held, host);
        }
    }
}

/// Record `source`/`pid` as the window the Shell is to draw: a new player, or the same player's
/// window made again, takes over only when it can draw (`hand_the_picture_over`).
///
/// INVARIANT: a standing registration is not taken down while a picture stands — the old picture
/// (outgoing registration or painted still) keeps drawing while a relaunch's new window opens, and
/// unregistering first exposes the host's black erase (the flash a seek and a subtitle copy reported).
/// With `!the_picture_is_standing`, resets the record to `Thumbnail::NOTHING`, lets its registration go
/// (`let_the_registration_go`) and clears `REGISTERED_HOST`.
///
/// CONTRACT: no-op when `SOURCE == number && SOURCE_PROCESS == pid`. Else forgets any pending source,
/// stores `SOURCE`/`SOURCE_PROCESS`, arms a `PendingSource` (the first source too: a registration says
/// the Shell has a window to draw, never that a frame is in it), seeds `THUMBNAIL_TRACKING.source_show`
/// (`note_where_the_source_stands`), and traces `thumbnail source waiting ...` when a picture stood.
pub(super) fn note_the_source(source: HWND, pid: u32) {
    let number = source.0 as isize;
    if SOURCE.load(Ordering::SeqCst) == number && SOURCE_PROCESS.load(Ordering::SeqCst) == pid {
        return;
    }

    let standing = the_picture_is_standing();
    let drawn = THUMBNAIL
        .lock()
        .ok()
        .map(|held| held.registered)
        .unwrap_or(0);
    if !standing {
        let registration = THUMBNAIL.lock().ok().map(|held| held.registration);
        if let Ok(mut held) = THUMBNAIL.lock() {
            *held = Thumbnail::NOTHING;
        }
        if let Some(registration) = registration {
            let_the_registration_go(registration);
        }
        REGISTERED_HOST.store(0, Ordering::SeqCst);
    }
    forget_the_pending_source();
    SOURCE.store(number, Ordering::SeqCst);
    SOURCE_PROCESS.store(pid, Ordering::SeqCst);
    // Every source waits its turn, the first one included: a registration says the Shell has a
    // window to draw, never that the player has put a frame in it. `PendingSource.drew` is what the
    // player-watching pass latches (`the_source_drew`) and what a host's show is gated on (see
    // `the_picture_is_composed_in`).
    arm_the_pending_source(source, pid);
    note_where_the_source_stands(source);
    if !standing {
        return;
    }
    if drawn != 0 {
        note_pin_trace!(
            "thumbnail source waiting {:?} pid {}: the picture standing is {:?} and draws until it \
             is ready",
            source,
            pid,
            HWND(drawn as *mut _),
        );
    } else {
        note_pin_trace!(
            "thumbnail source waiting {:?} pid {pid}: the still painted for a relaunch draws until \
             it is ready",
            source,
        );
    }
}

/// Seed `THUMBNAIL_TRACKING.source_show` with `(source, IsWindowVisible(source))` at adoption
/// (`note_the_source`), so the next `set_the_source_visible` compares against the window's real
/// state: a just-adopted source has no show/hide in flight, so its own answer is the truth rather
/// than a `ShowWindowAsync` that may not have landed (see `set_the_source_visible`).
fn note_where_the_source_stands(source: HWND) {
    // Safety: the handle is one a player made and this module has just recorded, and the question is
    // about the window rather than a change to it.
    let up = unsafe { IsWindowVisible(source) }.as_bool();
    if let Ok(mut tracking) = THUMBNAIL_TRACKING.lock() {
        tracking.source_show = Some((source.0 as isize, up));
    }
}

/// The adopted film's source window (`SOURCE != 0`), whatever engine draws it (mpv, FFmpeg's player
/// or the f3d viewer); `None` while none is recorded.
///
/// XREF: returned by `ffplay_window::video_window_for` for a hosted player; published as
/// `PIN_KEYS_VIDEO` via `pin_film_host::the_films_own_window` (the third window a press can land
/// in, see `key_input::pin_owns_caret`); read by `pin_taskbar_mirror` capture and `f3d_player`.
pub(super) fn the_source_window() -> Option<HWND> {
    let number = SOURCE.load(Ordering::SeqCst);
    (number != 0).then_some(HWND(number as *mut _))
}

/// Whether `pid`'s source window is up: `SOURCE != 0 && pid != 0 && SOURCE_PROCESS == pid &&
/// IsWindow(source)`, and outside tests the window's owner (`GetWindowThreadProcessId`) is `pid`
/// (a reused handle's owner is another process). `#[cfg(test)]` returns after `IsWindow`: the suite
/// has one process and stands a player in by a real window of its own.
pub(super) fn the_source_is_up(pid: u32) -> bool {
    let number = SOURCE.load(Ordering::SeqCst);
    if number == 0 || pid == 0 || SOURCE_PROCESS.load(Ordering::SeqCst) != pid {
        return false;
    }
    let source = HWND(number as *mut _);
    // Safety: the handle is one this module adopted from a player's own window, and the questions are
    // about the window rather than changes to it.
    unsafe {
        if !IsWindow(source).as_bool() {
            return false;
        }
        #[cfg(test)]
        return true;
        #[cfg(not(test))]
        {
            let mut owner = 0u32;
            GetWindowThreadProcessId(source, Some(&mut owner));
            owner == pid
        }
    }
}

// Test-only stand-in for "the Shell has composed the picture": `Some(answer)` short-circuits
// `the_picture_is_composed_in` on this thread, `None` asks the real question. WHY: a registration
// between two windows of the suite's own says nothing about the compositor in front of the test
// run, and tests asking whether a host may be shown ask about the road, not this machine's display.
// Default `None`, so a test reads the real answer wherever it can.
#[cfg(test)]
thread_local! {
    static COMPOSED_STAND_IN: std::cell::Cell<Option<bool>> = const { std::cell::Cell::new(None) };
}

/// Stand the composed answer in for this thread (`None` = ask the real question; see
/// `COMPOSED_STAND_IN`, `the_picture_is_composed_in`).
#[cfg(test)]
pub(super) fn stand_the_composed_road_in(answer: Option<bool>) {
    COMPOSED_STAND_IN.with(|held| held.set(answer));
}

/// Whether the Shell is drawing `pid`'s picture into `host` and the source has a frame in it.
///
/// CONTRACT: `#[cfg(test)] COMPOSED_STAND_IN` overrides first. Else `the_source_is_up(pid)`; while
/// `the_source_is_invisible()` the source must still wear `WS_EX_LAYERED` (else the viewer's window
/// stands over the host; see `keep_the_source_invisible`); `THUMBNAIL.try_lock()` must see
/// `registration != 0 && host == host && registered == SOURCE && registered_process == pid`; and
/// `the_pending_source_for(SOURCE, pid)` is `None` or `pending.drew` (see `the_source_drew`).
///
/// GOTCHA: never `DwmFlush` and never a blocking lock here. This runs on the preview loop's tick
/// thread that pumps this app's messages: a blocking `DwmFlush` makes the pump wait on the compositor
/// that waits on the pump (the measured hang), and a composed frame would not answer anyway — a
/// viewer's blank is composed as faithfully as its scene. `THUMBNAIL.try_lock` only: the monitor
/// thread holds that record across host-window calls (see `the_source_is_standing_try`); contention
/// answers "not composed" (a host shown one tick later), never waits.
pub(super) fn the_picture_is_composed_in(host: HWND, pid: u32) -> bool {
    #[cfg(test)]
    if let Some(answer) = COMPOSED_STAND_IN.with(|held| held.get()) {
        return answer;
    }
    if !the_source_is_up(pid) {
        return false;
    }
    // The transparent window this road asks for: with invisibility on, a source that lost its
    // layered bit is f3d's window standing over the host it is meant to be drawn *into* — the
    // rectangle this gate keeps off the screen (`keep_the_source_invisible` puts the bit back).
    if the_source_is_invisible() {
        let Some(source) = the_source_window() else {
            return false;
        };
        let ex = unsafe { GetWindowLongPtrW(source, GWL_EXSTYLE) };
        if ex & (WS_EX_LAYERED.0 as isize) == 0 {
            return false;
        }
    }
    let number = SOURCE.load(Ordering::SeqCst);
    let standing = THUMBNAIL.try_lock().is_ok_and(|held| {
        held.registration != 0
            && held.host == host.0 as isize
            && held.registered == number
            && held.registered_process == pid
    });
    // And the road must have seen the source draw: a registration is made on adoption, before the
    // player has a frame in its window; `the_source_drew` latches `pending.drew` on the pending
    // record (an absent record counts as drawn, `is_none_or`).
    standing && the_pending_source_for(number, pid).is_none_or(|pending| pending.drew)
}

/// Re-apply the invisible-source style and alpha where something took them off the source; caller:
/// `ffplay_window::try_apply_noactivate_style`'s hosted branch (the style monitor) only.
///
/// GOTCHA: a video-output reinit can bring the window back without the style: mpv recreates its
/// window on a VO reinit (a new window is adopted by the monitor's own pass), and a same-handle window
/// can have its extended style reset under it. A window without `WS_EX_LAYERED` is a film over the
/// pin; every re-application traces `source invisible ... re-applied: the layered style had gone |
/// the alpha had gone alpha 1 ok 0|1`.
///
/// GOTCHA: the bit is half the answer; the alpha is the half that can be refused. `WS_EX_LAYERED`
/// with no alpha draws nothing (a black band); the alpha ask is refused while the window has not read
/// its style yet — the state of a source adopted in the pass it was born in (measured:
/// `source invisible ... applied ok 0` on two hovers of one run, the window left over the desktop for
/// the whole hover). So `!layered` re-applies `source_ex_style` + `SWP_FRAMECHANGED`, then the alpha
/// is re-asked unless `layered && the_sources_alpha(source) == Some(INVISIBLE_ALPHA)` (returns early).
///
/// Safety: the handle is the source this module adopted, if any; the calls only put a style on a
/// window of another process's (same pair as `adopt_the_source`, plus the frame-change `SetWindowPos`).
pub(super) unsafe fn keep_the_source_invisible() {
    if !the_source_is_invisible() {
        return;
    }
    let Some(source) = the_source_window() else {
        return;
    };
    let ex = unsafe { GetWindowLongPtrW(source, GWL_EXSTYLE) };
    let layered = ex & (WS_EX_LAYERED.0 as isize) != 0;
    if layered && the_sources_alpha(source) == Some(INVISIBLE_ALPHA) {
        return;
    }
    if !layered {
        let _ = unsafe { SetWindowLongPtrW(source, GWL_EXSTYLE, source_ex_style(ex, true)) };
        let _ = unsafe {
            SetWindowPos(
                source,
                HWND::default(),
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
            )
        };
    }
    let applied =
        unsafe { SetLayeredWindowAttributes(source, COLORREF(0), INVISIBLE_ALPHA, LWA_ALPHA) };
    note_pin_trace!(
        "source invisible {:?} re-applied: {} alpha {} ok {}",
        source,
        if layered {
            "the alpha had gone"
        } else {
            "the layered style had gone"
        },
        INVISIBLE_ALPHA,
        applied.is_ok() as u8,
    );
}

/// The alpha `GetLayeredWindowAttributes` reads back for the source: `Some(alpha)` when the read
/// succeeds, `None` when it fails (a layered window with no attributes set, or not layered).
/// Caller: `keep_the_source_invisible` treats `Some(INVISIBLE_ALPHA)` as applied, anything else as
/// needing the alpha re-asked.
fn the_sources_alpha(source: HWND) -> Option<u8> {
    let mut key = COLORREF(0);
    let mut alpha: u8 = 0;
    let mut flags = LAYERED_WINDOW_ATTRIBUTES_FLAGS(0);
    // Safety: the window is the source this app adopted, and the call only reads its attributes.
    unsafe {
        GetLayeredWindowAttributes(source, Some(&mut key), Some(&mut alpha), Some(&mut flags))
    }
    .is_ok()
    .then_some(alpha)
}

/// Re-point the Shell's thumbnail in `host` (`settle_the_registration`): destination = the host's
/// whole live client, source = the picture crop (`the_thumbnail_box`).
///
/// CONTRACT: no-op when `SOURCE == 0`, `a_still_stands()`, or the `THUMBNAIL` lock is poisoned. A
/// frame whose pair is unchanged hands the Shell nothing (`the_registration_wants`: `held.shown`).
///
/// GOTCHA: "no cross-process work" is the steady state only. `settle_the_registration` may slide the
/// source asynchronously (`keep_the_crop_on_the_screen` -> `move_the_source`, `SWP_NOSIZE |
/// SWP_ASYNCWINDOWPOS`) when the crop would leave the monitor's work area, and may synchronously read
/// `osd-dimensions` (`the_pictures_area` -> `the_outputs_area`, `mpv_ipc::READ_WAIT` bound, paced
/// `PICTURE_AREA_EVERY`, settled `PICTURE_AREA_SETTLE`) when the client changed or the cached answer
/// is behind it. Never resizes the source.
///
/// Callers: `pin_film_host` (host take-up, placement, promotion) and
/// `hover_film_host::place_the_hover_film_host` (box follow).
pub(super) fn the_band_was_placed(host: HWND) {
    if SOURCE.load(Ordering::SeqCst) == 0 || a_still_stands() {
        return;
    }
    let Ok(mut held) = THUMBNAIL.lock() else {
        return;
    };
    settle_the_registration(&mut held, host);
}

/// The one placement a source ever takes: `origin = client_origin(host)`, `largest =
/// the_largest_source_box(host)`, `the_one_placement(None, Some(origin), native.box_size(largest),
/// largest)` -> `size_the_source` (posted, `SWP_ASYNCWINDOWPOS`), returning the `SourceShape`.
///
/// CONTRACT: `placed.is_some()` -> traces `source re-placed ...`, counts test-only
/// `SOURCE_REPLACEMENTS`, `None`. `client_origin(host)` `None` -> `None`; `NativeSize::NotYet` ->
/// `None` (traces `thumbnail source native unknown ...`). Else `Some(SourceShape { source, process,
/// client: (width, height), aspect: native.aspect() })` (`aspect` `None` for `Unobtainable`).
///
/// INVARIANT: one placement per source; `source re-placed` must never appear in a run. Every later
/// frame is the destination rectangle plus a crop from `SourceShape.aspect`, never a `SetWindowPos` on
/// the source and never a read of a just-resized player.
///
/// GOTCHA: the ask is posted and the box recorded is the one it names (never read back), so the crop
/// is the picture the ask describes whether or not the player has taken it yet.
///
/// Traces `thumbnail source native ...`: `Known` (`... native WxH+X+Y aspect A placed once ...`),
/// `Late` (`thumbnail source native late ...`), `Unobtainable` (`... unobtainable ... placed once ...`).
fn place_the_source(
    source: HWND,
    host: HWND,
    pid: u32,
    placed: Option<SourceShape>,
    native: NativeSize,
) -> Option<SourceShape> {
    if placed.is_some() {
        // The line that must never appear in a run; the test-only counter (`SOURCE_REPLACEMENTS`)
        // lets a test prove no road reaches a second placement silently.
        note_pin_trace!(
            "source re-placed {:?} host {:?}: a source takes one placement and this is a second ask",
            source,
            host,
        );
        #[cfg(test)]
        SOURCE_REPLACEMENTS.fetch_add(1, Ordering::SeqCst);
        return None;
    }
    let origin = (unsafe { client_origin(host) })?;
    let largest = the_largest_source_box(host);
    let wanted = native.box_size(largest);
    let Some((x, y, width, height)) = the_one_placement(None, Some(origin), wanted, largest) else {
        if native == NativeSize::NotYet {
            note_pin_trace!(
                "thumbnail source native unknown {:?}: no box asked yet, the player has not answered",
                source,
            );
        }
        return None;
    };
    let asked = size_the_source(source, (x, y, width, height));
    let aspect = native.aspect();
    let (left, top, picture_width, picture_height) = a_picture_fitted_to(aspect, (width, height));
    match native {
        // Unobtainable: placed once at the largest box the road can justify; `aspect` is `None`, so
        // the whole client is stretched into that box (the Shell upscales it), and the line says the
        // size was never read so a run cannot mistake the box for the film's own.
        NativeSize::Unobtainable => note_pin_trace!(
            "thumbnail source native unobtainable {:?}: no answer from the player or the probe, \
             placed once at the largest box {}x{}+{}+{} ok {}",
            source,
            width,
            height,
            x,
            y,
            asked as u8,
        ),
        // Late: the answer that came after adoption gave up waiting; the same one placement, at the
        // film's own size.
        NativeSize::Late(_) => note_pin_trace!(
            "thumbnail source native late {}x{}+{}+{} aspect {:.4} placed once {:?} at {}x{}+{}+{} \
             ok {}",
            picture_width,
            picture_height,
            left,
            top,
            aspect.unwrap_or(0.0),
            source,
            width,
            height,
            x,
            y,
            asked as u8,
        ),
        NativeSize::Known(_) => note_pin_trace!(
            "thumbnail source native {}x{}+{}+{} aspect {:.4} placed once {:?} at {}x{}+{}+{} ok {}",
            picture_width,
            picture_height,
            left,
            top,
            aspect.unwrap_or(0.0),
            source,
            width,
            height,
            x,
            y,
            asked as u8,
        ),
        // NotYet already returned above (no ask was made).
        NativeSize::NotYet => return None,
    }
    #[cfg(test)]
    SOURCE_PLACEMENTS.fetch_add(1, Ordering::SeqCst);
    Some(SourceShape {
        source: source.0 as isize,
        process: pid,
        client: (width, height),
        aspect,
    })
}

/// Make the one late placement for a source adoption could not size: ask the player each
/// `LATE_NATIVE_EVERY`, and at `LATE_NATIVE_WAIT` place once at `the_largest_source_box`
/// (`NativeSize::Unobtainable`) when it never answers; also re-point a settled picture whose area is
/// owed.
///
/// CONTRACT: no-op while `pin_film_host::a_resize_drag_is_live()` or with `SOURCE`/`SOURCE_PROCESS` 0
/// (forgets the late wait). `the_source_is_taking_the_picture_over` and the pending record are read
/// before `THUMBNAIL.lock` (both may lock it via `the_picture_is_standing`). A placed source
/// (`pending.placed` for a pending swap, else `held.source.belongs_to(source, process)`) forgets the
/// late wait and re-runs `settle_the_registration` only while `!a_still_stands() &&
/// a_picture_is_owed_its_answer()` (`the_pictures_area` re-read; no cross-process call when settled).
/// Else the matching `late_placement` is asked only when `a_late_placement_is_due(waited, since last
/// ask)`; the read is `the_players_picture_size(process).or_else(the_films_own_size(process))`:
/// `Some` -> `NativeSize::Late`, `None` before `LATE_NATIVE_WAIT` -> return, `None` at/after ->
/// `NativeSize::Unobtainable`; placement goes to the pending record (swap) or `held.source`, then
/// `settle_the_registration`.
///
/// XREF: called from `ffplay_window::try_apply_noactivate_style` (hosted branch), on the
/// style-monitor pass (`ffplay_window::ensure_noactivate_monitor`).
pub(super) fn place_the_source_when_the_player_answers(host: HWND) {
    if pin_film_host::a_resize_drag_is_live() {
        return;
    }
    let number = SOURCE.load(Ordering::SeqCst);
    let process = SOURCE_PROCESS.load(Ordering::SeqCst);
    if number == 0 || process == 0 {
        forget_the_late_placement();
        return;
    }
    // Asked before `THUMBNAIL.lock` is taken: both helpers may lock it themselves
    // (`the_picture_is_standing`), so this avoids a nested re-lock.
    let taking_over = the_source_is_taking_the_picture_over(number, process);
    let recorded = the_pending_source_for(number, process);
    let Ok(mut held) = THUMBNAIL.lock() else {
        return;
    };
    // Which source this pass is about: the pending swap source while a swap waits (its
    // `pending.placed`), else the standing record's shape for this `(source, process)`.
    let sized = match recorded {
        Some(pending) if taking_over => pending.placed.is_some(),
        _ => held
            .source
            .is_some_and(|shape| shape.belongs_to(HWND(number as *mut _), process)),
    };
    if sized {
        forget_the_late_placement();
        // A picture whose source moved under it (Windows rescaling the window on a display change)
        // is re-pointed here while its area answer is owed: cached `osd-dimensions` behind the live
        // client within `PICTURE_AREA_SETTLE` (`a_picture_is_owed_its_answer` -> `the_pictures_area`).
        if !a_still_stands() && a_picture_is_owed_its_answer() {
            settle_the_registration(&mut held, host);
        }
        return;
    }
    let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() else {
        return;
    };
    let Some(waiting) = adoption
        .late_placement
        .filter(|waiting| waiting.source == number && waiting.process == process)
    else {
        return;
    };
    let waited = waiting.since.elapsed();
    if !a_late_placement_is_due(waited, waiting.asked.map(|asked| asked.elapsed())) {
        return;
    }
    if let Some(waiting) = adoption.late_placement.as_mut() {
        waiting.asked = Some(Instant::now());
    }
    drop(adoption);

    let source = HWND(number as *mut _);
    let native = match the_players_picture_size(process).or_else(|| the_films_own_size(process)) {
        Some(size) => NativeSize::Late(size),
        // Waited out and answered nothing: place once at the largest box, not at the box the player
        // chose for itself (that box is not the film's picture and nothing here reads it again).
        None if waited >= LATE_NATIVE_WAIT => NativeSize::Unobtainable,
        None => return,
    };
    let placed = place_the_source(source, host, process, None, native);
    if let Some(placed) = placed {
        if taking_over {
            // Pending swap: the standing picture keeps drawing; this placement is the swap's (see
            // `hand_the_picture_over`).
            note_the_placement_of_a_pending_source(number, process, placed);
        } else {
            held.source = Some(placed);
        }
        forget_the_late_placement();
    }
    settle_the_registration(&mut held, host);
}

/// Hand the picture from the source the host is drawing to the replacement, once it can draw the
/// frame it was placed for (`the_source_can_draw && the_source_drew`).
///
/// INVARIANT: the one visible swap of a relaunch is one step — the new registration's pair reaches the
/// Shell before the old registration is let go (`let_the_registration_go`), so the Shell never draws an
/// empty host; until then the standing registration (or a painted still) draws the old picture. A
/// refused `DwmRegisterThumbnail` (`held.registration == 0`) restores `old`; pending stays to retry.
///
/// ORDER: `a_resize_drag_is_live` gate -> pending record (`SOURCE` must match) -> `IsWindow` ->
/// already-the-picture branch -> `pending.placed` -> `the_source_can_draw` + `the_source_drew` -> on
/// `!ready` `note_the_source_not_ready` and wait until `VIDEO_START_WAIT_SECS`, then swap anyway with
/// the `never drew` / `still not ready` line -> clear registration fields, `held.source = shape`,
/// `settle_the_registration` -> `let_the_registration_go(old.registration)` -> clear
/// `STILL_HOST`/`STILL_PID`, forget pending, trace `thumbnail swapped old ... new ... after Nms` ->
/// `pin_film_host::{put_the_cover_away, note_the_band_has_a_picture, the_band_owes_a_repaint}` ->
/// `still_probe::note_swapped` -> `pin_playback::settle_the_published_relaunch` -> if
/// `take_the_last_restart_reason() == Some(Seek)` -> `note_the_seek_picture`.
///
/// GOTCHA: paced by the pass that watches the player (`ffplay_window::try_apply_noactivate_style`):
/// while a swap waits it costs a client read, one bounded `vo-configured` read for a piped player
/// (`pin_film_host::the_players_output_is_configured`), and a paced sample/report read otherwise;
/// otherwise only the resize gate and record locks. A resize gesture holds the swap off.
///
/// GOTCHA: a source that never reaches its client or never draws keeps the old picture drawing during
/// the wait (`thumbnail source not ready cli WxH asked WxH`, on change and once a second); at
/// `VIDEO_START_WAIT_SECS` it changes hands anyway (`thumbnail source never drew after Nms, swapping
/// anyway` / `thumbnail source still not ready after Nms: ...`) — never leaving the old picture to a
/// player that is ending.
pub(super) fn hand_the_picture_over(host: HWND) {
    if pin_film_host::a_resize_drag_is_live() {
        return;
    }
    let Some(pending) = THUMBNAIL_ADOPTION
        .lock()
        .ok()
        .and_then(|adoption| adoption.pending_source)
    else {
        return;
    };
    let current = SOURCE.load(Ordering::SeqCst);
    if pending.source == 0 || current != pending.source {
        // The record names a window this road has left: there is nothing to hand over.
        forget_the_pending_source_of(pending.source, pending.process);
        return;
    }
    let source = HWND(pending.source as *mut _);
    // Safety: the handle is one a player made and this module adopted, and the question is about it.
    if !unsafe { IsWindow(source) }.as_bool() {
        forget_the_pending_source_of(pending.source, pending.process);
        return;
    }
    // A source registered the moment it was adopted has nothing to swap to: the picture was never
    // taken down for it, so there is no second registration to make or let go of. Swapping it for
    // itself would re-make the registration under the pin's picture — the black band the swap
    // exists to avoid. What this pass still owes it is the drawn answer (`the_source_drew`).
    let already_the_picture = THUMBNAIL
        .lock()
        .ok()
        .is_some_and(|held| held.registration != 0 && held.registered == pending.source);
    if already_the_picture {
        if let Some((width, height)) = unsafe { client_size(source) } {
            // Already the picture and drawn: nothing is left waiting. A kept pending record would
            // make `the_source_is_taking_the_picture_over` answer yes for this very source, holding
            // back the placement of a re-adoption for a handover that never comes (see
            // `adopt_the_source`). An absent record counts as drawn for the host's show (see
            // `the_picture_is_composed_in`).
            if the_source_drew(pending, source, (width.max(1), height.max(1))) {
                forget_the_pending_source_of(pending.source, pending.process);
            }
        }
        return;
    }
    // Still waiting for its own size: nothing to be ready for yet (see
    // `place_the_source_when_the_player_answers`).
    let Some(shape) = pending.placed else {
        return;
    };
    let live = unsafe { client_size(source) };
    let sized = the_source_can_draw(live, shape, pending.process);
    // A source with a pipe is taken as drawn here (`mpv_ipc::answers_properties`); its frame was
    // gated by `the_source_can_draw` (`the_players_output_is_configured`). A pipe-less source is
    // decided by `the_source_drew` (model loading report, else paced pixel sample).
    let ready = sized && the_source_drew(pending, source, shape.client);
    let waited = pending.since.elapsed();
    if !ready {
        note_the_source_not_ready(pending, live);
        if waited < Duration::from_secs(VIDEO_START_WAIT_SECS) {
            return;
        }
        if sized {
            // Sized but not drawn: the box is right and the picture has not come (a black opening
            // frame, or a surface the sample cannot read). Swapping anyway is the one answer that
            // never leaves the old picture to a player that is ending.
            note_pin_trace!(
                "thumbnail source never drew after {}ms, swapping anyway",
                waited.as_millis(),
            );
        } else {
            note_pin_trace!(
                "thumbnail source still not ready after {}ms: the picture changes hands anyway rather \
                 than leaving the one before it to a player that is ending",
                waited.as_millis(),
            );
        }
    }

    let Ok(mut held) = THUMBNAIL.lock() else {
        return;
    };
    let old = *held;
    // The new source's pair first: nothing of the old registration is touched until the Shell has
    // taken the new one.
    held.registration = 0;
    held.registered = 0;
    held.shown = None;
    held.source = Some(shape);
    settle_the_registration(&mut held, host);
    if held.registration == 0 {
        // A registration the Shell refused is not a swap: restore the standing picture; the pending
        // record stays, so a later pass retries.
        *held = old;
        REGISTERED_HOST.store(old.host, Ordering::SeqCst);
        return;
    }
    let_the_registration_go(old.registration);
    let swapped = held.registered;
    drop(held);
    // `STILL_HOST`/`STILL_PID` cleared: the new registration already composes over the still this
    // app painted (`stand_the_outgoing_picture_from_its_dc`), so no clear is needed.
    STILL_HOST.store(0, Ordering::SeqCst);
    STILL_PID.store(0, Ordering::SeqCst);
    forget_the_pending_source_of(pending.source, pending.process);
    // Both players' pids in the swap line: a handover onto a dead window is invisible in a pair of
    // handles.
    note_pin_trace!(
        "thumbnail swapped old {:?} pid {} new {:?} pid {} after {}ms",
        HWND(old.registered as *mut _),
        old.source.map_or(0, |shape| shape.process),
        HWND(swapped as *mut _),
        pending.process,
        waited.as_millis(),
    );
    // The host's retained cover goes with the registration that covers it: from here the Shell
    // draws the replacement over that box; a cover left standing would be repainted over it on the
    // next erase or paint (see `pin_film_host::put_the_cover_away`).
    pin_film_host::put_the_cover_away();
    // The band owes a repaint for the picture it now stands over: `note_the_band_has_a_picture`
    // repaints only on a false->true claim of `holds_the_band`, so the explicit debt covers a swap
    // onto an already-claimed band (a band painted for the wait would otherwise keep that paint;
    // see `pin_film_host::the_band_owes_a_repaint`).
    pin_film_host::note_the_band_has_a_picture();
    pin_film_host::the_band_owes_a_repaint();
    // The still probe's measurement closes on the same step (see `still_probe::note_swapped`).
    super::still_probe::note_swapped();
    // The replacement is the picture, so the relaunch that began it is over: until this line the
    // in-flight record is a player a newer gesture may kill; from here it is the source the host
    // draws (see `pin_playback::settle_the_published_relaunch`).
    pin_playback::settle_the_published_relaunch(pending.process);
    // Where a seek is what asked for this source, write the seek's own picture line (the frame a
    // seek lands on); the reason is consumed (`take_the_last_restart_reason` swaps it to 0) so it
    // cannot be read as a second seek's.
    if pin_playback::take_the_last_restart_reason() == Some(pin_playback::RestartReason::Seek) {
        note_the_seek_picture(
            pending.process,
            pin_playback::pinned_playhead().unwrap_or(0.0),
        );
    }
}

/// Whether a source adopted to take the picture over can draw the frame it was placed for:
/// `live == Some(shape.client) && pin_film_host::the_players_output_is_configured(process)`.
///
/// CONTRACT: a piped player must answer `vo-configured == "true"`; a pipe-less player passes on the
/// client check alone. XREF: `pin_film_host::the_hosted_frame_is_presented` without its `time-pos`
/// second (a replacement is begun at a seek's/cue's second; this pass has no second to hold it to).
fn the_source_can_draw(live: Option<(i32, i32)>, shape: SourceShape, process: u32) -> bool {
    live == Some(shape.client) && pin_film_host::the_players_output_is_configured(process)
}

/// Whether a handover's source has drawn a frame; latched in `PendingSource.drew`.
///
/// CONTRACT: `pending.drew` stays true once set. A piped player (`mpv_ipc::answers_properties`) counts
/// as drawn — its frame is gated by `the_source_can_draw` (`the_players_output_is_configured`). Else
/// `a_models_loading(f3d_load::the_load_of(pid), pending.since, now)`: `Waiting` -> `false` (no sample,
/// no latch); `Loaded` -> `true`; `Unreported` -> `the_source_sample(source, client)`, paced to one per
/// `SOURCE_DREW_EVERY` from `pending.sampled`.
///
/// WHY the model report (see `f3d_load`): a scene clears its surface to the backdrop colour first, so
/// a lit pixel is the grey rectangle the old gate showed; `100%` is the file loaded and
/// `MODEL_LOAD_GRACE` after marker and `placed` is the first frame. A silent viewer is sampled like a
/// film.
///
/// CONTRACT: after the early returns the answer is latched on the matching `PendingSource` (`sampled =
/// Some(now)`, `drew |= drew`) because `the_picture_is_composed_in` reads `pending.drew` too; traces
/// `thumbnail source drew after Nms` once.
fn the_source_drew(pending: PendingSource, source: HWND, client: (i32, i32)) -> bool {
    // A source with a pipe is taken as drawn here instead of sampled (`the_source_can_draw` asks
    // its `vo-configured`), and a source that has drawn once has drawn (`pending.drew`).
    let answered = pending.drew || mpv_ipc::answers_properties(pending.process);
    let now = Instant::now();
    // Latched on the matching pending record (the early returns above do not latch): the host's
    // show reads `pending.drew`, not only the swap does (see `the_picture_is_composed_in`).
    let drew = if answered {
        true
    } else {
        match a_models_loading(f3d_load::the_load_of(pending.process), pending.since, now) {
            // Still loading: no sample and no latch, so the pacing is not spent on a model whose
            // file has nothing of its own to show yet.
            AViewersLoading::Waiting => return false,
            AViewersLoading::Loaded => true,
            AViewersLoading::Unreported => {
                if pending
                    .sampled
                    .is_some_and(|sampled| now.duration_since(sampled) < SOURCE_DREW_EVERY)
                {
                    return false;
                }
                the_source_sample(source, client)
            }
        }
    };
    if let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() {
        if let Some(waiting) = adoption.pending_source.as_mut().filter(|waiting| {
            waiting.source == pending.source && waiting.process == pending.process
        }) {
            waiting.sampled = Some(now);
            waiting.drew |= drew;
        }
    }
    if drew && !answered {
        note_pin_trace!(
            "thumbnail source drew after {}ms",
            pending.since.elapsed().as_millis(),
        );
    }
    drew
}

/// What a viewer's own loading report says about whether its source has a scene in it.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum AViewersLoading {
    /// `load.loaded` marker arrived and `MODEL_LOAD_GRACE` has run from both the marker and the
    /// report's `placed` argument: the renderer has had its first frame.
    Loaded,
    /// Report still coming: no marker yet within the wait bound, or marker seen with a grace still
    /// running; nothing of the picture is owed yet.
    Waiting,
    /// No report worth waiting on: no record for this pid (not a viewer of this app's), silence past
    /// `MODEL_REPORT_WAIT`, reporting but no marker by `MODEL_LOAD_CAP`, or the pipe ended
    /// (`load.ended`) without a marker. Pixels are the only answer left (`the_source_has_lit_pixels`).
    Unreported,
}

/// Decision rule for `the_source_drew`: what a model viewer's `ModelLoad` report says.
///
/// CONTRACT: `load == None` -> `Unreported`. `load.loaded == Some(at)` -> `Loaded` once
/// `now >= at + MODEL_LOAD_GRACE` and `now >= placed + MODEL_LOAD_GRACE`, else `Waiting`. With no
/// marker: `Unreported` when `load.ended` or `now >= load.begun + waited`, else `Waiting`; `waited`
/// is `MODEL_LOAD_CAP` when `load.reported` else `MODEL_REPORT_WAIT`.
///
/// WHY both graces: a loaded file is not yet a drawn scene, and a report from before the window was at
/// its box says nothing about what it shows now (`placed` = `PendingSource.since`, adoption time).
/// WHY the bounds: a warning or failed load is a viewer reporting with no progress after it, so
/// `MODEL_LOAD_CAP` falls back to pixels; a format this build's viewer does not report for must still
/// show. A late marker only means the backdrop, then the model: the pixel sample latches `drew` and a
/// source that answered is never sampled again (see `the_source_drew`).
fn a_models_loading(
    load: Option<f3d_load::ModelLoad>,
    placed: Instant,
    now: Instant,
) -> AViewersLoading {
    let Some(load) = load else {
        return AViewersLoading::Unreported;
    };
    if let Some(loaded) = load.loaded {
        let its_grace_has_run = now.saturating_duration_since(loaded) >= MODEL_LOAD_GRACE;
        let the_placements_has_too = now.saturating_duration_since(placed) >= MODEL_LOAD_GRACE;
        return if its_grace_has_run && the_placements_has_too {
            AViewersLoading::Loaded
        } else {
            AViewersLoading::Waiting
        };
    }
    // Silent viewer: wait `MODEL_REPORT_WAIT`; reporting viewer: wait `MODEL_LOAD_CAP` for the
    // marker before pixels are asked instead (both measured from `load.begun`).
    let waited = if load.reported {
        MODEL_LOAD_CAP
    } else {
        MODEL_REPORT_WAIT
    };
    if load.ended || now.saturating_duration_since(load.begun) >= waited {
        return AViewersLoading::Unreported;
    }
    AViewersLoading::Waiting
}

/// `DREW_STAND_IN` (test: `Some(answer)` short-circuits, `None` falls through) else
/// `the_source_has_lit_pixels(source, client)` on the machine's own pixels.
fn the_source_sample(source: HWND, client: (i32, i32)) -> bool {
    #[cfg(test)]
    if let Ok(held) = DREW_STAND_IN.lock() {
        if let Some(answer) = *held {
            return answer;
        }
    }
    // Safety: the handle is one this module adopted from a player's own window.
    unsafe { the_source_has_lit_pixels(source, client) }
}

/// Whether the picture the source of `pid` holds is lit, read now (unpaced):
/// `Some(the_source_sample(source, client))` (`the_source_has_lit_pixels` or the test stand-in
/// `DREW_STAND_IN`) with `client = client_size(source).unwrap_or((0, 0))` clamped per axis to >= 1;
/// `None` when `!the_source_is_up(pid)`.
///
/// Callers: `pin_playback::freeze_the_outgoing_picture` (after suspending FFmpeg's player: `ok` for
/// `Some(true)`, `black` for `Some(false)`, `none` for `None`) and `still_probe::run` (every sample).
/// Reads a few pixels of the window's own DC; a suspended player is asked nothing.
pub(super) fn the_sources_picture_is_lit(pid: u32) -> Option<bool> {
    if !the_source_is_up(pid) {
        return None;
    }
    let source = the_source_window()?;
    // Safety: the handle is the source this module adopted from a player's own window, and the calls
    // read a few of its pixels or report that they cannot.
    let client = unsafe { client_size(source) }.unwrap_or((0, 0));
    Some(the_source_sample(
        source,
        (client.0.max(1), client.1.max(1)),
    ))
}

/// `(visible, layered, topmost)` of `pid`'s source window: `IsWindowVisible` and the
/// `WS_EX_LAYERED` / `WS_EX_TOPMOST` bits of `GetWindowLongPtrW(GWL_EXSTYLE)`; `None` when
/// `!the_source_is_up(pid)`.
///
/// Companion to `the_sources_picture_is_lit`; caller: `still_probe::run` only. Separates a black pin
/// with a lit source (compositor stopped drawing) from a black source (player stopped drawing).
pub(super) fn the_sources_window_facts(pid: u32) -> Option<(bool, bool, bool)> {
    if !the_source_is_up(pid) {
        return None;
    }
    let source = the_source_window()?;
    // Safety: the handle is the source this module adopted from a player's own window, and both
    // questions are about the window rather than changes to it.
    unsafe {
        let visible = IsWindowVisible(source).as_bool();
        let style = GetWindowLongPtrW(source, GWL_EXSTYLE) as u32;
        Some((
            visible,
            style & WS_EX_LAYERED.0 != 0,
            style & WS_EX_TOPMOST.0 != 0,
        ))
    }
}

/// Whether any of five points in the source's client is lit: the only "it has drawn" for a player
/// that answers nothing, paced by `the_source_drew`.
///
/// UNIT: client pixels, dims clamped per axis to >= 1. Points: `(w/4, h/4)`, `(w/2, h/4)`,
/// `(w/2, h/2)`, `(w/4, 3h/4)`, `(3w/4, 3h/4)` — inside the client, away from letterbox corners.
/// Lit = `GetPixel` != `CLR_INVALID` and `pixel & 0x00FF_FFFF != 0`; one lit point answers; `false`
/// when `GetDC` fails. A genuinely black frame (fade, black leader) falls to the `VIDEO_START_WAIT_SECS`
/// bound, which swaps anyway (see `hand_the_picture_over`).
///
/// shortcut: a swapchain-presented picture whose redirection surface is not updated answers black
/// here (such a player waits the bound and is swapped at it); confirm the sample reaches a live
/// FFmpeg window before trusting `thumbnail source drew`, else upgrade to a read of the composed
/// picture.
pub(super) unsafe fn the_source_has_lit_pixels(source: HWND, client: (i32, i32)) -> bool {
    let (width, height) = (client.0.max(1), client.1.max(1));
    let points = [
        (width / 4, height / 4),
        (width / 2, height / 4),
        (width / 2, height / 2),
        (width / 4, height * 3 / 4),
        (width * 3 / 4, height * 3 / 4),
    ];
    // Safety: the handle is a window this module adopted from a player's own, and the calls read a few
    // of its pixels or report that they cannot; the context is given back before this answers.
    unsafe {
        let dc = GetDC(source);
        if dc.is_invalid() {
            return false;
        }
        let lit = points.iter().any(|&(x, y)| {
            let pixel = GetPixel(dc, x, y);
            pixel.0 != CLR_INVALID && pixel.0 & 0x00FF_FFFF != 0
        });
        ReleaseDC(source, dc);
        lit
    }
}

/// Write the handover's `not ready` line (`thumbnail source not ready cli WxH asked WxH`) for the
/// matching pending source: `live` = live client (`None` -> `(0, 0)`), `asked` =
/// `pending.placed.client` (`None` -> `(0, 0)`).
///
/// CONTRACT: written when there is no previous value, when `live` changed, or once a second since the
/// last write; never per frame. Dedupe state: `PendingSource.not_ready = (live, at)`. Silent when the
/// pending record is absent or for another `(source, process)`.
fn note_the_source_not_ready(pending: PendingSource, live: Option<(i32, i32)>) {
    let live = live.unwrap_or((0, 0));
    let asked = pending.placed.map_or((0, 0), |shape| shape.client);
    let now = Instant::now();
    let due = {
        let Ok(mut adoption) = THUMBNAIL_ADOPTION.lock() else {
            return;
        };
        let Some(waiting) = adoption.pending_source.as_mut().filter(|waiting| {
            waiting.source == pending.source && waiting.process == pending.process
        }) else {
            return;
        };
        let due = waiting.not_ready.is_none_or(|(seen, at)| {
            seen != live || now.duration_since(at) >= Duration::from_secs(1)
        });
        if due {
            waiting.not_ready = Some((live, now));
        }
        due
    };
    if due {
        note_pin_trace!(
            "thumbnail source not ready cli {}x{} asked {}x{}",
            live.0,
            live.1,
            asked.0,
            asked.1,
        );
    }
}

/// Trace one bounded read of what the player reports drawing after a seek: source window, sampled
/// client (`cli`), player's picture (`pic`), and placed client (`asked`).
///
/// CONTRACT: `cli!=asked` when the live source client differs from the placed client (a window
/// rescaled on a display change; the crop fits the reported area, see `note_the_crop_area`);
/// `pic!=asked` only when `pic` was actually read — a player that answers nothing (FFmpeg's) writes
/// `pic none` and no mismatch. The line is written once per seek: in place in `pin_playback` for an
/// mpv seek, and at the swap in `hand_the_picture_over` for a relaunch.
///
/// `pic` is read from the source whose registration stands (`the_standing_source`), the caller's
/// `pid` only while nothing is registered, so a line written during a relaunch wait describes the
/// frame on screen and never a window that has drawn nothing.
pub(super) fn note_the_seek_picture(pid: u32, seconds: f64) {
    let asked = THUMBNAIL
        .lock()
        .ok()
        .and_then(|held| held.source)
        .map(|shape| shape.client);
    let standing = the_standing_source();
    let source = standing
        .map(|(window, _)| window)
        .or_else(the_source_window);
    let cli = source.and_then(|source| unsafe { client_size(source) });
    // The picture belongs to the player whose window is on screen; the caller's pid is used only
    // while nothing is registered.
    let pid = standing.map(|(_, process)| process).unwrap_or(pid);
    let pic = the_players_picture_size(pid);
    let differs = match asked {
        Some(asked) if cli != Some(asked) => " cli!=asked",
        Some(asked) if pic.is_some_and(|pic| pic != asked) => " pic!=asked",
        _ => "",
    };
    note_pin_trace!(
        "seek picture cli {} pic {} asked {} source {:?}{differs} second {seconds:.3}",
        a_box_as_text(cli),
        a_box_as_text(pic),
        a_box_as_text(asked),
        source,
    );
}

/// The window the standing registration draws and its player: the picture on screen, where one
/// stands. Host-less variant of `the_standing_source_process` (a seek line is about the film, not a
/// host).
///
/// CONTRACT: `None` unless `registration != 0 && registered != 0 && registered_process != 0`.
/// GOTCHA: unlike `the_standing_source_process` it does not check `IsWindow(registered)` or a host, so
/// a dead handle still answers.
fn the_standing_source() -> Option<(HWND, u32)> {
    let held = THUMBNAIL.lock().ok()?;
    if held.registration == 0 || held.registered == 0 || held.registered_process == 0 {
        return None;
    }
    Some((HWND(held.registered as *mut _), held.registered_process))
}

/// Format a box for a trace line: `{width}x{height}`, or `none` for `None`.
fn a_box_as_text(size: Option<(i32, i32)>) -> String {
    size.map_or_else(
        || "none".to_string(),
        |(width, height)| format!("{width}x{height}"),
    )
}

/// Whether a late-sized film is owed another player ask: `true` once `waited >= LATE_NATIVE_WAIT`
/// (the final ask; if the player still answers nothing, it places at the largest box), else `true`
/// when there was no earlier ask or the last was at least `LATE_NATIVE_EVERY` ago. Caller:
/// `place_the_source_when_the_player_answers`.
fn a_late_placement_is_due(waited: Duration, since_the_last_ask: Option<Duration>) -> bool {
    if waited >= LATE_NATIVE_WAIT {
        return true;
    }
    since_the_last_ask.is_none_or(|since| since >= LATE_NATIVE_EVERY)
}

/// The one box a source is ever asked for: the film's own size at the host corner, scaled
/// proportionally into `largest` (`min(lw/w, lh/h, 1.0)`) and never reshaped.
///
/// CONTRACT: `None` when `placed.is_some()`, `host_origin` is `None`, or `native` is `None`;
/// otherwise `Some((x, y, w, h))` with `w = round(width * scale).clamp(1, largest.0)` and `h`
/// likewise; all sizes clamped to >= 1. UNIT: pixels.
///
/// WHY proportional: per-axis clamping gives the source a shape its film does not have (the player
/// letterboxes the film: margins to exclude, box taller than the work area). One scale keeps the
/// shape, fills the client with the picture, and stays inside the work area (measured failure:
/// `cannot hold the crop on screen`).
///
/// GOTCHA: `placed.is_some() -> None` keeps a source to one placement; press, drag, release and settle
/// go through `settle_the_registration` (`the_band_was_placed`), not this. A second placement is
/// refused in `place_the_source`, not here. A film not yet sized returns `None` rather than a guess
/// (see `the_films_native_size`).
fn the_one_placement(
    placed: Option<SourceShape>,
    host_origin: Option<(i32, i32)>,
    native: Option<(i32, i32)>,
    largest: (i32, i32),
) -> Option<SourceBox> {
    if placed.is_some() {
        return None;
    }
    let (x, y) = host_origin?;
    let (width, height) = native?;
    let (width, height) = (width.max(1), height.max(1));
    let (largest_width, largest_height) = (largest.0.max(1), largest.1.max(1));
    let scale = (f64::from(largest_width) / f64::from(width))
        .min(f64::from(largest_height) / f64::from(height))
        .min(1.0);
    Some((
        x,
        y,
        ((f64::from(width) * scale).round() as i32).clamp(1, largest_width),
        ((f64::from(height) * scale).round() as i32).clamp(1, largest_height),
    ))
}

/// The window system's max-track limit per axis (`SM_CXMAXTRACK`/`SM_CYMAXTRACK`, min 1): the hard
/// ceiling `the_largest_source_box_at` clamps to.
fn the_max_track() -> (i32, i32) {
    // SAFETY: two desktop metric queries; no window needed.
    unsafe {
        (
            GetSystemMetrics(SM_CXMAXTRACK).max(1),
            GetSystemMetrics(SM_CYMAXTRACK).max(1),
        )
    }
}

/// Largest box a source may take on the display containing `point`: that monitor's work area, each
/// axis clamped to `the_max_track()` and at least 1. UNIT: screen pixels.
///
/// WHY work area and not `the_max_track`: max-track adds the window-system border allowance and can
/// exceed the work area; a crop taller than the work area leaves the band outside black (measured
/// `cannot hold the crop on screen` on every 4K film of one run). The smaller limit is the real one.
fn the_largest_source_box_at(point: (i32, i32)) -> (i32, i32) {
    let work = displays::work_area_at(point.0, point.1);
    let (max_track_width, max_track_height) = the_max_track();
    (
        (work.right - work.left).clamp(1, max_track_width),
        work.height().clamp(1, max_track_height),
    )
}

/// `the_largest_source_box_at` at the centre of `host`'s window box; `the_max_track()` when
/// `window_box(host)` fails.
fn the_largest_source_box(host: HWND) -> (i32, i32) {
    let Some((x, y, width, height)) = (unsafe { window_box(host) }) else {
        return the_max_track();
    };
    the_largest_source_box_at((x + width / 2, y + height / 2))
}

/// The box a player of this film is born at: the probe's measured size clamped exactly as
/// `the_one_placement` clamps it, or the drawn box `(box_.2, box_.3)` (each at least 1).
///
/// CONTRACT: `behind_the_host == false` -> drawn box. `cached_video_geometry(path)` not
/// `ProbedGeometry::Measured` -> drawn box. Otherwise the `(w, h)` of `the_one_placement` called with
/// `None`, origin `(0, 0)`, the geometry size and `the_largest_source_box_at(box centre)`; the drawn
/// box when that returns `None`.
///
/// WHY: a source born at the box its one placement will ask for is never resized under the Shell
/// (`size_the_source` is the only call that ever sizes a source); a player begun at the preview's box
/// and grown after its first frame holds a box-sized picture while the crop follows it (black around
/// it — a frame or two at 1080p, seconds at 4K). Callers: `video_playback::start_video_playback_where`
/// (ffplay), `video_playback::start_mpv_video_playback` (mpv), `mpv_resident::serve` (resident).
///
/// XREF: uses the probe's cached measurement, not the player's `video-params`, because it is asked
/// before a player exists; equal except for films the probe crops. An unmeasured film is born at the
/// drawn box and placed later by `place_the_source_when_the_player_answers`; a film drawn over the
/// preview (`behind_the_host == false`) is born at the preview's box.
pub(super) fn the_box_a_source_is_born_at(
    path: &Path,
    behind_the_host: bool,
    box_: (i32, i32, i32, i32),
) -> (i32, i32) {
    let (x, y, width, height) = box_;
    let drawn_in = (width.max(1), height.max(1));
    if !behind_the_host {
        return drawn_in;
    }
    let Some(ProbedGeometry::Measured(geometry)) = cached_video_geometry(path) else {
        return drawn_in;
    };
    // Reuse the_one_placement with a dummy origin (0, 0) so the launch size and the placement's clamp
    // can never drift apart; the origin is not part of the answer asked for here.
    let native = (geometry.width as i32, geometry.height as i32);
    let largest = the_largest_source_box_at((x + width / 2, y + height / 2));
    the_one_placement(None, Some((0, 0)), Some(native), largest)
        .map(|(_, _, width, height)| (width, height))
        .unwrap_or(drawn_in)
}

/// The film's own picture size as the player reports it (`the_players_picture_size`), or the probe's
/// measurement (`the_films_own_size`) when the player has not opened the file yet.
///
/// CONTRACT: up to `NATIVE_SIZE_ASKS` (4) reads; sleeps `NATIVE_SIZE_WAIT` (3 ms) between them only
/// while `mpv_ipc::answers_properties(pid)` (a pipe exists). Always falls back to
/// `the_films_own_size(pid)`; `None` when neither answers. Adoption additionally falls back to
/// `f3d_player::the_box_of_a_model` for a model window (`adopt_the_source`).
///
/// WHY bounded wait: a freshly created player window has not opened the file yet. The wait is on the
/// adoption pass only, never on a drag.
fn the_films_native_size(pid: u32) -> Option<(i32, i32)> {
    for ask in 0..NATIVE_SIZE_ASKS {
        if let Some(size) = the_players_picture_size(pid) {
            return Some(size);
        }
        // GOTCHA: a player without a pipe (FFmpeg's) never answers; skip the sleeps and fall through to the
        // probe's measurement (see `mpv_ipc::answers_properties`).
        if ask + 1 < NATIVE_SIZE_ASKS && mpv_ipc::answers_properties(pid) {
            std::thread::sleep(NATIVE_SIZE_WAIT);
        }
    }
    the_films_own_size(pid)
}

/// The film's own picture size as the probe measured it: `cached_video_geometry` of the file the
/// player `pid` was begun for (`the_film_the_player_plays`). Fallback for `the_films_native_size`.
///
/// CONTRACT: `ProbedGeometry::Measured` -> `Some((width, height))`; `Unmeasurable`, no cached entry,
/// or no named file -> `None`. Never asks the player.
///
/// INVARIANT: the probe answers only for the film the player was begun for. During a swap the pin
/// still shows the outgoing file, so its media would size the incoming source by the old film's shape.
fn the_films_own_size(pid: u32) -> Option<(i32, i32)> {
    let path = the_film_the_player_plays(pid)?;
    match cached_video_geometry(&path)? {
        ProbedGeometry::Measured(geometry) => Some((geometry.width as i32, geometry.height as i32)),
        // Unmeasurable is not a size: wait for the player's own answer instead of placing on the shape of
        // a file nothing measured.
        ProbedGeometry::Unmeasurable => None,
    }
}

/// The file `pid` was begun for, from this app's records: hover player ->
/// `hover_film_host::the_hover_players_file`; pin host player ->
/// `pin_film_host::the_hosted_players_file`; else the pin's own media (`pinned_media_owner`) only when
/// `CURRENT_MEDIA`'s video process id equals `pid`.
///
/// CONTRACT: `None` for `pid == 0` or no matching record. INVARIANT: the per-player record keeps a
/// swap's outgoing film from answering for the incoming one (the pin's media is still the outgoing
/// file during a swap; see `the_films_own_size`).
fn the_film_the_player_plays(pid: u32) -> Option<PathBuf> {
    if pid == 0 {
        return None;
    }
    if hover_film_host::hover_film_host_player() == Some(pid) {
        return hover_film_host::the_hover_players_file(pid);
    }
    if let Some(path) = pin_film_host::the_hosted_players_file(pid) {
        return Some(path);
    }
    let (path, _) = pinned_media_owner()?;
    let held = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.video_process.as_ref().map(|process| process.id()))
    });
    (held == Some(pid)).then_some(path)
}

/// The film's drawn picture size from one `video-params` read: `dw`/`dh` (display size, pixel aspect
/// counted), else coded `w`/`h`; a `rotate` with `rem_euclid(180) == 90` (90 or 270) swaps to the
/// drawn shape. UNIT: pixels.
///
/// CONTRACT: `None` for `pid == 0`, a failed read, missing fields, or width/height <= 0.
///
/// GOTCHA: `osd-dimensions` is not this — measured on mpv 0.41.0 it reports the configured output
/// window and its letterbox (`{"w":640,"h":300,...}`), what the box made the picture; the film's own
/// size is `video-params` (see module note and `the_pictures_area`).
fn the_players_picture_size(pid: u32) -> Option<(i32, i32)> {
    if pid == 0 {
        return None;
    }
    let params = mpv_ipc::get_property(pid, "video-params")?;
    let (width, height) = (
        a_node_field(&params, "dw").or_else(|| a_node_field(&params, "w"))?,
        a_node_field(&params, "dh").or_else(|| a_node_field(&params, "h"))?,
    );
    if width <= 0 || height <= 0 {
        return None;
    }
    let turned = a_node_field(&params, "rotate").unwrap_or(0).rem_euclid(180) == 90;
    Some(if turned {
        (height, width)
    } else {
        (width, height)
    })
}

/// One numeric field from a flat mpv node answer: find `"name":`, parse text up to the next `,` or
/// `}` with `a_pixel_count`. No JSON parser (see `mpv_ipc::reply_data` for the envelope).
fn a_node_field(object: &str, name: &str) -> Option<i32> {
    let key = format!("\"{name}\":");
    let after = object.find(&key)? + key.len();
    a_pixel_count(object[after..].split([',', '}']).next()?)
}

/// Parse a property scalar as a pixel count: trim, parse `f64` (mpv may write whole numbers as
/// floats), round to `i32`; `None` only when not parseable.
fn a_pixel_count(answer: &str) -> Option<i32> {
    answer
        .trim()
        .parse::<f64>()
        .ok()
        .map(|value| value.round() as i32)
}

/// Show or hide the source window with the host it is drawn in (`ShowWindowAsync`, posted for the
/// reason every cross-process call here is — see `adopt_the_source`).
///
/// INVARIANT: a hidden source is a thumbnail the Shell stops drawing, so the source is shown/hidden
/// with its host and never hidden while the host stays up. Callers:
/// `pin_film_host::set_the_pin_film_host_visible` (mirrors host visibility) and
/// `pin_film_host::take_down_the_pin_film_host` (`false` before the host is destroyed).
///
/// WHY the remembered ask (`THUMBNAIL_TRACKING.source_show`, also set by `note_where_the_source_stands`
/// and cleared by `let_the_picture_go`): `ShowWindowAsync` crosses processes and a hide/show can still
/// be in flight; comparing `IsWindowVisible` would see the stale state and let a queued hide land after
/// a show (host up, black band). Comparing the last `(source, visible)` ask costs one comparison and
/// no message on every tick.
pub(super) fn set_the_source_visible(visible: bool) {
    let Some(source) = the_source_window() else {
        return;
    };
    let number = source.0 as isize;
    let asked = THUMBNAIL_TRACKING
        .lock()
        .ok()
        .and_then(|tracking| tracking.source_show);
    if asked == Some((number, visible)) {
        return;
    }
    if let Ok(mut tracking) = THUMBNAIL_TRACKING.lock() {
        tracking.source_show = Some((number, visible));
    }
    // SAFETY: the handle is a window this module adopted, and the requested show state is the pin's own.
    let _ = unsafe { ShowWindowAsync(source, if visible { SW_SHOWNOACTIVATE } else { SW_HIDE }) };
}

/// Drop the thumbnail registration and its state for a passing pin/film: trace `reason`, unregister
/// via `let_the_picture_go`, clear `STILL_HOST`/`STILL_PID`, forget `still_probe`, reset
/// `THUMBNAIL_TRACKING.held_frames`, mark the band as owing a repaint.
///
/// CONTRACT: callers: `pin_film_host::take_the_film_off_the_band`,
/// `pin_film_host::take_down_the_pin_film_host`, `forget_the_thumbnail_of` (host gone), test
/// `forget_the_thumbnail`. A registration on a dead host leaks Shell resources; dropping it without a
/// repaint leaves black (see `pin_film_host::the_band_owes_a_repaint`).
pub(super) fn forget_the_thumbnail_because(reason: &str) {
    note_pin_trace!("forget thumbnail (reason={reason})");
    let_the_picture_go();
    STILL_HOST.store(0, Ordering::SeqCst);
    STILL_PID.store(0, Ordering::SeqCst);
    // still_probe's measurement goes with the pin.
    super::still_probe::forget("the pin is going");
    if let Ok(mut tracking) = THUMBNAIL_TRACKING.lock() {
        // The next pin opens its own held-frame second.
        tracking.held_frames = HeldFrames::default();
    }
    // INVARIANT: a standing registration is a picture, so dropping it changes the band; the caller's
    // fill must be repainted rather than left over the last paint (see
    // `pin_film_host::the_band_owes_a_repaint`).
    pin_film_host::the_band_owes_a_repaint();
}

/// Test-only door to `forget_the_thumbnail_because` with the suite's reason; app roads must call
/// `forget_the_thumbnail_because` with their own.
#[cfg(test)]
pub(super) fn forget_the_thumbnail() {
    forget_the_thumbnail_because("the caller let the picture go");
}

/// Clear the thumbnail record and unregister: `THUMBNAIL` -> `Thumbnail::NOTHING` (registration
/// unregistered), forget the late placement, pending source (`arm_the_pending_source`) and picture
/// area, clear `REGISTERED_HOST`, `SOURCE`, `SOURCE_PROCESS` and `THUMBNAIL_TRACKING.source_show`.
///
/// Caller: `forget_the_thumbnail_because` only. Does not touch `STILL_HOST`/`STILL_PID`, `still_probe`
/// or `held_frames` (its caller does); a still cover uses `let_the_registration_go_for_a_still`.
fn let_the_picture_go() {
    if let Ok(mut held) = THUMBNAIL.lock() {
        let registration = held.registration;
        *held = Thumbnail::NOTHING;
        let_the_registration_go(registration);
    }
    // The film's late placement, pending source (`arm_the_pending_source`) and reported picture area go
    // with the window they were waiting for.
    forget_the_late_placement();
    forget_the_pending_source();
    forget_the_pictures_area();
    REGISTERED_HOST.store(0, Ordering::SeqCst);
    SOURCE.store(0, Ordering::SeqCst);
    SOURCE_PROCESS.store(0, Ordering::SeqCst);
    if let Ok(mut tracking) = THUMBNAIL_TRACKING.lock() {
        // Forget the show ask: this window is nobody's source now (see `set_the_source_visible`).
        tracking.source_show = None;
    }
}

/// Unregister the outgoing player's registration so a cover can stand where it was, without dropping a
/// pending replacement's placement.
///
/// CONTRACT: `THUMBNAIL` -> `Thumbnail::NOTHING` + unregister; forget the late placement; clear
/// `REGISTERED_HOST`. If `THUMBNAIL_ADOPTION.pending_source` is `Some`, keep its record and placement
/// (asking for it again is the flash `place_the_source` avoids); otherwise clear pending source,
/// `SOURCE` and `SOURCE_PROCESS`. `STILL_HOST`/`STILL_PID` are set by the caller (`stand_the_still`),
/// and `a_still_stands` holds registration back in `adopt_the_source` and `the_band_was_placed`.
fn let_the_registration_go_for_a_still() {
    if let Ok(mut held) = THUMBNAIL.lock() {
        let registration = held.registration;
        *held = Thumbnail::NOTHING;
        let_the_registration_go(registration);
    }
    forget_the_late_placement();
    REGISTERED_HOST.store(0, Ordering::SeqCst);
    if !THUMBNAIL_ADOPTION
        .lock()
        .is_ok_and(|adoption| adoption.pending_source.is_some())
    {
        forget_the_pending_source();
        SOURCE.store(0, Ordering::SeqCst);
        SOURCE_PROCESS.store(0, Ordering::SeqCst);
    }
}

/// Drop the thumbnail if it is drawn in `host` (`REGISTERED_HOST == host`), because the host is going:
/// callers `hover_film_host` and `pin_film_host` (a previous pin host being destroyed).
pub(super) fn forget_the_thumbnail_of(host: HWND) {
    let drawn_in = REGISTERED_HOST.load(Ordering::SeqCst) == host.0 as isize;
    if drawn_in {
        forget_the_thumbnail_because("the host it was drawn in has gone");
    }
}

/// Host of the relaunch cover, or 0 when none stands: a picture of this app's own where the
/// registration drew, keeping a new source from taking the box (`the_picture_is_standing`,
/// `adopt_the_source`, `the_band_was_placed`, `place_the_source_when_the_player_answers`). Cleared by
/// `forget_the_thumbnail_because`, `hand_the_picture_over`, `reset_thumbnail_state`.
static STILL_HOST: AtomicIsize = AtomicIsize::new(0);

/// Player the standing still was captured from, or 0 when none stands: `adopt_the_source` refuses that
/// pid again (its player is ended inside `stand_the_still`, but a pass can arrive before the window is
/// gone). Cleared with `STILL_HOST`.
static STILL_PID: AtomicU32 = AtomicU32::new(0);

/// Whether a relaunch cover is standing (`STILL_HOST != 0`).
pub(super) fn a_still_stands() -> bool {
    STILL_HOST.load(Ordering::SeqCst) != 0
}

/// Capture the outgoing player's frame from the source window's own DC and paint it as the pin's
/// cover: the `RHP_FREEZE=dc` road, the default (`pin_playback::FreezeRoad`).
///
/// WHY the source's own DC, not the screen nor a presented frame: the source wears `WS_EX_LAYERED`
/// at alpha 1/255, so a screen `BitBlt` is black, and a D3D window answers an ask for its last frame
/// with black or nothing (see `surfaces`). The source's client DC still holds the frame the player
/// drew; `still_probe` already reads it at 20 Hz through the covered gap
/// (`the_sources_picture_is_lit` -> `the_source_has_lit_pixels`).
///
/// UNIT/time: one `BitBlt`, ~1 ms, taken at the release; nothing decoded, nothing waited.
///
/// CONTRACT: `false` (no cover for this relaunch) when the pin has no host or `capture_the_sources_dc`
/// rejects the frame (see `THE_DC_STILL_MIN_LIT_SHARE`): nothing painted, unregistered or ended, and the
/// outgoing player keeps drawing until its replacement does. Otherwise `stand_the_still` runs: cover
/// into host, repaint without erase, `DwmFlush`, registration released, player ended (ORDER is
/// load-bearing there).
pub(super) fn stand_the_outgoing_picture_from_its_dc(pid: u32, seconds: f64) -> bool {
    let Some(host) = pin_film_host::film_host() else {
        note_pin_trace!(
            "placeholder unavailable pid {pid}: the pin has no host to paint a still in"
        );
        return false;
    };
    // still_probe's measurement of the covered gap starts where the cover does.
    super::still_probe::start(pid);
    let Some(((width, height), pixels)) = capture_the_sources_dc(pid) else {
        note_pin_trace!("placeholder unavailable pid {pid}: the old picture plays on");
        return false;
    };
    stand_the_still(host.0 as isize, pid, (width, height), pixels, seconds)
}

/// File name of the captured frame dumped beside the trace log in `%TEMP%` (see `dump_the_frame`).
const THE_DC_STILL_PNG: &str = "rhp-pin-dc-still.png";

/// Minimum lit share of a captured frame's sampled grid for it to count as a picture: 2% of the 16x16
/// `still_probe::GRID` (= at least 6 of 256 points lit; integer percentage).
///
/// WHY: rejects the all-zero frame of an empty, dead or never-drawn window while accepting a dark frame
/// (its pixels are small numbers, not zeros). A fraction rather than one lit point as the readiness
/// probe `the_source_has_lit_pixels` accepts, because a stale surface can hold one bright pixel and a
/// cover painted from it is a black band with a speck in it.
const THE_DC_STILL_MIN_LIT_SHARE: u32 = 2;

/// Copy the source's client DC into a DIB and gate it as a picture: `Some(((w, h), pixels))` with
/// opaque BGRA pixels, or `None` when `the_source_is_up` fails, `client_size`/`DibSurface::create`
/// fails or the client is empty, `GetDC`/`BitBlt` fails, or `the_frames_lit_share` is under
/// `THE_DC_STILL_MIN_LIT_SHARE` (see `stand_the_outgoing_picture_from_its_dc`).
fn capture_the_sources_dc(pid: u32) -> Option<((u32, u32), Vec<u8>)> {
    let begun = Instant::now();
    if !the_source_is_up(pid) {
        return None;
    }
    let source = the_source_window()?;
    // SAFETY: the handle is the source this module adopted from a player's own window.
    let (width, height) = unsafe { client_size(source) }.filter(|(w, h)| *w > 0 && *h > 0)?;
    let surface = DibSurface::create(width as u32, height as u32)?;
    // SAFETY: the contexts are the source's own client and this call's surface, one `SRCCOPY` between
    // them; the source DC is released before returning.
    let copied = unsafe {
        let dc = GetDC(source);
        if dc.is_invalid() {
            return None;
        }
        let copied = BitBlt(surface.dc, 0, 0, width, height, dc, 0, 0, SRCCOPY).is_ok();
        ReleaseDC(source, dc);
        // GOTCHA: GDI batches; the pixels read next come from memory, not a GDI call, so flush first.
        let _ = GdiFlush();
        copied
    };
    if !copied {
        note_pin_trace!("still captured from the source dc pid {pid}: the copy failed");
        return None;
    }
    // `DibSurface::pixels` returns opaque BGRA at the surface's size — the shape the cover is put in as.
    let pixels = surface.pixels();
    let lit = the_frames_lit_share(&pixels, width as u32, height as u32);
    note_pin_trace!(
        "still captured from the source dc pid {pid} {width}x{height} lit={lit}% in {}ms",
        begun.elapsed().as_millis(),
    );
    if lit < THE_DC_STILL_MIN_LIT_SHARE {
        note_pin_trace!(
            "still captured from the source dc pid {pid} rejected: lit={lit}% is under {THE_DC_STILL_MIN_LIT_SHARE}%, so it is not a picture"
        );
        return None;
    }
    // A run compares the checksum and size against a frame decoded at the same second; the PNG beside
    // the trace log is the picture itself (see `dump_the_frame`).
    if super::pin_trace::asked() {
        let dumped = dump_the_frame(&pixels, width as u32, height as u32);
        note_pin_trace!(
            "still captured frame pid {pid} {width}x{height} checksum={:016x} png={}",
            the_frames_checksum(&pixels),
            if dumped { THE_DC_STILL_PNG } else { "-" },
        );
    }
    Some(((width as u32, height as u32), pixels))
}

/// Percentage (integer, floor) of a 16x16 `still_probe::GRID` grid over the inner half of an opaque
/// BGRA frame whose R/G/B bytes are non-zero. UNIT: percent 0..=100.
///
/// CONTRACT: 0 for zero width/height or `pixels.len() < width*height*4`. WHY inner half: a player's
/// border and letterbox sit at the edges and would read as a picture on a black frame.
fn the_frames_lit_share(pixels: &[u8], width: u32, height: u32) -> u32 {
    let grid = super::still_probe::GRID;
    if width == 0 || height == 0 || pixels.len() < width as usize * height as usize * 4 {
        return 0;
    }
    let stride = width as usize * 4;
    let (left, right) = (width / 4, width * 3 / 4);
    let (top, bottom) = (height / 4, height * 3 / 4);
    let mut lit = 0;
    for row in 0..grid {
        let y = top + (bottom - top) * row / grid;
        for column in 0..grid {
            let x = left + (right - left) * column / grid;
            let at = y as usize * stride + x as usize * 4;
            if pixels[at] | pixels[at + 1] | pixels[at + 2] != 0 {
                lit += 1;
            }
        }
    }
    lit * 100 / (grid * grid)
}

/// 64-bit FNV-1a over the frame's bytes (offset basis `0xcbf29ce484222325`, prime `0x100000001b3`):
/// the number a run compares against a frame decoded at the same second (see `dump_the_frame`).
fn the_frames_checksum(pixels: &[u8]) -> u64 {
    pixels.iter().fold(0xcbf2_9ce4_8422_2325, |hash, byte| {
        (hash ^ u64::from(*byte)).wrapping_mul(0x0000_0100_0000_01b3)
    })
}

/// Dump a captured frame as an opaque RGBA PNG in `%TEMP%` beside the trace log as `<THE_DC_STILL_PNG>`:
/// `DibSurface::pixels` gives opaque BGRA (GDI writes no alpha; `pixels()` forces 255), so B/R are
/// swapped and alpha written `0xFF` for `image::save_buffer`. Returns whether the write succeeded.
///
/// Measurement dump only: one file, overwritten by each capture, nothing reads it back.
fn dump_the_frame(pixels: &[u8], width: u32, height: u32) -> bool {
    let rgba: Vec<u8> = pixels
        .as_chunks::<4>()
        .0
        .iter()
        .flat_map(|bgra| [bgra[2], bgra[1], bgra[0], 0xFF])
        .collect();
    image::save_buffer(
        std::env::temp_dir().join(THE_DC_STILL_PNG),
        &rgba,
        width,
        height,
        image::ExtendedColorType::Rgba8,
    )
    .is_ok()
}

/// Paint a captured frame as the pin's cover, let the registration go, then end the player — in that
/// order, which is the correctness of the cover.
///
/// ORDER (load-bearing): `pin_film_host::put_the_cover_in` -> repaint without erase
/// (`InvalidateRect(host, None, false)` + `UpdateWindow`; `pin_film_host::answer_the_paint_of_a_cover`)
/// -> `DwmFlush` -> `let_the_registration_go_for_a_still` -> `STILL_PID`/`STILL_HOST` ->
/// `still_probe::note_painted` -> `retire_orphaned_player` + `forget_the_retirement_of`.
/// WHY: a thumbnail composes above host content; unregistering before the paint commits shows the
/// host's black erase; ending the player frees its devices before the replacement needs them.
/// CONTRACT: `false` when width/height is 0 or `pixels` is shorter than `w*h*4`, the host has no
/// non-empty client, or `put_the_cover_in` refuses (host is not `pin_film_host::film_host()`).
/// One trace line per step on success; returns `true`.
fn stand_the_still(
    host: isize,
    pid: u32,
    (width, height): (u32, u32),
    pixels: Vec<u8>,
    at: f64,
) -> bool {
    let expected = width as usize * height as usize * 4;
    // A short frame is a smear rather than a picture: never painted.
    if width == 0 || height == 0 || pixels.len() < expected {
        note_pin_trace!("placeholder unavailable pid {pid}: the frame came back short");
        return false;
    }
    let host = HWND(host as *mut _);
    // SAFETY: the handle is the host this still was captured for, a window of this app's.
    if (unsafe { client_size(host) }).is_none_or(|(width, height)| width <= 0 || height <= 0) {
        note_pin_trace!("placeholder unavailable pid {pid}: the pin has no box to fill");
        return false;
    }
    if !pin_film_host::put_the_cover_in(host, pixels, width, height) {
        note_pin_trace!(
            "placeholder unavailable pid {pid}: the host is not the one it was decoded for"
        );
        return false;
    }
    // INVARIANT: one repaint and no erase; the host's erase is the black a still must never show (see
    // `pin_film_host::answer_the_paint_of_a_cover`).
    unsafe {
        let _ = InvalidateRect(host, None, false);
        let _ = UpdateWindow(host);
    }
    note_pin_trace!("placeholder painted from a still pid {pid} at {at:.3}");
    note_pin_trace!("still painted pid {pid} {width}x{height}");
    // ORDER: commit the paint before releasing the registration, so the switch from the Shell's
    // picture to the cover has no visible gap.
    unsafe {
        let _ = DwmFlush();
    }
    note_pin_trace!("dwm flushed");
    // ORDER: unregister before writing `STILL_PID`/`STILL_HOST`, so the monitor pass cannot adopt the
    // outgoing player back in between. Pin state (what it counted/measured, a pending replacement) is
    // kept: this is the picture only.
    let_the_registration_go_for_a_still();
    STILL_PID.store(pid, Ordering::SeqCst);
    STILL_HOST.store(host.0 as isize, Ordering::SeqCst);
    note_pin_trace!("thumbnail let go for a still pid {pid}");
    super::still_probe::note_painted();
    // The player is ended at once, its file/sound/GPU devices free before the replacement needs them;
    // one already parked in `video_retire` is forgotten rather than ended twice.
    retire_orphaned_player(pid);
    forget_the_retirement_of(pid);
    if pid != 0 {
        note_pin_trace!("outgoing player ended at once pid {pid}");
    }
    true
}

/// Fit a picture of `aspect` inside `box_` and centre it: `(x, y, width, height)`, integer, inside the
/// box, never negative. Non-finite or `<= 0` aspect, or `None`, -> whole box.
///
/// CONTRACT: one axis is the box's, the other is `round(box * aspect)` or `round(box / aspect)` clamped
/// to the box, so at most one pixel out and never a pixel over; inputs clamped to >= 1. UNIT: pixels.
///
/// Callers: `the_pictures_crop` (every `the_thumbnail_box` crop and `pin_film_host::paint_the_cover`)
/// and `place_the_source` (trace picture rect). Pure function of `(aspect, box_)`.
fn a_picture_fitted_to(aspect: Option<f64>, box_: (i32, i32)) -> (i32, i32, i32, i32) {
    let (box_width, box_height) = (box_.0.max(1), box_.1.max(1));
    let (width, height) = match aspect {
        Some(aspect) if aspect.is_finite() && aspect > 0.0 => {
            if (box_width as f64 / box_height as f64) > aspect {
                let width = (box_height as f64 * aspect)
                    .round()
                    .clamp(1.0, box_width as f64);
                (width as i32, box_height)
            } else {
                let height = (box_width as f64 / aspect)
                    .round()
                    .clamp(1.0, box_height as f64);
                (box_width, height as i32)
            }
        }
        _ => (box_width, box_height),
    };
    (
        (box_width - width) / 2,
        (box_height - height) / 2,
        width,
        height,
    )
}

/// What one thumbnail registration draws: the destination box in the host, the source rectangle in
/// the source client, and the area the crop was fitted into.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
struct ThumbnailBox {
    /// Rectangle in the host's client: always the whole client `(0, 0, box_.0, box_.1)` (clamped >= 1;
    /// see `the_thumbnail_box`).
    destination: (i32, i32, i32, i32),
    /// Rect in source-client coordinates as `(left, top, right, bottom)`, inside `client`; `None` when
    /// `aspect` is unknown (the whole client is shown; see `the_thumbnail_box`).
    source: Option<(i32, i32, i32, i32)>,
    /// The area the crop was fitted into (each side >= 1): the source's live client, or the player's
    /// reported output area where that is behind it (`the_pictures_area`); never a box the film was not
    /// drawn in.
    client: (i32, i32),
    /// `true` when the box is larger than the picture on either axis (crop is the whole picture, Shell
    /// upscales) or rounding clipped the crop (`the_crop_filling`). Read by tests only; no trace field
    /// reads it.
    clamped: bool,
}

/// Box the thumbnail shows, filled: destination is the host's whole client (`box_`), source is the
/// picture cropped to the box's shape (`the_pictures_crop(client, box_, aspect)`), so no bar is
/// possible whatever the two shapes are (see `the_crop_filling`).
///
/// CONTRACT: inputs clamped to >= 1; `aspect == None` -> `source: None` (whole client into the whole
/// box; fallback for a shape nothing read). Pure: reads no window and no player; a frame is a function
/// of `(box_, client, aspect)`. `aspect` is the placement constant (`SourceShape::aspect`); `client`
/// is live (`the_pictures_area`) and may change under an external resize.
///
/// WHY fill: a destination fitted to the picture's shape left pillars/letterbox whenever box and film
/// aspects disagreed. A video pin is `PinFrame::Shaped`, so a drag keeps its starting aspect
/// (`pin_geometry::resize_pinned_content`); at rest box aspect == film aspect and the crop is the
/// picture whole.
///
/// INVARIANT: returned through `ThumbnailBox::checked` (debug asserts destination is the whole box and
/// the crop is a non-empty rect inside `client`).
fn the_thumbnail_box(box_: (i32, i32), client: (i32, i32), aspect: Option<f64>) -> ThumbnailBox {
    let client = (client.0.max(1), client.1.max(1));
    let box_ = (box_.0.max(1), box_.1.max(1));
    let (source, clamped) = match aspect {
        Some(_) => {
            let ((left, top, width, height), clamped) = the_pictures_crop(client, box_, aspect);
            (Some((left, top, left + width, top + height)), clamped)
        }
        None => (None, false),
    };
    ThumbnailBox {
        destination: (0, 0, box_.0, box_.1),
        source,
        client,
        clamped,
    }
    .checked(box_)
}

/// Debug invariants of a pair handed to the Shell: destination equals the whole box `(0, 0, w, h)`
/// (each at least 1), and `source` when `Some` is a non-empty rect inside `client`. Nothing is
/// clamped here: a violating crop would sample outside the Shell's surface (a band of desktop), a
/// program error rather than a frame to paint.
impl ThumbnailBox {
    fn checked(self, box_: (i32, i32)) -> Self {
        debug_assert_eq!(
            self.destination,
            (0, 0, box_.0.max(1), box_.1.max(1)),
            "the destination is the whole box the pair was built for"
        );
        debug_assert!(
            self.source.is_none_or(|(left, top, right, bottom)| {
                left >= 0
                    && top >= 0
                    && right > left
                    && bottom > top
                    && right <= self.client.0.max(1)
                    && bottom <= self.client.1.max(1)
            }),
            "the crop {:?} is a non-empty rect inside the client {:?}",
            self.source,
            self.client
        );
        self
    }
}

/// The crop filling a box with a picture inside `client`: `a_picture_fitted_to(aspect, client)` then
/// `the_crop_filling(..., box_)`, returning `((left, top, width, height), clamped)`.
///
/// Callers: `the_thumbnail_box` (registration pair) and `pin_film_host::paint_the_cover` (relaunch
/// cover), so the Shell's crop and the cover are the same rectangle.
pub(super) fn the_pictures_crop(
    client: (i32, i32),
    box_: (i32, i32),
    aspect: Option<f64>,
) -> ((i32, i32, i32, i32), bool) {
    the_crop_filling(a_picture_fitted_to(aspect, client), box_)
}

/// The rect of `picture` (`left, top, width, height` in source-client coordinates) with `box_`'s shape,
/// centred: a wider picture keeps its height and loses sides; a narrower one keeps its width and loses
/// top/bottom.
///
/// CONTRACT: integer, always non-empty and inside `picture`; inputs clamped to >= 1. Returns
/// `(crop, clamped)`: `clamped` is `true` when the box is larger than the picture on either axis
/// (picture whole, Shell upscales — cropping an already-magnified picture only discards pixels), or
/// when rounding was clipped (`crop != asked`, defensive). Read by tests only; no trace field reads it.
fn the_crop_filling(
    picture: (i32, i32, i32, i32),
    box_: (i32, i32),
) -> ((i32, i32, i32, i32), bool) {
    let (left, top, width, height) = picture;
    let (width, height) = (width.max(1), height.max(1));
    let (box_width, box_height) = (box_.0.max(1), box_.1.max(1));
    if box_width > width || box_height > height {
        return ((left, top, width, height), true);
    }
    let (crop_width, crop_height, clamped) =
        if width as f64 / height as f64 > box_width as f64 / box_height as f64 {
            let asked = (height as f64 * box_width as f64 / box_height as f64).round() as i32;
            let crop = asked.clamp(1, width);
            (crop, height, crop != asked)
        } else {
            let asked = (width as f64 * box_height as f64 / box_width as f64).round() as i32;
            let crop = asked.clamp(1, height);
            (width, crop, crop != asked)
        };
    (
        (
            left + (width - crop_width) / 2,
            top + (height - crop_height) / 2,
            crop_width,
            crop_height,
        ),
        clamped,
    )
}

/// The source's live client via `GetClientRect` (`client_size`), or `fallback` when the read fails or
/// either side is `<= 0`; used for the crop and the trace's `cli`.
///
/// Caller: `settle_the_registration` passes `placed.unwrap_or(host client)`, so a failed read keeps the
/// standing pair rather than cropping a client no surface has.
///
/// GOTCHA: a Win32 window question, not a player read; the source is launched borderless (mpv
/// `--no-border` in `video_launch`, ffplay `-noborder` in `video_playback`), so window box == client
/// rect. A window another program resized is answered as it stands — the surface the Shell samples.
fn the_source_client(source: HWND, fallback: (i32, i32)) -> (i32, i32) {
    match unsafe { client_size(source) } {
        Some(client) if client.0 > 0 && client.1 > 0 => client,
        _ => fallback,
    }
}

/// A player's reported drawn area (`osd-dimensions` via `the_outputs_area`) for one source/client,
/// cached in `THUMBNAIL_TRACKING.picture_area` (see `the_pictures_area`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
struct PictureArea {
    source: isize,
    process: u32,
    /// The live client the question was asked of; a changed client is a new question.
    client: (i32, i32),
    /// The player's reported output area, in client coordinates; clamped per axis to `client.max(1)`
    /// (`the_outputs_area`).
    area: (i32, i32),
    /// When this client's first answer was read (kept across re-asks of the same triple). Windows sends
    /// `WM_DPICHANGED` before the player's output follows, so the first answer can be the old display's;
    /// `the_pictures_area` stops re-asking once this is `PICTURE_AREA_SETTLE` old (accepted as the
    /// player's real output), during a live resize drag, or within `PICTURE_AREA_EVERY` of `asked`.
    since: Instant,
    /// When the player was last asked; re-asks of an answer behind its client are paced at
    /// `PICTURE_AREA_EVERY`.
    asked: Instant,
}

/// Clear the cached `PictureArea`: the answer belongs to one film/shape. Callers: `let_the_picture_go`
/// (teardown) and `forget_the_shape_of_another_film` (adopting another window).
fn forget_the_pictures_area() {
    if let Ok(mut tracking) = THUMBNAIL_TRACKING.lock() {
        tracking.picture_area = None;
    }
}

/// What the crop is fitted into: the source's live client, or the output area the player reports
/// drawing into (`osd-dimensions`); the rectangle a film of the source's shape is cropped inside
/// (see `the_thumbnail_box`).
///
/// WHY: a client is where a source was placed, not what its player drew. A player whose video
/// output is a size behind its window (e.g. mpv after `WM_DPICHANGED` rescales the window; see
/// `video_launch::mpv_box_size`) draws into the top-left of a client it has outgrown; a crop fitted
/// to the client is the film's pixels in a field of black. The crop follows the player's reported
/// output area; the film's own shape supplies the margins.
///
/// CONTRACT: `process == 0` or `!mpv_ipc::answers_properties(process)` (e.g. FFmpeg's player) ->
/// `live`. Any failed/empty read (`the_outputs_area` -> `None`) -> `live`. A cached `PictureArea`
/// matching `(source, process, client)` is returned without a read once `area_is_the_client` is
/// true. Reads are synchronous (`mpv_ipc::get_property`, 10 ms `READ_WAIT` + pipe open retries),
/// bounded per call.
///
/// GOTCHA: after a DPI carry the client doubles at once while `osd-dimensions` still reports the
/// old display for 1-6 ms (measured on mpv 0.41.0, 6 of 10 carries). A cached answer that is not
/// `live` is returned until: `since` (first answer for this client) is `PICTURE_AREA_SETTLE` old
/// (then it is accepted as the player's real output, e.g. an externally resized window), a resize
/// drag is live (`pin_film_host::a_resize_drag_is_live`), or less than `PICTURE_AREA_EVERY` passed
/// since `asked`. `a_picture_is_owed_its_answer` tells `ffplay_window::ensure_noactivate_monitor` to
/// poll at the start cadence while the answer is owed; `place_the_source_when_the_player_answers`
/// re-runs `settle_the_registration` on it.
fn the_pictures_area(source: HWND, process: u32, live: (i32, i32)) -> (i32, i32) {
    if process == 0 || !mpv_ipc::answers_properties(process) {
        return live;
    }
    let number = source.0 as isize;
    let now = Instant::now();
    let standing = THUMBNAIL_TRACKING
        .lock()
        .ok()
        .and_then(|tracking| tracking.picture_area);
    if let Some(asked) = standing.filter(|asked| asked.is_about(number, process, live)) {
        if asked.area_is_the_client(live) {
            // The reported area equals live: settled; nothing more is owed.
            return asked.area;
        }
        // GOTCHA: once `since` is `PICTURE_AREA_SETTLE` old, a behind-client answer is the player's real
        // output (e.g. a window resized externally under an output that does not follow); never re-read.
        if now.saturating_duration_since(asked.since) >= PICTURE_AREA_SETTLE {
            return asked.area;
        }
        // GOTCHA: never read the pipe while a resize drag is live (`pin_film_host::a_resize_drag_is_live`):
        // a drag crosses this road on every box step; the monitor re-asks after the gesture.
        if pin_film_host::a_resize_drag_is_live() {
            return asked.area;
        }
        // Pace the re-asks so a monitor passing every few ms does not read the pipe every pass
        // (`PICTURE_AREA_EVERY`, 8 ms).
        if now.saturating_duration_since(asked.asked) < PICTURE_AREA_EVERY {
            return asked.area;
        }
    }
    let since = standing
        .filter(|asked| asked.is_about(number, process, live))
        .map_or(now, |asked| asked.since);
    let Some(area) = the_outputs_area(source, process, live) else {
        return live;
    };
    if let Ok(mut tracking) = THUMBNAIL_TRACKING.lock() {
        tracking.picture_area = Some(PictureArea {
            source: number,
            process,
            client: live,
            area,
            since,
            asked: now,
        });
    }
    area
}

/// UNIT: 8 ms. Re-ask interval for a source whose reported area is behind its client (the first
/// answer after a DPI carry is the display the window left; see `the_pictures_area`).
const PICTURE_AREA_EVERY: Duration = Duration::from_millis(8);

/// UNIT: 100 ms from the first answer (`PictureArea::since`). An answer still behind its client
/// after this is the player's real output, not carry staleness (1-6 ms measured on mpv 0.41.0).
/// See `the_pictures_area`.
const PICTURE_AREA_SETTLE: Duration = Duration::from_millis(100);

impl PictureArea {
    /// Whether this cached answer was asked for the same `(source, process, client)` triple.
    fn is_about(&self, source: isize, process: u32, client: (i32, i32)) -> bool {
        self.source == source && self.process == process && self.client == client
    }

    /// Whether the reported area equals the client (`area == (live.0.max(1), live.1.max(1))`): the
    /// answer a DPI carry waits for. `false` is old-display size or a genuinely smaller output;
    /// `the_pictures_area` tells them apart with `PICTURE_AREA_SETTLE`.
    fn area_is_the_client(&self, live: (i32, i32)) -> bool {
        self.area == (live.0.max(1), live.1.max(1))
    }
}

/// Whether the cached picture-area answer is behind its client and still inside the settle window:
/// `!area_is_the_client(asked.client) && asked.since.elapsed() < PICTURE_AREA_SETTLE`.
///
/// CONTRACT: `false` when no record exists or `try_lock` fails (contended/poisoned); never waits.
/// Callers: `ffplay_window::ensure_noactivate_monitor` passes it as `catching_up` into
/// `ffplay_window::the_monitor_wait` (start cadence); `place_the_source_when_the_player_answers`
/// re-runs `settle_the_registration` while true.
pub(super) fn a_picture_is_owed_its_answer() -> bool {
    THUMBNAIL_TRACKING
        .try_lock()
        .ok()
        .and_then(|tracking| tracking.picture_area)
        .is_some_and(|asked| {
            !asked.area_is_the_client(asked.client) && asked.since.elapsed() < PICTURE_AREA_SETTLE
        })
}

/// `osd-dimensions` `w`/`h` as the area the player's output is configured for, in physical px;
/// `None` when unanswered (read failure, missing or <= 0 `w`/`h`).
///
/// CONTRACT: `w`/`h` equal to `live` -> `Some(live)`. Otherwise when the source display's
/// `displays::dpi_at(client_origin(source))` != 96 (origin unknown -> 96), `w`/`h` are multiplied
/// by `dpi / 96` and rounded; then clamped per axis to `live.max(1)` so no crop names a rect past
/// the surface the Shell samples (see `ThumbnailBox`).
///
/// XREF: this answers what the player drew (crops the source); the film's own size is
/// `video-params` `dw`/`dh` (`the_players_picture_size`, places the source). Margins
/// (`ml`/`mr`/`mt`/`mb`) are ignored on purpose: they are the film's shape fitted into this area,
/// which `a_picture_fitted_to` redoes.
fn the_outputs_area(source: HWND, process: u32, live: (i32, i32)) -> Option<(i32, i32)> {
    let answer = mpv_ipc::get_property(process, "osd-dimensions")?;
    let (width, height) = (a_node_field(&answer, "w")?, a_node_field(&answer, "h")?);
    if width <= 0 || height <= 0 {
        return None;
    }
    if width == live.0 && height == live.1 {
        return Some(live);
    }
    let dpi = unsafe { client_origin(source) }.map_or(96, |(x, y)| displays::dpi_at(x, y));
    let (phys_w, phys_h) = if dpi != 96 {
        let scale = dpi as f64 / 96.0;
        (
            (width as f64 * scale).round() as i32,
            (height as f64 * scale).round() as i32,
        )
    } else {
        (width, height)
    };
    Some((phys_w.min(live.0.max(1)), phys_h.min(live.1.max(1))))
}

/// Drop `held.source` when its `source` differs from the window this record draws, and forget the
/// picture area with it.
///
/// INVARIANT: a `SourceShape` belongs to one film. Dropped at teardown, reset on adopting another
/// window (`note_the_source`), and checked every frame here: a record left by a finished film must
/// never crop the next film's first frames. Traces `thumbnail source shape forgotten` when dropped.
/// Drawn window = `held.registered` if a registration stands, else `SOURCE`; a pending swap's shape
/// is not this record's to drop (see `hand_the_picture_over`).
fn forget_the_shape_of_another_film(held: &mut Thumbnail) {
    // The window the shape must belong to is the one the standing registration draws (`held.registered`),
    // else the current `SOURCE`: a pending swap's shape (`hand_the_picture_over`) must not be dropped.
    let drawn = if held.registration != 0 {
        held.registered
    } else {
        SOURCE.load(Ordering::SeqCst)
    };
    let Some(shape) = held.source.filter(|shape| shape.source != drawn) else {
        return;
    };
    held.source = None;
    forget_the_pictures_area();
    note_pin_trace!(
        "thumbnail source shape forgotten {:?}: it was placed for another film",
        HWND(shape.source as *mut _),
    );
}

/// `DwmUnregisterThumbnail(registration)` (no-op on 0), tracing failure; increments test-only
/// `UNREGISTRATIONS` (`the_unregistrations`) when nonzero, even if the Shell call failed.
fn let_the_registration_go(registration: isize) {
    if registration == 0 {
        return;
    }
    if let Err(err) = unsafe { DwmUnregisterThumbnail(registration) } {
        note_pin_trace!("thumbnail DwmUnregisterThumbnail failed reg {registration:#x}: {err:?}");
    }
    #[cfg(test)]
    UNREGISTRATIONS.fetch_add(1, Ordering::SeqCst);
}

/// Whether `held` must be pointed at `wanted`: `held.registration == 0 || held.shown != Some(wanted)`.
/// CONTRACT: `held.shown` is the only comparison; any destination or crop difference re-points (a
/// stale pair crops off the surface the Shell samples; see `settle_the_registration`).
fn the_registration_wants(held: &Thumbnail, wanted: ThumbnailBox) -> bool {
    held.registration == 0 || held.shown != Some(wanted)
}

/// Register the picture in the host's client, or re-point the existing registration at the current
/// rectangles: destination = host's whole live client, source = crop from
/// `the_thumbnail_box(client, live, held.source.aspect)` (`the_pictures_area`).
///
/// INVARIANT: destination is the host's whole client (no bar possible), the host's erase
/// (`InvalidateRect`) paints that client under the thumbnail, and the crop never names a rect past
/// the sampled surface. On `DwmUpdateThumbnailProperties` failure `held.source` is kept through the
/// reset of `held` to `Thumbnail::NOTHING`; on `DwmRegisterThumbnail` failure `REGISTERED_HOST` is 0.
///
/// ORDER: drop a registration of another host -> resolve drawn `(number, process)` from the standing
/// registration (`held.registered`/`registered_process`) else `SOURCE`/`SOURCE_PROCESS` -> drop a
/// foreign shape (`forget_the_shape_of_another_film`) -> `live`, `shown`, `a_re_point`, crop-area
/// trace -> slide source on-screen -> register if needed, update properties -> note band picture,
/// `InvalidateRect`, trace pair (`note_the_thumbnail_pair`).
///
/// The film's shape is the placement constant; the crop area is what the player reports drawing
/// (`the_pictures_area`), not the placed client. When `!a_re_point`, a held pin-host frame is
/// counted (`note_a_held_frame`) and the function returns.
fn settle_the_registration(held: &mut Thumbnail, host: HWND) {
    if held.registration != 0 && held.host != host.0 as isize {
        let registration = held.registration;
        held.registration = 0;
        held.registered = 0;
        held.shown = None;
        let_the_registration_go(registration);
    }
    held.host = host.0 as isize;
    REGISTERED_HOST.store(held.host, Ordering::SeqCst);

    // The window the standing registration draws, not necessarily the current `SOURCE`: a source
    // adopted to take over is not the picture until ready (see `hand_the_picture_over`).
    let (number, process) = if held.registration != 0 && held.registered != 0 {
        (held.registered, held.registered_process)
    } else {
        (
            SOURCE.load(Ordering::SeqCst),
            SOURCE_PROCESS.load(Ordering::SeqCst),
        )
    };
    if number == 0 {
        return;
    }
    let source = HWND(number as *mut _);
    let Some(client) = (unsafe { client_size(host) }) else {
        return;
    };
    // Drop a shape left by the film that ended before cropping this film's frames
    // (see `forget_the_shape_of_another_film`).
    forget_the_shape_of_another_film(held);
    // Crop area: live source client (`the_source_client`; fallback = placed client, else host client),
    // overridden by the player's reported output area when it answers (`the_pictures_area`). A failed
    // read keeps the fallback so the standing pair holds instead of cropping no surface.
    let placed = held.source.map(|shape| shape.client);
    let source_client = the_source_client(source, placed.unwrap_or(client));
    let live = the_pictures_area(source, process, source_client);
    let shown = the_thumbnail_box(client, live, held.source.and_then(|shape| shape.aspect));
    let a_re_point = the_registration_wants(held, shown);
    note_the_crop_area(live, source_client, placed);
    // Slide the source if the sampled crop would leave the pin monitor's work area; runs even when the
    // pair is unchanged (pin dragged to another monitor; see `keep_the_crop_on_the_screen`).
    keep_the_crop_on_the_screen(host, source, shown, a_re_point);
    if !a_re_point {
        // Count held frames only for a pin host (`pin_film_host::film_host()`), not a hover's host
        // (see `HeldFrames`).
        if pin_film_host::film_host() == Some(host) {
            // `disagrees` = live source client differs from the placed client (external resize, not this
            // app's frame; see `note_the_crop_area`).
            note_a_held_frame(placed.is_some_and(|placed| placed != source_client));
        }
        return;
    }

    if held.registration == 0 {
        #[cfg(test)]
        REGISTRATIONS.fetch_add(1, Ordering::SeqCst);
        let Ok(registration) = (unsafe { DwmRegisterThumbnail(host, source) }) else {
            // A source that made its window but has not presented can be refused by `DwmRegisterThumbnail`;
            // trace the refusal and clear `REGISTERED_HOST` (0). The next `the_band_was_placed` pass retries
            // (`held.registration` is still 0).
            note_pin_trace!(
                "thumbnail register failed host {:?} source {:?}",
                host,
                source,
            );
            REGISTERED_HOST.store(0, Ordering::SeqCst);
            return;
        };
        held.registration = registration;
        held.registered = number;
        held.registered_process = process;
    }

    let (x, y, width, height) = shown.destination;
    let mut properties = DWM_THUMBNAIL_PROPERTIES {
        dwFlags: DWM_TNP_RECTDESTINATION | DWM_TNP_SOURCECLIENTAREAONLY | DWM_TNP_VISIBLE,
        // INVARIANT: destination = host's whole client, unconditionally (see `the_thumbnail_box`).
        rcDestination: RECT {
            left: x,
            top: y,
            right: x + width,
            bottom: y + height,
        },
        rcSource: RECT::default(),
        opacity: 255,
        fVisible: true.into(),
        // INVARIANT: thumbnail samples the player's client area only, never its window frame.
        fSourceClientAreaOnly: true.into(),
    };
    // Source rect = the film's picture inside the client, not the whole client: mpv's letterbox
    // margins around a differently shaped film are not film, and stretching them into the box read as
    // a zoomed-out pin (see `the_thumbnail_box`).
    if let Some((left, top, right, bottom)) = shown.source {
        properties.dwFlags |= DWM_TNP_RECTSOURCE;
        properties.rcSource = RECT {
            left,
            top,
            right,
            bottom,
        };
    }
    if unsafe { DwmUpdateThumbnailProperties(held.registration, &properties) }.is_err() {
        note_pin_trace!(
            "thumbnail properties failed host {:?} box {:?}",
            host,
            client,
        );
        let registration = held.registration;
        // Keep the placement (`held.source`) across the reset: the next registration is cropped by the
        // same shape; a Shell failure is not a reason to fall back to the whole client.
        let source = held.source;
        *held = Thumbnail::NOTHING;
        held.source = source;
        let_the_registration_go(registration);
        REGISTERED_HOST.store(0, Ordering::SeqCst);
        return;
    }
    held.shown = Some(shown);
    // A pin host now holding a registration is the band's picture, whatever the band was painted for
    // during the wait (see `pin_film_host::the_band_is_a_standing_host`).
    if pin_film_host::film_host() == Some(host) && held.registered != 0 {
        pin_film_host::note_the_band_has_a_picture();
    }
    // INVARIANT: erase the host's whole client under the thumbnail (`InvalidateRect(host, None, true)`):
    // the Shell composes the thumbnail over this app's content, so an unerased client shows desktop.
    let _ = unsafe { InvalidateRect(host, None, true) };
    note_the_thumbnail_pair(host, client, live, shown);
}

/// Trace `thumbnail crop area <area> of cli <client> placed <placed>` when the crop inputs differ:
/// `area` = fitted area (`the_pictures_area`), `client` = source live client, `placed` = the
/// placement's client (logged as `client` when `None`).
///
/// CONTRACT: silent when `area == client` and `placed` is `None` or equals `client`; otherwise one
/// line per distinct `CropState` stored in `THUMBNAIL_TRACKING.last_crop_area`, so a drag
/// re-pointing the same state logs once. States arise from external resizes (Windows rescaling mpv;
/// `video_launch::mpv_box_size`) or a player drawing into an area behind its window.
fn note_the_crop_area(area: (i32, i32), client: (i32, i32), placed: Option<(i32, i32)>) {
    if area == client && placed.is_none_or(|placed| placed == client) {
        return;
    }
    let state = CropState {
        area,
        client,
        placed,
    };
    let Ok(mut tracking) = THUMBNAIL_TRACKING.lock() else {
        return;
    };
    if tracking.last_crop_area == Some(state) {
        return;
    }
    tracking.last_crop_area = Some(state);
    let (placed_width, placed_height) = placed.unwrap_or(client);
    note_pin_trace!(
        "thumbnail crop area {}x{} of cli {}x{} placed {}x{}: the film is cropped where its player draws it",
        area.0,
        area.1,
        client.0,
        client.1,
        placed_width,
        placed_height,
    );
}

/// Crop inputs logged by `note_the_crop_area`: `area`, source live `client`, optional `placed` client.
#[derive(Clone, Copy, PartialEq, Eq)]
struct CropState {
    area: (i32, i32),
    client: (i32, i32),
    placed: Option<(i32, i32)>,
}
/// Trace one applied pair: `thumbnail update host WxH+X+Y box WxH dest WxH+X+Y cli WxH pic WxH
/// src WxH+X+Y`.
/// `host` = `window_box(host)` (`GetWindowRect`, includes non-client frame; falls back to `box`),
/// `box` = host client (`GetClientRect`), `dest` = `shown.destination`, `cli` = `live` (fitted
/// area from `the_pictures_area`, not the source's raw live client), `pic` = `shown.client`
/// (`live.max(1)`, the area the crop was built from), `src` = `shown.source` rect or the whole
/// `shown.client` at 0,0 when `shown.source` is `None`. `cli == pic` except for the min-1 clamp;
/// external resizes separating source client from crop area go to `note_the_crop_area`.
fn note_the_thumbnail_pair(host: HWND, client: (i32, i32), live: (i32, i32), shown: ThumbnailBox) {
    let (host_x, host_y, host_width, host_height) =
        unsafe { window_box(host) }.unwrap_or((0, 0, client.0, client.1));
    let (x, y, width, height) = shown.destination;
    let (left, top, right, bottom) = match shown.source {
        Some((left, top, right, bottom)) => (left, top, right, bottom),
        None => (0, 0, shown.client.0, shown.client.1),
    };
    note_pin_trace!(
        "thumbnail update host {}x{}+{}+{} box {}x{} dest {}x{}+{}+{} cli {}x{} pic {}x{} src {}x{}+{}+{}",
        host_width,
        host_height,
        host_x,
        host_y,
        client.0,
        client.1,
        width,
        height,
        x,
        y,
        live.0,
        live.1,
        shown.client.0,
        shown.client.1,
        right - left,
        bottom - top,
        left,
        top,
    );
}

/// Held-frame trace collapse: unchanged-pair frames are counted, not printed.
/// WHY: 2,375 held frames vs 446 updates in one measured run = 84% of lines repeating one fact.
///
/// `a_frame` emits at most one heartbeat line per second (`thumbnail held heartbeat n=<frames>
/// disagrees=<0|1>`); `a_summary` emits one line per settle (`thumbnail held n=<frames>
/// disagrees=<0|1>`) summing every frame held since the last summary.
/// Updates (`note_the_thumbnail_pair`) are never collapsed.
#[derive(Default)]
struct HeldFrames {
    /// Instant the counted second opened (`None` until the first held frame, which opens it silently).
    heartbeat: Option<Instant>,
    in_the_second: u32,
    /// Frames held since the last summary; `disagrees` = any had source client != placed client (see `note_the_crop_area`).
    since_summary: u32,
    disagrees: bool,
}

impl HeldFrames {
    /// Count one held frame (`in_the_second`, `since_summary`, `disagrees |= disagrees`). Returns the
    /// heartbeat line once >= 1 s elapsed since `heartbeat` (resetting `heartbeat` and `in_the_second`);
    /// `None` otherwise, including the frame that opens the second.
    fn a_frame(&mut self, now: Instant, disagrees: bool) -> Option<String> {
        self.in_the_second += 1;
        self.since_summary += 1;
        self.disagrees |= disagrees;
        let opened = *self.heartbeat.get_or_insert(now);
        if now.duration_since(opened) < Duration::from_secs(1) {
            return None;
        }
        let line = format!(
            "thumbnail held heartbeat n={} disagrees={}",
            self.in_the_second, self.disagrees as u8,
        );
        self.heartbeat = Some(now);
        self.in_the_second = 0;
        Some(line)
    }

    /// Summary line for frames held since the last call (`thumbnail held n=... disagrees=...`),
    /// resetting `since_summary` and `disagrees`; `None` when `since_summary == 0`.
    fn a_summary(&mut self) -> Option<String> {
        if self.since_summary == 0 {
            return None;
        }
        let line = format!(
            "thumbnail held n={} disagrees={}",
            self.since_summary, self.disagrees as u8,
        );
        self.since_summary = 0;
        self.disagrees = false;
        Some(line)
    }
}

/// Count one held frame and emit the heartbeat line if owed (`HeldFrames::a_frame`).
/// CONTRACT: no-op unless `pin_trace::asked()` (`RHP_PIN_TRACE`); without trace pays one flag read
/// and stores nothing. Locks `THUMBNAIL_TRACKING` only when trace is on.
fn note_a_held_frame(disagrees: bool) {
    if !super::pin_trace::asked() {
        return;
    }
    if let Ok(mut tracking) = THUMBNAIL_TRACKING.lock() {
        if let Some(line) = tracking.held_frames.a_frame(Instant::now(), disagrees) {
            note_pin_trace!("{}", line);
        }
    }
}

/// Emit the summary owed for held frames since the last settle, then restart counting (see
/// `HeldFrames::a_summary`). Callers: drag release and capture loss (`pin_drag.rs`), pin host
/// teardown (`pin_film_host.rs::take_down_the_pin_film_host`). Locks `THUMBNAIL_TRACKING`.
pub(super) fn settle_the_held_frames() {
    if let Ok(mut tracking) = THUMBNAIL_TRACKING.lock() {
        if let Some(line) = tracking.held_frames.a_summary() {
            note_pin_trace!("{}", line);
        }
    }
}

/// UNIT: 64 px. Slide grid for a moved source so a slow drag toward an edge moves it once per grid
/// step, not every frame (`a_source_axis`, `the_sources_position`).
const SOURCE_STEP: i32 = 64;

/// Why `the_sources_position` wants the source moved; trace phrases are in `keep_the_crop_on_the_screen`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum SourceFit {
    /// Crop left the work area; source slides the shortest way back onto it (grid-rounded).
    Moved,
    /// Crop is longer than the work area on at least one axis (no position holds it whole); source pins to the work-area start on that axis.
    Cramped,
}

/// Slide `source` (never resize) so the rectangle the Shell samples stays inside the work area of
/// the monitor the pin is on (`displays::work_area_at` at the host's centre). `crop` is
/// `shown.source` in source-client coords, or the whole `shown.client` when `shown.source` is `None`.
///
/// WHY: the source is native-sized and does not follow the pin; a crop hanging off-screen is black
/// in the pin (DWM does not compose an off-screen source; see module note). Moving cannot change
/// the crop's content (crop is relative to source client); resizing could, so `move_the_source`
/// carries `SWP_NOSIZE` and posts via `SWP_ASYNCWINDOWPOS`.
///
/// CONTRACT: no move when `the_sources_position` is `None` (crop already inside work area; a
/// centred drag and a still pin never ask). A cramped axis pins the source to the work-area start;
/// if already there nothing moves and the `thumbnail source cannot hold the crop on screen` trace is
/// written only when `a_re_point` (once per settle, not per tick). Any real move traces
/// `thumbnail source moved ... ok <posted>` (`move_the_source` result).
fn keep_the_crop_on_the_screen(host: HWND, source: HWND, shown: ThumbnailBox, a_re_point: bool) {
    let Some((at_x, at_y)) = (unsafe { client_origin(source) }) else {
        return;
    };
    // Sampled rect in source-client coords: shown.source as (l,t,w,h), else whole shown.client (no
    // aspect read; see `the_thumbnail_box`).
    let crop = shown.source.map_or(
        (0, 0, shown.client.0, shown.client.1),
        |(left, top, right, bottom)| (left, top, right - left, bottom - top),
    );
    let Some((host_x, host_y, host_width, host_height)) = (unsafe { window_box(host) }) else {
        return;
    };
    // Work area of the monitor containing the host's centre (not nearest corner): the display the user
    // is dragging across.
    let work = displays::work_area_at(host_x + host_width / 2, host_y + host_height / 2);
    let Some(((to_x, to_y), fit)) = the_sources_position((at_x, at_y), crop, work.region()) else {
        return;
    };

    let (width, height) = (work.right - work.left, work.height());
    let why = match fit {
        SourceFit::Moved => "the crop left the work area",
        SourceFit::Cramped => "the crop is longer than the work area on an axis",
    };
    if (to_x, to_y) == (at_x, at_y) {
        // Cramped with no move possible: trace once per re-point (`a_re_point`), not per tick, rather
        // than drawing black silently.
        if fit == SourceFit::Cramped && a_re_point {
            note_pin_trace!(
                "thumbnail source cannot hold the crop on screen at {},{}: {} (work {}x{}+{}+{})",
                at_x,
                at_y,
                why,
                width,
                height,
                work.left,
                work.top,
            );
        }
        return;
    }

    let asked = move_the_source(source, (to_x, to_y));
    note_pin_trace!(
        "thumbnail source moved {},{} -> {},{} because {} (work {}x{}+{}+{} ok {})",
        at_x,
        at_y,
        to_x,
        to_y,
        why,
        width,
        height,
        work.left,
        work.top,
        asked as u8,
    );
}

/// Position the source must stand at so its sampled rect is wholly inside `work`, and why — or
/// `None` when already inside (see `keep_the_crop_on_the_screen`).
/// UNIT: `crop` = sampled rect in source-client coords `(left, top, width, height)`; `work` =
/// screen `ScreenRegion` `(left, top, right, bottom)`; `at` = current source client origin on screen.
/// Returns the new client origin and `SourceFit`; source size is never returned.
fn the_sources_position(
    at: (i32, i32),
    crop: SourceBox,
    work: ScreenRegion,
) -> Option<((i32, i32), SourceFit)> {
    let (left, top, width, height) = crop;
    let (x, x_cramped) = a_source_axis(at.0, (left, width), (work.0, work.2));
    let (y, y_cramped) = a_source_axis(at.1, (top, height), (work.1, work.3));
    let cramped = x_cramped || y_cramped;
    if (x, y) == at && !cramped {
        return None;
    }
    Some((
        (x, y),
        if cramped {
            SourceFit::Cramped
        } else {
            SourceFit::Moved
        },
    ))
}

/// One axis of `the_sources_position` -> `(position, cramped)`.
/// `at` = current origin coord, `crop = (offset, extent)` (extent >= 1), `work = (start, end)`.
/// Inside `[start - offset, end - offset - extent]` -> `(at, false)`. `high < low` (crop longer than
/// work) -> `(low, true)`. Else the shortest slide to `at.clamp(low, high)`, rounded down to a
/// `SOURCE_STEP` (64) grid; a `low` bound not on the grid rounds up one step, then re-clamped to
/// `[low, high]`. Same grid point across drag frames -> same position, no move.
fn a_source_axis(at: i32, crop: (i32, i32), work: (i32, i32)) -> (i32, bool) {
    let (offset, extent) = (crop.0, crop.1.max(1));
    let low = work.0 - offset;
    let high = work.1 - offset - extent;
    if at >= low && at <= high {
        return (at, false);
    }
    if high < low {
        // No position holds the whole crop: align to `low` (work-area start) so the pin draws from the
        // picture's start rather than a desktop band; caller traces the cramped case.
        return (low, true);
    }
    let wanted = at.clamp(low, high);
    let rounded = wanted.div_euclid(SOURCE_STEP) * SOURCE_STEP;
    let rounded = if wanted == low && rounded != wanted {
        rounded + SOURCE_STEP
    } else {
        rounded
    };
    (rounded.clamp(low, high), false)
}

/// INVARIANT: the only call in this module that sizes the source (flags omit `SWP_NOSIZE`; posted
/// with `SWP_ASYNCWINDOWPOS`). Caller: `place_the_source` only. One placement per film at the film's
/// own size; never resized afterwards (module note).
fn size_the_source(source: HWND, box_: SourceBox) -> bool {
    let (x, y, width, height) = box_;
    debug_assert!(
        width >= 1 && height >= 1,
        "a source is never asked for an empty box"
    );
    unsafe {
        SetWindowPos(
            source,
            HWND::default(),
            x,
            y,
            width,
            height,
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS,
        )
    }
    .is_ok()
}

/// Slide `source` to client origin `at`; never resizes (`SWP_NOSIZE`) and never reorders. One of
/// the three geometry calls (`size_the_source`, `move_the_source`, `lower_the_source`); called by
/// `keep_the_crop_on_the_screen`.
fn move_the_source(source: HWND, at: (i32, i32)) -> bool {
    unsafe {
        SetWindowPos(
            source,
            HWND::default(),
            at.0,
            at.1,
            0,
            0,
            SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS,
        )
    }
    .is_ok()
}

/// Send the source to bottom z-order (`HWND_BOTTOM`, `SWP_NOMOVE | SWP_NOSIZE`, no activate); called by `adopt_the_source`.
fn lower_the_source(source: HWND) {
    let _ = unsafe {
        SetWindowPos(
            source,
            HWND_BOTTOM,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS,
        )
    };
}

/// Screen coords of `hwnd`'s client origin (`ClientToScreen`); `None` on failure.
pub(super) unsafe fn client_origin(hwnd: HWND) -> Option<(i32, i32)> {
    let mut origin = POINT::default();
    (unsafe { ClientToScreen(hwnd, &mut origin) }.as_bool()).then_some((origin.x, origin.y))
}

/// `hwnd` client size `(width, height)` via `GetClientRect`; `None` on failure.
pub(super) unsafe fn client_size(hwnd: HWND) -> Option<(i32, i32)> {
    let mut client = RECT::default();
    (unsafe { GetClientRect(hwnd, &mut client) }.is_ok())
        .then_some((client.right - client.left, client.bottom - client.top))
}

/// `hwnd` window rect `(x, y, width, height)` via `GetWindowRect` (includes non-client frame); `None` on failure.
unsafe fn window_box(hwnd: HWND) -> Option<(i32, i32, i32, i32)> {
    let mut rect = RECT::default();
    (unsafe { GetWindowRect(hwnd, &mut rect) }.is_ok()).then_some((
        rect.left,
        rect.top,
        rect.right - rect.left,
        rect.bottom - rect.top,
    ))
}

#[cfg(test)]
mod tests {
    use super::super::tests::the_room_to_itself;
    use super::*;

    /// Gate on `the_frames_lit_share` (inner-half `still_probe::GRID` 16x16 grid,
    /// `THE_DC_STILL_MIN_LIT_SHARE` = 2%) that keeps a `dc` capture from painting the black band it
    /// exists to prevent: all-zero frame -> 0 and rejected; dark frame(4) -> 100 and passes; one lit
    /// pixel -> 0; zero-size frame -> 0. Also checks FNV-1a checksum equality/inequality.
    #[test]
    fn a_captured_frame_is_a_picture_or_it_is_not_painted() {
        let (width, height) = (64u32, 64u32);
        let frame = |shade: u8| vec![shade; width as usize * height as usize * 4];

        assert_eq!(
            the_frames_lit_share(&frame(0), width, height),
            0,
            "an all-zero surface is what an empty or dead window answers with"
        );
        const {
            assert!(
                0 < THE_DC_STILL_MIN_LIT_SHARE,
                "and it must be rejected rather than painted as a still"
            )
        };
        assert_eq!(
            the_frames_lit_share(&frame(4), width, height),
            100,
            "a genuinely dark scene is small numbers rather than zeros, so it passes the gate"
        );

        // One bright pixel is not a picture: the inner-half 16x16 grid smooths it below 2%.
        let mut speck = frame(0);
        speck[32 * 64 * 4 + 32 * 4] = 0xFF;
        assert!(
            the_frames_lit_share(&speck, width, height) < THE_DC_STILL_MIN_LIT_SHARE,
            "a single lit pixel of a stale surface does not pass for a frame"
        );
        assert_eq!(
            the_frames_lit_share(&frame(0), 0, 0),
            0,
            "and a frame that is not a frame has no share at all"
        );

        // FNV-1a checksum: a run compares a dump against a frame decoded at the same second.
        assert_ne!(
            the_frames_checksum(&frame(0)),
            the_frames_checksum(&frame(4)),
            "two different pictures are two different checksums"
        );
        assert_eq!(
            the_frames_checksum(&frame(0)),
            the_frames_checksum(&frame(0)),
            "and the same picture is the same one"
        );
    }

    /// `a_models_loading` contract: `None` report -> `Unreported` (pixels decide); with a marker ->
    /// `Loaded` only once both marker and placement are `MODEL_LOAD_GRACE` (100 ms) old, else
    /// `Waiting`; without a marker -> `Unreported` when `ended` or waited >= `MODEL_REPORT_WAIT`
    /// (unreported) / `MODEL_LOAD_CAP` (reported), else `Waiting`. Also asserts
    /// `MODEL_LOAD_CAP < VIDEO_START_WAIT_SECS`.
    #[test]
    fn a_models_picture_is_its_viewers_loading_report() {
        let begun = Instant::now();
        let placed = begun + Duration::from_millis(50);
        let report = |reported: bool, loaded: Option<Instant>, ended: bool| f3d_load::ModelLoad {
            reported,
            loaded,
            ended,
            begun,
        };

        assert_eq!(
            a_models_loading(None, placed, placed),
            AViewersLoading::Unreported,
            "a player of another kind's is no report at all: the pixels answer, as they always did"
        );

        assert_eq!(
            a_models_loading(Some(report(false, None, false)), placed, placed + Duration::from_millis(200)),
            AViewersLoading::Waiting,
            "a viewer that has only just been begun is waited for: its first line is 150-200 ms out"
        );
        assert_eq!(
            a_models_loading(
                Some(report(false, None, false)),
                placed,
                begun + MODEL_REPORT_WAIT - Duration::from_millis(1)
            ),
            AViewersLoading::Waiting,
            "and the bound is the bound: nothing at all is not yet a viewer that reports nothing"
        );
        assert_eq!(
            a_models_loading(
                Some(report(false, None, false)),
                placed,
                begun + MODEL_REPORT_WAIT
            ),
            AViewersLoading::Unreported,
            "past it, a viewer that has said nothing is sampled the way a film's source is"
        );
        assert_eq!(
            a_models_loading(Some(report(false, None, true)), placed, placed),
            AViewersLoading::Unreported,
            "and a pipe that closed without the marker is no wait at all, however recently it began"
        );
        assert_eq!(
            a_models_loading(
                Some(report(true, None, false)),
                placed,
                begun + MODEL_REPORT_WAIT * 2
            ),
            AViewersLoading::Waiting,
            "a viewer that is reporting is waited for rather than sampled: a big file is still \
             loading"
        );
        const {
            assert!(
                MODEL_LOAD_CAP.as_secs() < VIDEO_START_WAIT_SECS,
                "the cap must answer inside the bound that ends the wait, or it never answers"
            )
        };
        assert_eq!(
            a_models_loading(
                Some(report(true, None, false)),
                placed,
                begun + MODEL_LOAD_CAP - Duration::from_millis(1)
            ),
            AViewersLoading::Waiting,
            "and it is waited for as long as it keeps reporting, warning lines and all"
        );
        assert_eq!(
            a_models_loading(
                Some(report(true, None, false)),
                placed,
                begun + MODEL_LOAD_CAP
            ),
            AViewersLoading::Unreported,
            "past the cap a report that never reached its marker has nothing left to wait for: a \
             viewer that wrote a warning and no progress is sampled the way a film's source is"
        );

        let loaded = placed + Duration::from_millis(300);
        assert_eq!(
            a_models_loading(
                Some(report(true, Some(loaded), false)),
                placed,
                loaded + MODEL_LOAD_GRACE - Duration::from_millis(1)
            ),
            AViewersLoading::Waiting,
            "a marker inside the grace is a file loaded and not yet a scene drawn"
        );
        assert_eq!(
            a_models_loading(
                Some(report(true, Some(begun), false)),
                placed,
                placed + MODEL_LOAD_GRACE - Duration::from_millis(1)
            ),
            AViewersLoading::Waiting,
            "and a marker from before the placement owes nothing: the grace runs from both ends"
        );
        assert_eq!(
            a_models_loading(
                Some(report(true, Some(loaded), false)),
                placed,
                loaded + MODEL_LOAD_GRACE
            ),
            AViewersLoading::Loaded,
            "a marker and a placement both a grace old is the scene"
        );
        assert_eq!(
            a_models_loading(
                Some(report(true, Some(loaded), true)),
                placed,
                loaded + MODEL_LOAD_GRACE
            ),
            AViewersLoading::Loaded,
            "and a report that closed after its marker is answered by the marker"
        );
    }

    /// `the_registration_wants`: same `shown` -> false; different host box (even 1 px) or source
    /// client -> true; `registration == 0` -> true (see `settle_the_registration`, `the_thumbnail_box`).
    #[test]
    fn a_step_re_points_a_registration_only_where_the_box_changed() {
        let client = (1000, 560);
        let aspect = Some(2595.0 / 1460.0);
        let source = SourceShape {
            source: 0x1000,
            process: 0x10,
            client: (2731, 1536),
            aspect,
        };
        let shown_at = |box_: (i32, i32)| the_thumbnail_box(box_, source.client, source.aspect);
        let shown = shown_at(client);
        let mut holding = Thumbnail {
            host: 0x2000,
            registration: 9,
            registered: source.source,
            registered_process: source.process,
            shown: Some(shown),
            source: Some(source),
        };

        assert!(
            !the_registration_wants(&holding, shown),
            "a tick that found the same box asks nothing"
        );
        assert!(
            the_registration_wants(&holding, shown_at((1200, 560))),
            "the host's own client is a new destination, and the pair is handed over again"
        );
        assert!(
            the_registration_wants(&holding, shown_at((1001, 560))),
            "one pixel of the box is one pixel the Shell has not drawn"
        );

        holding.shown = Some(shown_at((1200, 560)));
        assert!(
            !the_registration_wants(&holding, shown_at((1200, 560))),
            "and the pair it was just handed is not handed again"
        );
        holding.registration = 0;
        assert!(
            the_registration_wants(&holding, shown),
            "where no registration stands, the pair is what has to be drawn"
        );
    }

    /// An externally resized source (mpv adopting Windows' `WM_DPICHANGED` rect; see
    /// `video_launch::mpv_box_size`) is cropped by its new client: `the_thumbnail_box` with a
    /// 3840x2160 client yields `client=(3840,2160)` and the whole surface as crop; the placed
    /// 1920x1080 crop is then only the top-left quarter (reads as zoomed in).
    #[test]
    fn a_resized_source_is_cropped_by_the_client_it_has_now() {
        let box_ = (1920, 1080);
        let wide = Some(1920.0 / 1080.0);

        assert_eq!(
            a_crop_of(box_, (3840, 2160), wide),
            (0, 0, 3840, 2160),
            "the film's own shape in the doubled client is the picture whole, so the box is filled from \
             the same picture rather than from a quarter of it"
        );
        assert_eq!(
            the_thumbnail_box(box_, (3840, 2160), wide).client,
            (3840, 2160),
            "and the client the pair was fitted into is the one the window answers, which is the trace's pic"
        );
        assert_eq!(
            a_crop_of(box_, (1920, 1080), wide),
            (0, 0, 1920, 1080),
            "while the crop the placement asked for is the top-left quarter of that surface"
        );
    }

    /// For shapes incl. `None`, 0, 1, NaN and boxes 1x1..3840x2160: `a_picture_fitted_to` +
    /// `the_crop_filling` keeps the crop inside the picture; `the_thumbnail_box` destination is always
    /// `(0, 0, box)` so no bar can remain (see `the_thumbnail_box`).
    #[test]
    fn the_box_is_filled_and_no_pair_of_shapes_can_leave_a_bar() {
        let shapes = [
            None,
            Some(16.0 / 9.0),
            Some(9.0 / 16.0),
            Some(1.0),
            Some(2.39),
            Some(2595.0 / 1460.0),
            Some(1.0 + 1e-9),
            Some(0.0),
            Some(f64::NAN),
        ];
        for (box_width, box_height) in [
            (1, 1),
            (2, 3),
            (641, 361),
            (999, 1001),
            (1000, 560),
            (1920, 1080),
            (2100, 900),
            (2560, 1080),
            (3840, 2160),
        ] {
            for shape in shapes {
                let picture = a_picture_fitted_to(shape, (box_width, box_height));
                let ((x, y, width, height), _) = the_crop_filling(picture, (box_width, box_height));
                assert!(
                    x >= picture.0
                        && y >= picture.1
                        && width >= 1
                        && height >= 1
                        && x + width <= picture.0 + picture.2
                        && y + height <= picture.1 + picture.3,
                    "{width}x{height}+{x}+{y} is inside the picture {picture:?} at {shape:?}"
                );
                let shown =
                    the_thumbnail_box((box_width, box_height), (box_width, box_height), shape);
                assert_eq!(
                    shown.destination,
                    (0, 0, box_width, box_height),
                    "the destination is the box and never a picture fitted into one, at {shape:?}"
                );
            }
        }
    }

    /// `ThumbnailBox::checked` invariant over clients x shapes x boxes: destination == box;
    /// `source` is `None` only when `aspect` is `None`, else a non-empty rect inside `client`. Covers
    /// `None`, 0, -1, NaN, INFINITY and 1-px clients (see `ThumbnailBox::checked`).
    #[test]
    fn every_pair_is_a_non_empty_crop_inside_the_window_it_was_fitted_into() {
        let shapes = [
            None,
            Some(16.0 / 9.0),
            Some(9.0 / 16.0),
            Some(1.0),
            Some(2.39),
            Some(2595.0 / 1460.0),
            Some(1.0 + 1e-9),
            Some(0.0),
            Some(-1.0),
            Some(f64::NAN),
            Some(f64::INFINITY),
        ];
        let clients = [
            (1, 1),
            (2, 3),
            (1332, 749),
            (1920, 1080),
            (2880, 1460),
            (3217, 1460),
            (999, 1001),
            (3840, 2160),
        ];
        let boxes = [
            (1, 1),
            (2, 3),
            (641, 361),
            (1000, 560),
            (1332, 749),
            (1920, 1080),
            (2100, 900),
            (3840, 2160),
        ];
        for client in clients {
            for shape in shapes {
                for box_ in boxes {
                    let shown = the_thumbnail_box(box_, client, shape);
                    assert_eq!(
                        shown.destination,
                        (0, 0, box_.0, box_.1),
                        "the destination is the box, at {client:?} {shape:?} {box_:?}"
                    );
                    let Some((left, top, right, bottom)) = shown.source else {
                        assert!(
                            shape.is_none(),
                            "a shape nothing has read is the whole client"
                        );
                        continue;
                    };
                    assert!(
                        right > left && bottom > top,
                        "{right}x{bottom}+{left}+{top} is not empty"
                    );
                    assert!(
                        left >= 0 && top >= 0 && right <= client.0 && bottom <= client.1,
                        "{right}x{bottom}+{left}+{top} is inside the client {client:?}, at \
                         {shape:?} {box_:?}"
                    );
                }
            }
        }
    }

    /// `HeldFrames` collapse: frame 0 opens the second silently; +999 ms silent; +1000 ms emits
    /// `heartbeat n=3 disagrees=0`; next second emits `n=2 disagrees=1`; `a_summary` sums all 5 held
    /// frames (`n=5 disagrees=1`), then returns `None`.
    #[test]
    fn a_held_frame_prints_nothing_and_a_second_of_standing_still_prints_one_line() {
        let mut held = HeldFrames::default();
        let opened = Instant::now();
        let at = |ms: u64| opened + Duration::from_millis(ms);

        assert_eq!(
            held.a_frame(at(0), false),
            None,
            "a step that does not move the pair prints no line"
        );
        assert_eq!(
            held.a_frame(at(999), false),
            None,
            "and neither does the rest of the second it opened"
        );
        assert_eq!(
            held.a_frame(at(1000), false).as_deref(),
            Some("thumbnail held heartbeat n=3 disagrees=0"),
            "a second of standing still is exactly one line, and it carries that second's frames"
        );
        assert_eq!(
            held.a_frame(at(1500), true),
            None,
            "the next second is still inside its first half, and a disagreement is not a line"
        );
        assert_eq!(
            held.a_frame(at(2000), false).as_deref(),
            Some("thumbnail held heartbeat n=2 disagrees=1"),
            "one heartbeat a second, and whether any of them disagreed with the pair"
        );

        assert_eq!(
            held.a_summary().as_deref(),
            Some("thumbnail held n=5 disagrees=1"),
            "the settle sums every frame held since the last summary, not just the last second"
        );
        assert_eq!(
            held.a_summary(),
            None,
            "and a settle with nothing held since the last one prints nothing at all"
        );
    }

    /// DWM-sampled crop for `(box_, client, aspect)` as `(left, top, width, height)` in source client: `shown.source`, else whole `shown.client`.
    fn a_crop_of(box_: (i32, i32), client: (i32, i32), aspect: Option<f64>) -> SourceBox {
        let shown = the_thumbnail_box(box_, client, aspect);
        shown.source.map_or(
            (0, 0, shown.client.0, shown.client.1),
            |(left, top, right, bottom)| (left, top, right - left, bottom - top),
        )
    }

    /// Screen rect `(left, top, right, bottom)` = source origin `at` + crop inside its client.
    fn a_sampled_rect(at: (i32, i32), crop: SourceBox) -> ScreenRegion {
        (
            at.0 + crop.0,
            at.1 + crop.1,
            at.0 + crop.0 + crop.2,
            at.1 + crop.1 + crop.3,
        )
    }

    /// `the_sources_position` + `a_sampled_rect`: pins flush with left/centre/right x top/centre/bottom
    /// on both `(0,0,1920,1080)` and a left-of-primary work area `(-1920,0,0,1040)` end with their crop
    /// inside the work area.
    #[test]
    fn a_crop_at_any_edge_or_corner_ends_up_inside_the_work_area() {
        let film = (1280, 720);
        let box_ = (640, 360);
        let crop = a_crop_of(box_, film, Some(16.0 / 9.0));
        for work in [(0, 0, 1920, 1080), (-1920, 0, 0, 1040)] {
            let xs = [work.0, (work.0 + work.2 - box_.0) / 2, work.2 - box_.0];
            let ys = [work.1, (work.1 + work.3 - box_.1) / 2, work.3 - box_.1];
            for x in xs {
                for y in ys {
                    // Source adopted at the pin's corner = the box's origin.
                    let at = (x, y);
                    let (to, _) =
                        the_sources_position(at, crop, work).unwrap_or((at, SourceFit::Moved));
                    let sampled = a_sampled_rect(to, crop);
                    assert!(
                        sampled.0 >= work.0
                            && sampled.1 >= work.1
                            && sampled.2 <= work.2
                            && sampled.3 <= work.3,
                        "a crop {sampled:?} is inside the work area {work:?} for a pin at {at:?}"
                    );
                }
            }
        }
    }

    /// A 1280x720 source at `(320,180)` (centred in work `(0,0,1920,1080)`) asks no position
    /// (`the_sources_position` -> `None`) for every box from 640x360 to 2263x1274: a centred drag
    /// never moves the source (see `keep_the_crop_on_the_screen`).
    #[test]
    fn a_centred_drag_asks_the_source_for_no_position() {
        let film = (1280, 720);
        let work = (0, 0, 1920, 1080);
        let at = ((work.2 - film.0) / 2, (work.3 - film.1) / 2);
        for box_ in [
            (640, 360),
            (700, 394),
            (800, 450),
            (1000, 560),
            (1280, 720),
            (1200, 675),
            (2263, 1274),
        ] {
            let crop = a_crop_of(box_, film, Some(16.0 / 9.0));
            assert_eq!(
                the_sources_position(at, crop, work),
                None,
                "a centred drag's {box_:?} moves the source not at all"
            );
        }
    }

    /// `the_sources_position`: a slid axis lands on the `SOURCE_STEP` (64) grid, the moved crop is
    /// inside the work area, and re-asking from the moved position returns `None` (stable).
    #[test]
    fn a_move_lands_on_the_grid_and_is_then_stable() {
        let work = (0, 0, 1920, 1080);
        let crop = (97, 41, 1000, 600);
        for at in [(-400, -400), (1800, 900), (-97, 500), (900, 0)] {
            let (to, _) =
                the_sources_position(at, crop, work).expect("the crop left the work area");
            let sampled = a_sampled_rect(to, crop);
            assert!(
                sampled.0 >= work.0
                    && sampled.1 >= work.1
                    && sampled.2 <= work.2
                    && sampled.3 <= work.3,
                "the moved crop {sampled:?} is on the work area {work:?}"
            );
            for (from, to) in [(at.0, to.0), (at.1, to.1)] {
                if from != to {
                    assert_eq!(
                        to % SOURCE_STEP,
                        0,
                        "an axis that slides lands on the {SOURCE_STEP} px grid, at {to}"
                    );
                }
            }
            assert_eq!(
                the_sources_position(to, crop, work),
                None,
                "and a source already there is not asked to move again"
            );
        }
    }

    /// Crop longer than work: `the_sources_position` returns `(low, SourceFit::Cramped)` on that axis,
    /// even when already there (so `keep_the_crop_on_the_screen` can trace it); the fitting axis is
    /// still slid inside the work area.
    #[test]
    fn a_crop_longer_than_the_work_area_is_cramped_and_says_so() {
        let work = (0, 0, 1920, 1040);
        assert_eq!(
            the_sources_position((300, 200), (0, 0, 3840, 2160), work),
            Some(((0, 0), SourceFit::Cramped)),
            "both axes are longer than the work area, so the crop starts where it does"
        );
        assert_eq!(
            the_sources_position((0, 0), (0, 0, 3840, 2160), work),
            Some(((0, 0), SourceFit::Cramped)),
            "and a source already there is still answered as cramped, so the trace can say so"
        );
        let Some(((x, y), fit)) = the_sources_position((300, 900), (0, 0, 3840, 720), work) else {
            panic!("the crop is longer than the work area on one axis");
        };
        assert_eq!(
            (x, fit),
            (0, SourceFit::Cramped),
            "the axis longer than the work area is aligned with its start, and the trace says so"
        );
        assert!(
            y >= work.1 && y + 720 <= work.3,
            "and the axis that fits is still moved onto the work area, at {y}"
        );
    }

    /// Second `place_the_source` with an existing `SourceShape` returns `None` and increments
    /// `the_source_replacements()` (test seam for the `source re-placed` trace).
    #[test]
    fn a_second_placement_is_refused_out_loud_and_counted() {
        let _room = the_room_to_itself();
        clear_the_source_placements();
        let placed = SourceShape {
            source: 0x1000,
            process: 0x10,
            client: (1920, 1080),
            aspect: Some(16.0 / 9.0),
        };
        assert_eq!(
            place_the_source(
                HWND(0x1000 as *mut _),
                HWND(0x2000 as *mut _),
                0x10,
                Some(placed),
                NativeSize::Known((1920, 1080)),
            ),
            None,
            "a source that has been placed is not placed again"
        );
        assert_eq!(
            the_source_replacements(),
            1,
            "and the refusal is counted rather than swallowed"
        );
        clear_the_source_placements();
    }

    /// `Thumbnail::NOTHING` has `registration == 0`, `host == 0`, `shown == None`.
    #[test]
    fn nothing_stands_in_a_host_until_a_pair_is_handed_over() {
        assert_eq!(Thumbnail::NOTHING.registration, 0);
        assert_eq!(Thumbnail::NOTHING.host, 0);
        assert_eq!(Thumbnail::NOTHING.shown, None);
    }

    /// INVARIANT: a film adopted after another is never cropped by the old film's shape.
    /// `forget_the_shape_of_another_film` drops a shape whose `source != drawn` (B's first frame has
    /// no crop; destination stays whole box); `the_one_placement` for B uses B's `1920x1080` size;
    /// B's box crop is 16:9 from B's own aspect; `note_the_source` with nothing standing resets the
    /// record.
    #[test]
    fn a_film_adopted_after_another_is_never_cropped_by_the_old_films_shape() {
        let _room = the_room_to_itself();

        // Film A: 2595x1460, aspect 2595/1460 (about 16:9).
        let a = SourceShape {
            source: 0xA1,
            process: 0xAA,
            client: (2595, 1460),
            aspect: Some(2595.0 / 1460.0),
        };

        // Film B: next player's window; size not read yet.
        SOURCE.store(0xB2, Ordering::SeqCst);
        SOURCE_PROCESS.store(0xBB, Ordering::SeqCst);

        // Leftover record has no claim on B: dropped when frames are built.
        let mut held = Thumbnail {
            host: 0x2000,
            registration: 0,
            registered: 0,
            registered_process: 0,
            shown: None,
            source: Some(a),
        };
        forget_the_shape_of_another_film(&mut held);
        assert_eq!(
            held.source, None,
            "the shape A's placement left is given up with A"
        );
        let first = the_thumbnail_box((1000, 560), (1687, 949), held.source.and_then(|s| s.aspect));
        assert_eq!(
            first.source, None,
            "B's first frame is not cropped by a shape nobody has read for B"
        );
        assert_eq!(
            first.destination,
            (0, 0, 1000, 560),
            "and the whole box is still what B is drawn in"
        );

        // B's size known: placement is B's own and crop is B's 16:9 shape.
        let b_size = (1920, 1080);
        assert_eq!(
            the_one_placement(None, Some((0, 0)), Some(b_size), (3440, 1440)),
            Some((0, 0, 1920, 1080)),
            "the film's own size, and not the shape the film before it was placed at"
        );
        let b = SourceShape {
            source: 0xB2,
            process: 0xBB,
            client: b_size,
            aspect: NativeSize::Known(b_size).aspect(),
        };
        let second = the_thumbnail_box((1000, 560), b.client, b.aspect);
        let (left, top, right, bottom) = second
            .source
            .expect("B's own picture is what its frames are cropped by");
        let crop_aspect = (right - left) as f64 / (bottom - top) as f64;
        assert!(
            (crop_aspect - 16.0 / 9.0).abs() < 0.01,
            "B is cropped by B's 16:9 picture, not by A's 2.39 one: {crop_aspect}"
        );

        // Adoption with nothing standing resets the record regardless of the last film's shape.
        if let Ok(mut recorded) = THUMBNAIL.lock() {
            recorded.source = Some(a);
        }
        SOURCE.store(0, Ordering::SeqCst);
        SOURCE_PROCESS.store(0, Ordering::SeqCst);
        note_the_source(HWND(0xB2 as *mut _), 0xBB);
        assert_eq!(
            THUMBNAIL.lock().ok().and_then(|held| held.source),
            None,
            "a source adopted is a record emptied of the film that ended"
        );

        forget_the_thumbnail();
    }

    /// `the_films_own_size`: answers the cached probed geometry only for the pid recorded with that
    /// path (`hover_film_host::note_hover_film_host_player`); another pid gets `None`, so a step's
    /// outgoing film size can never place the incoming film (see `the_films_own_size`).
    #[test]
    fn a_probe_answers_only_for_the_film_the_player_was_begun_for() {
        let _room = the_room_to_itself();
        let path = PathBuf::from("a-probed-film.mkv");
        let key = VideoGeometryKey {
            path: path.clone(),
            version: file_version(&path),
        };
        video_geometry_cache().insert(
            key.clone(),
            ProbedGeometry::Measured(VideoGeometry {
                width: 2595,
                height: 1460,
                frame_width: 2595,
                frame_height: 1460,
                crop: None,
                duration: None,
                subtitles: SubtitleStreams::default(),
                sidecar: None,
                derived: None,
                subtitle_codecs: Vec::new(),
                attachment_codecs: Vec::new(),
                subtitle_extraction_failed: false,
            }),
        );

        let pid = 0x5eed;
        hover_film_host::note_hover_film_host_player(pid, &path);
        assert_eq!(
            the_films_own_size(pid),
            Some((2595, 1460)),
            "the film the player was begun for is the film the probe answers for"
        );
        assert_eq!(
            the_films_own_size(pid + 1),
            None,
            "and another player — the next film of a step — is answered nothing rather than the \
             size of the film before it"
        );

        unsafe { hover_film_host::take_down_the_hover_film_host() };
        video_geometry_cache().remove(&key);
    }

    /// `the_box_a_source_is_born_at`: with `behind_the_host` true and probe geometry measured,
    /// returns the size `the_one_placement` asks for (film size scaled whole into
    /// `the_largest_source_box_at` at box centre, never past it, aspect preserved);
    /// `behind_the_host == false` or `Unmeasurable` -> the drawn box `(w, h)`.
    /// WHY: source is born at the box it will be placed at, so it never resizes under the Shell.
    #[test]
    fn a_source_kept_for_a_host_is_born_at_the_box_its_one_placement_asks() {
        let _room = the_room_to_itself();
        let path = PathBuf::from("a-4k-film.mkv");
        let key = VideoGeometryKey {
            path: path.clone(),
            version: file_version(&path),
        };
        let measured = |width: u32, height: u32| {
            ProbedGeometry::Measured(VideoGeometry {
                width,
                height,
                frame_width: width,
                frame_height: height,
                crop: None,
                duration: None,
                subtitles: SubtitleStreams::default(),
                sidecar: None,
                derived: None,
                subtitle_codecs: Vec::new(),
                attachment_codecs: Vec::new(),
                subtitle_extraction_failed: false,
            })
        };
        // drawn_in = box the film is drawn in; largest = display's largest source box.
        let drawn_in = (1200, 300, 1400, 800);
        let largest = the_largest_source_box_at((1200 + 700, 300 + 400));

        video_geometry_cache().insert(key.clone(), measured(3840, 2160));
        let placed_at = the_one_placement(None, Some((0, 0)), Some((3840, 2160)), largest)
            .map(|(_, _, width, height)| (width, height))
            .expect("a film of a size a source may take is placed once");
        assert_eq!(
            the_box_a_source_is_born_at(&path, true, drawn_in),
            placed_at,
            "the box the player is born at is the box its one placement will ask it for"
        );

        // Clamp preserves the film's aspect: an oversized film is scaled down whole (never squeezed on
        // one axis); one axis hits the work-area bound (see `the_one_placement`).
        video_geometry_cache().insert(key.clone(), measured(7680, 4320));
        let (width, height) = the_box_a_source_is_born_at(&path, true, drawn_in);
        assert!(
            width <= largest.0 && height <= largest.1,
            "a source is never asked for a window larger than the work area it stands in: {width}x{height} in {largest:?}"
        );
        assert!(
            width == largest.0 || height == largest.1,
            "and it is as large as that work area allows"
        );
        assert!(
            (f64::from(width) / f64::from(height) - 16.0 / 9.0).abs() < 0.01,
            "a 16:9 film is born 16:9, whatever box it is clamped into: {width}x{height}"
        );

        // Nothing widened when nothing is placed: over-preview film and unmeasured film use drawn box.
        assert_eq!(
            the_box_a_source_is_born_at(&path, false, drawn_in),
            (drawn_in.2, drawn_in.3),
            "a film drawn over the preview has no source for a crop to disagree with"
        );
        video_geometry_cache().insert(key.clone(), ProbedGeometry::Unmeasurable);
        assert_eq!(
            the_box_a_source_is_born_at(&path, true, drawn_in),
            (drawn_in.2, drawn_in.3),
            "a film nothing measured is born at the box it is drawn in"
        );

        video_geometry_cache().remove(&key);
    }

    /// `NativeSize::box_size`/`aspect`: `Known`/`Late` -> film size, aspect = w/h; `Unobtainable` ->
    /// `(fallback, fallback)` and `None` aspect; `NotYet` -> `None`. `a_late_placement_is_due`: true
    /// when `waited >= LATE_NATIVE_WAIT` or no ask yet, else only when `since_the_last_ask >=
    /// LATE_NATIVE_EVERY`.
    #[test]
    fn a_film_with_no_answer_is_placed_at_the_largest_box_after_its_wait() {
        assert_eq!(
            NativeSize::NotYet.box_size((3440, 1440)),
            None,
            "a film still waiting is not placed on a guess"
        );
        assert_eq!(
            NativeSize::Known((1920, 1080)).box_size((3440, 1440)),
            Some((1920, 1080)),
            "the player's answer is the box"
        );
        assert_eq!(
            NativeSize::Late((1920, 1080)).box_size((3440, 1440)),
            Some((1920, 1080)),
            "and the answer that came after adoption is the same box, placed once"
        );
        assert_eq!(
            NativeSize::Unobtainable.box_size((3440, 1440)),
            Some((3440, 1440)),
            "and a film answered nothing is the largest box the road can justify"
        );
        assert_eq!(
            NativeSize::Unobtainable.aspect(),
            None,
            "which is a box and not the film's shape"
        );
        assert_eq!(
            NativeSize::Known((1920, 1080)).aspect(),
            Some(16.0 / 9.0),
            "while the film's own size is the shape its crop is cut by"
        );

        assert!(
            a_late_placement_is_due(Duration::ZERO, None),
            "the first pass after adoption asks the player"
        );
        assert!(
            !a_late_placement_is_due(Duration::from_millis(10), Some(Duration::ZERO)),
            "and the next passes wait out the pace rather than asking on every one"
        );
        assert!(
            a_late_placement_is_due(Duration::from_millis(100), Some(LATE_NATIVE_EVERY)),
            "one ask per pace"
        );
        assert!(
            a_late_placement_is_due(LATE_NATIVE_WAIT, Some(Duration::from_millis(1))),
            "and the end of the wait is the last ask, which places the box where nothing answers"
        );
    }

    /// `source_is_invisible_from`: only `Some("0")` is off; `None`, empty, `"1"` and `"off"` are on.
    /// `source_ex_style`: always TOOLWINDOW|NOACTIVATE|TRANSPARENT, clears APPWINDOW|TOPMOST; sets
    /// LAYERED iff invisible (clears it otherwise).
    #[test]
    fn the_invisible_knob_is_on_unless_it_says_zero_and_is_the_layered_bit() {
        assert_eq!(INVISIBLE_VARIABLE, "RHP_THUMBNAIL_INVISIBLE");
        let named = |value: Option<&str>| source_is_invisible_from(value.map(std::ffi::OsStr::new));
        assert!(
            named(None),
            "this road's default is the source nothing of which is seen"
        );
        assert!(named(Some("1")));
        assert!(
            !named(Some("0")),
            "and `0` is the visible road, byte for byte"
        );
        assert!(
            named(Some("")),
            "a value that names nothing is not read as off"
        );
        assert!(
            named(Some("off")),
            "only the one value turns it off, and it is `0`"
        );

        let inert = WS_EX_APPWINDOW.0 as isize | WS_EX_TOPMOST.0 as isize;
        let invisible = source_ex_style(inert, true);
        assert_eq!(
            invisible & (WS_EX_LAYERED.0 as isize),
            WS_EX_LAYERED.0 as isize
        );
        for bit in [WS_EX_TOOLWINDOW, WS_EX_NOACTIVATE, WS_EX_TRANSPARENT] {
            assert_eq!(
                invisible & (bit.0 as isize),
                bit.0 as isize,
                "{bit:?} is kept"
            );
        }
        assert_eq!(
            invisible & (WS_EX_APPWINDOW.0 as isize),
            0,
            "and the app-window bit mpv opens with is gone: this film is not a window of the user's"
        );
        assert_eq!(
            invisible & (WS_EX_TOPMOST.0 as isize),
            0,
            "nor is it held over the pin it is seen in"
        );

        let visible = source_ex_style(WS_EX_LAYERED.0 as isize | inert, false);
        assert_eq!(
            visible & (WS_EX_LAYERED.0 as isize),
            0,
            "the visible road's source is not layered, whatever it was wearing"
        );
    }

    /// Default `the_source_is_invisible()` is true; `stand_the_invisible_road_in(false)` flips it per thread.
    #[test]
    fn a_test_stands_the_invisible_road_it_is_about_in() {
        assert!(the_source_is_invisible());
        stand_the_invisible_road_in(false);
        assert!(!the_source_is_invisible());
        stand_the_invisible_road_in(true);
    }

    /// `the_pictures_area`: reported `osd-dimensions` 1280x720 wins over client 2560x1440; one read
    /// per (source, process, client); an answer equal to the client stays; an answer larger than the
    /// client is clamped into it (1920x1080 -> 1024x576); no answer (`None`) or another pid -> client.
    #[test]
    fn a_crop_is_fitted_into_the_area_the_player_says_it_draws() {
        let _room = the_room_to_itself();
        let pid = 0x5eed;
        let source = HWND(0x5150 as *mut _);
        mpv_ipc::remember_pipe(pid, "rhp-test-picture-area", false);
        mpv_ipc::clear_reads();
        forget_the_pictures_area();

        // Client 2560x1440, output configured 1280x720: the area is that quarter.
        let client = (2560, 1440);
        mpv_ipc::answer_a_read(
            pid,
            "osd-dimensions",
            Some(
                r#"{"w":1280,"h":720,"par":1.000000,"aspect":1.777778,"mt":0,"mb":0,"ml":0,"mr":0}"#,
            ),
        );
        assert_eq!(the_pictures_area(source, pid, client), (1280, 720));
        assert_eq!(
            mpv_ipc::noted_reads(),
            vec![format!("{pid}:osd-dimensions")],
            "asked once for one client, and never on a frame"
        );

        // Same client again: cached answer returned; no second pipe read.
        assert_eq!(the_pictures_area(source, pid, client), (1280, 720));
        assert_eq!(
            mpv_ipc::noted_reads().len(),
            1,
            "one read, not one per frame"
        );

        // Output caught up with window: area == client -> whole client area.
        mpv_ipc::answer_a_read(
            pid,
            "osd-dimensions",
            Some(
                r#"{"w":1920,"h":1080,"par":1.000000,"aspect":1.777778,"mt":0,"mb":0,"ml":0,"mr":0}"#,
            ),
        );
        assert_eq!(the_pictures_area(source, pid, (1920, 1080)), (1920, 1080));

        // INVARIANT: output area > client is clamped into client (never sample past the surface).
        assert_eq!(the_pictures_area(source, pid, (1024, 576)), (1024, 576));

        // Unanswered read (None) falls back to the client.
        assert_eq!(the_pictures_area(source, pid + 1, client), client);
        mpv_ipc::answer_a_read(pid, "osd-dimensions", None);
        forget_the_pictures_area();
        assert_eq!(the_pictures_area(source, pid, client), client);

        mpv_ipc::forget_pipe(pid);
        mpv_ipc::clear_reads();
        forget_the_pictures_area();
    }

    /// DPI carry: client doubles to 3840x2160 while the first `osd-dimensions` answer is 1920x1080 ->
    /// area is 1920x1080 and `a_picture_is_owed_its_answer()` is true; another pass within
    /// `PICTURE_AREA_EVERY` does not re-read; after sleeping `PICTURE_AREA_EVERY` and a caught-up
    /// answer, area == client and nothing is owed.
    #[test]
    fn a_carried_source_is_asked_again_until_its_player_catches_up() {
        let _room = the_room_to_itself();
        let pid = 0x5eed;
        let source = HWND(0x5150 as *mut _);
        mpv_ipc::remember_pipe(pid, "rhp-test-carried-area", false);
        mpv_ipc::clear_reads();
        forget_the_pictures_area();

        let carried = (3840, 2160);
        let left = r#"{"w":1920,"h":1080,"aspect":1.777778}"#;
        let caught_up = r#"{"w":3840,"h":2160,"aspect":1.777778}"#;
        // Output has not followed the window yet: first answer is the old display.
        mpv_ipc::answer_a_read(pid, "osd-dimensions", Some(left));
        assert_eq!(the_pictures_area(source, pid, carried), (1920, 1080));
        assert!(
            a_picture_is_owed_its_answer(),
            "a size behind its client is an answer the road is still owed"
        );
        // Within PICTURE_AREA_EVERY: no second read.
        assert_eq!(the_pictures_area(source, pid, carried), (1920, 1080));
        assert_eq!(
            mpv_ipc::noted_reads().len(),
            1,
            "one read per pace, not one per pass"
        );
        // Output caught up: reported area is the client and no answer is owed.
        mpv_ipc::answer_a_read(pid, "osd-dimensions", Some(caught_up));
        std::thread::sleep(PICTURE_AREA_EVERY);
        assert_eq!(the_pictures_area(source, pid, carried), carried);
        assert!(
            !a_picture_is_owed_its_answer(),
            "an answer that is the client owes nothing more"
        );

        mpv_ipc::forget_pipe(pid);
        mpv_ipc::clear_reads();
        forget_the_pictures_area();
    }

    /// `the_players_picture_size`: one `video-params` read; `dw`/`dh` else `w`/`h`; `rotate` 90/270
    /// (mod 180 == 90) swaps to the drawn shape; non-positive/missing fields -> `None`; pid 0 ->
    /// `None` without a read.
    #[test]
    fn the_picture_size_is_one_read_of_the_video_params_node() {
        let _room = the_room_to_itself();
        let pid = 0x5eed;
        mpv_ipc::remember_pipe(pid, "rhp-test-picture-size", false);
        mpv_ipc::clear_reads();

        // Anamorphic: dw/dh (1920x1080) wins over coded w/h (1440x1080).
        mpv_ipc::answer_a_read(
            pid,
            "video-params",
            Some(
                r#"{"pixelformat":"yuv420p","w":1440,"h":1080,"dw":1920,"dh":1080,"aspect":1.777778}"#,
            ),
        );
        assert_eq!(the_players_picture_size(pid), Some((1920, 1080)));
        assert_eq!(
            mpv_ipc::noted_reads(),
            vec![format!("{pid}:video-params")],
            "asked once, and for the node: a read per field is more round trips at adoption"
        );

        mpv_ipc::answer_a_read(pid, "video-params", Some(r#"{"w":640,"h":360}"#));
        assert_eq!(
            the_players_picture_size(pid),
            Some((640, 360)),
            "a player that writes no display size is read at its coded one"
        );

        // rotate 90: drawn portrait -> (1080,1920).
        mpv_ipc::answer_a_read(
            pid,
            "video-params",
            Some(r#"{"w":1920,"h":1080,"dw":1920,"dh":1080,"rotate":90}"#),
        );
        assert_eq!(
            the_players_picture_size(pid),
            Some((1080, 1920)),
            "a film the player turns on its side is asked for at the shape it is drawn"
        );

        mpv_ipc::answer_a_read(pid, "video-params", Some(r#"{"w":0,"h":0,"dw":0,"dh":0}"#));
        assert_eq!(
            the_players_picture_size(pid),
            None,
            "a player with no picture in its output has no size to place anything at"
        );
        mpv_ipc::answer_a_read(pid, "video-params", None);
        assert_eq!(the_players_picture_size(pid), None);
        assert_eq!(
            the_players_picture_size(0),
            None,
            "a player this app does not hold is not asked"
        );

        mpv_ipc::forget_pipe(pid);
        mpv_ipc::clear_reads();
    }

    /// `the_films_native_size`: with a player that never answers, falls back to `the_films_own_size`
    /// after exactly `NATIVE_SIZE_ASKS` (4) reads; `the_one_placement` with `native = None` -> `None`.
    #[test]
    fn a_film_that_is_not_yet_sized_is_waited_for_and_not_guessed() {
        let _room = the_room_to_itself();
        let pid = 0x5eed;
        mpv_ipc::remember_pipe(pid, "rhp-test-unsized-film", false);
        mpv_ipc::clear_reads();
        mpv_ipc::answer_a_read(pid, "video-params", None);

        assert_eq!(
            the_films_native_size(pid),
            the_films_own_size(pid),
            "a player that never answers is the probe's own measurement, not a box this app guessed"
        );
        assert_eq!(
            mpv_ipc::noted_reads().len(),
            NATIVE_SIZE_ASKS as usize,
            "and the wait is bounded: one read per ask and no more"
        );
        assert_eq!(
            the_one_placement(None, Some((100, 200)), None, (3440, 1440),),
            None,
            "a film of no known size is never placed at the pin's box to be corrected later"
        );

        mpv_ipc::forget_pipe(pid);
        mpv_ipc::clear_reads();
    }

    /// `the_one_placement`: film size at host corner; `None` when already placed, no host origin, or
    /// native size unknown; oversized film scaled whole into `largest` (8192x4608 -> 2560x1440);
    /// zero native -> `(1, 1)` minimum.
    #[test]
    fn a_source_takes_one_placement_and_never_a_second_one() {
        let native = Some((1920, 1080));
        let max_track = (3440, 1440);

        assert_eq!(
            the_one_placement(None, Some((100, 200)), native, max_track,),
            Some((100, 200, 1920, 1080)),
            "the film's own size, at the pin's corner"
        );

        let placed = Some(SourceShape {
            source: 0x1000,
            process: 0x10,
            client: (1920, 1080),
            aspect: Some(16.0 / 9.0),
        });
        for native in [None, Some((1920, 1080)), Some((3840, 2160))] {
            assert_eq!(
                the_one_placement(placed, Some((100, 200)), native, max_track),
                None,
                "a placement already taken is not taken again, whatever the film is"
            );
        }
        assert_eq!(
            the_one_placement(None, None, native, max_track),
            None,
            "no host is no corner to place at"
        );
        assert_eq!(
            the_one_placement(None, Some((0, 0)), None, max_track),
            None,
            "a native size that is not known yet is not the box: it is waited for"
        );
        assert_eq!(
            the_one_placement(None, Some((0, 0)), Some((8192, 4608)), max_track),
            Some((0, 0, 2560, 1440)),
            "a film bigger than the desktop is scaled down whole, into the box a window may be"
        );
        assert_eq!(
            the_one_placement(None, Some((0, 0)), Some((0, 0)), max_track),
            Some((0, 0, 1, 1)),
            "and never to nothing at all"
        );
    }

    /// `a_picture_fitted_to` fits 16:9 and centres: in 640x480 -> (0,60,640,360); in 2100x900 ->
    /// (250,0,1600,900); in its own 1920x1080 -> whole client. (Picture rect, not the box's crop.)
    #[test]
    fn a_picture_is_fitted_into_its_client_and_centred() {
        let wide = Some(16.0 / 9.0);

        assert_eq!(a_picture_fitted_to(wide, (640, 480)), (0, 60, 640, 360));
        assert_eq!(a_picture_fitted_to(wide, (2100, 900)), (250, 0, 1600, 900));
        assert_eq!(
            a_picture_fitted_to(wide, (1920, 1080)),
            (0, 0, 1920, 1080),
            "a client the film's own shape is the film and nothing beside it"
        );
    }

    /// `the_crop_filling`: wider picture keeps height and loses sides (3200x1000 in 1600x1000 ->
    /// 800,0,1600,1000; in 800x1000 -> 1200,0,800,1000); taller keeps width and loses top/bottom;
    /// same shape -> whole picture, `clamped` false; odd rounding stays inside the picture; 1px box
    /// -> largest square; box larger than picture on either axis -> whole picture, `clamped` true.
    #[test]
    fn a_crop_fills_the_box_whatever_shape_the_box_is() {
        // Picture wider than box: keep height, crop sides.
        assert_eq!(
            the_crop_filling((0, 0, 3200, 1000), (1600, 1000)).0,
            (800, 0, 1600, 1000)
        );
        assert_eq!(
            the_crop_filling((0, 0, 3200, 1000), (800, 1000)).0,
            (1200, 0, 800, 1000)
        );
        // Picture no wider than box: keep width, crop top/bottom.
        assert_eq!(
            the_crop_filling((0, 0, 1000, 4000), (1000, 1000)).0,
            (0, 1500, 1000, 1000)
        );
        // Same shape: whole picture, clamped=false.
        assert_eq!(
            the_crop_filling((311, 0, 2595, 1460), (2595, 1460)),
            ((311, 0, 2595, 1460), false),
            "nothing is cropped where the two shapes agree"
        );
        // Crop centred on picture (left offset 311 kept; odd rounding height 1453).
        assert_eq!(
            the_crop_filling((311, 0, 2595, 1460), (1000, 560)).0,
            (311, 3, 2595, 1453),
            "the odd pixel of the rounding is the picture's own and never a bar"
        );
        // 1px box -> largest square, never empty.
        assert_eq!(
            the_crop_filling((0, 0, 1440, 1080), (1, 1)).0,
            (180, 0, 1080, 1080)
        );
        assert_eq!(the_crop_filling((0, 0, 1, 4000), (1, 1)).0, (0, 1999, 1, 1));
        // Box larger than picture on either axis -> whole picture, clamped=true (Shell upscales; cropping
        // an already-magnified picture only discards pixels, and destination is the box either way).
        for box_ in [(4000, 1), (1920, 1080), (1921, 1080), (5, 100), (4, 101)] {
            let ((left, top, width, height), upscaled) = the_crop_filling((0, 0, 4, 100), box_);
            assert_eq!(
                (left, top, width, height),
                (0, 0, 4, 100),
                "{box_:?} is over the picture, so the whole picture is what fills it"
            );
            assert!(
                upscaled,
                "and the trace says the crop was cut to the picture"
            );
        }
    }

    /// `the_pictures_crop` (relaunch still): film fitted into source client then cropped to box shape —
    /// 1920x1080 16:9 frame in 400x400 -> (420,0,1080,1080); in 320x240 -> (240,0,1440,1080); 4:3 film
    /// (aspect 0.75) in 1920x1080 client, 400x400 box -> (555,135,810,810).
    #[test]
    fn a_captured_still_is_cropped_by_the_boxs_shape() {
        let wide = Some(16.0 / 9.0);
        // 1920x1080 frame in 400x400 box: keep height, crop sides, centre.
        assert_eq!(
            the_pictures_crop((1920, 1080), (400, 400), wide).0,
            (420, 0, 1080, 1080)
        );
        // Same frame in 320x240 (4:3) box: largest 4:3 rect.
        assert_eq!(
            the_pictures_crop((1920, 1080), (320, 240), wide).0,
            (240, 0, 1440, 1080)
        );
        // 4:3 film in 16:9 client: picture has pillars; crop cuts the picture, not the client.
        assert_eq!(
            the_pictures_crop((1920, 1080), (400, 400), Some(0.75)).0,
            (555, 135, 810, 810)
        );
        // Box matching film shape: whole picture.
        assert_eq!(
            the_pictures_crop((1920, 1080), (1920, 1080), wide).0,
            (0, 0, 1920, 1080)
        );
    }

    /// `a_picture_fitted_to` rounds within the client: 2595x1460 aspect in 1000x560 -> (2,0,995,560)
    /// (never outside); 1x1 and 0x0 clients -> (0,0,1,1); `None` or NaN aspect -> whole client.
    #[test]
    fn a_fitted_picture_rounds_inside_its_client_and_never_out_of_it() {
        let measured = Some(2595.0 / 1460.0);
        let (x, y, width, height) = a_picture_fitted_to(measured, (1000, 560));
        assert_eq!((x, y, width, height), (2, 0, 995, 560));
        assert!(
            x + width <= 1000 && y + height <= 560,
            "never a pixel over the client"
        );
        assert!(x >= 0 && y >= 0, "and never one outside it");

        assert_eq!(a_picture_fitted_to(Some(1.7773973), (1, 1)), (0, 0, 1, 1));
        assert_eq!(a_picture_fitted_to(Some(16.0 / 9.0), (1, 1)), (0, 0, 1, 1));
        assert_eq!(
            a_picture_fitted_to(Some(16.0 / 9.0), (0, 0)),
            (0, 0, 1, 1),
            "a client of nothing is asked for what a window can be"
        );
        assert_eq!(a_picture_fitted_to(None, (800, 600)), (0, 0, 800, 600));
        assert_eq!(
            a_picture_fitted_to(Some(f64::NAN), (800, 600)),
            (0, 0, 800, 600)
        );
    }

    /// `the_thumbnail_box(1000x560, 3217x1460 client, 2595:1460 aspect)` -> source `(311,3,2906,1456)` in
    /// the picture (not the whole client), destination `(0,0,1000,560)`; `None` aspect -> source `None`.
    #[test]
    fn a_thumbnail_shows_the_pictures_rectangle() {
        // Measured 2595:1460 film in a 3217x1460 client: 311 px pillars each side.
        let aspect = Some(2595.0 / 1460.0);
        let shown = the_thumbnail_box((1000, 560), (3217, 1460), aspect);
        assert_eq!(shown.client, (3217, 1460));
        assert_eq!(
            shown.source,
            Some((311, 3, 2906, 1456)),
            "the picture is taken out of the source's margins and cropped to the box's shape, not \
             stretched with them"
        );
        assert_eq!(
            shown.destination,
            (0, 0, 1000, 560),
            "and the box is filled by it: no pillar, and no letterbox above or below"
        );

        let nothing_read = the_thumbnail_box((1000, 560), (3217, 1460), None);
        assert_eq!(
            nothing_read.source, None,
            "a picture nothing has read is not cropped by"
        );
        assert_eq!(nothing_read.destination, (0, 0, 1000, 560));
    }

    /// With a `SourceShape` already placed, `the_one_placement` returns `None` for every drag box;
    /// `the_thumbnail_box` fills the box edge to edge, crops inside the picture, is a pure function of
    /// `(box, client, aspect)`; a box over the film size returns the whole picture with `clamped=true`.
    #[test]
    fn a_press_a_drag_a_release_and_a_settle_ask_the_source_for_no_box() {
        // Placement fixed at adoption: 1920x1080 film at its own size.
        let source = SourceShape {
            source: 0x1000,
            process: 0x10,
            client: (1920, 1080),
            aspect: Some(16.0 / 9.0),
        };
        let picture = a_picture_fitted_to(source.aspect, source.client);
        let placed = Some(source);
        let boxes = [
            (640, 360),
            (867, 487),
            (1000, 560),
            (1332, 749),
            (1920, 1080),
            (2263, 1274),
            (3840, 2160),
        ];

        for box_ in boxes {
            assert_eq!(
                the_one_placement(placed, Some((100, 200)), Some((1920, 1080)), (3440, 1440),),
                None,
                "{box_:?} is a moment of the gesture, and the gesture asks for no box"
            );
            let shown = the_thumbnail_box(box_, source.client, source.aspect);
            assert_eq!(
                shown.destination,
                (0, 0, box_.0, box_.1),
                "the box is filled, edge to edge, at {box_:?}"
            );
            assert_eq!(
                shown.client, source.client,
                "the crop's window is the one placement's, never a box the pin was dragged to"
            );
            let (left, top, right, bottom) =
                shown.source.expect("the picture is what is cropped by");
            assert!(
                left >= picture.0
                    && top >= picture.1
                    && right <= picture.0 + picture.2
                    && bottom <= picture.1 + picture.3,
                "{box_:?} crops inside the film's own picture"
            );
            assert_eq!(
                shown,
                the_thumbnail_box(box_, source.client, source.aspect),
                "and the same box is always the same pair: nothing else is an input"
            );
        }

        let over = the_thumbnail_box((3840, 2160), source.client, source.aspect);
        assert_eq!(
            over.source,
            Some((
                picture.0,
                picture.1,
                picture.0 + picture.2,
                picture.1 + picture.3
            )),
            "a box over the film's own size is the picture whole, upscaled by the Shell"
        );
        assert!(
            over.clamped,
            "and the box reaches past the picture on both axes, so the crop is clamped to the \
             picture's own edge"
        );
        assert_eq!(
            over.destination,
            (0, 0, 3840, 2160),
            "and the box is still filled, so there is no bar either way"
        );
    }
}
