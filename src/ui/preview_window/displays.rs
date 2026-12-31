//! Display lookup seam: which display a point is on, what room it has, and which display sits
//! beside another.
//!
//! WHY: every box is fitted to one display's work area and drawn at one display's scale.
//! Before this seam, callers of `compute_mouse_layout` resolved bounds/scale inline through
//! Win32 and `clamp_pinned_box` resolved its display inside its own body, so placement could
//! only be tested against a real monitor.
//!
//! CONTRACT: the decision lives above the trait. `Displays::nearest` returns `Option<Display>`
//! (`None` when the driver cannot name a display, e.g. mid-display-change), and `display_at`
//! falls back to `Displays::primary` at `BASELINE_DPI`. Adapters never invent a fallback;
//! `RecordedDisplays` exercises both branches and records every ask in order.
//!
//! Two adapters: `Desktop` (real machine, reached through `DESKTOPS` and the `*_at` wrappers)
//! and `RecordedDisplays` (`#[cfg(test)]`). Same split as the pin-window seam:
//! `src/ui/preview_window/pin_window/window.rs::PinWindow` answers `hwnd() == 0` and
//! `src/ui/preview_window/pin_window.rs::end_pin` decides what a road does about it; kept
//! separate because this is the desk a hover asks before any window exists, not one pin's
//! window.
//!
//! Out of scope: display arrangement (which monitor is left of which, taskbar exclusion) is
//! Windows' answer; only `display_at` and `the_display_beside` decide which display a point or
//! direction belongs to.

use once_cell::sync::Lazy;
use std::sync::Mutex;
use windows::Win32::Foundation::{BOOL, LPARAM, POINT, RECT};
use windows::Win32::Graphics::Gdi::{
    EnumDisplayMonitors, GetMonitorInfoW, MonitorFromPoint, HDC, HMONITOR, MONITORINFO,
    MONITOR_DEFAULTTONEAREST,
};
use windows::Win32::UI::HiDpi::{GetDpiForMonitor, MDT_EFFECTIVE_DPI};
use windows::Win32::UI::WindowsAndMessaging::{
    GetSystemMetrics, SystemParametersInfoW, SM_CXVIRTUALSCREEN, SM_CYVIRTUALSCREEN,
    SM_XVIRTUALSCREEN, SM_YVIRTUALSCREEN, SPI_GETWORKAREA, SYSTEM_PARAMETERS_INFO_UPDATE_FLAGS,
};

use super::PinSide;
use super::ScreenBounds;

/// Fallback effective DPI when a display's scale cannot be read (`GetDpiForMonitor` fails or
/// returns 0 in `Desktop::scale_of`), and the 100% baseline layout margins assume (`dpi / 96`;
/// see `src/ui/preview_window/pointer.rs::logical_px`).
/// UNIT: effective DPI (96 = 100%); too high overflows the display, too low gives needlessly
/// small previews.
const BASELINE_DPI: u32 = 96;

/// One display as placement sees it: work area, effective DPI, and full monitor height.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct Display {
    /// Work area in physical (unscaled) pixels: monitor rectangle minus taskbar/app bars
    /// (`MONITORINFO::rcWork`).
    pub(super) work_area: ScreenBounds,
    /// Effective DPI (`MDT_EFFECTIVE_DPI`; 96 = 100%). Logical layout margins scale by `dpi / 96`
    /// (see `src/ui/preview_window/pointer.rs::logical_px`).
    pub(super) dpi: u32,
    /// Full monitor height in physical pixels (`rcMonitor.bottom - rcMonitor.top`), not work
    /// area. Text previews size glyphs as a share of this height so the same `Font Size` percent
    /// takes the same screen fraction on every display (see
    /// `src/text/text_paint.rs::TextMetrics::for_screen_height`).
    pub(super) screen_height: u32,
}

/// What a caller may ask of the desk: three questions about the machine's displays.
///
/// The point lookup, the primary fallback and the enumeration replace bare `MonitorFromPoint`
/// calls inside placement code. `nearest` returns `None` rather than a default so the fallback
/// decision stays above this trait and is reachable from `RecordedDisplays`.
pub(super) trait Displays {
    /// Display nearest `(x, y)`, or `None` when the driver names none.
    ///
    /// CONTRACT: nearest (not only containing) — a point in a gap between displays or beyond
    /// them still resolves to one (`MONITOR_DEFAULTTONEAREST` semantics), so placement needs
    /// no rule for invisible seams.
    fn nearest(&self, x: i32, y: i32) -> Option<Display>;

    /// Primary display's work area, used by `display_at` when `nearest` returns `None`.
    ///
    /// CONTRACT: one display, not the virtual-screen union (which straddles monitors).
    fn primary(&self) -> ScreenBounds;

    /// Every display's work area, for choosing the display beside another (see
    /// `the_display_beside`). CONTRACT: empty when no display can be named, in which case a
    /// move is refused rather than guessed.
    fn every(&self) -> Vec<ScreenBounds>;
}

/// Resolve the display for `(x, y)`: `nearest` if named, else `primary` at `BASELINE_DPI`.
///
/// GOTCHA: fallback `screen_height` is the primary work area's height, which may be smaller
/// than the monitor's full height by the taskbar size; `primary()` returns only `ScreenBounds`.
pub(super) fn display_at(displays: &dyn Displays, x: i32, y: i32) -> Display {
    displays.nearest(x, y).unwrap_or_else(|| {
        let work_area = displays.primary();
        Display {
            screen_height: work_area.height().max(1) as u32,
            work_area,
            dpi: BASELINE_DPI,
        }
    })
}

/// Real-machine `Desktop` adapter: the production `&dyn Displays` for every non-test caller,
/// reached directly or through the `*_at` wrappers.
///
/// Unit struct (holds no state), so callers cannot disagree about a value that carries none.
/// Tests pass `RecordedDisplays` directly instead of swapping a global. The only mutable state
/// on the real side is the module-level single-entry `MONITOR_DPI` cache.
pub(super) const DESKTOPS: Desktop = Desktop;

/// Work area of the display containing or nearest `(x, y)` (see `display_at`).
pub(super) fn work_area_at(x: i32, y: i32) -> ScreenBounds {
    display_at(&DESKTOPS, x, y).work_area
}

/// `work_area_at(0, 0)` under a name that means "the primary" — dead code, no callers.
///
/// GOTCHA: `work_area_at(0, 0)` resolves the display nearest the origin, which is not
/// necessarily the primary when another monitor sits left of or above it. Films are launched
/// off-screen and moved onto their box during adoption
/// (`src/ui/preview_window/pin_film_thumbnail.rs::adopt_the_source` -> `place_the_source`), before
/// the source draws (`the_source_drew`), so no geometry offsets by a work-area origin (see
/// `src/ui/preview_window/pin_film_thumbnail.rs::the_source_launch_origin`, which returns the
/// fixed `OFF_THE_SCREEN` origin).
#[allow(dead_code)]
pub(super) fn the_primary_work_area() -> ScreenBounds {
    work_area_at(0, 0)
}

/// Display beside `from` on `side`, chosen by work-area horizontal middle: among displays whose
/// middle lies left/right of `from`'s middle, the nearest; `None` when none qualifies.
///
/// CONTRACT: no wrap-around — the leftmost display + `PinSide::Left` is `None`, so the window
/// stays put instead of jumping to the far edge of the desk. Horizontal middles only; no y
/// comparison.
pub(super) fn the_display_beside(
    displays: &dyn Displays,
    from: ScreenBounds,
    side: PinSide,
) -> Option<ScreenBounds> {
    let middle = |bounds: ScreenBounds| (bounds.left + bounds.right) / 2;
    let here = middle(from);

    displays
        .every()
        .into_iter()
        .filter(|room| match side {
            PinSide::Left => middle(*room) < here,
            PinSide::Right => middle(*room) > here,
        })
        .min_by_key(|room| (middle(*room) - here).abs())
}

/// Effective DPI of the display containing or nearest `(x, y)` (see `display_at`).
pub(super) fn dpi_at(x: i32, y: i32) -> u32 {
    display_at(&DESKTOPS, x, y).dpi
}

/// Full monitor pixel height of the display containing or nearest `(x, y)`; text previews size
/// glyphs as a share of this (see `Display::screen_height`).
pub(super) fn screen_height_at(x: i32, y: i32) -> u32 {
    display_at(&DESKTOPS, x, y).screen_height
}

/// Real-machine `Displays` adapter: Win32 `MonitorFromPoint`, `GetMonitorInfoW`,
/// `GetDpiForMonitor`, `EnumDisplayMonitors`.
///
/// Unit struct like `src/ui/preview_window/pin_lifecycle.rs::Win32PinWindow`: holds no state,
/// so callers cannot disagree about a value that carries none.
#[derive(Clone, Copy)]
pub(super) struct Desktop;

impl Desktop {
    /// Primary display's work area: `SystemParametersInfoW(SPI_GETWORKAREA)` first, else
    /// `virtual_screen` (union of all displays) as a last resort.
    ///
    /// WHY the order: `SPI_GETWORKAREA` answers one display minus taskbar; the virtual screen
    /// is every display with no taskbar excluded and would straddle monitors, so it is used
    /// only when the primary query fails.
    fn primary_work_area(&self) -> ScreenBounds {
        unsafe {
            let mut work = RECT::default();
            if SystemParametersInfoW(
                SPI_GETWORKAREA,
                0,
                Some(&mut work as *mut RECT as *mut core::ffi::c_void),
                SYSTEM_PARAMETERS_INFO_UPDATE_FLAGS(0),
            )
            .is_ok()
            {
                return ScreenBounds {
                    left: work.left,
                    top: work.top,
                    right: work.right,
                    bottom: work.bottom,
                };
            }
        }

        self.virtual_screen()
    }

    /// Union of all displays in virtual-screen coordinates (`SM_X/YVIRTUALSCREEN`, `SM_CX/CY`
    /// width/height clamped to >= 1).
    ///
    /// XREF: last-resort fallback in `primary_work_area`, and the rectangle a model viewer's
    /// window is parked past — `desktop.right + PARKING_MARGIN`, off every monitor (see
    /// `src/ui/preview_window/f3d_player.rs::the_parking_origin`).
    pub(super) fn virtual_screen(&self) -> ScreenBounds {
        unsafe {
            let left = GetSystemMetrics(SM_XVIRTUALSCREEN);
            let top = GetSystemMetrics(SM_YVIRTUALSCREEN);
            let width = GetSystemMetrics(SM_CXVIRTUALSCREEN).max(1);
            let height = GetSystemMetrics(SM_CYVIRTUALSCREEN).max(1);

            ScreenBounds {
                left,
                top,
                right: left + width,
                bottom: top + height,
            }
        }
    }

    /// Effective DPI for `monitor` (an `HMONITOR` carried as `isize`), cached in the
    /// single-entry `MONITOR_DPI` slot keyed by handle.
    ///
    /// CONTRACT: `GetDpiForMonitor(MDT_EFFECTIVE_DPI)`; failure or `dpi_x == 0` -> `BASELINE_DPI`.
    /// WHY per-monitor, not per-window: a window reports the scale its own process was told
    /// about (a UWP window can disagree with the display).
    /// GOTCHA: same handle never re-asks the driver; a monitor whose scaling changes in place
    /// returns the stale cached value until a different monitor is queried. The pointer probe
    /// calls this each tick and each layout calls it again, so the cache bounds lock traffic.
    fn scale_of(&self, monitor: isize) -> u32 {
        if let Ok(cached) = MONITOR_DPI.lock() {
            if let Some((cached_monitor, dpi)) = *cached {
                if cached_monitor == monitor {
                    return dpi;
                }
            }
        }

        let mut dpi = BASELINE_DPI;
        let mut dpi_x = 0u32;
        let mut dpi_y = 0u32;
        unsafe {
            if GetDpiForMonitor(
                monitor_handle(monitor),
                MDT_EFFECTIVE_DPI,
                &mut dpi_x,
                &mut dpi_y,
            )
            .is_ok()
                && dpi_x > 0
            {
                dpi = dpi_x;
            }
        }

        if let Ok(mut cached) = MONITOR_DPI.lock() {
            *cached = Some((monitor, dpi));
        }

        dpi
    }
}

impl Displays for Desktop {
    fn nearest(&self, x: i32, y: i32) -> Option<Display> {
        let monitor = unsafe { MonitorFromPoint(POINT { x, y }, MONITOR_DEFAULTTONEAREST) };
        if monitor.is_invalid() {
            return None;
        }

        let mut work = None;
        let mut screen_height = None;
        unsafe {
            let mut info = MONITORINFO {
                cbSize: std::mem::size_of::<MONITORINFO>() as u32,
                ..Default::default()
            };
            if GetMonitorInfoW(monitor, &mut info).as_bool() {
                let area = info.rcWork;
                work = Some(ScreenBounds {
                    left: area.left,
                    top: area.top,
                    right: area.right,
                    bottom: area.bottom,
                });
                screen_height = Some((info.rcMonitor.bottom - info.rcMonitor.top).max(1) as u32);
            }
        }

        // A named monitor whose `GetMonitorInfoW` failed still returns a `Display`: work area
        // falls back to `primary_work_area()`, `screen_height` to that work area's height, while
        // `dpi` still comes from this monitor. Only an invalid `HMONITOR` yields `None`.
        let work_area = work.unwrap_or_else(|| self.primary_work_area());
        Some(Display {
            screen_height: screen_height.unwrap_or_else(|| work_area.height().max(1) as u32),
            work_area,
            dpi: self.scale_of(monitor.0 as isize),
        })
    }

    fn primary(&self) -> ScreenBounds {
        self.primary_work_area()
    }

    /// Every display's work area from `EnumDisplayMonitors` (`rcWork`, not `rcMonitor`), for
    /// carrying a window to another display.
    ///
    /// CONTRACT: unreadable monitors are skipped; the callback always continues (`BOOL(1)`). A
    /// failed or early-stopped walk still returns the displays already collected, so the caller
    /// refuses a move only when the list is empty.
    fn every(&self) -> Vec<ScreenBounds> {
        /// `EnumDisplayMonitors` callback: push one monitor's `rcWork` into the
        /// `Vec<ScreenBounds>` pointed to by `data`; skip if `GetMonitorInfoW` fails; always
        /// continue (`BOOL(1)`).
        ///
        /// SAFETY: `data` must be a valid `*mut Vec<ScreenBounds>` for the synchronous
        /// `EnumDisplayMonitors` walk that invokes this callback.
        unsafe extern "system" fn collect(
            monitor: HMONITOR,
            _dc: HDC,
            _rect: *mut RECT,
            data: LPARAM,
        ) -> BOOL {
            let mut info = MONITORINFO {
                cbSize: std::mem::size_of::<MONITORINFO>() as u32,
                ..Default::default()
            };
            if GetMonitorInfoW(monitor, &mut info).as_bool() {
                let room = info.rcWork;
                (*(data.0 as *mut Vec<ScreenBounds>)).push(ScreenBounds {
                    left: room.left,
                    top: room.top,
                    right: room.right,
                    bottom: room.bottom,
                });
            }

            BOOL(1)
        }

        let mut rooms: Vec<ScreenBounds> = Vec::new();
        unsafe {
            let data = LPARAM(&mut rooms as *mut Vec<ScreenBounds> as isize);
            // Result ignored: a partial walk still leaves collected rooms in `rooms`.
            let _ = EnumDisplayMonitors(None, None, Some(collect), data);
        }

        rooms
    }
}

/// Single-entry cache of the last queried monitor handle and its effective DPI.
/// INVARIANT: keyed by `HMONITOR` as `isize`; only `Desktop::scale_of` reads/writes it (tests
/// reset it).
static MONITOR_DPI: Lazy<Mutex<Option<(isize, u32)>>> = Lazy::new(|| Mutex::new(None));

/// Cast a display handle stored as `isize` back to `HMONITOR` (`*mut c_void`).
///
/// Handles are opaque raw pointers (same `isize` convention as
/// `src/ui/preview_window/pin_window/window.rs::PinWindow`); never an `HWND` and never
/// dereferenced in this file.
fn monitor_handle(monitor: isize) -> HMONITOR {
    HMONITOR(monitor as *mut _)
}

/// Test `Displays` adapter: answers from supplied bounds/scales and records every ask in order.
///
/// Models a desk with one or more named displays (`one_display` / `desk_of`) and one that can
/// name none (`no_display_to_name`), making the `display_at` fallback branch and "which point
/// was asked about" assertions reachable without a real desktop. Not a Windows mock: it returns
/// only the `ScreenBounds`/scale values `Displays` exposes.
#[cfg(test)]
pub(super) struct RecordedDisplays {
    /// Fallback display when a point lies inside no `every` room; `None` = cannot name one.
    named: Option<ScreenBounds>,
    /// Effective DPI reported for every named display.
    named_dpi: u32,
    /// Work area returned by `Displays::primary`.
    primary: ScreenBounds,
    /// Displays returned by `Displays::every` and searched by `nearest` for containment.
    every: Vec<ScreenBounds>,
    /// Every recorded ask, in order.
    asks: Mutex<Vec<DisplayAsk>>,
}

/// One recorded ask: `Nearest((x, y))` or `Primary` (the fallback queried after `nearest`
/// returned `None`).
#[cfg(test)]
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum DisplayAsk {
    /// Display nearest `(x, y)` was asked for.
    Nearest((i32, i32)),
    /// Primary work area was asked for (only reached via `display_at` fallback).
    Primary,
}

#[cfg(test)]
impl RecordedDisplays {
    /// Machine with one display whose work area is `bounds`, reported at `dpi`.
    pub(super) fn one_display(bounds: ScreenBounds, dpi: u32) -> Self {
        Self::desk_of(&[bounds], dpi)
    }

    /// Machine with several displays at one `dpi`: `nearest` resolves a point to the room
    /// containing it (half-open `[left, right) x [top, bottom)`), else the first room; `every`
    /// returns all rooms in order.
    pub(super) fn desk_of(rooms: &[ScreenBounds], dpi: u32) -> Self {
        let first = rooms.first().copied().unwrap_or(ScreenBounds {
            left: 0,
            top: 0,
            right: 0,
            bottom: 0,
        });

        Self {
            named: rooms.first().copied(),
            named_dpi: dpi,
            primary: first,
            every: rooms.to_vec(),
            asks: Mutex::new(Vec::new()),
        }
    }

    /// Machine whose driver names no display for any point (`nearest` -> `None`, `every` ->
    /// empty); `primary` still answers `primary`, at `BASELINE_DPI`.
    pub(super) fn no_display_to_name(primary: ScreenBounds) -> Self {
        Self {
            named: None,
            named_dpi: BASELINE_DPI,
            primary,
            every: Vec::new(),
            asks: Mutex::new(Vec::new()),
        }
    }

    /// Every recorded ask, in the order asked.
    pub(super) fn asks(&self) -> Vec<DisplayAsk> {
        self.asks
            .lock()
            .map(|asks| asks.clone())
            .unwrap_or_default()
    }

    /// Points recorded for `DisplayAsk::Nearest`, in order; `Primary` asks omitted.
    /// CONTRACT: narrow form for tests asserting which anchor point a box decision queried.
    pub(super) fn points_asked_about(&self) -> Vec<(i32, i32)> {
        self.asks()
            .into_iter()
            .filter_map(|ask| match ask {
                DisplayAsk::Nearest(point) => Some(point),
                DisplayAsk::Primary => None,
            })
            .collect()
    }

    fn record(&self, ask: DisplayAsk) {
        if let Ok(mut asks) = self.asks.lock() {
            asks.push(ask);
        }
    }
}

#[cfg(test)]
impl Displays for RecordedDisplays {
    fn nearest(&self, x: i32, y: i32) -> Option<Display> {
        self.record(DisplayAsk::Nearest((x, y)));
        // INVARIANT: containment is half-open `[left, right) x [top, bottom)`; first containing
        // room wins. A point in no room falls back to `named` (first room of `desk_of`, `None`
        // for `no_display_to_name`). `screen_height` is the room's own height and every room
        // shares `named_dpi`.
        let room = self
            .every
            .iter()
            .copied()
            .find(|room| x >= room.left && x < room.right && y >= room.top && y < room.bottom)
            .or(self.named)?;

        Some(Display {
            work_area: room,
            dpi: self.named_dpi,
            screen_height: room.height().max(1) as u32,
        })
    }

    fn primary(&self) -> ScreenBounds {
        self.record(DisplayAsk::Primary);
        self.primary
    }

    fn every(&self) -> Vec<ScreenBounds> {
        self.every.clone()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Work area 1000x800 at the origin, used by most tests (DPI is passed separately).
    fn the_desk() -> ScreenBounds {
        ScreenBounds {
            left: 0,
            top: 0,
            right: 1000,
            bottom: 800,
        }
    }

    /// Second work area to the right of `the_desk` (x 1000..2000), so the two can be told apart.
    fn the_second_display() -> ScreenBounds {
        ScreenBounds {
            left: 1000,
            top: 0,
            right: 2000,
            bottom: 800,
        }
    }

    /// A point resolves to the display whose work area contains it.
    ///
    /// Guards against using the primary or the union of displays: on a single-monitor machine
    /// the union and the display are the same rectangle, so a union bug is invisible there.
    #[test]
    fn a_point_is_placed_on_the_display_it_is_on() {
        for (point, expected) in [
            ((10, 10), the_desk()),
            ((1500, 400), the_second_display()),
            ((10, 700), the_desk()),
            ((1990, 790), the_second_display()),
        ] {
            let desk = RecordedDisplays::one_display(expected, 96);
            assert_eq!(
                display_at(&desk, point.0, point.1).work_area,
                expected,
                "({point:?}) belongs to the display it is on"
            );
        }
    }

    /// When `nearest` returns `None`, `display_at` asks `primary` and returns it at
    /// `BASELINE_DPI` with `screen_height` from the work area height.
    /// ORDER: `Nearest` is recorded before `Primary`.
    #[test]
    fn a_point_no_display_can_be_named_for_is_placed_on_the_primary_one() {
        let desk = RecordedDisplays::no_display_to_name(the_desk());

        assert_eq!(
            display_at(&desk, 400, 400),
            Display {
                work_area: the_desk(),
                dpi: BASELINE_DPI,
                screen_height: the_desk().height() as u32,
            },
            "somewhere it is wholly visible, rather than somewhere it is not"
        );
        assert_eq!(
            desk.asks(),
            vec![
                DisplayAsk::Nearest((400, 400)),
                DisplayAsk::Primary,
            ],
            "the display is looked for first and the fallback is only reached because it was not found"
        );
    }

    /// `screen_height` comes from the same display as `work_area`, not from the desk's first
    /// display (the recorder reports the resolved room's height).
    #[test]
    fn the_screen_height_comes_from_the_same_display_as_the_room() {
        let tall = ScreenBounds {
            left: 1000,
            top: 0,
            right: 2920,
            bottom: 2160,
        };
        let desk = RecordedDisplays::desk_of(&[the_desk(), tall], 96);

        assert_eq!(
            display_at(&desk, 1500, 300).screen_height,
            tall.height() as u32,
            "the taller display answers with its own height"
        );
        assert_eq!(
            display_at(&desk, 10, 10).screen_height,
            the_desk().height() as u32,
            "and the short one with its own"
        );
    }

    /// `work_area` and `dpi` come from the same display for a point.
    ///
    /// Previously bounds and DPI were two separate Win32 lookups; a box sized by one and clamped
    /// by the other had margins in another display's pixels (`monitor_dpi_from_point` in
    /// `src/ui/preview_window/dimensions.rs` still wraps `dpi_at`).
    #[test]
    fn the_room_and_the_scale_come_from_the_same_display() {
        let desk = RecordedDisplays::one_display(the_second_display(), 144);

        assert_eq!(
            display_at(&desk, 1200, 300),
            Display {
                work_area: the_second_display(),
                dpi: 144,
                screen_height: the_second_display().height() as u32,
            },
            "both halves are the display the point is on"
        );
    }

    /// `Desktop::scale_of` caches one monitor handle's DPI and queries the driver again for a
    /// different handle.
    ///
    /// Uses fake handles (0x1, 0x2) against the real `DESKTOPS`: `GetDpiForMonitor` fails for
    /// them and yields `BASELINE_DPI`, enough to assert cache read/write. Resets `MONITOR_DPI`
    /// before and after. GOTCHA: cache is single-entry; the same handle never re-asks.
    #[test]
    fn a_display_s_scale_is_remembered_for_that_display_and_no_other() {
        if let Ok(mut cached) = MONITOR_DPI.lock() {
            *cached = None;
        }

        let first = DESKTOPS.scale_of(0x1);
        assert_eq!(
            DESKTOPS.scale_of(0x1),
            first,
            "the same display answered from the cache rather than from the driver"
        );
        let cached = MONITOR_DPI.lock().map(|cached| *cached).unwrap_or(None);
        assert_eq!(
            cached.map(|(_, dpi)| dpi),
            Some(first),
            "and the cached answer is the one that was asked for"
        );

        DESKTOPS.scale_of(0x2);
        let cached = MONITOR_DPI.lock().map(|cached| *cached).unwrap_or(None);
        assert_eq!(
            cached.map(|(monitor, _)| monitor),
            Some(0x2),
            "a display named after the one that was cached is asked about rather than read out"
        );

        if let Ok(mut cached) = MONITOR_DPI.lock() {
            *cached = None;
        }
    }

    /// `primary` fallback is one display, not the virtual-screen union (`SM_XVIRTUALSCREEN` is
    /// every display at once and would straddle monitors).
    #[test]
    fn the_fallback_is_one_display_and_not_the_union_of_them() {
        let desk = RecordedDisplays::no_display_to_name(the_desk());
        let Display { work_area, .. } = display_at(&desk, -5_000, -5_000);

        assert_eq!(work_area, the_desk());
        assert!(
            work_area
                != ScreenBounds {
                    left: 0,
                    top: 0,
                    right: 2000,
                    bottom: 800,
                },
            "a point no display can be named for is placed on one display rather than on the union"
        );
    }

    /// `the_display_beside` picks the nearest display by horizontal work-area middle on the asked
    /// side; `None` at the desk edge (no wrap-around, so `Win`+`Shift`+`Left` on the leftmost
    /// display cannot jump to the far right).
    #[test]
    fn the_display_beside_is_the_nearest_one_on_that_side_and_nothing_at_the_edge() {
        let third = ScreenBounds {
            left: 2000,
            top: 0,
            right: 3000,
            bottom: 800,
        };
        let desk = RecordedDisplays::desk_of(&[the_desk(), the_second_display(), third], 96);

        assert_eq!(
            the_display_beside(&desk, the_desk(), PinSide::Right),
            Some(the_second_display()),
            "the display beside this one is the nearest of those on that side, not the furthest"
        );
        assert_eq!(
            the_display_beside(&desk, third, PinSide::Left),
            Some(the_second_display()),
            "and the same the other way"
        );
        assert_eq!(
            the_display_beside(&desk, the_desk(), PinSide::Left),
            None,
            "the leftmost display has nothing to its left: the desk is not wrapped around"
        );
        assert_eq!(
            the_display_beside(&desk, third, PinSide::Right),
            None,
            "nor does the rightmost have anything to its right"
        );
    }
}
