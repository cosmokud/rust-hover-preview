//! Wheel zoom for a pinned picture: drawn size, pan, bounce, and the window box that follows.
//!
//! Applies only to `MediaType::is_zoomable_picture`; those kinds are `PinFrame::Shaped` with overlay
//! chrome, so window box == media box == band (`pin_overlay_chrome`, `pinned_band_rows`).
//!
//! Two stages, one number: the window grows about the picture's centre until it reaches the
//! `Fit to Screen` cap (`pin_zoom_cap`), then stays there while the picture keeps growing inside it.
//! Both stages are `window_w = min(drawn_w, cap)`; `drawn_w / window_w` is 1 below the cap and > 1
//! above it, and a zoom out spends that overhang before the window shrinks (`pin_zoom_to`).
//!
//! A picture already wider than its fit gets its own width as the cap: the cap only stops a window
//! growing and never shrinks one (`pin_zoom_cap`).
//!
//! A pan carried off the window (backdrop showing) is brought home by a zoom out over the last
//! notch's worth of overhang (`home_share`), with an optional bounce over the end that moves the
//! image inside the window only, never the window box (`pin_zoom_step`, `bounce_swing`).

use super::*;

/// Wheel multiplier per notch.
///
/// CONTRACT: zoom out divides by this factor (negative exponent in `notch_step`), so one notch in
/// and one notch out cancel. A fractional notch (high-resolution wheel: `PIN_ZOOM_DELTA` raw delta
/// divided by `WHEEL_DELTA`) uses a fractional exponent of the same factor.
pub(super) const PIN_ZOOM_PER_NOTCH: f32 = 1.10;

/// Arrival threshold for a release, in drawn px: within this of `toward`, `pin_zoom_release` snaps
/// to `toward`.
///
/// WHY: the chase never lands by itself; without the snap the loop would keep the frame cadence
/// forever for sub-pixel movement. Settling to `toward` also ends `PinZoom::travelling`, after
/// which the loop stops animating and `pin_zoom_oversize_box` may relayout at the settled size.
pub(super) const PIN_ZOOM_SETTLED_PIXELS: f32 = 0.25;

/// Time constant of a release, in seconds: 90% of the remaining ask is carried out in this time
/// (`released_share`).
///
/// WHY share-of-remainder in seconds: frame-rate independent (two half-length frames equal one full
/// frame) and stateless (no velocity carried between frames).
pub(super) const PIN_ZOOM_RELEASE_SECONDS: f32 = 0.1;

/// Fraction of the remaining ask still left after `PIN_ZOOM_RELEASE_SECONDS`: 0.1, giving
/// `released_share = 1 - 0.1^(dt / PIN_ZOOM_RELEASE_SECONDS)` (0.9 carried out in one time
/// constant, 0.99 in two).
const PIN_ZOOM_RELEASE_LEFT: f32 = 0.1;

/// Fallback for `pin_zoom_bounce_seconds` when the `CONFIG` lock is poisoned: 100 ms
/// (`crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_MS`).
///
/// It is the phase-1 home glide of a bounce (image pan factor 1 -> 0); `bounce_swing` lays the
/// optional phase-2 overshoot after it.
pub(super) const PIN_ZOOM_BOUNCE_SECONDS: f32 =
    crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_MS as f32 / 1000.0;

/// Bounce phase-1 (return home) duration in seconds: `config.pin_zoom_bounce_ms / 1000` (default
/// 100 ms; `sanitize_pin_zoom_bounce_ms` clamps 0..=10000; 0 disables the bounce). Falls back to
/// `PIN_ZOOM_BOUNCE_SECONDS` if the `CONFIG` lock is poisoned.
pub(super) fn pin_zoom_bounce_seconds() -> f32 {
    crate::CONFIG
        .lock()
        .map(|config| config.pin_zoom_bounce_ms as f32 / 1000.0)
        .unwrap_or(PIN_ZOOM_BOUNCE_SECONDS)
}

/// Whether bounce phase 2 (overshoot past centre) is enabled: `config.pin_zoom_bounce_gate`
/// (default `true`, `DEFAULT_PIN_ZOOM_BOUNCE_GATE`). Effective only with
/// `pin_zoom_bounce_speed_ms > 0` and `pin_zoom_bounce_power > 0` (`bounce_swing`).
pub(super) fn pin_zoom_bounce_gate() -> bool {
    crate::CONFIG
        .lock()
        .map(|config| config.pin_zoom_bounce_gate)
        .unwrap_or(crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_GATE)
}

/// Bounce phase-2 (overshoot) duration in seconds: `config.pin_zoom_bounce_speed_ms / 1000`
/// (default 0 = phase 2 disabled; `sanitize_pin_zoom_bounce_speed_ms` clamps 0..=5000). Phase 2
/// swings `-power * sin(pi * t)` over this duration (`bounce_swing`).
pub(super) fn pin_zoom_bounce_speed_seconds() -> f32 {
    crate::CONFIG
        .lock()
        .map(|config| config.pin_zoom_bounce_speed_ms as f32 / 1000.0)
        .unwrap_or(crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS as f32 / 1000.0)
}

/// Overshoot amplitude of bounce phase 2: `config.pin_zoom_bounce_power` (default
/// `DEFAULT_PIN_ZOOM_BOUNCE_POWER` = 0.04), as a share of the pan offset being brought home.
/// UNIT: factor; peak offset is `-power * pan` (`bounce_swing`).
pub(super) fn pin_zoom_bounce_power() -> f32 {
    crate::CONFIG
        .lock()
        .map(|config| config.pin_zoom_bounce_power)
        .unwrap_or(crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_POWER)
}

/// Minimum bounce travel, in px: `max(|pan.x|, |pan.y|) * (1 + power)` must exceed this for a
/// bounce to start (`pin_zoom_bounce`).
///
/// WHY: a picture at or near the window centre has almost no offset to swing; the frames are not
/// worth it and the zoom out stays a plain motion.
const PIN_ZOOM_BOUNCE_LEAST_PIXELS: f32 = 1.0;

/// Clamp for one frame's elapsed time in a release, in seconds.
///
/// GOTCHA: the loop wakes on input as well as on cadence, so a tick can be arbitrarily late (hover
/// answered, file read, machine asleep); releasing a whole second's ask at once would jump. Above
/// `FRAME_WAIT_MS` (16 ms, `tick.rs`) so ordinary frames are never clamped (`released_share`).
pub(super) const PIN_ZOOM_LONGEST_FRAME: f32 = 0.033;

/// Zoom-out floor as a share of the display's work area (`PinZoomInputs::room`), in either
/// direction: the hard limit a zoom out stops at (`pin_zoom_floor`).
///
/// WHY share of room, not logical px: the limit is about the screen, not the picture; 1% keeps a
/// mark that can be found and grown again on any monitor.
pub(super) const PIN_ZOOM_FLOOR_SHARE: f32 = 0.01;

/// Upper clamp on `PinZoom::drawn.0`, in physical px: arithmetic guard, not a zoom-in limit.
///
/// WHY: `notch_step` is an exponent of the accumulated wheel delta (`src/shell/wheel_input.rs::wheel_hook_proc`
/// adds the raw signed 16-bit delta to `PIN_ZOOM_DELTA`; `take_pin_zoom_delta` drains it), so a
/// large or repeated delta asks for a size no float holds. At 1e9 the placement term
/// `(width - drawn_w) / 2` in `picture_box` still fits an `i32` with room to spare.
pub(super) const PIN_ZOOM_CEILING: f32 = 1.0e9;

/// Wheel-zoom view of a pinned picture: drawn size, pan, travel target/anchor, ideal window centre,
/// and bounce clock.
///
/// Held as `PinnedPreview::zoom` (`Some` only for `MediaType::is_zoomable_picture`). Persists
/// across repaints and answers hit tests: a press on the media pans instead of moving the window
/// when `picture_box(size) != (0, 0, size.0, size.1)` (`pin_input.rs::begin_pin_pan`).
#[derive(Clone, Copy, PartialEq, Debug)]
pub(super) struct PinZoom {
    /// Drawn picture size, `(width, height)` in physical px: equal to the window while the picture
    /// fills it, larger once the window stops at `pin_zoom_cap` and the picture does not.
    ///
    /// INVARIANT: `drawn.1 / drawn.0` (`shape`) is the picture's aspect and never changes: every
    /// step multiplies this pair, never a rounded window box, so aspect cannot drift over a long
    /// scroll. `drawn.0` follows `toward` over the travel frames (`pin_zoom_step`); it is where the
    /// picture *is*, not where it is going.
    pub(super) drawn: (f32, f32),
    /// Picture-centre offset from the window centre, in physical px (positive = picture centre
    /// right/down of the window centre; `picture_box` adds `pan.round()` to the centred box).
    /// INVARIANT: `(0, 0)` while the picture fills the window (`fills` gate in `pin_zoom_to`);
    /// scaled by `home_share` on zoom out and by `bounce_swing` at draw time (`swung_pan`); pan
    /// drags add pointer travel (`pin_geometry.rs::apply_pin_drag`).
    pub(super) pan: (f32, f32),
    /// Target drawn width asked for by the wheel: where `drawn.0` is travelling to. One width
    /// because height = width * `shape`; `still`/`filling` set `toward == drawn.0` (settled),
    /// `aim_pin_zoom` writes the new target, `pin_zoom_after` sets it to its landed `drawn.0`.
    pub(super) toward: f32,
    /// Screen px point captured at the last wheel notch (`cursor_screen_point`), kept for every
    /// frame of the travel so the picture does not follow a moving cursor.
    ///
    /// CONTRACT: `pin_zoom_inputs` passes it as `PinZoomInputs::pointer`. `pin_zoom_to` uses it
    /// only while the picture does not fill the window (`!fills(drawn, bounce, size)`); below the
    /// cap the picture fills the window, so pan is `(0, 0)` and the window grows about the picture's
    /// centre. `None` (no pointer) forces pan `(0, 0)`.
    pub(super) anchor: Option<(i32, i32)>,
    /// Ideal window centre on screen, in `f32` px: the point every travel frame places the box
    /// about. `pin_zoom_to` rounds the ideal rect outward once per edge about this centre and never
    /// reads the placed whole-pixel box back as the next frame's centre (that caused half-pixel
    /// shake on odd-width boxes).
    ///
    /// Only `still`/`filling`, `reseat` (`aim_pin_zoom` when not travelling; `pin_bubble.rs::restore_pin`
    /// on a carried-bubble re-place) and `carried` (`pin_geometry.rs::apply_pin_drag` Move, with the
    /// clamped box delta) choose its value; `pin_zoom_to` copies it through unchanged. Private so
    /// no other module can add a fourth rule.
    centre: (f32, f32),
    /// Bounce clock in seconds: 0 = no bounce. Non-zero only while a zoom out that reaches the fit
    /// animates the image home and overshoots (`pin_zoom_bounce`); `travelling()` stays true while
    /// `bounce > 0`.
    /// Image-only motion: `swung_pan` scales the drawn pan by this; the window box never depends on
    /// it, and `fills` treats `bounce > 0` as not filling so the swung pan keeps being drawn.
    pub(super) bounce: f32,
}

impl PinZoom {
    /// Fill `content` (media box, physical px): the initial view for a zoomable take-up/swap
    /// (`pin_install.rs::take_up_pinned_window_with_facts`) and the reset of any whole-window box
    /// change (`reset_pin_zoom`). Settled: `toward = drawn.0`, `anchor = None`, `bounce = 0`.
    pub(super) fn filling(content: ScreenRegion) -> Self {
        let (width, height) = region_size(content);

        Self::still(
            (width as f32, height as f32),
            (0.0, 0.0),
            centred_on(content),
        )
    }

    /// Settled view at `drawn`/`pan` about `centre`: what an arrived zoom is, and the constructor
    /// tests use to spell a landing state. `toward = drawn.0` (not travelling), `anchor = None`,
    /// `bounce = 0`. `centre` is the window middle in the `f32` px placement walks (`PinZoom::centre`).
    pub(super) fn still(drawn: (f32, f32), pan: (f32, f32), centre: (f32, f32)) -> Self {
        Self {
            drawn,
            pan,
            toward: drawn.0,
            anchor: None,
            centre,
            bounce: 0.0,
        }
    }

    /// Seat `centre` on a box just chosen for the whole window: `centre = centred_on(content)`
    /// (exact middle, odd-width half pixel kept). Callers: `aim_pin_zoom` when `!travelling()`, and
    /// `pin_bubble.rs::restore_pin` after re-placing a carried bubble. Together with `carried` and
    /// `still`/`filling` (which rebuild the view on other box roads) these are the only writers of
    /// `centre` (`PinZoom::centre`).
    pub(super) fn reseat(&mut self, content: ScreenRegion) {
        self.centre = centred_on(content);
    }

    /// Translate `centre` by `moved` px when a hand moves the whole window (no size change):
    /// `pin_geometry.rs::apply_pin_drag` Move branch passes the clamped delta `content - was`, so
    /// the next notch grows about the box the hand left. The delta is the clamped movement (not the
    /// pointer ask); resize resets the view through `reset_pin_zoom` instead.
    pub(super) fn carried(&mut self, moved: (i32, i32)) {
        self.centre.0 += moved.0 as f32;
        self.centre.1 += moved.1 as f32;
    }

    /// Whether there is animation work for the loop: `drawn.0 != toward` (release in flight) or
    /// `bounce > 0` (swing in flight). Drives `pin_zoom_in_flight` and the loop's frame cadence.
    pub(super) fn travelling(&self) -> bool {
        self.drawn.0 != self.toward || self.bounce > 0.0
    }

    /// Pan used for drawing: `pan` scaled by `bounce_swing(bounce)` while a bounce runs (phase 1
    /// glides 1 -> 0, optional phase 2 overshoots negative and returns to 0); `pan` unchanged
    /// otherwise. Image-only: the window box comes from `pin_zoom_to` and never uses this.
    fn swung_pan(&self) -> (f32, f32) {
        if self.bounce <= 0.0 {
            return self.pan;
        }

        let swing = bounce_swing(self.bounce);

        (self.pan.0 * swing, self.pan.1 * swing)
    }

    /// Whole-pixel drawn size (`drawn_pixels`): the box `pin_zoom_oversize_box` asks
    /// `relayout_pinned_media` to decode at once a travel settles. Paint uses
    /// `picture_box`/`picture_place` instead.
    pub(super) fn drawn_size(&self) -> (i32, i32) {
        drawn_pixels(self.drawn)
    }

    /// Aspect ratio `drawn.1 / drawn.0` (height per unit width): constant for the pin's life;
    /// kept in floats so window rounding never distorts it.
    pub(super) fn shape(&self) -> f32 {
        self.drawn.1 / self.drawn.0
    }

    /// Whether the picture *is* its window (`fills(drawn, bounce, window)`): the whole band is the
    /// picture, with no pan to place and no overhang to sample.
    ///
    /// INVARIANT: `pin_zoom_to`'s pan gate asks the same `fills` of the placed whole-pixel box, and
    /// `picture_box`/`picture_place` ask this. The two roads must agree, or a pan is written into
    /// state that this frame's paint ignores and the next overhanging frame jumps.
    fn fills_window(&self, window: (i32, i32)) -> bool {
        fills(self.drawn, self.bounce, window)
    }

    /// Exact float landing rect in band-local px `(left, top, width, height)`: what the sampler is
    /// handed as `BandTarget::exact` (`resample_into_band`), and the float counterpart of
    /// `picture_box`. Returns `(0, 0, w, h)` while `fills_window`.
    ///
    /// WHY floats: the release moves `drawn`/pan by fractions of a pixel per frame; mapped through
    /// a whole-pixel box, the picture steps one px at each half-px crossing and jolts backwards at
    /// the end of a zoom. `BandTarget::exact` carries this rect to the sampler's fixed-point map.
    ///
    /// GOTCHA: `picture_place` and `picture_box` agree only up to rounding (`picture_box` rounds
    /// `drawn` and `pan` separately); a caller uses one or the other, never a mix.
    pub(super) fn picture_place(&self, window: (i32, i32)) -> (f32, f32, f32, f32) {
        let (width, height) = (window.0.max(1), window.1.max(1));
        if self.fills_window(window) {
            return (0.0, 0.0, width as f32, height as f32);
        }

        let (pan_x, pan_y) = self.swung_pan();

        (
            (width as f32 - self.drawn.0) / 2.0 + pan_x,
            (height as f32 - self.drawn.1) / 2.0 + pan_y,
            self.drawn.0,
            self.drawn.1,
        )
    }

    /// Whole-pixel landing box in band-local px `(left, top, right, bottom)`: where fill/backdrop
    /// and `compose_media_into_band`'s copy road (`copy_frame_into_band`) write the picture.
    ///
    /// CONTRACT: `(0, 0, w, h)` whenever `fills_window`, regardless of a stale pan; otherwise
    /// centred (`(w - drawn_w) / 2`) plus `pan.round()`, sized by `drawn_pixels`. Positive `pan`
    /// moves the box right/down: a hand dragging right (pan.x increases) steps the box right and the
    /// window shows the picture's left side.
    ///
    /// WHY the whole-pixel box: an opaque source whose size equals `frame` is copied 1:1 rather
    /// than resampled (`compose_media_into_band`; the sampler costs milliseconds per frame).
    pub(super) fn picture_box(&self, window: (i32, i32)) -> (i32, i32, i32, i32) {
        let (width, height) = (window.0.max(1), window.1.max(1));
        if self.fills_window(window) {
            return (0, 0, width, height);
        }

        let (drawn_width, drawn_height) = drawn_pixels(self.drawn);

        let (pan_x, pan_y) = self.swung_pan();
        let left = (width - drawn_width) / 2 + pan_x.round() as i32;
        let top = (height - drawn_height) / 2 + pan_y.round() as i32;

        (left, top, left + drawn_width, top + drawn_height)
    }
}

/// Share of a panned picture's offset kept, by overhang `overhang = drawn_w - window_w`: 1.0 when
/// `overhang >= window * (PIN_ZOOM_PER_NOTCH - 1)` (one notch's worth), else smoothstep of
/// `overhang / last` (0 at the fit, 1 at the threshold).
///
/// CONTRACT: called only on zoom out (`pin_zoom_to` when `drawn.0 < input.zoom.drawn.0`) and on pan
/// drags (`pin_geometry.rs::apply_pin_drag`), so the offset reaches 0 exactly as the picture
/// reaches the fit — no jump when the fit leaves no room to pan.
pub(super) fn home_share(overhang: f32, window: f32) -> f32 {
    let last = window * (PIN_ZOOM_PER_NOTCH - 1.0);
    if last <= 0.0 || overhang >= last {
        return 1.0;
    }

    let left = (overhang / last).clamp(0.0, 1.0);

    left * left * (3.0 - 2.0 * left)
}

/// Swing factor on the pan being brought home, at `at` seconds into a bounce. Phase 1
/// (`at < move_duration = pin_zoom_bounce_seconds()`): smoothstep glide 1.0 -> 0.0. Phase 2 (only
/// when `pin_zoom_bounce_gate()`, power > 0 and `pin_zoom_bounce_speed_seconds() > 0`):
/// `-power * sin(pi * t / bounce_duration)` — overshoots to `-power`, returns to 0. `at <= 0`,
/// `move_duration <= 0` or past phase 2 -> 0.0.
fn bounce_swing(at: f32) -> f32 {
    let move_duration = pin_zoom_bounce_seconds();
    if at <= 0.0 || move_duration <= 0.0 {
        return 0.0;
    }

    let gate = pin_zoom_bounce_gate();
    let bounce_duration = pin_zoom_bounce_speed_seconds();
    let power = pin_zoom_bounce_power();

    if at < move_duration {
        let p = (at / move_duration).clamp(0.0, 1.0);
        let smooth = p * p * (3.0 - 2.0 * p);
        1.0 - smooth
    } else if gate && power > 0.0 && bounce_duration > 0.0 {
        let t_bounce = at - move_duration;
        if t_bounce < bounce_duration {
            let p_bounce = (t_bounce / bounce_duration).clamp(0.0, 1.0);
            let turn = std::f32::consts::PI * p_bounce;
            -power * turn.sin()
        } else {
            0.0
        }
    } else {
        0.0
    }
}

/// Result of one zoom decision: the window/media box (`content`) and the picture view inside it.
pub(super) struct PinZoomPlan {
    pub(super) content: ScreenRegion,
    pub(super) zoom: PinZoom,
}

/// Inputs to one zoom decision, snapshotted from the pin once (`pin_zoom_inputs`): current media
/// box, current view, display DPI, work area, and the anchor point.
///
/// UNIT/CONTRACT: `content` is `PinnedPreview::content` (media box; equals the window box for
/// overlay zoomable pins); `room` is `work_area_at` at the middle of `pin.window_box()`, so a window
/// straddling two displays gets the work area of the display under its middle (`pin_zoom_inputs`).
/// `dpi` is the pin's stored DPI (`PinnedPreview::dpi`).
pub(super) struct PinZoomInputs {
    pub(super) content: ScreenRegion,
    pub(super) zoom: PinZoom,
    pub(super) dpi: u32,
    pub(super) room: ScreenBounds,
    /// Anchor captured at the last notch (`PinZoom::anchor`), NOT the live cursor: `Some` in screen
    /// px, used by `pin_zoom_to` only while `!fills(drawn, bounce, size)`; `None` forces pan
    /// `(0, 0)` (centred).
    pub(super) pointer: Option<(i32, i32)>,
}

/// Take a pinned picture one wheel's worth further in or out: the landed plan (`pin_zoom_to` at
/// `pin_zoom_toward`), or `None` when `notches == 0.0`.
///
/// `notches` is signed (positive = zoom in) and fractional: `event_loop.rs` passes
/// `take_pin_zoom_delta() as f32 / WHEEL_DELTA as f32` (`src/app/seam.rs`); more than one notch is
/// the same gesture multiplied out, so fast and slow wheels land on the same sizes (`notch_step`).
///
/// CONTRACT: pure — the cap, floor and picture/window split live here and in `pin_zoom_to`, never in
/// the window calls; a caller placing a box itself would be a second size rule. The plan is the
/// state the picture would have if the notches landed at once (`toward = drawn.0`): tests step it
/// notch by notch, while `aim_pin_zoom` reads only `plan.zoom.toward` and leaves the travel to
/// `pin_zoom_step` (the wheel hook never zooms; it only atomically adds the raw delta to
/// `PIN_ZOOM_DELTA` in `src/shell/wheel_input.rs::wheel_hook_proc`).
pub(super) fn pin_zoom_after(
    input: &PinZoomInputs,
    notches: f32,
    displays: &dyn Displays,
) -> Option<PinZoomPlan> {
    if notches == 0.0 {
        return None;
    }

    let mut plan = pin_zoom_to(input, pin_zoom_toward(input, notches), displays);
    // CONTRACT: the returned plan is a *settled* view (the notches landed at once): `toward` is
    // set to `drawn.0` so `travelling()` is false and tests can step it notch by notch.
    // `aim_pin_zoom` reads only `plan.zoom.toward`; its box/pan are discarded because the next
    // `pin_zoom_step` recomputes them from the travel width.
    plan.zoom.toward = plan.zoom.drawn.0;

    Some(plan)
}

/// Zoom cap in physical px: the `Fit to Screen` width of the current `input.content` shape in
/// `input.room` (`pinned_media_box(..., PreviewScale::FitToScreen)`). If `input.content` is already
/// at least that wide (taken up at 100% or dragged past fit), the cap is the current width, so the
/// cap only stops a window growing and never shrinks one.
pub(super) fn pin_zoom_cap(input: &PinZoomInputs) -> f32 {
    let (width, height) = region_size(input.content);
    let (fit_width, _) = pinned_media_box(
        (width.max(1) as u32, height.max(1) as u32),
        input.room,
        PreviewScale::FitToScreen,
    );
    if width as f32 >= fit_width as f32 {
        width as f32
    } else {
        fit_width.max(1) as f32
    }
}

/// Target drawn width for a wheel turn: `input.zoom.toward * notch_step(notches)`, clamped to
/// `pin_zoom_floor(input, input.zoom.toward)..=PIN_ZOOM_CEILING`.
///
/// INVARIANT: accumulates on `toward` (what the wheel asked for), not on `drawn` (where the picture
/// is), so a notch taken mid-travel counts from the previous target and fast/slow wheels land on
/// the same size.
///
/// CONTRACT: a zoom out (`notches < 0`) starting above `pin_zoom_cap` and landing below it clamps
/// to the cap exactly, so the window stops at fit rather than crossing it.
pub(super) fn pin_zoom_toward(input: &PinZoomInputs, notches: f32) -> f32 {
    let step = notch_step(notches);
    let floor = pin_zoom_floor(input, input.zoom.toward);
    let mut toward = (input.zoom.toward * step).max(floor).min(PIN_ZOOM_CEILING);

    if notches < 0.0 {
        let cap = pin_zoom_cap(input);
        if input.zoom.toward > cap && toward < cap {
            toward = cap;
        }
    }

    toward
}

/// Wheel turn as a multiplicative factor:
/// `PIN_ZOOM_PER_NOTCH.powi(trunc(notches)) * PIN_ZOOM_PER_NOTCH.powf(frac(notches))`.
///
/// WHY split exponent: a whole notch uses the exact power (notch in then out cancels); a sub-notch
/// delta from a precision wheel gets the same factor by fractional exponent instead of being
/// rounded to whole notches (which would discard most messages of a 1/3-notch wheel).
fn notch_step(notches: f32) -> f32 {
    let whole = notches.trunc();
    let part = notches - whole;

    // Whole notch = exact `powi`; `powf(0.0)` is exactly 1.0, so a detent wheel (integer notches)
    // takes the same product with no branch.
    PIN_ZOOM_PER_NOTCH.powi(whole as i32) * PIN_ZOOM_PER_NOTCH.powf(part)
}

/// Zoom-out floor width in physical px: `PIN_ZOOM_FLOOR_SHARE * max(room_w, room_h / shape)`,
/// capped at `already` (the width the zoom is currently targeting), so the floor stops a zoom out
/// without ever growing a box already below it.
///
/// WHY max of both axes: the picture has a shape; the wider of the two shares keeps both width
/// and height above the 1% limit.
// GOTCHA: `.min(already)` leaves a box that starts below the floor below it until it is zoomed in
// past the floor and back out. The resize floor `PIN_MIN_MEDIA_PIXELS` (48 logical px,
// `src/ui/preview_window/pin_geometry.rs`) exceeds this 1% floor on common displays; the gap only
// shows on displays wider/taller than ~4800 logical px.
fn pin_zoom_floor(input: &PinZoomInputs, already: f32) -> f32 {
    let shape = input.zoom.shape();
    let (room_width, room_height) = input.room.room();

    (PIN_ZOOM_FLOOR_SHARE * (room_width as f32).max(room_height as f32 / shape)).min(already)
}

/// Place a picture drawn `drawn_width` across: the window box (`content`) and the resulting
/// `PinZoom`. Single placement rule for a zoom: window = `min(drawn, cap)`, centred on
/// `input.zoom.centre`, desk-clamped; pan anchored on `input.pointer` unless the picture fills.
pub(super) fn pin_zoom_to(
    input: &PinZoomInputs,
    drawn_width: f32,
    displays: &dyn Displays,
) -> PinZoomPlan {
    let content = input.content;
    let shape = input.zoom.shape();

    // Clamp drawn width to [floor, ceiling]. The floor is asked of the width the picture currently
    // *is* (`input.zoom.drawn.0`), so a travel that reached the floor cannot be taken below it by
    // its own next frame (`pin_zoom_floor`).
    let drawn_width = drawn_width
        .max(pin_zoom_floor(input, input.zoom.drawn.0))
        .min(PIN_ZOOM_CEILING);
    let drawn = (drawn_width, drawn_width * shape);

    // Window cap = Fit-to-Screen width of the current box shape (`pin_zoom_cap`).
    let cap = pin_zoom_cap(input);

    // Two stages in one number: `window_w = min(drawn_w, cap)` (min 1.0). Height follows from
    // `shape` (no independent height clamp, so the window never takes a shape no picture has).
    let window_width = drawn_width.min(cap).max(1.0);

    // Place the ideal rect about `input.zoom.centre` and quantize once: one rounding per edge, to
    // nearest with ties outward (left/top `ceil(v - 0.5)`, right/bottom `floor(v + 0.5)`).
    // WHY ties outward: `round` (half away from zero) rounds both edges out on an odd-width ideal
    // rect, shifting the box half a px right/down and back the next frame; outward ties widen by
    // 1 px while keeping the travel's centre. NEVER re-derive the centre from the rounded box
    // (`PinZoom::centre`).
    let (half_width, half_height) = (window_width / 2.0, window_width * shape / 2.0);
    let placed = (
        (input.zoom.centre.0 - half_width - 0.5).ceil() as i32,
        (input.zoom.centre.1 - half_height - 0.5).ceil() as i32,
        (input.zoom.centre.0 + half_width + 0.5).floor() as i32,
        (input.zoom.centre.1 + half_height + 0.5).floor() as i32,
    );

    // Clamp the already-rounded whole-pixel rect (`clamp_pinned_box*`: reads the rect's own middle
    // to choose the display, pins edges to constants), never the float ideal rect: a float clamp
    // would be a second desk-edge rule and the edge does not shake. No "same size keep box"
    // early-out: an ideal rect of the same size may have moved, and holding the old box freezes a
    // slow travel until it jumps.
    // GOTCHA: a window already carried above the work-area top (`input.content.1 <
    // input.room.top`) keeps that place (`clamp_pinned_box` allows past-top); any other box is
    // pinned under the top (`clamp_pinned_box_within_top`).
    let placed = if input.content.1 < input.room.top {
        clamp_pinned_box(placed, input.dpi, displays)
    } else {
        clamp_pinned_box_within_top(placed, input.dpi, displays)
    };
    let size = region_size(placed);
    let box_centre = (
        (placed.0 + placed.2) as f32 / 2.0,
        (placed.1 + placed.3) as f32 / 2.0,
    );

    // Pan gate: allowed only where the picture has room to move — the same `fills(drawn,
    // bounce, size)` question `picture_box`/`picture_place` ask of this frame's box, evaluated on
    // the placed whole-pixel `size`. Must stay the same predicate: a pan the gate allows but the
    // paint fills sits in state and lands as a jump on the first overhanging frame after it.
    // (A picture the window's own size, or at the 1 px floor where the window can be wider than
    // `drawn`, fills and gets pan `(0, 0)` whatever it was carrying.)
    //
    // Anchor rule: the picture point under `pointer` stays put while the picture scales by `grown`:
    // new absolute picture centre = point + (current picture centre - point) * grown. Current
    // centre is `exact_x/exact_y` below; `dx/dy` is its offset from the pointer.
    //
    // Current picture centre on screen, unrounded: `input.content`'s float middle (odd-width box
    // keeps its .5 px) + `input.zoom.pan`. Anchor preservation is exact in floats; deriving this
    // from a rounded middle or rounded pan accumulates drift in the point under the anchor across
    // frames.
    let (exact_x, exact_y) = (
        (content.0 + content.2) as f32 / 2.0 + input.zoom.pan.0,
        (content.1 + content.3) as f32 / 2.0 + input.zoom.pan.1,
    );
    let pan = match input
        .pointer
        .filter(|_| !fills(drawn, input.zoom.bounce, size))
    {
        Some(point) => {
            let grown = drawn.0 / input.zoom.drawn.0;
            let (dx, dy) = (exact_x - point.0 as f32, exact_y - point.1 as f32);

            (
                point.0 as f32 - box_centre.0 + dx * grown,
                point.1 as f32 - box_centre.1 + dy * grown,
            )
        }
        None => (0.0, 0.0),
    };

    // Bring the pan home on zoom out only: scale by `home_share(overhang, window_w)` over the last
    // notch of overhang. A zoom in leaves the pan (and opens room for it).
    let pan = if drawn.0 < input.zoom.drawn.0 {
        let share = home_share(drawn.0 - size.0 as f32, size.0 as f32);

        (pan.0 * share, pan.1 * share)
    } else {
        pan
    };

    PinZoomPlan {
        content: placed,
        zoom: PinZoom {
            drawn,
            pan,
            // Travel target and anchor are not decided here: carried through so this function
            // only decides where the picture lands (`pin_zoom_step` walks the size).
            toward: input.zoom.toward,
            anchor: input.zoom.anchor,
            // Travel centre carried through unchanged (`PinZoom::centre`).
            centre: input.zoom.centre,
            bounce: input.zoom.bounce,
        },
    }
}

/// One release step: drawn width after `elapsed` seconds toward `toward`. Returns `toward` once
/// `|toward - drawn| < PIN_ZOOM_SETTLED_PIXELS`.
///
/// CONTRACT: moves monotonically toward `toward`, never past it; each frame carries
/// `released_share(elapsed)` of the remaining distance. Share-of-remainder in seconds (no spring
/// velocity) makes the curve frame-rate independent: two half-length frames equal one full one
/// (`released_share`).
pub(super) fn pin_zoom_release(drawn: f32, toward: f32, elapsed: f32) -> f32 {
    let left = toward - drawn;
    if left.abs() < PIN_ZOOM_SETTLED_PIXELS {
        return toward;
    }

    drawn + left * released_share(elapsed)
}

/// Fraction of the remaining ask one frame of `elapsed` seconds carries out:
/// `1 - PIN_ZOOM_RELEASE_LEFT.powf(dt.clamp(0, PIN_ZOOM_LONGEST_FRAME) / PIN_ZOOM_RELEASE_SECONDS)`
/// (90% in `PIN_ZOOM_RELEASE_SECONDS`).
///
/// WHY share of remainder: a share of the ask would be a curve in frames, so frame rate would
/// change travel duration. Clamped to `PIN_ZOOM_LONGEST_FRAME` so a late tick cannot jump.
fn released_share(elapsed: f32) -> f32 {
    let dt = elapsed.clamp(0.0, PIN_ZOOM_LONGEST_FRAME);

    1.0 - PIN_ZOOM_RELEASE_LEFT.powf(dt / PIN_ZOOM_RELEASE_SECONDS)
}

/// Advance a travel one frame: release `drawn.0` toward `toward`, compute the bounce clock, and
/// return the plan from `pin_zoom_to` — or `None` when `!input.zoom.travelling()` (settled and no
/// bounce).
///
/// CONTRACT: bounce never changes the window box (`plan.content`). While a bounce runs
/// (`bounce > 0`), pan is frozen at `input.zoom.pan` (the anchor-computed pan from `pin_zoom_to` is
/// discarded); on the frame it ends (`input.zoom.bounce > 0 && bounce == 0`), pan is set to `(0, 0)`.
/// Otherwise pan is `pin_zoom_to`'s (already home-share scaled).
pub(super) fn pin_zoom_step(
    input: &PinZoomInputs,
    elapsed: f32,
    displays: &dyn Displays,
) -> Option<PinZoomPlan> {
    if !input.zoom.travelling() {
        return None;
    }

    let drawn = pin_zoom_release(input.zoom.drawn.0, input.zoom.toward, elapsed);
    let bounce = pin_zoom_bounce(input, drawn, elapsed);
    let mut plan = pin_zoom_to(input, drawn, displays);

    plan.zoom.bounce = bounce;
    if bounce > 0.0 {
        plan.zoom.pan = input.zoom.pan;
    } else if input.zoom.bounce > 0.0 && bounce == 0.0 {
        plan.zoom.pan = (0.0, 0.0);
    }

    Some(plan)
}

/// Bounce clock after this frame, in seconds (0 = not bouncing).
///
/// Edge-triggered, not state-triggered: starts on the frame a zoom out first has
/// `drawn < input.zoom.drawn.0`, `input.zoom.drawn.0 > cap`, `input.zoom.toward <= cap` and
/// `drawn - cap <= cap * (PIN_ZOOM_PER_NOTCH - 1)` (within one notch's overhang of the cap), and
/// only if `max(|pan|) * (1 + power) > PIN_ZOOM_BOUNCE_LEAST_PIXELS`. Once started it counts
/// `bounce + elapsed` until `total_duration` (`move_duration`, plus `bounce_duration` when gated on
/// with power > 0), then returns 0.
///
/// GOTCHA: returns 0 immediately while `input.zoom.toward > cap` (a zoom-in notch cancels an
/// in-flight bounce; `pin_zoom_step` then zeroes pan) or when phase-1 duration <= 0.
fn pin_zoom_bounce(input: &PinZoomInputs, drawn: f32, elapsed: f32) -> f32 {
    let move_duration = pin_zoom_bounce_seconds();
    if move_duration <= 0.0 {
        return 0.0;
    }

    let gate = pin_zoom_bounce_gate();
    let bounce_duration = pin_zoom_bounce_speed_seconds();
    let power = pin_zoom_bounce_power();
    let total_duration = if gate && power > 0.0 && bounce_duration > 0.0 {
        move_duration + bounce_duration
    } else {
        move_duration
    };

    let cap = pin_zoom_cap(input);
    if input.zoom.toward > cap {
        return 0.0;
    }

    if input.zoom.bounce > 0.0 {
        let at = input.zoom.bounce + elapsed;

        return if at < total_duration { at } else { 0.0 };
    }

    let last = cap * (PIN_ZOOM_PER_NOTCH - 1.0);
    let crossing = drawn < input.zoom.drawn.0
        && input.zoom.drawn.0 > cap
        && input.zoom.toward <= cap
        && drawn - cap <= last;

    // A swing is worth the frame cadence only if visible: `max(|pan|) * (1 + power)` is the full
    // travel from home through overshoot (`bounce_swing` peaks at `-power * pan`).
    let swung = input.zoom.pan.0.abs().max(input.zoom.pan.1.abs()) * (1.0 + power);

    if crossing && swung > PIN_ZOOM_BOUNCE_LEAST_PIXELS {
        elapsed
    } else {
        0.0
    }
}

/// The zoom view if the wheel may take this pin: `pin.zoom` filtered by
/// `!collapsed && dragging.is_none()`. Refusals: kind not zoomable (`pin.zoom` is `None`), collapsed bubble
/// (`pin.collapsed`), any active drag (`pin.dragging`: a notch mid-drag would be a second answer),
/// and no pin up (callers ask `pin_state` / `pin()`).
pub(super) fn pin_zoom_view(pin: &PinnedPreview) -> Option<PinZoom> {
    pin.zoom
        .filter(|_| !pin.collapsed && pin.dragging.is_none())
}

/// Snapshot the inputs for one zoom decision from the standing pin, or `None` when no pin or
/// `pin_zoom_view` refuses. Reads `work_area_at` at the middle of `pin.window_box()` so a window
/// straddling two displays takes the work area of the display under its middle.
fn pin_zoom_inputs() -> Option<PinZoomInputs> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    let zoom = pin_zoom_view(pin)?;
    let window = pin.window_box();

    Some(PinZoomInputs {
        content: pin.content,
        zoom,
        dpi: pin.dpi,
        room: work_area_at((window.0 + window.2) / 2, (window.1 + window.3) / 2),
        // CONTRACT: the anchor captured at the last notch (`PinZoom::anchor`), not the live cursor,
        // so the picture cannot follow mouse movement while the wheel turns.
        pointer: zoom.anchor,
    })
}

/// Whether the pin's zoom is still animating (`travelling()`): the loop keeps the frame cadence
/// while true (`event_loop.rs` -> `wait_before_the_next_tick`).
///
/// Asks the same gate as `pin_zoom_inputs` (no `work_area_at`/window call): a collapsed or dragging
/// pin reports false, so the loop does not wake for a travel it could not step.
pub(super) fn pin_zoom_in_flight() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().and_then(pin_zoom_view))
        .is_some_and(|zoom| zoom.travelling())
}

/// Relayout box `(0, 0, drawn_w, drawn_h)` when the rounded drawn size exceeds the media box in
/// either axis, else `None` (only the extents are used by `relayout_pinned_media`). `Some` only
/// when `pin.zoom` exists and the picture overhangs its window; a picture at its window size needs
/// no re-decode.
///
/// Used by `event_loop.rs` once `pin_zoom_in_flight()` is false, to call
/// `relayout_pinned_media(.., PinRelayoutRoad::Zoom)` at the settled size (sharp re-decode of a
/// scaled-up frame).
pub(super) fn pin_zoom_oversize_box() -> Option<ScreenRegion> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    let (drawn_width, drawn_height) = pin.zoom?.drawn_size();
    let (width, height) = region_size(pin.content);

    (drawn_width > width || drawn_height > height).then_some((0, 0, drawn_width, drawn_height))
}

/// Record the wheel's ask on the standing pin: writes `PinZoom::toward` and `PinZoom::anchor`
/// (from `cursor_screen_point`), reseats `centre` when the view was settled, and leaves `drawn`
/// untouched — the travel frames belong to `step_pin_zoom` on the loop tick.
///
/// Runs on the preview loop after `take_pin_zoom_delta` (`event_loop.rs`); the low-level hook only
/// atomically adds the raw wheel delta (`src/shell/wheel_input.rs::wheel_hook_proc`). Accumulating
/// on `toward` lets a fast wheel land where a slow one would (`pin_zoom_toward`).
pub(super) fn aim_pin_zoom(notches: f32) {
    let Some(input) = pin_zoom_inputs() else {
        return;
    };
    // Landed plan for this turn (`pin_zoom_after`): only its target `toward` is kept; the plan's
    // box/pan are where the travel is headed and are not written (`pin_zoom_step` recomputes them).
    let Some(plan) = pin_zoom_after(&input, notches, &DESKTOPS) else {
        return;
    };
    let toward = plan.zoom.toward;
    let (content, zoom) = (input.content, input.zoom);

    // INVARIANT: compare-and-write under one `pin_state` lock: skip if a walk/reset/other box road
    // changed `pin.content` or `pin.zoom` since the snapshot — that road's tick lays out its own
    // box (`reset_pinned_size` uses the same guard). Skipping rather than writing over it is the
    // decision, so it is made beside the write.
    pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        if pin.content != content || pin.zoom != Some(zoom) {
            return None;
        }

        let view = pin.zoom.as_mut()?;
        // Not travelling: seat the centre on the box the hand is looking at (`PinZoom::centre`).
        // Mid-travel: keep the travel's centre; re-deriving it from the placed box would shift the
        // next notch's start half a pixel (the shake).
        if !view.travelling() {
            view.reseat(content);
        }
        view.toward = toward;
        // Capture the anchor once per notch; every travel frame reuses `zoom.anchor`.
        view.anchor = cursor_screen_point();
        Some(())
    });
}

/// Advance the pin's zoom travel one frame and repaint where it landed.
///
/// SAFETY: preview-loop thread only (takes `pin_state`, calls `render_pinned_preview_at`);
/// `elapsed` = seconds since the previous tick (`event_loop.rs` resets its clock every tick, not
/// only while travelling).
///
/// WHY loop-side: the release is measured in seconds and only the loop knows its own tick length
/// (`PIN_ZOOM_LONGEST_FRAME`). `render_pinned_preview_at(pinned_window(), x, y)` places, sizes and
/// paints in one `UpdateLayeredWindow` (sizing then painting separately shows the old surface in
/// the new box, same reason as `apply_pin_drag`).
///
/// WHY `pinned_window()` and not a handle from the loop: loop messages carry the hover's window,
/// which an own-window pin has put down; painting into it never reaches the screen and the tick
/// restore would stretch each frame into the next box (`real_pin_window_at`,
/// `the_pin_window_is_down`).
///
/// CONTRACT: returns `()`; settlement is detected by asking the state (`pin_zoom_in_flight`,
/// `pin_zoom_oversize_box`), so a travel ended by a hand is relaid out the same as one that ran
/// its course.
pub(super) unsafe fn step_pin_zoom(elapsed: f32) {
    let Some(input) = pin_zoom_inputs() else {
        return;
    };

    let Some(plan) = pin_zoom_step(&input, elapsed, &DESKTOPS) else {
        return;
    };

    let written = pin_state()
        .and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            // INVARIANT: compare-and-write under one `pin_state` lock: skip if the pin changed
            // since `pin_zoom_inputs` (walk/reset/other box road), leaving the frame to that road's
            // tick.
            if pin.content != input.content || pin.zoom != Some(input.zoom) {
                return None;
            }

            // Any box change drops a carried maximize (`pin_restore_box` returns `Some` only when
            // the box did not change): the wheel's arrangement replaces the button's.
            pin.restore = pin_restore_box(pin.restore, pin.content, plan.content);
            // A zoom that changes the window is a resize (same bound rule as `apply_pin_drag`):
            // while under the cap the window is the picture, so the longest side of this frame's box
            // becomes `PinnedPreview::bound` for later files. Past the cap `plan.content` keeps the
            // same size, so nothing is written.
            if region_size(plan.content) != region_size(pin.content) {
                pin.bound = Some(
                    (plan.content.2 - plan.content.0)
                        .max(plan.content.3 - plan.content.1)
                        .max(1),
                );
            }
            pin.content = plan.content;
            pin.zoom = Some(plan.zoom);
            Some(())
        })
        .is_some();

    // ORDER: the `pin_state` guard is dropped at the end of the `let` above before
    // `render_pinned_preview_at` (never paint Win32 while holding `PIN_STATE`).
    if written {
        render_pinned_preview_at(pinned_window(), plan.content.0, plan.content.1);
    }
}

/// Reset a zoomable pin's view to filling its current `content` (`PinZoom::filling`); no-op when
/// `pin.zoom` is `None`.
/// Called by every whole-window box road in `pin_geometry.rs` (`replace_pinned_window`,
/// `toggle_pin_maximized`, `reset_pinned_size`, `apply_pin_drag` Resize, `centre_pinned_window`,
/// `carry_pinned_window_to_the_display_beside_with`); a take-up/swap builds `PinZoom::filling`
/// directly (`pin_install.rs::take_up_pinned_window_with_facts`).
pub(super) fn reset_pin_zoom(pin: &mut PinnedPreview) {
    if pin.zoom.is_some() {
        pin.zoom = Some(PinZoom::filling(pin.content));
    }
}

/// Whole-pixel drawn size: each axis `round().max(1.0)` as `i32`. Used by `fills` (with 1 px
/// tolerance), `picture_box` and `drawn_size`; the travel arithmetic itself walks `PinZoom::drawn`
/// in floats.
fn drawn_pixels(drawn: (f32, f32)) -> (i32, i32) {
    (
        drawn.0.round().max(1.0) as i32,
        drawn.1.round().max(1.0) as i32,
    )
}

/// Whether a picture drawn at `drawn` (bounce clock `bounce`) *is* the window `window` px:
/// `bounce <= 0.0 && drawn_px <= window + 1` per axis.
///
/// CONTRACT: one predicate for both roads: `pin_zoom_to` gates the pan on it (placed box) and
/// `picture_box`/`picture_place` choose the fill road with it. The +1 px tolerance absorbs the
/// outward rounding of a placed box (up to 1 px wider/narrower than the picture). `bounce > 0`
/// never fills so the swung pan keeps being drawn. A gate/paint disagreement would put a pan into
/// state the paint ignores and land it as a jump on the next overhanging frame.
fn fills(drawn: (f32, f32), bounce: f32, window: (i32, i32)) -> bool {
    let (width, height) = (window.0.max(1), window.1.max(1));
    let (drawn_width, drawn_height) = drawn_pixels(drawn);

    bounce <= 0.0 && drawn_width <= width + 1 && drawn_height <= height + 1
}

/// Width/height of a `ScreenRegion`, each at least 1 px (no zero-size boxes downstream).
pub(super) fn region_size(region: ScreenRegion) -> (i32, i32) {
    ((region.2 - region.0).max(1), (region.3 - region.1).max(1))
}

/// Middle of a whole-pixel box as `f32` screen px: `(l + r) / 2`, `(t + b) / 2`, summed in `i32`
/// then halved in `f32` so an odd width keeps its 0.5 px. Seeds and reseats `PinZoom::centre`; never
/// truncate it to an integer.
pub(super) fn centred_on(content: ScreenRegion) -> (f32, f32) {
    (
        (content.0 + content.2) as f32 / 2.0,
        (content.1 + content.3) as f32 / 2.0,
    )
}
