//! Pin swap planning and execution: `PinUpdate`/`PinPlan`/`PinBox` decisions, the box and room a
//! swap lays out in (`PinSwapSpace`, `pin_update_content`, `pin_swap_room`), the standing-media
//! take-down, and the first-frame `PinSwapHold` wait settled by `settle_pin_swap`.

use super::pin_trace::note_pin_trace;
use super::*;

/// Plan inputs for showing a pin another file: final media box (`content`), display metrics
/// (`dpi`, `screen_height`), and the arriving kind's playback level.
///
/// CONTRACT: read off `pin_state()` in one look and carried by value (`pin_swap_space`), so the pin
/// lock is released before the file read, decode and player start that follow (`PinLoad::start`,
/// `src/ui/preview_window/pin_install.rs`). INVARIANT: the window procedure takes the same lock for
/// drags, buttons and repaint, so it must not be held across that work.
#[derive(Debug)]
pub(super) struct PinUpdate {
    pub(super) content: ScreenRegion,
    pub(super) dpi: u32,
    /// Full pixel height of the display this update is for; text/archive/audio font metrics scale
    /// as a share of it (`src/text/text_paint.rs::TextMetrics::for_screen_height`, via `load_media`).
    pub(super) screen_height: u32,
    pub(super) volume: u32,
}

/// What a pin that is up should do with a file it was offered.
pub(super) enum PinPlan {
    /// Show it now: swap the file in at `PinUpdate`'s media box, display metrics and volume.
    Show(PinUpdate),
    /// Box not in hand yet (off-thread measure, video probe or engine render in flight): the pin
    /// keeps its current file; the caller records `path` as awaiting (`mark_pin_awaiting_box`) and
    /// re-picks it by name when the answer lands (`take_pin_engine_answer`, `PinBox::Waiting`).
    Awaiting,
}

/// What a swap has of the arriving file: its measured media box, or the wait for one.
///
/// CONTRACT: `Waiting` must never be laid out as a shape — most measurers answer the square
/// `office_preview::WAITING_BOX` placeholder while their read runs (`box_is_the_wait`), and fitting
/// a picture into that square stretches it (see `pin_swap_awaits`). GOTCHA: the audio card waits at
/// its own room box instead, so it is told apart via `measure_waiting` (`pin_update_content_measured`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinBox {
    /// Measured media box for the arriving file, already clamped onto the display (`pin_swap_content`).
    Measured(ScreenRegion),
    /// No box yet; an off-thread measure, video probe or engine render owes it.
    Waiting,
}

/// Snapshot of the standing pin a swap lays the arriving file out with: current media box, bound,
/// the chrome facts that size the display room (`transport_bar`, `overlay`, `caption`), maximize
/// state and the display room itself.
///
/// CONTRACT: read off `pin_state()` once and carried by value (`pin_swap_space_for`) so the pin lock
/// is released before any file read or decode; the window procedure takes that lock for drags,
/// buttons and repaint. GOTCHA: `room` is sized by the leaving kind's chrome (`pinned_room`).
#[derive(Clone, Copy)]
pub(super) struct PinSwapSpace {
    /// Standing media box; swap layouts centre on it (`pin_swap_centre`) so a moved pin keeps its
    /// place while resizing.
    pub(super) current: ScreenRegion,
    /// Longest-side ceiling (px, `PinnedPreview::bound`) for the arriving media in either direction;
    /// `None` until a bound is known. Fitted into via `pin_swap_room`, never derived from the last box.
    pub(super) bound: Option<i32>,
    /// Standing kind carries a transport bar; its band comes off the display room (`pinned_room`).
    pub(super) transport_bar: bool,
    /// Standing kind draws chrome over its media (`pin_overlay_chrome`); its room is the whole work area.
    pub(super) overlay: bool,
    /// Standing caption band height (px; 0 for `MediaType::Audio`); lost at the top of the display
    /// room unless `overlay` (`pinned_caption_height`).
    pub(super) caption: i32,
    /// `pin.restore.is_some()`; the `space.maximized` arm lays shaped (non-engine, non-keeps-box)
    /// kinds out in `room` at `FitToScreen`, and take-up carries `restore` so maximize survives.
    pub(super) maximized: bool,
    /// Display room: work area at the pin's display inset by the standing chrome (`pinned_room`).
    /// Layout room for the keeps-its-box and maximized arms (`pin_update_content_measured`).
    pub(super) room: ScreenBounds,
}

/// `CONFIG.pin_scaling_mode`, falling back to `DEFAULT_PIN_SCALING_MODE` (`UntilResized`) on a
/// poisoned lock.
pub(super) fn current_pin_scaling_mode() -> PinScalingMode {
    CONFIG
        .lock()
        .map(|cfg| cfg.pin_scaling_mode)
        .unwrap_or(DEFAULT_PIN_SCALING_MODE)
}

/// `PinSwapSpace` read off `pin` under the configured `PinScalingMode`.
pub(super) fn pin_swap_space(pin: &PinnedPreview) -> PinSwapSpace {
    pin_swap_space_for(pin, current_pin_scaling_mode())
}

// GOTCHA: UseScalingSettings passes bound None so swaps re-fit from the whole pinned_room at each
// kind's configured scale; UntilResized keeps pin.bound.
pub(super) fn pin_swap_space_for(
    pin: &PinnedPreview,
    scaling_mode: PinScalingMode,
) -> PinSwapSpace {
    let bounds = work_area_at(pin.content.0, pin.content.1);
    PinSwapSpace {
        current: pin.content,
        bound: match scaling_mode {
            PinScalingMode::UntilResized => pin.bound,
            PinScalingMode::UseScalingSettings => None,
        },
        transport_bar: pin.transport_bar,
        overlay: pin.overlay,
        caption: pin.caption,
        maximized: pin.restore.is_some(),
        room: pinned_room(bounds, pin.dpi, pin.transport_bar, pin.overlay, pin.caption),
    }
}

/// Plan for showing the pinned window `path` as a listing pick or walk step, if there is one.
///
/// `None` when no pin is up, when `path` is the file already on screen (`refuses_the_file_on_screen`
/// is true here), or when the file has no preview/box answer (`media_dimensions_of` -> `None`):
/// a pin that is up can only keep the file it is showing. A file whose box is still owed produces
/// `Some(PinPlan::Awaiting)`, not `None`: the pin keeps its current file and re-picks `path` by
/// name when the measure/probe/render answer lands (`take_pin_engine_answer`).
///
/// Caller contract (`src/ui/preview_window/event_loop.rs` pick arm): a listing pick
/// (`walk.is_none()`) for a collapsed pin goes to `pin_bubble_pick` without planning (unless an
/// update brings a put-away pin back) — a swap under a bubble would come back on a file nobody
/// picked in it — while a walk step is still planned while collapsed so an automatic advance
/// starts its player minimized.
///
/// CONTRACT: a shaped kind's arriving box is fitted against the pin's own bound (a longest-side
/// square, `PinnedPreview::bound`), not the standing file's box, so a walk through mixed shapes
/// never shrinks step by step; with `bound == None` the shaped fit uses the whole display room
/// (`pin_swap_room`), and keeps-its-box pins stay `None` (`pin_bound_after`).
pub(super) fn pin_update_plan(path: &PathBuf) -> Option<PinPlan> {
    plan_the_pin_file(path, true)
}

/// Plan for the file a pin was taken up cold on: `pin_update_plan` without refusing `path` when it
/// equals the pin's current file.
///
/// WHY: a cold pin stands on its file before any real media is in its band (a stand-in carries that
/// path, `src/ui/preview_window/pin_install.rs::take_up_a_cold_pin`), so the plan is what starts the
/// real load rather than a duplicated pick; a listing pick of the file already on screen would be
/// a second decode for one press. Called after the stand-in take-up (`a_cold_pins_plan`).
pub(super) fn pin_cold_update_plan(path: &PathBuf) -> Option<PinPlan> {
    plan_the_pin_file(path, false)
}

/// Shared body of `pin_update_plan` and `pin_cold_update_plan`; `refuses_the_file_on_screen`
/// controls whether `path == pin.path` returns `None`.
fn plan_the_pin_file(path: &PathBuf, refuses_the_file_on_screen: bool) -> Option<PinPlan> {
    let (space, showing) = {
        let pinned = pin_state()?;
        let pin = pinned.pin()?;
        (pin_swap_space(pin), pin.path.clone())
    };

    note_pin_trace!(
        "swap plan: {} pin content {} bound {} room {} caption {} keeps_its_box {}",
        pin_trace::path_name(path),
        pin_trace::a_box(space.current),
        pin_trace::a_bound(space.bound),
        pin_trace::a_box(space.room.region()),
        space.caption,
        pin_keeps_its_box(path)
    );

    if refuses_the_file_on_screen && showing == *path {
        return None;
    }

    // Display metrics are read at the pin's current box with the same `dpi_at`/`screen_height_at`
    // the take-up calls on the installed box (`take_up_pinned_window_with_facts`), so the media
    // loaded at this DPI and the new kind's chrome agree on how large a pixel is.
    let dpi = dpi_at(space.current.0, space.current.1);
    let screen_height = screen_height_at(space.current.0, space.current.1);
    let bounds = work_area_at(space.current.0, space.current.1);

    // Level for the arriving kind, not the standing pin's: `pinned_level` keeps sound and video
    // levels apart so a sound's level never leaks onto a film.
    let volume = pinned_level(drawn_as_audio(path));

    Some(
        match pin_update_content(space, path, bounds, dpi, screen_height)? {
            PinBox::Measured(content) => PinPlan::Show(PinUpdate {
                content,
                dpi,
                screen_height,
                volume,
            }),
            PinBox::Waiting => PinPlan::Awaiting,
        },
    )
}

/// Display room `(width, height)` the engine that draws a pin's arriving file is asked for:
/// `work_area_at(pin.content).room()`; `None` when no pin is up or the pin is collapsed.
///
/// WHY the display room and not the pin box: the ask is sized the way the hover's is
/// (`PendingLoad::room`), and it is the pin box the engine's answer is later fitted into
/// (`pin_swap_room`). The document cache key is source + version + engine, no room
/// (`src/engines/document_cache.rs::key`), so both sides share one entry; a page drawn small cannot
/// be shown larger when the pin is maximized afterwards.
pub(super) fn pin_engine_room() -> Option<(u32, u32)> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;

    if pin.collapsed {
        return None;
    }

    Some(work_area_at(pin.content.0, pin.content.1).room())
}

/// Ask the engine that owes `path` a page, picture or listing, at `pin_engine_room()`, and return
/// the `(path, generation)` wait; `None` when no pin/room or no engine is due.
///
/// Same ask the hover loader makes (`src/ui/preview_window/engine_render.rs::request_engine_render`),
/// made here because a swap does not go through the hover loader: the pin keeps its current file
/// until the answer lands. Completion is a message for Office, ImageMagick and PeaZip, or a cached
/// page polled through `engine_page_answer` for the render engine and Calibre (see `PinPlan::Awaiting`).
pub(super) fn request_pin_engine_render(path: &Path, generation: u64) -> Option<(PathBuf, u64)> {
    request_engine_render(path, generation, pin_engine_room()?)
}

/// Take an engine answer (`ok` = page/picture/listing landed) when `awaiting` names `path` and a
/// pin is up: clears `awaiting`, sets `pick = Some(path)` on `ok`, and returns whether the answer
/// belonged to the pin's wait.
///
/// CONTRACT: `false` leaves both slots untouched (the answer falls through to the cold-pin wait or
/// hover); `true` consumes the wait, including `ok == false` — the pin keeps its current file, and
/// engines remember refusals so a repeat pick launches nothing (`page_is_on_the_way`, engine
/// `refused` marks). Taking the answer here instead of replaying a hover avoids a second preview
/// beside the pin; the swap lays the file out for the pin box (`PinPlan::Awaiting`).
pub(super) fn take_pin_engine_answer(
    path: &Path,
    ok: bool,
    awaiting: &mut Option<PathBuf>,
    pick: &mut Option<PathBuf>,
) -> bool {
    if !pinned() || awaiting.as_deref() != Some(path) {
        return false;
    }

    *awaiting = None;

    if ok {
        *pick = Some(path.to_path_buf());
    }

    true
}

/// Media box a swap lays the arriving file out in, or `PinBox::Waiting` when its box is still owed.
///
/// Shaped kinds: the new media is centred on the standing box (`pin_swap_centre`) and fitted at the
/// hover's scale (`effective_preview_scale_of`) inside the pin's bound (`pin_swap_room`); the bound
/// is a longest side, so every shape may use its whole square. If the pin is maximized
/// (`space.maximized`), the shaped-kind arm lays the file out in `space.room` at `FitToScreen` so
/// a walk of shapes stays one window size and `restore` keeps the window maximized.
///
/// Kinds that keep their own box (`pin_keeps_its_box_of`: text, archive/Peazip listings; sound cards
/// return in the audio arm before them) are laid out in `space.room` at their kind's scale
/// (`scale_of_kind` -> `Percent(100)` for these) and re-centred on the standing box, not fitted into
/// the bound; a carried bound stays unchanged and none is derived (`pin_bound_after`).
/// Engine-drawn pages (`webview_preview::draws`: SVG, font, HTML) have a shape and take the bound
/// like other shaped kinds (`pin_update_content_measured` engine-drawn arm).
///
/// A box still being read, or an engine page still owed, returns `PinBox::Waiting`: the pin keeps
/// its current file until the answer lands (`PinBox`, `request_pin_engine_render`). No preview at
/// all (`media_dimensions_of` -> `None`, unplayable audio) returns `None` — the pin keeps its file.
pub(super) fn pin_update_content(
    space: PinSwapSpace,
    path: &Path,
    bounds: ScreenBounds,
    dpi: u32,
    screen_height: u32,
) -> Option<PinBox> {
    // Measure first, then clamp/keep on screen (`pin_swap_content`), so the box answered here is
    // exactly the box the take-up installs: the swap starts a player at this box before the take-up
    // runs (`src/ui/preview_window/pin_install.rs::swap_pinned_media`), and a box moved afterwards
    // would leave player and band disagreeing.
    Some(
        match pin_update_content_measured(space, path, bounds, dpi, screen_height)? {
            PinBox::Measured(content) => PinBox::Measured(pin_swap_content(content, space, dpi)),
            PinBox::Waiting => PinBox::Waiting,
        },
    )
}

/// Measure the arriving file's media box before it is clamped and kept on screen; see
/// `pin_update_content` for the two-step contract.
fn pin_update_content_measured(
    space: PinSwapSpace,
    path: &Path,
    bounds: ScreenBounds,
    dpi: u32,
    screen_height: u32,
) -> Option<PinBox> {
    // Audio: the card is built from a track probe (source reader or `ffprobe`, `audio_track::ask`),
    // run off the preview thread inside `audio_box` (`measured_off_the_tick`). `media_dimensions`
    // starts that measure, and its answer says both what the card draws at and whether the file can
    // play at all.
    if drawn_as_audio(path) {
        let measured = media_dimensions(path, bounds, dpi, screen_height);

        return match measured {
            // Nothing can play the file: no card to swap in, pin keeps its current file. The
            // `None` is held in the measure cache for this version/scope (`held_box`), so a repeat
            // pick does not probe again.
            None => {
                note_a_swap_box("audio", path, &space, None, None, space.room.region(), None);
                None
            }
            // Probe in flight (`measure_waiting`): the wait box is the audio card's room, not the
            // square `WAITING_BOX` (`audio_box`), so the box alone cannot tell the wait from the
            // answer; the running measure is what does (`pin_swap_awaits_of` does the same for
            // non-audio kinds).
            Some(_) if measure_waiting(path) => {
                note_a_swap_box(
                    "audio",
                    path,
                    &space,
                    measured,
                    None,
                    space.room.region(),
                    None,
                );
                Some(PinBox::Waiting)
            }
            // Card measured: its own measured box centred on the standing box (`pin_swap_centre`),
            // never fitted into the bound (sound cards derive no bound, `pin_bound_after`).
            Some(shape) => {
                let centre = (
                    (space.current.0 + space.current.2) / 2,
                    (space.current.1 + space.current.3) / 2,
                );
                let content = centred_at((shape.0 as i32, shape.1 as i32), centre);

                note_a_swap_box(
                    "audio",
                    path,
                    &space,
                    Some(shape),
                    None,
                    space.room.region(),
                    Some(content),
                );

                Some(PinBox::Measured(content))
            }
        };
    }

    // A page, picture or listing an engine owes the file is a wait, not a refusal: nothing can be
    // laid out yet and the pin keeps its current file while the loop asks for the render
    // (`request_pin_engine_render`). An engine-refused file is not on the way
    // (`page_is_on_the_way_with(&hover.probe)` checks each engine's refused mark), so it falls
    // through to measurement and may be `None` (pin keeps its file). The hover is read once here
    // and reused by this wait check and the measurement below (`HoverFacts::probe`).
    let hover = HoverFacts::read(path);
    if page_is_on_the_way_with(&hover.probe) {
        note_a_swap_box(
            "waiting",
            path,
            &space,
            None,
            None,
            space.room.region(),
            None,
        );

        return Some(PinBox::Waiting);
    }

    let scale = effective_preview_scale_of(&hover, hover.scales);
    let Some(shape) = media_dimensions_of(&hover, path, bounds, dpi, screen_height) else {
        note_a_swap_box(
            "none",
            path,
            &space,
            None,
            Some(scale),
            space.room.region(),
            None,
        );

        return None;
    };

    // Measure or video probe still running behind the placeholder shape: keep the pin on its
    // current file and wait (`pin_swap_awaits_of`). `media_dimensions_of` above started the read.
    if pin_swap_awaits_of(&hover, shape) {
        note_a_swap_box(
            "waiting",
            path,
            &space,
            Some(shape),
            Some(scale),
            space.room.region(),
            None,
        );

        return Some(PinBox::Waiting);
    }

    // Engine-drawn pages (WebView2: SVG, font specimen, HTML) are drawn at whatever box they are
    // handed: give them the box a fresh take-up gives the file — `pinned_media_box(shape, bounds,
    // share)` at the hover's kind scale — then keep it inside the pin's bound. `share` is
    // `effective_preview_scale_of`, the same answer take-up and `reset_pinned_size` use.
    //
    // Gated on `pinned()`: only a live pin takes this arm (`plan_the_pin_file` already requires a
    // pin via `pin_state()?.pin()?`).
    if pinned() && webview_preview::draws(path) {
        let share = scale;
        let own = pinned_media_box(shape, bounds, share);
        let content = match space.bound {
            // No bound yet: the file's own size centred on the standing box (what take-up gives it).
            None => centred_at(own, pin_swap_centre(space)),
            // Bound is a longest side from a shaped file: fit the file's own box into
            // `pin_swap_room` (the bound square cut to the display room) at `FitToScreen`, filling
            // up as well as down, aspect kept, never re-applying its own percentage share.
            Some(_) => pin_update_box(
                pin_swap_room(space, bounds, dpi),
                (own.0 as u32, own.1 as u32),
                PreviewScale::FitToScreen,
            ),
        };

        note_a_swap_box(
            "engine-drawn",
            path,
            &space,
            Some(shape),
            Some(share),
            space.room.region(),
            Some(content),
        );

        return Some(PinBox::Measured(content));
    }

    // Kinds that keep their own box (`pin_keeps_its_box_of`: text and archive/Peazip listings;
    // sound cards returned in the audio arm above): laid out in `space.room` at their kind's scale
    // (`Percent(100)` -> never enlarged, shrunk to fit) and re-centred on the standing box, not
    // fitted into the bound (which centres on the screen middle, a fresh placement; `pin_update_box`).
    // `pin_keeps_its_box_of` is false for engine-drawn HTML, handled above.
    //
    // Maximize is not applied here: these are already measured against `space.room` (the display
    // room), and take-up carries `restore`, so the window stays maximized. `pin_bound_after`
    // derives no bound for them and leaves a carried bound unchanged.
    //
    // GOTCHA: `space.room` is sized by the leaving kind's chrome (`pin_swap_space_for` ->
    // `pinned_room`), not the arriving kind's. These kinds carry no transport bar and no overlay
    // chrome, so only the caption band (30 logical px; 0 for `MediaType::Audio`) or a leaving
    // film's transport band shortens the room — the way every other swap here measures
    // (`pin_swap_room`).
    if pin_keeps_its_box_of(&hover) {
        let laid_out = pin_update_box(space.room.region(), shape, scale);
        let content = centred_at(
            (laid_out.2 - laid_out.0, laid_out.3 - laid_out.1),
            pin_swap_centre(space),
        );

        note_a_swap_box(
            "keeps-its-box",
            path,
            &space,
            Some(shape),
            Some(scale),
            space.room.region(),
            Some(content),
        );

        return Some(PinBox::Measured(content));
    }

    if space.maximized {
        // Maximized: measure against the display room (`space.room`), never the previous file's
        // box, and at `FitToScreen` (scales up and down; `pinned_media_box`). Measuring against the
        // last box would step the window down file by file while `restore` keeps the caption
        // drawing the restore glyph; a kept percentage would likewise show the file smaller than
        // the room it claims to fill.
        let content = pin_update_box(space.room.region(), shape, PreviewScale::FitToScreen);

        note_a_swap_box(
            "maximized",
            path,
            &space,
            Some(shape),
            Some(PreviewScale::FitToScreen),
            space.room.region(),
            Some(content),
        );

        return Some(PinBox::Measured(content));
    }

    let room = pin_swap_room(space, bounds, dpi);
    let swap_scale = pin_swap_scale(space.bound, scale);
    let content = pin_update_box(room, shape, swap_scale);

    note_a_swap_box(
        "bound",
        path,
        &space,
        Some(shape),
        Some(swap_scale),
        room,
        Some(content),
    );

    Some(PinBox::Measured(content))
}

// CONTRACT: with `bound` set, `pin_swap_room` already caps the room at the bound (sized by an
// earlier file's reduced share), so `FitToScreenReduced` must not apply `fit_share` a second time;
// with no bound the room is the display room and the reduced fit applies once.
pub(super) fn pin_swap_scale(bound: Option<i32>, scale: PreviewScale) -> PreviewScale {
    match (bound, scale) {
        (Some(_), PreviewScale::FitToScreenReduced(_)) => PreviewScale::FitToScreen,
        _ => scale,
    }
}

/// Trace one line about the box an arm measured for the arriving file, tagged with the arm name;
/// the take-up logs its own box beside it (`take_up_pinned_window_with_facts`).
///
/// `shape`, `scale` and `content` are `None` where the arm has none; `None` shape/scale print as
/// `-`, `None` content prints as `waiting`.
fn note_a_swap_box(
    tag: &str,
    path: &Path,
    space: &PinSwapSpace,
    shape: Option<(u32, u32)>,
    scale: Option<PreviewScale>,
    room: ScreenRegion,
    content: Option<ScreenRegion>,
) {
    // Skip formatting when no trace line can be written (`src/ui/preview_window/pin_trace.rs::wanted`).
    if !pin_trace::wanted() {
        return;
    }

    let shape = shape
        .map(|(width, height)| format!("{width}x{height}"))
        .unwrap_or_else(|| "-".to_string());
    let scale = scale
        .map(|scale| format!("{scale:?}"))
        .unwrap_or_else(|| "-".to_string());
    let content = content
        .map(pin_trace::a_box)
        .unwrap_or_else(|| "waiting".to_string());

    note_pin_trace!(
        "swap box: {tag} {} shape {shape} scale {scale} bound {} room {} -> content {content}",
        pin_trace::path_name(path),
        pin_trace::a_bound(space.bound),
        pin_trace::a_box(room)
    );
}

/// Test-only path-based form of `pin_swap_awaits_of`: waits when `shape` is the `WAITING_BOX`
/// square placeholder (`box_is_the_wait`) AND a read (`measure_waiting`) or unprobed video
/// (`video_probe_due`) behind it is still running.
///
/// WHY both halves: a real file can be 36x36 px and is a size, not a wait; a placeholder with
/// nothing running behind it will never change, and waiting on it would wait forever.
#[cfg(test)]
pub(super) fn pin_swap_awaits(path: &Path, shape: (u32, u32)) -> bool {
    box_is_the_wait(shape) && (measure_waiting(path) || video_probe_due(&HoverFacts::read(path)))
}

pub(super) fn pin_swap_awaits_of(hover: &HoverFacts, shape: (u32, u32)) -> bool {
    box_is_the_wait(shape) && (measure_waiting(hover.probe.path()) || video_probe_due(hover))
}

/// Whether a measured shape is the wait placeholder `(office_preview::WAITING_BOX, WAITING_BOX)`
/// (36x36): what `measured_off_the_tick` and `peazip_box` answer while a measure or listing is
/// due, and what `video_box` answers for an unprobed video.
///
/// GOTCHA: it is square, so laying a swap out at it makes a square window with the picture
/// stretched (see `pin_swap_awaits`). Sound cards wait at their own room box instead and are told
/// apart with `measure_waiting` (`pin_update_content_measured`).
pub(super) fn box_is_the_wait(shape: (u32, u32)) -> bool {
    shape == (office_preview::WAITING_BOX, office_preview::WAITING_BOX)
}

/// Media room a swap fits the arriving file into: a square of the pin's bound (its longest side on
/// both axes) capped per axis by the display room (`pinned_room(...).room()`), centred on the
/// standing box (`pin_swap_centre`); with no bound, the whole display room.
///
/// WHY the display-room cap: a bound outlives the display it was measured on, so a window carried
/// to a smaller or rearranged display is fitted into the room that is there. Per-axis `min` lets a
/// display wider than tall keep the bound's width while capping its height (the square is cut to
/// the room, not shrunk within it). The take-up clamp that follows is
/// `src/ui/preview_window/layout.rs::clamp_pinned_box_within_top` (also applied by `pin_swap_content`).
///
/// `None` bound: the whole display room, since no size has been asked of the window yet
/// (`PinnedPreview::bound`).
pub(super) fn pin_swap_room(space: PinSwapSpace, bounds: ScreenBounds, dpi: u32) -> ScreenRegion {
    let (room_width, room_height) = pinned_room(
        bounds,
        dpi,
        space.transport_bar,
        space.overlay,
        space.caption,
    )
    .room();
    let (room_width, room_height) = (room_width.max(1) as i32, room_height.max(1) as i32);

    // CONTRACT: `Some(bound)` clamps each axis to the display room (`bound` is a longest-side
    // ceiling); `None` yields the whole room. Callers fit the shape into this via `pin_update_box`.
    let (width, height) = match space.bound {
        Some(side) => (side.max(1).min(room_width), side.max(1).min(room_height)),
        None => (room_width, room_height),
    };

    centred_at((width, height), pin_swap_centre(space))
}

/// Centre of the pin's current box; swap layouts centre here so a moved pin keeps its place
/// while resizing.
///
/// CONTRACT: midpoint, not top-left — a fixed top-left would walk across the display as the
/// box size changes. Maximized swaps instead centre in the display room (`pin_update_box`).
///
/// XREF: `pin_swap_room`, `pin_update_content_measured` (audio, keeps-its-box, engine-drawn).
pub(super) fn pin_swap_centre(space: PinSwapSpace) -> (i32, i32) {
    (
        (space.current.0 + space.current.2) / 2,
        (space.current.1 + space.current.3) / 2,
    )
}

/// Largest box of `shape`'s aspect fitting `room` at `scale`, centred in `room`.
///
/// CONTRACT: same fit as `pinned_media_box` asked of a box rather than a display; nothing of
/// the new media leaves `room` and leftover space is shared equally, so another shape stays the
/// same window showing something else.
///
/// XREF: `src/ui/preview_window/pin_model.rs::pinned_media_box`.
pub(super) fn pin_update_box(
    room: ScreenRegion,
    shape: (u32, u32),
    scale: PreviewScale,
) -> ScreenRegion {
    let bounds = ScreenBounds {
        left: room.0,
        top: room.1,
        right: room.2,
        bottom: room.3,
    };
    let (width, height) = pinned_media_box(shape, bounds, scale);
    let centre = ((room.0 + room.2) / 2, (room.1 + room.3) / 2);

    centred_at((width, height), centre)
}

/// Media box a swap lays the incoming file out in, clamped on screen like the take-up will be.
///
/// WHY: `src/ui/preview_window/pin_install.rs::swap_pinned_media` starts an external player at
/// this box *before* the take-up runs (`take_up_pinned_window_with_facts` clamps the window
/// after). Player and band must be one box: a video band is transparent (the player's window is
/// the picture), so a gap leaves backdrop or draws the film over the caption and routes presses
/// to whichever window is under the pointer.
///
/// GOTCHA: same role as `toggle_pin_maximized`'s pre-clamp (it clamps before writing
/// `pin.content`, so relayout starts in the box the window stands in); here the measured media
/// box is built into a window, clamped with `clamp_pinned_box_within_top` (top pinned to work
/// area), and converted back. `clamp_pinned_box_by` moves an overhanging box only as far as
/// needed to keep `logical_px(dpi, PIN_KEEP_ON_SCREEN_PIXELS).max(8)` px inside the display
/// (64 logical px, not 64 physical; capped at box width/height).
///
/// CONTRACT: chrome measured is the standing pin's (`space` fields), same as the room above,
/// because a kind-changing swap is laid out with the leaving kind's chrome; the take-up's clamp
/// knows the arriving kind and is the one place that can correct it.
fn pin_swap_content(content: ScreenRegion, space: PinSwapSpace, dpi: u32) -> ScreenRegion {
    content_box_of(
        clamp_pinned_box_within_top(
            pinned_window_box_of(
                content,
                dpi,
                space.transport_bar,
                space.overlay,
                space.caption,
            ),
            dpi,
            &DESKTOPS,
        ),
        dpi,
        space.transport_bar,
        space.overlay,
        space.caption,
        // UNIT: 6th arg `playlist` = 0. `content` is a media box; the sound card playlist band is
        // added only by `PinnedPreview::window_box`
        // (`src/ui/preview_window/pin_lifecycle.rs`), so `content_box_of`
        // removes caption/transport chrome and no playlist rows.
        0,
    )
}

/// Whether the kind is drawn to the box it is given rather than scaled from a file shape:
/// app-painted text, archive/Peazip listing, sound card.
///
/// CONTRACT (swap): true means `pin_update_content_measured` lays it out in the display room
/// (`space.room`) at its kind's share, not the pin bound; `pin_bound_after` derives no bound
/// from it (with no carried bound it stays `None`).
/// GOTCHA: a sound card's box is its own measured box (`pin_update_content_measured` audio
/// arm); for audio this predicate only governs the bound.
/// Engine-drawn HTML is false despite kind Text: the WebView2 engine draws at whatever box it is
/// handed, so it gets a file box and gives its own bound (`pin_update_content_measured`
/// engine-drawn arm; `HoverFacts::html_drawn_by_the_engine`).
pub(super) fn pin_keeps_its_box(path: &Path) -> bool {
    pin_keeps_its_box_of(&HoverFacts::read(path))
}

pub(super) fn pin_keeps_its_box_of(hover: &HoverFacts) -> bool {
    if hover.html_drawn_by_the_engine() {
        return false;
    }

    if let crate::formats::content_type::Content::Kind(kind) = hover.route.content {
        return matches!(
            kind,
            PreviewType::Text | PreviewType::Archives | PreviewType::Peazip | PreviewType::Audio
        );
    }

    hover.is_text()
        || (hover.archive_named && PreviewType::Archives.enabled())
        || (hover.engine_archive() && PreviewType::Peazip.enabled())
        || hover.is_audio()
}

/// Bound carried after the file now on screen, used to fit later swap files.
///
/// CONTRACT:
/// - `carried: Some(b)` -> `Some(b)` unchanged (bound is the window's own, not the file's).
/// - `carried: None` and `keeps_its_box` -> `None` (box is drawn to, not a ceiling).
/// - else `Some(longest_side(content).max(1))`: the first shaped file sets it (pin taken up on
///   a picture; swap content already laid out against display room at its kind's scale).
pub(super) fn pin_bound_after(
    carried: Option<i32>,
    keeps_its_box: bool,
    content: ScreenRegion,
) -> Option<i32> {
    if let Some(bound) = carried {
        return Some(bound);
    }

    if keeps_its_box {
        return None;
    }

    Some((content.2 - content.0).max(content.3 - content.1).max(1))
}

/// Result of a pin swap: ready to install, held for a first frame, or refused.
///
/// WHY enum not `Option`: `None` would conflate Refused and Holding, which need opposite walk
/// handling — step off (`refuse_pinned_media`) vs carry into install (`install_pinned_media`).
pub(super) enum PinSwap {
    /// Ready to install now. Every kind returns directly except native video and external-player
    /// films holding a kept picture, which return `Holding` first and reach `Ready` on settle
    /// (`PinSwapHold`).
    Ready(PinInstallable),
    /// Wait for first frame (`PinSwapHold`): pin keeps showing the standing file at its frame
    /// and box; `settle_pin_swap` polls on later ticks until the wait resolves.
    Holding(PinSwapHold),
    /// File cannot be shown (media load `None` or a player failed to start): `path` and `walk`
    /// carried for `refuse_pinned_media` (`pin_step_off` or failure mark).
    Refused {
        path: PathBuf,
        walk: Option<PinStep>,
    },
}

/// Everything one swap install needs: path, plan, media, sound clock inputs and walk.
///
/// WHY one struct: a swap may settle ticks later (`PinSwapHold`), and splitting the answer into
/// loop locals then reassembling risks mixing files — the same class of bug `PinStep::from`
/// refuses (`src/ui/preview_window/pin_walk.rs`).
pub(super) struct PinInstallable {
    /// File being installed. `install_pinned_media` writes it to `pin.path`, reads its facts,
    /// and issues the `PreviewMessage::Pin { path, rect, .. }` take-up by it.
    pub(super) path: PathBuf,
    /// Plan the load was made with (`content`, `dpi`, `screen_height`, `volume`), kept rather
    /// than re-read from the pin so media and box cannot disagree (`PinUpdate`).
    pub(super) update: PinUpdate,
    /// Loaded media/frame and any started player process (`MediaData`). Native video: the
    /// non-opaque placeholder buffer that `take_native_video_frame` overwrites per tick.
    pub(super) media: MediaData,
    /// Sound clock inputs for the loop (`SwappedAudio`); `None` for non-audio kinds.
    pub(super) audio: Option<SwappedAudio>,
    /// Walk this file is a step of, carried so install can store it (`install_walk`) and refusal
    /// can step it (`pin_step_off`); also survives through a held first-frame wait.
    pub(super) walk: Option<PinStep>,
}

/// Tear down the standing media before the incoming file at `coming` installs.
///
/// ORDER: scrub/index frames -> PDF viewer (unless kept for a document-to-document walk) ->
/// `CURRENT_MEDIA` cancel + `stop_video_playback` then clear -> unsafe
/// `pin_film_host::take_the_film_off_the_band` ->
/// `pin_page_thumbnail::forget_the_page_thumbnail_because`.
/// GOTCHA: player must stop before `*current = None` drops the frame it draws into.
///
/// NOT here: WebView2 engine page switching, which `swap_pinned_media` drives with
/// `webview_preview::show` / `hide` from the arriving kind; a collapsed bubble skips this whole
/// call (`take_the_pinned_media_down_for_a_swap`). `showing`/`coming` are passed explicitly
/// because the pin still stands on `showing` (`swap_pinned_media`).
pub(super) fn take_down_pinned_media(showing: &Path, coming: &Path) {
    // INVARIANT: scrub/index frames belong to the outgoing file and box size; drop them here
    // (`pin_scrub::forget`, `pin_index::forget`); the next install repopulates for the new file.
    pin_scrub::forget();
    pin_index::forget();

    // PDF viewer goes with the media it draws: the incoming file paints the same band, so a
    // browser left standing is a stale document (`src/engines/pdf_viewer.rs`).
    // GOTCHA: a document-to-document walk keeps the same browser navigated rather than closing
    // and reopening (closing emptied the band / left a page-1 raster;
    // `a_walk_between_documents_keeps_the_viewer`). `the_pinned_document_is_full` is the pin's
    // own mode, not the setting; both `showing` and `coming` must resolve (`viewer_pdf_for`,
    // includes PDFs and whole engine artifacts). `showing`/`coming` are in hand because
    // `pinned_path()` is still the old file during swap (`swap_pinned_media`).
    let keeping_the_viewer = the_pinned_document_is_full()
        && crate::engines::pdf_viewer::viewer_pdf_for(showing).is_some()
        && crate::engines::pdf_viewer::viewer_pdf_for(coming).is_some();

    if !keeping_the_viewer {
        // Keyed by owner pin + resolved file: same document pinned twice has two viewers; close
        // only this pin's viewer, or all if no valid owner HWND (`pdf_viewer::{close, close_all}`).
        let owner = pinned_window();
        if owner.is_invalid() {
            crate::engines::pdf_viewer::close_all();
        } else {
            crate::engines::pdf_viewer::close(showing, owner.0 as isize);
        }
    }

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(ref mut existing) = *current {
            existing.cancel_background_work();
            stop_video_playback(existing);
        }
        *current = None;
    }

    // Hosted film's picture IS the host: leaving it up paints a black rectangle over the
    // incoming file until a later show destroys it (`pin_film_host::take_the_film_off_the_band`).
    // GOTCHA: a player relaunch keeps host and source (`relaunch_pinned_player`); this is the
    // whole-media take-down only.
    unsafe { pin_film_host::take_the_film_off_the_band() };

    // Page registration goes too: a hidden DWM source is dropped by the Shell, not frozen, so a
    // registration left standing paints black over the incoming file
    // (`pin_page_thumbnail::forget_the_page_thumbnail_because`).
    pin_page_thumbnail::forget_the_page_thumbnail_because("the pin's media is going for a swap");
}

/// Take the standing media down for a swap, unless the pin is in its bubble (collapsed).
///
/// WHY skip collapsed: the bubble shows a frame of that media (`bubble_art`), so a step that
/// cannot be shown would leave the theme face instead of the film the press was made over;
/// where the file is shown, install overwrites the media anyway. The player is not kept: a film
/// window off screen still decodes; the replacement arm ends it (`stop_pinned_player` /
/// `kill_stray_video_process`).
///
/// `showing`/`coming` are in hand because the pin still stands on `showing`; they decide PDF
/// viewer navigation vs close (`take_down_pinned_media`).
pub(super) fn take_the_pinned_media_down_for_a_swap(showing: &Path, coming: &Path) {
    if !pin_is_collapsed() {
        take_down_pinned_media(showing, coming);
    }
}

/// End the standing player process for a native-video swap, keeping the media frame in
/// `CURRENT_MEDIA` (the hold keeps the old frame up while the engine seeks a first frame).
///
/// CALLER: `src/ui/preview_window/pin_install.rs::swap_pinned_media` only, on the native-video
/// arm before `video_player::play`. Audio FFmpeg and ffplay/mpv must stop at swap start or they
/// play over the incoming file for the whole hold; the stray sweep stands down while a pin is
/// up (`kill_stray_video_process`). The media engine's session needs nothing here:
/// `video_player::play` stops any prior session before starting, so the standing file is never
/// inspected for whether it is native video.
pub(super) fn stop_pinned_player() {
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(ref mut existing) = *current {
            kill_player_process(existing);
        }
    }
    // `kill_player_process` kills the process but leaves `VIDEO_PID` for leftover checks, and the
    // stray sweep is gated off while a pin is up (`a_stray_player_may_be_killed`); without this
    // sweep the killed ffplay is re-raised over the native picture by the tick/monitor until pin
    // end. Sweep like every ffplay start, then park unconfirmed pids with the loop reaper
    // (`retire_orphaned_player`).
    kill_stray_video_process();
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    if pid != 0 {
        retire_orphaned_player(pid);
    }

    // Hosted player's picture is the host: leaving it up after the film is gone paints black over
    // the band (`pin_film_host::take_the_film_off_the_band`). A top-level player has no host.
    unsafe { pin_film_host::take_the_film_off_the_band() };
}

/// Result of polling a swap's first-frame wait; `Option<PinSwapWait>::None` = still waiting.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinSwapWait {
    /// Wait succeeded: engine frame or player handover arrived. `settle_pin_swap` installs the
    /// held file; the pin shows the incoming video from that install on.
    Arrived,
    /// Wait ended without a frame (engine gone/refused/retry failed, player dead or timed out).
    /// `settle_pin_swap` still installs the held file like Arrived; later ticks'
    /// `pin_media_failed_before_a_frame` handles a player that never drew.
    Abandoned,
}

/// Decide a swap's first-frame wait: `Arrived` if `frame_in_hand`; else `Abandoned` if
/// `!playing || failing`; else `None` (keep waiting).
///
/// CONTRACT: `frame_in_hand` wins regardless of engine state, unlike `player_wait`
/// (`src/ui/preview_window/video_playback.rs`), where a window with no live player is not a
/// preview: a drawn frame proves the file is showable. `failing_before_a_frame` likewise excludes
/// sessions that have drawn; a film that played then hit a bad sector is `pin_media_is_alive`'s
/// question on a later tick, not this one.
///
/// GOTCHA: no elapsed-time bound here. A short timeout was rejected: cold-reading a large film's
/// first frame can exceed it, and a timeout installs the placeholder/backdrop flash the hold
/// exists to remove. Wait ends only on a frame, engine gone (`!playing`: no session or failed),
/// engine error (`failing_before_a_frame`), or failed picture-only retry
/// (`a_video_only_retry_failed`, itself bounded by `FIRST_FRAME_GIVE_UP`).
///
/// XREF: `src/readers/video_player/playback.rs::{is_playing, failing_before_a_frame,
/// a_video_only_retry_failed}`.
pub(super) fn pin_swap_wait(
    frame_in_hand: bool,
    playing: bool,
    failing: bool,
) -> Option<PinSwapWait> {
    if frame_in_hand {
        return Some(PinSwapWait::Arrived);
    }

    if !playing || failing {
        return Some(PinSwapWait::Abandoned);
    }

    None
}

/// A swap waiting for its film to reach the screen, plus the file to install when it does.
///
/// Unlike hover `FirstFrameWait` (`src/ui/preview_window/video_playback.rs`), no
/// generation/epoch/hide count is needed: the pin window is already up and user-owned, and the
/// file is fixed by the walk; only "has the film reached the screen" is asked, per tick by
/// `settle`.
///
/// Two routes with different signals:
/// - native engine (`is_native_video`): draws into `file.media`; `take_native_video_frame`
///   pulls the frame (`pin_swap_wait`).
/// - external player (ffplay/mpv/f3d): draws its own window; host DWM thumbnail registration
///   changes hands when the incoming source can draw (`the_source_is_standing_try` +
///   `player_swap_wait`; `pin_film_thumbnail::hand_the_picture_over`).
///
/// INVARIANT: `file` is carried whole, never re-looked-up by path. While this hold is `Some`,
/// the loop's per-tick native-video take is gated off
/// (`src/ui/preview_window/event_loop.rs`: `pin_swap_hold.is_none()`), else it would pull the
/// new film into the standing old file's
/// buffer/size. Standing `CURRENT_MEDIA` and pin stay untouched until install.
pub(super) struct PinSwapHold {
    /// File to install when the wait ends, owned whole (`PinInstallable`).
    pub(super) file: PinInstallable,
    /// Load-painted arc carried across the hold: old file stays up with the arc turning; cleared
    /// by the install (`pin_arc_set(None)`). `src/ui/preview_window/event_loop.rs` paints it
    /// while `arc.due()`.
    pub(super) arc: PinArc,
    /// Instant the wait began (hold construction). Native route uses it for trace ms only;
    /// player route passes `elapsed()` to `player_swap_wait` (`VIDEO_START_WAIT_SECS`).
    pub(super) started: Instant,
}

impl PinSwapHold {
    /// Poll the wait: `Some(Arrived|Abandoned)` when decided, `None` to keep waiting.
    ///
    /// Native route reads the `video_player` session started for this file; player route asks
    /// only this file's own `video_process` id and the host registration
    /// (`the_source_is_standing_try`), never global `VIDEO_PID`.
    pub(super) fn settle(&mut self) -> Option<PinSwapWait> {
        // Native engine route: direct frame handoff (frame in hand => Arrived, session gone or
        // refused => Abandoned). No time bound in `pin_swap_wait`; retry bound lives in
        // `a_video_only_retry_failed`.
        if self.file.media.media_type.is_native_video() {
            let frame_in_hand = self.file.media.take_native_video_frame();
            let playing = video_player::is_playing();
            // `failing_before_a_frame`: engine's explicit error is the quick answer, no clock.
            // `a_video_only_retry_failed`: picture-only retry gives up at `FIRST_FRAME_GIVE_UP`,
            // so a hold does not wait forever on a file the retry cannot draw either. Ordinary
            // pinned sessions keep their deliberate lack of a clock (`a_video_only_retry_failed`).
            let failing = video_player::failing_before_a_frame().is_some()
                || video_player::a_video_only_retry_failed().is_some();

            let wait = pin_swap_wait(frame_in_hand, playing, failing);
            if wait == Some(PinSwapWait::Abandoned) {
                // Engine's own answer: session gone (`!playing`) or engine refused (`failing`).
                note_pin_trace!(
                    "swap hold given up after {}ms: frame {frame_in_hand} playing {playing} failing {failing}",
                    self.started.elapsed().as_millis()
                );
            }

            return wait;
        }

        // External-player route: picture is the DWM thumbnail the pin's host registers;
        // `hand_the_picture_over` hands the registration to the new source once it can draw
        // the frame it was placed for (cap `VIDEO_START_WAIT_SECS` from adoption). Until then
        // the host draws the old film's last frame.
        //
        // Window-up is NOT the signal: a player window appears tens-hundreds ms before it draws,
        // and installing on that would resize the box over old film (`the_thumbnail_box`). Ask
        // registration handover via `the_source_is_standing_try` (non-blocking step of
        // `the_source_is_standing`). GOTCHA: must use `try_lock` — monitor thread holds
        // `THUMBNAIL` across host geometry calls on the UI-thread window; blocking would deadlock;
        // contention/poison answers false, so wait one more tick.
        //
        // Bound is the handover's own `VIDEO_START_WAIT_SECS` (`player_swap_wait`): handover
        // changes at that cap rather than leaving the picture to a dying player. Clocks differ
        // slightly (handover starts at source adoption, this hold at swap), so when picture is
        // never ready both expire within a tick-ish; that degrades to the no-hold swap, not a
        // new failure.
        //
        // Use this hold's own player (`file.media.video_process`), never global `VIDEO_PID`
        // (overwritten by every player started in the run; a second pick would make the wait
        // poll someone else's film for the full `VIDEO_START_WAIT_SECS`). `alive` = try_wait
        // Ok(None) (still running); only a live player's id is passed, else 0 makes
        // `the_source_is_standing_try` false. `the_player_on_the_band` asks the picture the
        // same way rather than the newest id.
        let mut player = self.file.media.video_process.as_mut();
        let alive = player
            .as_mut()
            .is_some_and(|player| matches!(player.try_wait(), Ok(None)));
        let picture = pin_film_thumbnail::the_source_is_standing_try(if alive {
            player.as_ref().map_or(0, |player| player.id())
        } else {
            0
        });

        let waited = self.started.elapsed();
        player_swap_wait(picture, alive, waited)
            .inspect(|wait| {
                // Trace both degraded ways: player never made a window (dead), or did not draw
                // within the start bound (`player_swap_wait`). After install the pin shows the
                // incoming file over the standing picture — pre-hold behaviour, findable in trace.
                if *wait == PlayerWait::Abandoned {
                    note_pin_trace!(
                        "swap hold given up after {}ms: picture {picture} player_alive {alive}",
                        waited.as_millis()
                    );
                }
            })
            .map(|wait| match wait {
                PlayerWait::Arrived => PinSwapWait::Arrived,
                PlayerWait::Abandoned => PinSwapWait::Abandoned,
            })
    }

    /// Consume the hold into the file to install. Moving `file.media` (the engine's frame buffer)
    /// rather than cloning avoids duplicating a frame buffer per swap.
    pub(super) fn into_installable(self) -> PinInstallable {
        let PinSwapHold { file, .. } = self;
        file
    }
}

/// Drop an un-installed hold, stopping playback on the *held* media (not the standing file's).
///
/// Called when a new pick supersedes the hold or the pin closes
/// (`src/ui/preview_window/event_loop.rs`): the held
/// engine/player is this app's own and would otherwise decode into a buffer nobody reads for the
/// rest of the run. `stop_video_playback` stops the engine session and kills the held
/// `video_process`; the standing media is untouched.
pub(super) fn abandon_pin_swap(hold: &mut Option<PinSwapHold>) {
    if let Some(mut held) = hold.take() {
        stop_video_playback(&mut held.file.media);
    }
}

/// Settle a tick's pin waits into at most one `PinSwap`: active hold first, else answered load.
///
/// ORDER: poll `hold` first (older); either settled end (Arrived or Abandoned) becomes
/// `PinSwap::Ready` through the same install path; only if no swap resulted and no hold remains
/// is `load` taken (`take_pin_load` -> `swap_pinned_media`, which may return `Holding`).
/// INVARIANT: hold and answered load do not coexist — a pick abandons the hold before starting
/// the load that answers here (`src/ui/preview_window/event_loop.rs`).
pub(super) fn settle_pin_swap(
    hold: &mut Option<PinSwapHold>,
    load: &mut Option<PinLoad>,
) -> Option<PinSwap> {
    let mut swap: Option<PinSwap> = None;

    if let Some(mut held) = hold.take() {
        swap = if held.settle().is_some() {
            // Wait ended either way => install; a player/engine that failed before drawing is
            // picked up by `pin_media_failed_before_a_frame` on later ticks.
            Some(PinSwap::Ready(held.into_installable()))
        } else {
            // Not drawn yet: keep the hold; pin stays on the frozen old frame with the held arc
            // still turning (`src/ui/preview_window/event_loop.rs` paints `hold.arc`).
            *hold = Some(held);
            None
        };
    }

    // Gate on the *answer*: take the load only when this tick has no swap AND no active hold.
    // `hold.is_none()` alone is also true on the tick a hold just resolved (`hold.take()`), and
    // reading load there would overwrite the freshly built Ready(held) and discard the frame the
    // engine drew. A load answered on such a tick waits in its slot for the next.
    // Also skip while a hold is still waiting: `swap_pinned_media` starts an engine and would
    // race the held playback/engine (`abandon_pin_swap` stops held playback on new picks).
    if swap.is_none() && hold.is_none() {
        swap = take_pin_load(load).map(swap_pinned_media);
    }

    swap
}
