//! Preview-window request API (show/hide/refresh/pin asks) and renderer completion notices.
//! Asks cross to the preview loop through `send_preview`; async answers carry `(path, generation)`.

use super::pin_trace::note_pin_trace;
use super::*;
use crate::engines::document_cache;
use once_cell::sync::Lazy;
use std::sync::Mutex;

/// Whether a pin is up on this process's screen: process-local `PIN_UP_HERE` via
/// `src/ui/preview_window/pin_window.rs::pin_is_up_here`.
///
/// GOTCHA: not the run's published fact `crate::app::seam::PIN_UP` (which
/// `crate::app::seam::the_pin_is_up` reads for the Explorer hook and which
/// `src/ui/preview_window/pin_detach.rs::detach_the_pinned_window` clears). A detached window keeps
/// `PIN_UP_HERE` true because this process still draws it.
pub fn pinned() -> bool {
    pin_window::pin_is_up_here()
}

/// Dead legacy hand-off note with no remaining caller: sets `crate::app::seam::PIN_HANDED_OFF`
/// via `src/ui/preview_window/pin_window.rs::note_pin_handed_off`.
///
/// CONTRACT: the Explorer hook reads the next pin end as a hand-off to another program (suspends
/// previews until the next user input) rather than a close. Live hand-off roads call
/// `pin_window::note_pin_handed_off` directly.
// WHY: its `--detach` launch road is gone (`src/app/detach.rs::parse` accepts only `--viewer` and
// the elevated helper); dead code, safe to delete in a code change.
#[allow(dead_code)]
pub fn note_the_pin_was_handed_off() {
    pin_window::note_pin_handed_off();
}

/// Ask for the standing pin to come down, from any thread: sets
/// `crate::app::seam::PIN_END_REQUESTED` via `crate::app::seam::ask_the_pin_to_come_down`.
///
/// CONTRACT: the preview loop swaps the flag on its next tick and calls
/// `end_pin_state(Reason::Asked)` (`src/ui/preview_window/pin_lifecycle.rs`); a detached window
/// ignores the flag. The caption cross is `PinCommand::Close` -> `end_pin_state(Reason::Closed)`,
/// not this flag. Asking twice is asking once.
pub fn request_pin_end() {
    crate::app::seam::ask_the_pin_to_come_down();
}

/// Ask for the pin's card/bubble menu to be put away, from any thread: sets
/// `crate::app::seam::PIN_MENU_DISMISS_REQUESTED` via
/// `crate::app::seam::ask_the_pin_menu_to_come_down`.
///
/// CONTRACT: raised by the Explorer hook (`src/shell/explorer_hook/window_state.rs::pin_menu_dismiss_ask`)
/// when a press lands outside the pin's own windows: the pin window is `WS_EX_NOACTIVATE` and holds
/// no capture, so the hook poll is the only side that sees every press. The loop closes the menu on
/// its next tick (`pin_menu::take_pin_menu_dismiss`); the pin stays up. A press on the pin's own
/// windows does not raise the ask. Asking twice is asking once.
pub fn request_pin_menu_dismiss() {
    crate::app::seam::ask_the_pin_menu_to_come_down();
}

/// One of the tray's two `Volume` rows moved (`audio`: `false` = video/film, `true` = audio/sound).
///
/// CONTRACT: sends `PreviewMessage::TrayVolume { audio }`; handled on the preview loop by
/// `src/ui/preview_window/pin_chrome_layout.rs::tray_volume_moved`. Detached windows ignore it, a
/// knob being dragged is left alone, a pin playing that kind takes the new level, a matching hover's
/// ffplay mixer is told, and the other kind is untouched.
/// WHY: a standing pin keeps its take-up level until reopened; this is the only road that reaches
/// its live player.
pub fn publish_tray_volume(audio: bool) {
    send_preview(PreviewMessage::TrayVolume { audio });
}

/// Take the one-shot `crate::app::seam::PIN_RESUMED` flag, set by
/// `src/ui/preview_window/pin_window.rs::end_pin` on every pin end and cleared on read.
///
/// CONTRACT: the Explorer hook takes it once per tick beside `take_pin_handed_off` and calls
/// `reset_for_pin_resume`: the file the pin was on becomes a fresh hover due at once, not delayed by
/// the re-hover delay (`src/shell/explorer_hook/hook_session.rs::reset_for_pin_resume`).
pub fn take_pin_resumed() -> bool {
    pin_window::take_pin_resumed()
}

/// Take the one-shot `crate::app::seam::PIN_MENU_PRESSED` flag (cleared on read): whether a press landed
/// inside the pin's own card/bubble menu, so the Explorer hook counts it as the pin's own
/// (`src/shell/explorer_hook/window_state.rs::press_is_on_the_pins_menu`).
pub fn take_pin_menu_pressed() -> bool {
    pin_menu::take_pin_menu_pressed()
}

/// File the standing pin is showing in this process's `PIN_STATE`, or `None` if no pin is up or the
/// lock is poisoned (`src/ui/preview_window/pin_window.rs::PinState`).
///
/// GOTCHA: process-local copy (`pin_window::pin_state`); the run's published copy for the Explorer
/// hook is `crate::app::seam::pinned_path()` (`src/shell/explorer_hook/pin_watch.rs::PinnedPathReader`).
/// `show_pinned_file` compares both.
pub fn pinned_path() -> Option<PathBuf> {
    pin_state().and_then(|state| state.pin().map(|pin| pin.path.clone()))
}

/// File the hover on this process's screen is showing, or `None` while no hover is up.
///
/// GOTCHA: process-local answer, not the run's: a detached pin runs its own loop/process and has
/// its own shown hover. Read by `a_local_preview_shows` for warm-engine reuse checks.
static SHOWN_HOVER_PATH: Lazy<Mutex<Option<PathBuf>>> = Lazy::new(|| Mutex::new(None));

/// Note the file the hover on this process's screen is showing (`None` when gone), then wake the
/// Office worker (`crate::engines::office_render::wake`).
pub(crate) fn note_the_shown_hover(path: Option<&Path>) {
    if let Ok(mut shown) = SHOWN_HOVER_PATH.lock() {
        *shown = path.map(Path::to_path_buf);
    }

    // WHY: the Office worker waits on its kept engines' idle deadlines; under `EngineIdle::Away`
    // the engine family a local preview is showing is spared until it goes
    // (`src/engines/office_render/engines.rs::a_local_preview_shows_family`), and a hover move/hide
    // can be the moment an engine is due to be released.
    crate::engines::office_render::wake();
}

/// Whether this process's own preview (hover or pin on its screen) is showing a file `holds` claims.
///
/// CONTRACT: this process only — a detached pin draws in its own process and keeps its own engines.
/// Checks `SHOWN_HOVER_PATH` then the local pin path; used by warm-engine spares
/// (`src/engines/office_render/engines.rs::a_local_preview_shows_family`,
/// `src/engines/libreoffice_render.rs`).
pub(crate) fn a_local_preview_shows(holds: impl Fn(&Path) -> bool) -> bool {
    let hover = SHOWN_HOVER_PATH.lock().ok().and_then(|shown| shown.clone());
    hover.as_deref().is_some_and(&holds) || pinned_path().as_deref().is_some_and(holds)
}

/// Whether a pin is up anywhere in the run: this process's `pinned()` OR the run's published
/// `crate::app::seam::the_pin_is_up()`.
///
/// WHY both: in a two-process run the Explorer hook lives in the tray, which never owns a pin
/// window, while the pin is in a viewer process. `pinned()` alone would drop every hook ask
/// (`press_pinned_preview`, `pin_press_was_not_a_pick`, `update_pinned_preview`). A detached window
/// publishes no `PIN_UP` for the run, so hook asks stay away from it (`src/app/detach.rs`); its own
/// playlist door still sees `pinned() == true`.
fn a_pin_is_up_anywhere() -> bool {
    pinned() || crate::app::seam::the_pin_is_up()
}

/// Ask the standing pin to show another file, from any thread: the Explorer hook's answer to a file
/// click/selection, or to settling on one under `Pin Mode → Update Preview → On Hover`.
///
/// CONTRACT: drops the ask unless `a_pin_is_up_anywhere()` and `pin_update_enabled()`
/// (`Follow Selection`); `show_pinned_file` then drops a file already shown or already in flight.
/// Sends `PreviewMessage::PinUpdate`, handled on the preview loop's next tick.
///
/// GOTCHA: a file the pin is already on its way to is not a new pick — the pin's `path` stays on the
/// old file until install, so without the in-flight check a press on the incoming file would restart
/// the swap and drop the held picture (`pin_install::pin_file_in_flight`,
/// `crate::app::seam::pin_is_on_its_way_to`).
pub fn update_pinned_preview(path: &Path) {
    if !a_pin_is_up_anywhere() {
        return;
    }

    if !pin_update_enabled() {
        return;
    }

    show_pinned_file(path);
}

/// Ask the standing pin to show another file, from inside the pin window's own playlist (a row
/// pressed twice or stepped to): the hand names a file the pin can already see.
///
/// CONTRACT: same road as `update_pinned_preview` minus the `pin_update_enabled()` gate — that
/// gate limits following the listing's picks, not the user picking from the pin's own playlist.
/// Drops the ask unless `a_pin_is_up_anywhere()`, or if `path` is the local or published pinned
/// path, or is the file in flight (`pin_install::pin_file_in_flight` /
/// `crate::app::seam::pin_is_on_its_way_to`). Sends `PreviewMessage::PinUpdate`.
pub(super) fn show_pinned_file(path: &Path) {
    if !a_pin_is_up_anywhere() {
        return;
    }

    if pinned_path().as_deref() == Some(path)
        || crate::app::seam::pinned_path().as_deref() == Some(path)
    {
        return;
    }

    if pin_install::pin_file_in_flight().as_deref() == Some(path)
        || crate::app::seam::pin_is_on_its_way_to(path)
    {
        note_pin_trace!(
            "pick dropped: {} is already the file in flight",
            pin_trace::path_name(path)
        );
        return;
    }

    send_preview(PreviewMessage::PinUpdate(path.to_path_buf()));
}

/// Note that the hand pressed the listing behind the pin, before the picked file is known. Sends
/// `PreviewMessage::PinPress { window }`; `window` is the listing frame the press landed in.
///
/// ORDER: the click activates the listing over the pin and the shell's file answer can lag; the
/// loop raises the pin with the band held and arms `PinFrontOwed` on this frame now, so the listing
/// activation cannot put the pin behind (`src/ui/preview_window/pin_lifecycle.rs::PinFrontOwed`).
/// `window` is the frame, not the foreground: the activation has not landed when the loop reads the
/// press (`Pin Mode → Update Preview → Move to Top`). A press naming no file is answered by
/// `pin_press_was_not_a_pick`; a later pick raises the pin again.
pub fn press_pinned_preview(window: isize) {
    if !a_pin_is_up_anywhere() {
        return;
    }

    send_preview(PreviewMessage::PinPress { window });
}

/// Note that the press above named no file (folder, unpreviewable file, row gap): sends
/// `PreviewMessage::PinNoPick { window }` so the loop puts the pin back behind the listing frame the
/// press was made in and clears the press's front debt/band hold.
///
/// `window` is the frame, not the foreground: the click's activation has not landed yet and the
/// foreground is still the window the user came from
/// (`src/shell/explorer_hook/pin_watch.rs::press_frame`). A press on the desktop has no place to go
/// behind and leaves the pin in place; a pick that lands after still raises the pin.
pub fn pin_press_was_not_a_pick(window: isize) {
    if !a_pin_is_up_anywhere() {
        return;
    }

    send_preview(PreviewMessage::PinNoPick { window });
}

/// Show a hover preview of `path` opened at cursor point `(x, y)`.
///
/// CONTRACT: `avoid` is `(region, column)` measured by the Explorer hook off the hovered item —
/// left, top, right, bottom of item/column and whether it is a view column rather than the item's
/// own text; `None` when unmeasured. Layout keeps the preview off it
/// (`src/ui/preview_window/pointer.rs::AvoidRegion`).
pub fn show_preview(path: &Path, x: i32, y: i32, avoid: Option<((i32, i32, i32, i32), bool)>) {
    // INVARIANT: a pin suppresses hover shows; raising a hover over a pin would put two previews
    // on screen (`pinned`, `src/ui/preview_window/pin_window.rs::PIN_UP_HERE`).
    if pinned() {
        return;
    }
    pin_lifecycle::cancel_deferred_preview_hide();
    crate::app::afk::note_activity();
    super::hide_hover_chrome();

    // Keep only this film's subtitle extraction: the pass reads the whole film, and only the film
    // being shown is worth that read
    // (`src/ui/preview_window/subtitle_files.rs::keep_extraction_for`).
    subtitle_files::keep_extraction_for(Some(path));

    // `column` picks `AvoidRegion::column` (view column) vs `AvoidRegion::text` (item text); see
    // `AvoidRegion` in `src/ui/preview_window/pointer.rs`.
    let avoid = avoid.map(|(region, column)| {
        if column {
            AvoidRegion::column(region)
        } else {
            AvoidRegion::text(region)
        }
    });

    send_preview(PreviewMessage::Show(path.to_path_buf(), x, y, avoid));
}

pub fn show_preview_keyboard(
    path: &Path,
    item_left: i32,
    item_top: i32,
    item_right: i32,
    item_bottom: i32,
    avoid: Option<ScreenRegion>,
    draws_columns: bool,
) {
    // INVARIANT: a pin suppresses hover shows, keyboard included (`pinned`).
    if pinned() {
        return;
    }
    pin_lifecycle::cancel_deferred_preview_hide();
    crate::app::afk::note_activity();

    // Same subtitle-extraction keep rule as `show_preview` (`subtitle_files::keep_extraction_for`).
    subtitle_files::keep_extraction_for(Some(path));

    // GOTCHA: a keyboard preview is not the pointer's; clear `POINTER_ITEM_BOX` so a stale pointer
    // box cannot gate or suppress it (`crate::app::seam::POINTER_ITEM_BOX`,
    // `src/ui/preview_window/pointer.rs::clear_pointer_item_box`).
    clear_pointer_item_box();

    send_preview(PreviewMessage::ShowKeyboard(
        path.to_path_buf(),
        item_left,
        item_top,
        item_right,
        item_bottom,
        avoid,
        draws_columns,
    ));
}

pub fn hide_preview() {
    // INVARIANT: a pin is not a hover — hook dismissals while a pointer moves must not take it
    // down; it ends only by its own end road (`src/ui/preview_window/pin_window.rs::end_pin`).
    //
    // GOTCHA: a pin take-up in flight is treated as a pin already
    // (`pin_window::pin_take_up_in_flight`): the middle-click that pins raises the listing and takes
    // focus, and the hook's hides that follow would stop the animation the pin inherits and freeze
    // it on the press frame.
    if pinned() || pin_window::pin_take_up_in_flight() {
        return;
    }
    pin_lifecycle::cancel_deferred_preview_hide();
    crate::app::afk::note_activity();

    // A hover going away drops its film's subtitle extraction: the pass reads the whole film and a
    // read outliving its window waits for nobody (`subtitle_files::keep_extraction_for`). A pin is
    // left alone above (a standing pin still shows its film).
    subtitle_files::keep_extraction_for(None);

    // INVARIANT: bump `HIDDEN_EPOCH` and withdraw `POINTER_ITEM_BOX` while holding the
    // `HIDDEN_EPOCH` guard; reveal paths (`hover_still_wanted`, `show_loading_spinner`,
    // `show_failure_mark`) check the epoch and pointer box under that guard, so a load started
    // before this hide cannot re-show the preview and nothing is revealed against a gone hover
    // (`src/ui/preview_window/tick.rs::HIDDEN_EPOCH`, `crate::app::seam::POINTER_ITEM_BOX`).
    {
        let mut hidden = HIDDEN_EPOCH.lock().ok();
        if let Some(hidden) = hidden.as_mut() {
            **hidden += 1;
        }
        clear_pointer_item_box();
        unsafe {
            let hwnd = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
            if !hwnd.is_invalid() {
                // GOTCHA: posted (`ShowWindowAsync`), never sent: the window belongs to the
                // preview loop, and a synchronous send from the hook thread to a busy loop would
                // block the hook. The hide's observable state (`HIDDEN_EPOCH` above) is already
                // moved; the loop also takes the window down on the `PreviewMessage::Hide` below,
                // and either path yields the same window state.
                let _ = ShowWindowAsync(hwnd, SW_HIDE);
            }
        }
    }

    if let Ok(mut current) = CURRENT_MEDIA.try_lock() {
        if let Some(ref mut media) = *current {
            media.cancel_background_work();
            // Only the player process is killed here; the media-engine session is owned by the
            // thread that created it (the preview loop's), so stopping it from this thread would
            // touch nothing while the sound kept playing
            // (`src/readers/video_player/playback.rs::SESSION`). The loop's `PreviewMessage::Hide`
            // take-down calls `stop_video_playback`; leave the media in `CURRENT_MEDIA` for it
            // rather than clearing it here.
            kill_player_process(media);
        }
    } else {
        // GOTCHA: `CURRENT_MEDIA` is locked elsewhere. Kill the recorded player PID after
        // verifying its process image (`src/ui/preview_window/ffplay_window.rs::kill_stray_video_process`);
        // skips the mpv resident and warm F3D model.
        kill_stray_video_process();
    }

    // Take the hover film host off screen. Only the host's creating thread may destroy it; on the
    // hook thread this posts `SW_HIDE` and the loop's `Hide` below destroys it
    // (`src/ui/preview_window/hover_film_host.rs::take_down_the_hover_film_host`).
    unsafe { hover_film_host::take_down_the_hover_film_host() };

    send_preview(PreviewMessage::Hide);
}

pub fn refresh_preview() {
    send_preview(PreviewMessage::Refresh);
}

/// The tray's `Render HTML` row or `Text` kind was switched off: sends
/// `PreviewMessage::HideHtmlPage` so the viewer takes down a browser-engine page drawn for a hover.
///
/// CONTRACT: a pin's page is left standing — a pin is not a hover; the `Text` kind gate ends a pin
/// via `RefreshTypes` (`Reason::SwitchedOff`). The page belongs to the viewer process, so the tray
/// only asks (`hide_html_page`).
pub fn refresh_render_html() {
    send_preview(PreviewMessage::HideHtmlPage);
}

/// Answer `PreviewMessage::HideHtmlPage` on the preview loop: hides the hover's browser-engine page
/// if either the wanted or shown document is HTML
/// (`src/engines/webview_preview/pages.rs::hide_html_preview`).
///
/// CONTRACT: no-op while `pinned()` — a pin's page comes down with its kind via `RefreshTypes`
/// (`Reason::SwitchedOff`), not here.
pub(crate) fn hide_html_page() {
    if pinned() {
        return;
    }

    webview_preview::hide_html_preview();
}

/// Trim budgeted caches now on the preview loop: `document_cache::{trim_now, trim_image_now}`,
/// `trim_image_cache`, `crate::others_cache::trim`; then release idle surfaces/unbudgeted caches
/// and trim the working set if anything was freed.
///
/// WHY on the preview loop: caches and the page a hover is waiting for
/// (`src/engines/document_cache.rs::HELD`) live here; trimming in the tray would not see the held
/// page and could drop it.
/// CONTRACT: every budgeted cache is trimmed regardless of the row that changed because each reads
/// its own budget from `CONFIG`, which the tray row just wrote. Idle surfaces and unbudgeted caches
/// are freed only when `nothing_is_on_screen_here()` holds (`release_idle_surfaces`,
/// `clear_idle_caches`); `trim_the_working_set()` runs only if `clear_idle_caches()` returned true.
/// Subtitle/audio-track disk caches trim directly in the tray (`subtitle_files::trim_now`), not
/// here.
pub(crate) fn trim_caches() {
    document_cache::trim_now();
    document_cache::trim_image_now();
    trim_image_cache();
    crate::others_cache::trim();

    // What no budget bounds: once nothing is on screen, give back surfaces and unbudgeted caches
    // and trim the working set (`release_idle_surfaces`, `clear_idle_caches`,
    // `trim_the_working_set` in `src/ui/preview_window.rs`).
    release_idle_surfaces();
    if clear_idle_caches() {
        trim_the_working_set();
    }
}

/// Preview Mode, the toggle-key pin gate, or `Always on Top` changed: sends
/// `PreviewMessage::PinChanged` so the preview loop re-evaluates a standing pin.
///
/// CONTRACT: if pinned, the loop clears `PIN_FRONT_OWED` when topmost is on or `Move to Top` is off,
/// ends the pin (`Reason::SwitchedOff`) when `!pin_invocation_allowed()` and not detached, else
/// re-applies topmost. A detached window ignores the end ask.
pub fn refresh_pin() {
    send_preview(PreviewMessage::PinChanged);
}

/// A preview type gate was switched or reset in the tray: sends `PreviewMessage::RefreshTypes`.
///
/// CONTRACT: on the preview loop, a hover whose kind/engine kind is disabled replays its `Show` so
/// layout drops it; a pin whose kind/engine kind is disabled ends (`Reason::SwitchedOff`).
pub fn refresh_preview_types() {
    send_preview(PreviewMessage::RefreshTypes);
}

/// The Office render tier finished with a document: sends `PreviewMessage::OfficeRenderReady`.
///
/// CONTRACT: `ok = true` = page cached; `ok = false` = refused/no page. The loop serves a
/// pin/cold wait by path first, else holds it for the hover only when
/// `generation == current_generation` and the shown path matches; stale answers are ignored.
pub fn notify_office_render(path: &Path, generation: u64, ok: bool) {
    send_preview(PreviewMessage::OfficeRenderReady {
        path: path.to_path_buf(),
        generation,
        ok,
    });
}

/// A video geometry probe finished: sends `PreviewMessage::VideoProbed` from the probe thread via
/// `send_preview`, so a hover waiting on it replays once the answer lands.
pub(super) fn notify_video_probed(path: &Path, generation: u64) {
    send_preview(PreviewMessage::VideoProbed {
        path: path.to_path_buf(),
        generation,
    });
}

/// Copied subtitle files for `path` are ready in the subtitle cache: sends
/// `PreviewMessage::VideoSubtitlesReady`.
///
/// CONTRACT: sent by `src/ui/preview_window/subtitle_files.rs` only when the extraction pass made
/// a derived copy (a failed pass notifies nothing). Handled by
/// `pin_playback::reload_pinned_subtitles`: a pinned film gets the copy on a live mpv over IPC or
/// preloaded for the next ffplay relaunch; a hover is never restarted and picks the copy up on the
/// next hover (`src/ui/preview_window/video_launch.rs::subtitle_filter`).
pub(super) fn notify_video_subtitles_ready(path: &Path) {
    send_preview(PreviewMessage::VideoSubtitlesReady(path.to_path_buf()));
}

/// The ImageMagick engine finished with `path`: sends `PreviewMessage::MagickReady` from the engine
/// thread via `send_preview`.
///
/// CONTRACT: `ok = true` = picture developed (cached by the engine); `ok = false` = refused for this
/// file version.
/// The loop clears any measured box, serves a pin/cold wait by path first, otherwise holds the
/// answer for the hover only when `generation == current_generation` and the shown path matches;
/// stale answers are ignored and the developed picture stays cached
/// (`src/ui/preview_window/engine_render.rs::magick_render_is_due`).
pub fn notify_magick_ready(path: &Path, generation: u64, ok: bool) {
    send_preview(PreviewMessage::MagickReady {
        path: path.to_path_buf(),
        generation,
        ok,
    });
}

/// The PeaZip engine finished with `path`: sends `PreviewMessage::PeazipReady` from the engine
/// thread via `send_preview`, on the same terms as `notify_magick_ready`.
///
/// CONTRACT: `ok = true` = archive listing ready; `ok = false` = refused for this file version.
/// The loop serves a pin/cold wait by path first, else holds it for the hover only when
/// `generation == current_generation` and the shown path matches; stale answers are ignored and the
/// listing stays in the engine cache (`src/ui/preview_window/engine_render.rs::peazip_render_is_due`).
pub fn notify_peazip_ready(path: &Path, generation: u64, ok: bool) {
    send_preview(PreviewMessage::PeazipReady {
        path: path.to_path_buf(),
        generation,
        ok,
    });
}

/// Probe video geometry and the playing-engine answer off the drawing thread, then notify the
/// preview loop via `notify_video_probed`.
///
/// WHY off-thread: the geometry probe may run two external processes and the hover waits on it;
/// the loop shows the spinner meanwhile and replays the hover on `PreviewMessage::VideoProbed`
/// (`src/ui/preview_window/dimensions.rs::video_probe_due`,
/// `src/ui/preview_window/event_loop.rs`). A probe whose hover moved on is not wasted:
/// `probe_video_geometry` caches its answer (failure included) per path+version for the next hover,
/// so nothing here is cancelled or waited for.
/// CONTRACT: `notify_video_probed` is sent even if the probe panics (`catch_unwind`); otherwise the
/// spinner would stand forever (`src/ui/preview_window/load_dispatch.rs::PendingLoad::awaiting_engine`).
pub(super) fn spawn_video_probe(path: PathBuf, generation: u64) {
    std::thread::spawn(move || {
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            probe_video_geometry(&path);

            // Ask the routing question off the drawing thread and warm its per-file memo
            // (`src/ui/preview_window/video_hw.rs::media_engine_plays`): `video_route` may open
            // the file and build a decoder chain for the media engine (`video_player::plays`), and
            // its answer is cached per path+version so the replay, load and pin pay a lookup.
            // Asked for every video probe: the route decides whether the file has a media-engine
            // preview; only a candidate order that reaches `Native` calls
            // `named_for_the_media_engine` (which opens the file via `video_player::plays`); when
            // mpv/FFmpeg answers first the file is never opened.
            let _ = media_engine_plays(&path);
        }));

        notify_video_probed(&path, generation);
    });
}

/// Whether `handle` is one of this app's own preview windows: `PREVIEW_HWND`, the real pin window
/// (`pin_real_window::real_pin_window`), or the pin film host (`pin_film_host::film_host`).
///
/// Read by `hover_facts::cursor_preview_hover` (published as `PREVIEW_HOVER` for the Explorer
/// hook) and `pin_drag::settle_pinned_press` to decide whether a press is on the app's own preview
/// rather than the desktop/listing (`src/shell/explorer_hook/window_state.rs::click_is_over_a_listing`).
pub fn is_preview_window(handle: isize) -> bool {
    if handle == 0 {
        return false;
    }

    // The hover preview window.
    if handle == PREVIEW_HWND.load(Ordering::Acquire) {
        return true;
    }

    // An own-window pin lives in a real top-level window, not `PREVIEW_HWND`.
    if pin_real_window::real_pin_window().is_some_and(|hwnd| hwnd.0 as isize == handle) {
        return true;
    }

    // The pin film host draws the pin's picture (the band) and owns the chrome window, which
    // stands over the host (`pin_film_host::own_the_pin_window`; `place_pair_in_band_atomic` puts
    // the host directly behind the chrome). The host's `WM_NCHITTEST` answers `HTTRANSPARENT`
    // (`src/ui/preview_window/pin_film_host.rs`) rather than taking a press itself. If this
    // returned false, a press on the pin's picture would read as a press on the desktop
    // (`pin_drag::settle_pinned_press`, `click_is_over_a_listing`). The hover film host is
    // deliberately absent: it is no pin window.
    pin_film_host::film_host().is_some_and(|host| host.0 as isize == handle)
}

/// Screen-space box `(left, top, right, bottom)` of the preview surface on screen now, if any.
///
/// Checks the engine's own window first (`src/engines/webview_preview/api.rs::screen_rect`, for
/// engine-drawn documents), then visible app windows in order: real pin window, hover film host,
/// `PREVIEW_HWND`, `VIDEO_HWND`. The preview loop publishes the result each tick as
/// `crate::app::seam::PREVIEW_SCREEN_RECT`; the Explorer hook uses that box to decide whether a
/// keyboard preview sits over the parked pointer, so a pointer under the preview cannot drive or
/// dismiss previews.
pub fn preview_screen_rect() -> Option<(i32, i32, i32, i32)> {
    if let Some(rect) = webview_preview::screen_rect() {
        return Some(rect);
    }

    unsafe {
        let candidates = [
            pin_real_window::real_pin_window()
                .map(|hwnd| hwnd.0 as isize)
                .unwrap_or(0),
            // Hosted hover film: `PREVIEW_HWND` is hidden behind the hover film host, which is the
            // visible preview surface (`src/ui/preview_window/hover_film_host.rs::hover_film_host`).
            hover_film_host::hover_film_host()
                .map(|hwnd| hwnd.0 as isize)
                .unwrap_or(0),
            PREVIEW_HWND.load(Ordering::SeqCst),
            VIDEO_HWND.load(Ordering::SeqCst),
        ];

        for hwnd_value in candidates {
            if hwnd_value == 0 {
                continue;
            }

            let hwnd = HWND(hwnd_value as *mut _);
            if !IsWindowVisible(hwnd).as_bool() {
                continue;
            }

            let mut rect = RECT::default();
            if GetWindowRect(hwnd, &mut rect).is_ok()
                && rect.right > rect.left
                && rect.bottom > rect.top
            {
                return Some((rect.left, rect.top, rect.right, rect.bottom));
            }
        }
    }

    None
}

/// Box `(left, top, right, bottom)` of this app's own preview window from `GetWindowRect`, read
/// whether or not the window is visible (a pin collapsed to its bubble hides its window without
/// moving it). Prefers the real pin window when `pin_is_its_own_window()`, else reads `PREVIEW_HWND`.
///
/// WHY not `preview_screen_rect`: a document the engine draws has its own window inside the pin's,
/// which is the surface on screen, while the Explorer hook watches for this app's own window moving
/// under a still hand (`PinUpdateWatch::note_pin_box`). The preview loop publishes this box each
/// tick as `crate::app::seam::PIN_WINDOW_BOX`; the hook reads it via
/// `crate::app::seam::preview_window_rect`.
pub fn preview_window_rect() -> Option<(i32, i32, i32, i32)> {
    // An own-window pin's real window is the box the hook watches for a pin moving under a still hand.
    if let Some(hwnd) = pin_real_window::real_pin_window() {
        if pin_is_its_own_window() {
            return window_rect_of(hwnd.0 as isize);
        }
    }

    let value = PREVIEW_HWND.load(Ordering::SeqCst);
    if value == 0 {
        return None;
    }
    window_rect_of(value)
}

/// Box of a window of this app's own; `None` when invalid, unreadable, or empty.
fn window_rect_of(value: isize) -> Option<(i32, i32, i32, i32)> {
    unsafe {
        let mut rect = RECT::default();
        if GetWindowRect(HWND(value as *mut _), &mut rect).is_ok()
            && rect.right > rect.left
            && rect.bottom > rect.top
        {
            return Some((rect.left, rect.top, rect.right, rect.bottom));
        }
    }

    None
}
