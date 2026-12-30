//! Taskbar-thumbnail hover transport buttons: Previous, Play/Pause, Next.
//!
//! The hover over a pinned video/audio taskbar button is the only transport reachable without
//! bringing the window forward. A press maps to the pin's own `PinCommand` queued via `ask_pin`
//! exactly like a caption/Key press, so `pin_command_request` applies the same Navigation settings,
//! shuffle and end-of-file rules, and the same play/pause hold.
//!
//! Shell side: `ITaskbarList3`'s thumbnail toolbar is added with `ThumbBarAddButtons`; the Shell keeps
//! it for the life of the window it was added to (`pin_taskbar`). A button cannot be added or removed
//! afterwards, only shown or hidden, so every later state change is `ThumbBarUpdateButtons`.
//!
//! State is sampled on every preview-loop tick from the same facts the chrome is drawn from, and only
//! a change is sent. Nothing is sent while the stand-in is not visible (`showing_taskbar_window`
//! requires `IsWindowVisible`): a hidden window has no taskbar button to hang a toolbar on.

use super::*;

use windows::Win32::Foundation::RECT;
use windows::Win32::Graphics::Gdi::HBITMAP;
use windows::Win32::System::Com::{CoCreateInstance, CLSCTX_INPROC_SERVER};
use windows::Win32::System::Registry::{
    RegCloseKey, RegOpenKeyExW, RegQueryValueExW, HKEY, HKEY_CURRENT_USER, KEY_READ,
};
use windows::Win32::UI::Controls::{
    ImageList_Add, ImageList_Create, ImageList_Destroy, HIMAGELIST, ILC_COLOR32,
};
use windows::Win32::UI::Shell::{
    ITaskbarList3, TaskbarList, THBF_ENABLED, THBF_HIDDEN, THBN_CLICKED, THB_BITMAP, THB_FLAGS,
    THB_TOOLTIP, THUMBBUTTON, THUMBBUTTONFLAGS,
};
use windows::Win32::UI::WindowsAndMessaging::{GetSystemMetrics, HICON, SM_CXSMICON};

/// Button ids returned in the low word of the `WM_COMMAND` wParam the Shell sends to
/// `pin_taskbar_proc`.
///
/// Deliberately separate from `PIN_MEDIA_IMAGE_*`: a click is answered by id, while the mark is an
/// image-list index that can be reordered without changing what a click means.
const PIN_MEDIA_PREVIOUS: u32 = 1;
const PIN_MEDIA_PLAY_PAUSE: u32 = 2;
const PIN_MEDIA_NEXT: u32 = 3;

/// Image-list index of each mark (`PIN_MEDIA_MARKS[i]`). The middle button swaps between
/// `PIN_MEDIA_IMAGE_PLAY` and `PIN_MEDIA_IMAGE_PAUSE`; marks are never redrawn.
const PIN_MEDIA_IMAGE_PREVIOUS: u32 = 0;
const PIN_MEDIA_IMAGE_PLAY: u32 = 1;
const PIN_MEDIA_IMAGE_PAUSE: u32 = 2;
const PIN_MEDIA_IMAGE_NEXT: u32 = 3;

/// Marks in image-list order: previous, play, pause, next. `PIN_MEDIA_IMAGE_*` are positions in this
/// array, pinned by `every_mark_sits_at_the_index_its_button_reads_it_by`.
const PIN_MEDIA_MARKS: [pin_chrome::ControlGlyph; 4] = [
    pin_chrome::ControlGlyph::Previous,
    pin_chrome::ControlGlyph::Play,
    pin_chrome::ControlGlyph::Pause,
    pin_chrome::ControlGlyph::Next,
];

/// Nominal icon side in pixels (`SM_CXSMICON` at 100% scale): `paint_card_control`'s scale is
/// `side / PIN_MEDIA_NOMINAL_SIDE`.
const PIN_MEDIA_NOMINAL_SIDE: i32 = 16;

/// Last state the Shell accepted, or `None` until the toolbar was added.
///
/// Two facts rather than a dirty flag: the tick runs every frame, so it compares today's state with
/// the last accepted one, and a change of either fact earns one `ThumbBarUpdateButtons` call.
///
/// shortcut: a toolbar lost to an Explorer restart is not put back — a toolbar cannot be removed and
/// re-added without recreating its window, and the stand-in window is created once per window
/// lifetime (`pin_taskbar::close_pin_taskbar` destroys it on Shell Close). Upgrade: recreate the
/// stand-in on `TaskbarCreated`, the message the tray already re-adds its own icon on
/// (`src/shell/tray/event_loop.rs`).
static PIN_MEDIA_BUTTONS: Mutex<Option<PinMediaButtons>> = Mutex::new(None);

/// `HIMAGELIST` handle (`isize`) the toolbar draws marks from: stored once `ThumbBarAddButtons`
/// accepts it, destroyed by `forget_media_toolbar` (called from `pin_taskbar::close_pin_taskbar`
/// just before `DestroyWindow`). The Shell reads marks from this list for the toolbar's whole life,
/// so it must outlive the window's toolbar.
static PIN_MEDIA_IMAGES: AtomicIsize = AtomicIsize::new(0);

/// The two facts the trio can be told.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
struct PinMediaButtons {
    /// Whether the pin is `Video`/`NativeVideo`/`Audio`; every other kind gets `THBF_HIDDEN` (a
    /// picture, document or card-less kind has no transport; three buttons walking the folder are
    /// not this feature).
    showing: bool,
    /// Whether playback is running: the middle button wears/means Pause.
    playing: bool,
}

/// Push the pin's transport state to the taskbar hover on every preview-loop tick, if the stand-in is
/// visible to take it.
///
/// CONTRACT: no Shell call before `pin_taskbar::showing_taskbar_window()` returns `Some` (a hidden
/// window has no button and cannot take a toolbar); the first successful tick adds the toolbar once;
/// afterwards only a change from `PIN_MEDIA_BUTTONS` calls `ThumbBarUpdateButtons`. `kind`/`playing`
/// come from the same tick facts the chrome is drawn from; `sync_pin_mirror` is the other hover
/// consumer and reads the same `kind`.
pub(super) fn refresh_pin_media_buttons(kind: Option<MediaType>, playing: bool) {
    let Some(hwnd) = pin_taskbar::showing_taskbar_window() else {
        return;
    };

    let wanted = PinMediaButtons {
        showing: matches!(
            kind,
            Some(MediaType::Video) | Some(MediaType::NativeVideo) | Some(MediaType::Audio)
        ),
        playing,
    };

    let Ok(mut pushed) = PIN_MEDIA_BUTTONS.lock() else {
        return;
    };

    match *pushed {
        None => {
            // Safety: hwnd is the stand-in window this thread created (showing_taskbar_window), and
            // the only window a toolbar is ever added to.
            if unsafe { add_media_toolbar(hwnd, wanted) } {
                *pushed = Some(wanted);
            }
        }
        Some(current) if current != wanted => {
            // Safety: same window, toolbar added on an earlier tick.
            if unsafe { push_media_buttons(hwnd, wanted) } {
                *pushed = Some(wanted);
            }
        }
        Some(_) => {}
    }
}

/// The `PinCommand` a button id queues (the same commands the caption asks for); `None` for any id
/// this module did not add. The id arrives in a `WM_COMMAND` from outside, so unknown means ignore,
/// never guess.
pub(super) fn pin_media_button_command(id: u32) -> Option<PinCommand> {
    match id {
        PIN_MEDIA_PREVIOUS => Some(PinCommand::PreviousFile),
        PIN_MEDIA_PLAY_PAUSE => Some(PinCommand::TogglePlayback),
        PIN_MEDIA_NEXT => Some(PinCommand::NextFile),
        _ => None,
    }
}

/// Decode a `WM_COMMAND` wParam: low word = button id, high word = notification (the Shell's own
/// packing, see `pin_taskbar_proc`). Only `THBN_CLICKED` maps to `pin_media_button_command(id)`.
pub(super) fn pin_media_button_click(wparam: WPARAM) -> Option<PinCommand> {
    let id = (wparam.0 & 0xFFFF) as u32;
    let notice = (wparam.0 >> 16) as u32;

    (notice == THBN_CLICKED)
        .then(|| pin_media_button_command(id))
        .flatten()
}

/// The three `THUMBBUTTON`s in draw order; all `THBF_ENABLED` while `state.showing`, else all
/// `THBF_HIDDEN`. The middle button's mark and tooltip follow `state.playing`.
fn media_buttons(state: PinMediaButtons) -> [THUMBBUTTON; 3] {
    let flags = if state.showing {
        THBF_ENABLED
    } else {
        THBF_HIDDEN
    };

    [
        media_button(
            PIN_MEDIA_PREVIOUS,
            PIN_MEDIA_IMAGE_PREVIOUS,
            &crate::lang::tr!("pin.taskbar.previous"),
            flags,
        ),
        media_button(
            PIN_MEDIA_PLAY_PAUSE,
            if state.playing {
                PIN_MEDIA_IMAGE_PAUSE
            } else {
                PIN_MEDIA_IMAGE_PLAY
            },
            &if state.playing {
                crate::lang::tr!("pin.menu.pause")
            } else {
                crate::lang::tr!("pin.menu.play")
            },
            flags,
        ),
        media_button(
            PIN_MEDIA_NEXT,
            PIN_MEDIA_IMAGE_NEXT,
            &crate::lang::tr!("pin.taskbar.next"),
            flags,
        ),
    ]
}

/// One `THUMBBUTTON`: `dwMask` enables bitmap index, tooltip and flags; the mark is the image-list
/// index (`ThumbBarSetImageList` in `add_media_toolbar`), so `hIcon` is unused.
fn media_button(id: u32, image: u32, name: &str, flags: THUMBBUTTONFLAGS) -> THUMBBUTTON {
    THUMBBUTTON {
        dwMask: THB_BITMAP | THB_TOOLTIP | THB_FLAGS,
        iId: id,
        iBitmap: image,
        // Mark comes from the image list set by `ThumbBarSetImageList`; `hIcon` is the alternative
        // and this module has no icon handles to give.
        hIcon: HICON::default(),
        szTip: tooltip(name),
        dwFlags: flags,
    }
}

/// UTF-16 name for `THUMBBUTTON::szTip` (`[u16; 260]`): NUL-terminated, truncated to 259 code units.
/// GOTCHA: never fill the terminator slot — the Shell would read past the field.
fn tooltip(name: &str) -> [u16; 260] {
    let mut field = [0u16; 260];
    let room = field.len() - 1;
    for (slot, unit) in field.iter_mut().zip(name.encode_utf16()).take(room) {
        *slot = unit;
    }
    field
}

/// Add the toolbar once to the stand-in window: image list, the three buttons, then their initial
/// state. `true` iff the Shell accepted the buttons.
///
/// CONTRACT: called only from the `None` arm of `refresh_pin_media_buttons`; a second
/// `ThumbBarAddButtons` on the same window fails.
unsafe fn add_media_toolbar(hwnd: HWND, state: PinMediaButtons) -> bool {
    let Some(list) = taskbar_list() else {
        return false;
    };

    // The list must outlive the toolbar (the stand-in window's life; see `pin_taskbar`). Stored only
    // once `ThumbBarAddButtons` succeeds; every failure path before that destroys it.
    let images = icon_list();
    if images.is_invalid() {
        return false;
    }

    if list.ThumbBarSetImageList(hwnd, images).is_err() {
        // Marks refused: destroy the list here. This path retries every tick while the Shell refuses
        // (e.g. mid-restart), so leaking it would leak per tick.
        let _ = ImageList_Destroy(images);
        return false;
    }

    // Added hidden, then updated to `state`: every live change goes through `ThumbBarUpdateButtons`,
    // and a refused update leaves buttons hidden rather than wrong.
    let hidden = PinMediaButtons {
        showing: false,
        ..state
    };
    if list
        .ThumbBarAddButtons(hwnd, &media_buttons(hidden))
        .is_err()
    {
        let _ = ImageList_Destroy(images);
        return false;
    }

    // Buttons belong to the Shell now and draw from `images`: store the list, then push `state` via
    // `ThumbBarUpdateButtons`. A refused update leaves the buttons hidden (not wrong) and they are
    // never re-added (a toolbar cannot add twice), so the return is true regardless of the update.
    PIN_MEDIA_IMAGES.store(images.0, Ordering::SeqCst);
    push_media_buttons(hwnd, state);
    true
}

/// Reset toolbar state for a destroyed stand-in window (`pin_taskbar::close_pin_taskbar`): clears
/// `PIN_MEDIA_BUTTONS` and destroys the remembered image list, so the next tick adds a fresh toolbar
/// and list for the new window.
///
/// Nothing here for a refused add: `add_media_toolbar` destroys its own list on failure, so only a
/// list the Shell accepted is ever in `PIN_MEDIA_IMAGES`.
pub(super) fn forget_media_toolbar() {
    if let Ok(mut pushed) = PIN_MEDIA_BUTTONS.lock() {
        *pushed = None;
    }

    let images = PIN_MEDIA_IMAGES.swap(0, Ordering::SeqCst);
    if images != 0 {
        // Safety: the list was created by this module and accepted by the Shell for the window
        // being destroyed; the slot was swapped to 0 in the same move, so this is the last reference.
        unsafe {
            let _ = ImageList_Destroy(HIMAGELIST(images));
        }
    }
}

/// Push the three buttons' current state via `ThumbBarUpdateButtons`; `true` iff the Shell took it.
unsafe fn push_media_buttons(hwnd: HWND, state: PinMediaButtons) -> bool {
    let Some(list) = taskbar_list() else {
        return false;
    };

    list.ThumbBarUpdateButtons(hwnd, &media_buttons(state))
        .is_ok()
}

/// The Shell's `ITaskbarList3` singleton, created for one call and dropped at the end of the caller.
///
/// WHY not cached in a static: the COM interface is thread-affine; keeping it would pin an apartment
/// lifetime across modules for a cheap singleton lookup done a few times per pin.
unsafe fn taskbar_list() -> Option<ITaskbarList3> {
    CoCreateInstance(&TaskbarList, None, CLSCTX_INPROC_SERVER).ok()
}

/// Image list with the four marks at `PIN_MEDIA_IMAGE_*` indices, or a null `HIMAGELIST` on any
/// failure.
///
/// CONTRACT: either the full four-mark list or null — a short list would shift indices and put the
/// wrong mark on a button (`PIN_MEDIA_MARKS` is indexed by the button's image number).
/// GOTCHA: on a failure after `ImageList_Create` the partially built list handle is not destroyed
/// here; `add_media_toolbar` sees it invalid and returns false, and the next tick retries — leaking
/// one list per failed retry until marks can be built.
unsafe fn icon_list() -> HIMAGELIST {
    let side = small_icon_side();
    let images = ImageList_Create(side, side, ILC_COLOR32, PIN_MEDIA_MARKS.len() as i32, 0);
    if images.is_invalid() {
        return images;
    }

    let ink = peek_ink(system_uses_light_theme());
    for mark in PIN_MEDIA_MARKS {
        let Some(icon) = icon_bitmap(mark, side, ink) else {
            return HIMAGELIST::default();
        };

        // ImageList_Add copies the bitmap, so the `DibSurface` is dropped at the end of this
        // iteration.
        if ImageList_Add(images, icon.bitmap(), HBITMAP::default()) < 0 {
            return HIMAGELIST::default();
        }
    }

    images
}

/// Paint `mark` into a fresh `side` x `side` `DibSurface` on a zeroed (transparent) buffer; `ink` is
/// the glyph colour, scale `side / PIN_MEDIA_NOMINAL_SIDE`.
///
/// WHY zeroed: `paint_card_control` writes premultiplied BGRA glyph coverage, so the alpha channel
/// is the glyph's shape and the zeroed buffer is the transparent hole behind it.
fn icon_bitmap(mark: pin_chrome::ControlGlyph, side: i32, ink: [u8; 3]) -> Option<DibSurface> {
    let surface = DibSurface::create(side as u32, side as u32)?;

    // Safety: the surface was made by this call and nothing else has a pointer to what is behind
    // it, so clearing the whole of it is writing what this call owns.
    unsafe {
        std::ptr::write_bytes(
            pin_chrome::surface_pixels(&surface),
            0,
            side as usize * side as usize * 4,
        );
    }

    pin_chrome::paint_card_control(
        &surface,
        RECT {
            left: 0,
            top: 0,
            right: side,
            bottom: side,
        },
        mark,
        ink,
        // Scale relative to the 100%-DPI nominal size, so a DPI-doubled box draws a doubled mark.
        side as f32 / PIN_MEDIA_NOMINAL_SIDE as f32,
    );

    Some(surface)
}

/// Icon side in pixels for this machine: `max(GetSystemMetrics(SM_CXSMICON), PIN_MEDIA_NOMINAL_SIDE)`.
///
/// GOTCHA: `SM_CXSMICON` is the system metric, DPI-scaled for the process; a taskbar on a monitor
/// with another scale would want that monitor's DPI/size instead.
/// shortcut: system metric rather than taskbar-monitor DPI; upgrade to per-monitor lookup if marks
/// are ever seen mis-sized on a differently scaled taskbar.
fn small_icon_side() -> i32 {
    // Safety: asks the system for a metric, which is a number rather than a resource.
    unsafe { GetSystemMetrics(SM_CXSMICON).max(PIN_MEDIA_NOMINAL_SIDE) }
}

/// Glyph ink for the hover's background: `PIN_MEDIA_LIGHT_INK` when `light_theme == Some(0)` (Windows
/// light theme off = dark taskbar), else `PIN_MEDIA_DARK_INK` (`Some(1)` light taskbar, unknown/`None`,
/// default light taskbar). The hover is the Shell's, so its background is the taskbar theme, not this
/// app's preview theme (see `system_uses_light_theme`).
fn peek_ink(light_theme: Option<u32>) -> [u8; 3] {
    match light_theme {
        Some(0) => PIN_MEDIA_LIGHT_INK,
        _ => PIN_MEDIA_DARK_INK,
    }
}

/// Ink on a light hover (`DARK_INK`, near-black `[32; 3]`) and on a dark hover (`LIGHT_INK`,
/// near-white `[238; 3]`): not extremes, which would erase antialiasing coverage.
const PIN_MEDIA_DARK_INK: [u8; 3] = [32, 32, 32];
const PIN_MEDIA_LIGHT_INK: [u8; 3] = [238, 238, 238];

/// Reads HKCU `Software\Microsoft\Windows\CurrentVersion\Themes\Personalize\SystemUsesLightTheme`
/// (DWORD: 0 dark, 1 light); `None` when the key/value is missing or shorter than 4 bytes.
///
/// Sampled once when the marks are painted; it only decides the ink. A theme switched at run time
/// keeps the old ink until restart (hard to see, not broken).
/// shortcut: runtime theme changes do not repaint marks. Upgrade: call `ThumbBarSetImageList` again
/// with repainted marks when the value changes.
fn system_uses_light_theme() -> Option<u32> {
    const PERSONALIZE: PCWSTR =
        w!("Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize");
    const LIGHT: PCWSTR = w!("SystemUsesLightTheme");

    // Safety: HKCU key opened KEY_READ for one value query; the handle is closed on every path after
    // the open.
    unsafe {
        let mut hkey = HKEY::default();
        if RegOpenKeyExW(HKEY_CURRENT_USER, PERSONALIZE, 0, KEY_READ, &mut hkey).is_err() {
            return None;
        }

        let mut value: u32 = 0;
        let mut size = std::mem::size_of::<u32>() as u32;
        let read = RegQueryValueExW(
            hkey,
            LIGHT,
            None,
            None,
            Some(std::ptr::from_mut(&mut value).cast()),
            Some(&mut size),
        )
        .is_ok();
        let _ = RegCloseKey(hkey);

        // Reject a value shorter than 4 bytes instead of trusting partially written `value`.
        (read && size >= std::mem::size_of::<u32>() as u32).then_some(value)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// CONTRACT: `PIN_MEDIA_MARKS[i]` is the glyph for `PIN_MEDIA_IMAGE_* == i`; moving a mark without
    /// its index would show the wrong glyph (a mistake clicks do not reveal).
    #[test]
    fn every_mark_sits_at_the_index_its_button_reads_it_by() {
        assert_eq!(
            PIN_MEDIA_MARKS[PIN_MEDIA_IMAGE_PREVIOUS as usize],
            pin_chrome::ControlGlyph::Previous
        );
        assert_eq!(
            PIN_MEDIA_MARKS[PIN_MEDIA_IMAGE_PLAY as usize],
            pin_chrome::ControlGlyph::Play
        );
        assert_eq!(
            PIN_MEDIA_MARKS[PIN_MEDIA_IMAGE_PAUSE as usize],
            pin_chrome::ControlGlyph::Pause
        );
        assert_eq!(
            PIN_MEDIA_MARKS[PIN_MEDIA_IMAGE_NEXT as usize],
            pin_chrome::ControlGlyph::Next
        );
    }

    /// CONTRACT: ids 1/2/3 map to PreviousFile/TogglePlayback/NextFile; any other id maps to `None`.
    #[test]
    fn the_three_buttons_are_the_pins_own_three_commands() {
        assert_eq!(
            pin_media_button_command(PIN_MEDIA_PREVIOUS),
            Some(PinCommand::PreviousFile)
        );
        assert_eq!(
            pin_media_button_command(PIN_MEDIA_PLAY_PAUSE),
            Some(PinCommand::TogglePlayback)
        );
        assert_eq!(
            pin_media_button_command(PIN_MEDIA_NEXT),
            Some(PinCommand::NextFile)
        );

        assert_eq!(pin_media_button_command(0), None);
        assert_eq!(pin_media_button_command(4), None);
        assert_eq!(pin_media_button_command(u32::MAX), None);
    }

    /// CONTRACT: only `id | (THBN_CLICKED << 16)` maps to a command; unknown id or missing notice is
    /// `None`.
    #[test]
    fn a_click_is_read_from_the_id_and_the_notice_together() {
        let clicked = |id: u32| WPARAM((id | (THBN_CLICKED << 16)) as usize);

        assert_eq!(
            pin_media_button_click(clicked(PIN_MEDIA_NEXT)),
            Some(PinCommand::NextFile)
        );
        assert_eq!(
            pin_media_button_click(clicked(PIN_MEDIA_PLAY_PAUSE)),
            Some(PinCommand::TogglePlayback)
        );
        assert_eq!(pin_media_button_click(clicked(9)), None);
        assert_eq!(
            pin_media_button_click(WPARAM(PIN_MEDIA_NEXT as usize)),
            None,
            "an id with no notice is not a click"
        );
    }

    /// CONTRACT: buttons in id/bitmap order; `playing` selects the Pause mark; `showing == false` sets
    /// all `THBF_HIDDEN` but keeps the `playing` mark; every tooltip is non-empty and NUL-terminated.
    #[test]
    fn the_middle_button_says_what_a_press_would_do_and_the_others_say_what_they_are() {
        let held = media_buttons(PinMediaButtons {
            showing: true,
            playing: false,
        });

        assert_eq!(held[0].iId, PIN_MEDIA_PREVIOUS);
        assert_eq!(held[0].iBitmap, PIN_MEDIA_IMAGE_PREVIOUS);
        assert_eq!(held[1].iId, PIN_MEDIA_PLAY_PAUSE);
        assert_eq!(
            held[1].iBitmap, PIN_MEDIA_IMAGE_PLAY,
            "a pin that is not playing wears the mark that begins it"
        );
        assert_eq!(held[2].iId, PIN_MEDIA_NEXT);
        assert_eq!(held[2].iBitmap, PIN_MEDIA_IMAGE_NEXT);

        for button in held {
            assert_eq!(button.dwFlags, THBF_ENABLED);
            assert!(
                button.szTip.iter().any(|unit| *unit != 0),
                "every button says what it is"
            );
            assert!(button.szTip.contains(&0), "and what it says is terminated");
        }

        let going = media_buttons(PinMediaButtons {
            showing: true,
            playing: true,
        });
        assert_eq!(going[1].iBitmap, PIN_MEDIA_IMAGE_PAUSE);

        // Nothing is offered by a pin that is not a medium, and the marks are the same ones behind
        // the flag: what the buttons wear and whether they are up are two questions.
        let offers_nothing = media_buttons(PinMediaButtons {
            showing: false,
            playing: true,
        });
        for button in offers_nothing {
            assert_eq!(button.dwFlags, THBF_HIDDEN);
        }
        assert_eq!(offers_nothing[1].iBitmap, PIN_MEDIA_IMAGE_PAUSE);
    }

    /// CONTRACT: `peek_ink(Some(0))` = light ink; `Some(1)`/`None` = dark ink (default light taskbar);
    /// the two inks differ by > 150 in the first channel.
    #[test]
    fn the_marks_are_drawn_against_the_theme_the_hover_is_drawn_in() {
        assert_eq!(
            peek_ink(Some(0)),
            PIN_MEDIA_LIGHT_INK,
            "a taskbar drawn dark is a light mark's background"
        );
        assert_eq!(peek_ink(Some(1)), PIN_MEDIA_DARK_INK);
        assert_eq!(
            peek_ink(None),
            PIN_MEDIA_DARK_INK,
            "a machine with no answer is given the theme Windows is in by default"
        );

        assert!(
            PIN_MEDIA_LIGHT_INK[0] > PIN_MEDIA_DARK_INK[0] + 150,
            "and the two are opposite enough for one of them to be read on the other's background"
        );
    }

    /// CONTRACT: `tooltip` writes the name and terminates; a 400-char name truncates into 260 units
    /// with index 259 == 0.
    #[test]
    fn a_name_fills_its_field_and_stops_at_the_end_of_it() {
        let named = tooltip("Play");
        assert_eq!(named[0], 'P' as u16);
        assert_eq!(named[3], 'y' as u16);
        assert_eq!(named[4], 0, "and it ends where the name does");

        let long = tooltip(&"n".repeat(400));
        assert_eq!(long.len(), 260);
        assert_eq!(
            long[259], 0,
            "the field is terminated rather than overflowed"
        );
    }
}
