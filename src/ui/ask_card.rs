//! Modal question card drawn over the owner's client area instead of the platform message box.
//! Caller: the editor's delete confirmation (`src/ui/custom_preview_settings.rs::delete_selected`).
//!
//! Window model: one `WS_POPUP` window (`WS_EX_LAYERED | WS_EX_TOOLWINDOW`) covering the owner's
//! client rect exactly, owned by `owner` (stands above it, destroyed with it), shown
//! `SW_SHOWNORMAL` so it takes keyboard and foreground (`WS_EX_NOACTIVATE` would receive neither).
//! `ask` disables `owner` (`EnableWindow(owner, false)`) for the length of the question and
//! restores it after the loop, so presses behind the card hit nothing.
//!
//! Theme: `Palette::of(theme_now())` — the same palette the editor draws itself from
//! (`src/ui/custom_preview_settings.rs::Palette`): One Dark Pro, Atom One Light, or a custom
//! `.tmTheme`.
//!
//! Painting: the platform draws nothing, dims nothing, fades nothing and beeps nothing. `compose`
//! renders scrim + card into a premultiplied-BGRA `Canvas` (shadow and rounded corners live in the
//! alpha byte GDI never writes) and `present` hands the whole surface to `UpdateLayeredWindow` in
//! one call. Text is the only GDI-drawn shape: drawn white-on-black into a scratch DIB, read back
//! as coverage (`Canvas::text`) and blended in palette ink. `text_font` uses
//! `ANTIALIASED_QUALITY` (grayscale: one alpha per pixel; ClearType's three subpixel coverages are
//! not a mask); heading is `FW_SEMIBOLD` 16, body/button `FW_NORMAL` 13.
//!
//! Shapes: every border is a fill inside a fill (never a stroked band, which thins below a pixel on
//! small arcs); edges are 4-sample SDF (`covered`).
//!
//! Answers: `Decision::Negative` (`dialog.cancel`) is the initial `focused` button, matching
//! `MB_DEFBUTTON2` in `src/app/dialogs.rs`. `Enter`/`Space` answer `focused`; `Escape`, `Alt+F4`,
//! `WM_CLOSE`, and `WM_ACTIVATE(WA_INACTIVE)` when foreground is another window (non-null, not the
//! card, not `owner`) answer `Negative`; foreground `owner` re-raises the card instead. `Tab`
//! toggles focus, `Left`/`Right` set it. Ring = keyboard focus, gradient fill = pointer state.
//! First answer wins (`Card::answered`).

use std::cell::Cell;
use std::ffi::c_void;
use std::ptr;
use std::sync::Once;

use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{COLORREF, HWND, LPARAM, LRESULT, POINT, RECT, SIZE, WPARAM};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, ClientToScreen, CreateCompatibleDC, CreateDIBSection, CreateFontW, DeleteDC,
    DeleteObject, DrawTextW, EndPaint, GetDC, GetStockObject, InvalidateRect, ReleaseDC,
    SelectObject, SetBkMode, SetTextColor, AC_SRC_ALPHA, AC_SRC_OVER, ANTIALIASED_QUALITY,
    BITMAPINFO, BITMAPINFOHEADER, BI_RGB, BLENDFUNCTION, CLIP_DEFAULT_PRECIS, DEFAULT_CHARSET,
    DEFAULT_PITCH, DIB_RGB_COLORS, DRAW_TEXT_FORMAT, DT_CALCRECT, DT_CENTER, DT_LEFT, DT_NOPREFIX,
    DT_SINGLELINE, DT_VCENTER, DT_WORDBREAK, FW_NORMAL, FW_SEMIBOLD, HBRUSH, HDC, HFONT, HGDIOBJ,
    NULL_BRUSH, OUT_DEFAULT_PRECIS, PAINTSTRUCT, TRANSPARENT,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::HiDpi::GetDpiForWindow;
use windows::Win32::UI::Input::KeyboardAndMouse::{
    EnableWindow, GetKeyState, ReleaseCapture, SetCapture, SetFocus, TrackMouseEvent, TME_LEAVE,
    TRACKMOUSEEVENT, VK_ESCAPE, VK_F4, VK_LEFT, VK_MENU, VK_RETURN, VK_RIGHT, VK_SHIFT, VK_SPACE,
    VK_TAB,
};
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, DispatchMessageW, GetClientRect,
    GetForegroundWindow, GetMessageW, GetWindowLongPtrW, IsWindow, LoadCursorW, PostQuitMessage,
    RegisterClassExW, SetCursor, SetForegroundWindow, SetWindowLongPtrW, SetWindowPos, ShowWindow,
    TranslateMessage, UpdateLayeredWindow, GWLP_USERDATA, HWND_TOP, IDC_ARROW, IDC_HAND, MSG,
    SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE, SW_SHOWNORMAL, ULW_ALPHA, WA_ACTIVE, WA_CLICKACTIVE,
    WA_INACTIVE, WM_ACTIVATE, WM_CAPTURECHANGED, WM_CHAR, WM_CLOSE, WM_DESTROY, WM_ERASEBKGND,
    WM_KEYDOWN, WM_KILLFOCUS, WM_LBUTTONDOWN, WM_LBUTTONUP, WM_MOUSEMOVE, WM_NCDESTROY, WM_PAINT,
    WM_SETCURSOR, WM_SETFOCUS, WM_SYSCHAR, WM_SYSKEYDOWN, WNDCLASSEXW, WNDCLASS_STYLES,
    WS_EX_LAYERED, WS_EX_TOOLWINDOW, WS_POPUP,
};

use super::custom_preview_settings::{mix, pt_in_rect, rgb, scale, theme_now, Palette};

/// Window class name registered once per process (`CLASS_REGISTERED` in `create`).
const CLASS_NAME: PCWSTR = w!("RustHoverPreviewAskCard");

/// `WM_MOUSELEAVE` (0x02A3), absent from `windows::Win32::UI::WindowsAndMessaging` 0.58: sent by
/// `TrackMouseEvent(TME_LEAVE)` when the pointer leaves the card; clears `Card::hovered`.
const WM_MOUSELEAVE: u32 = 0x02A3;

/// Scrim opacity over `Palette::page`. UNIT: 0..=1 alpha (`Canvas::blend`); the owner shows through
/// dimmed behind the card.
const SCRIM_SHARE: f32 = 0.56;

/// Card geometry in logical px at 96 dpi (scaled via `scale`/`s`): preferred max width, corner
/// radius, shadow spread (`Canvas::shadow` alpha 0.40 dark / 0.16 light in `compose`).
const CARD_WIDTH_LOGICAL: i32 = 420;
const CARD_RADIUS_LOGICAL: i32 = 14;
const CARD_SHADOW_LOGICAL: i32 = 22;

/// Approximate `DWMWCP_ROUND` corner radius (logical px) of the editor window
/// (`src/ui/custom_preview_settings.rs::apply_dwm_chrome` sets `DWMWA_WINDOW_CORNER_PREFERENCE`):
/// `compose` rounds the scrim corners to it so no square corner paints outside the rounded owner.
const CARD_CORNER_LOGICAL: i32 = 8;

/// Logical px text sizes at 96 dpi passed to `text_font`: heading 16 `FW_SEMIBOLD`, body 13
/// `FW_NORMAL`. Editor fonts (`src/ui/custom_preview_settings.rs::build`): 14 normal, 14 semibold,
/// 10 small.
const HEADING_LOGICAL: i32 = 16;
const BODY_LOGICAL: i32 = 13;
/// Button word size 13 `FW_NORMAL` (= `BODY_LOGICAL`).
/// WHY: 14 px hinted to a two-pixel stem and read heavier than the 13 px body beside it; weight
/// and `ANTIALIASED_QUALITY` are pinned by `a_buttons_word_is_an_unbolded_run_read_back_as_one_coverage`.
const BUTTON_LOGICAL: i32 = 13;

static CLASS_REGISTERED: Once = Once::new();

/// Card `HWND` most recently created in this process (`create` stores it), polled by
/// `wait_for_the_card` on a helper thread: `ask` blocks until the card is answered, so tests send
/// keys/clicks from another thread (`the_card_is_answered_by_a_key_or_by_a_click`).
#[cfg(test)]
static LAST_CARD: std::sync::atomic::AtomicIsize = std::sync::atomic::AtomicIsize::new(0);

thread_local! {
    /// Answer of this thread's card: reset to `None` at the top of `ask`, set by `answer` to
    /// `Some(decision == Decision::Affirmative)`, taken at the end of `ask`.
    ///
    /// WHY: read after the card's message loop exits rather than from the window — `answer`
    /// destroys the window (`WM_NCDESTROY` frees `Card`), so the HWND state is gone by then.
    static ANSWER: Cell<Option<bool>> = const { Cell::new(None) };
}

/// What one of the card's two buttons answers.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Decision {
    /// Goes ahead: `ask` returns `Some(true)`; label is `Question::affirmative` (`Delete` for the
    /// editor's delete).
    Affirmative,
    /// Changes nothing: `ask` returns `Some(false)`; label is `lang::tr!("dialog.cancel")`.
    Negative,
}

/// A question: `title` heading, `message` body, and the `affirmative` button's label (`Negative`
/// uses `lang::tr!("dialog.cancel")` in `Card::label`).
pub(super) struct Question {
    title: String,
    message: String,
    affirmative: String,
}

impl Question {
    pub(super) fn new(title: &str, message: &str, affirmative: &str) -> Self {
        Self {
            title: title.to_string(),
            message: message.to_string(),
            affirmative: affirmative.to_string(),
        }
    }
}

/// Whether this thread's card is up (`ASKING`); checked by
/// `src/ui/custom_preview_settings.rs::delete_selected` to refuse a second prompt while one is up.
pub(super) fn is_asking() -> bool {
    ASKING.with(|asking| asking.get())
}

thread_local! {
    /// True from just after `create` until `ask` finishes its loop and calls `dialogs::end`.
    static ASKING: Cell<bool> = const { Cell::new(false) };
}

/// Ask `question` over `owner`; blocks in a local message loop until the card is answered.
///
/// CONTRACT: `Some(true)` = affirmative (`Question::affirmative`), `Some(false)` = negative
/// (`dialog.cancel`), `None` = `create` failed (no card, nothing asked). The window is already
/// destroyed when this returns; the result is taken from `ANSWER` here, so the caller reads it from
/// the return value, not from a message posted by the card. Caller: `delete_selected` in
/// `src/ui/custom_preview_settings.rs`.
///
/// SIDE EFFECTS: pairs `begin`/`end` in `src/app/dialogs.rs` (tray context-menu gate), disables
/// `owner` during the loop then re-enables and re-foregrounds it, toggles `ASKING`.
pub(super) fn ask(owner: HWND, question: &Question) -> Option<bool> {
    ANSWER.with(|answer| answer.set(None));

    let hwnd = unsafe { create(owner, question) }?;

    ASKING.with(|asking| asking.set(true));
    // Tray context-menu gate for an app dialog (`src/app/dialogs.rs::{begin,end,is_confirming}`;
    // `src/shell/tray/event_loop.rs` checks `is_confirming` on tray clicks). The flag is a single
    // `AtomicBool` with no refcount; `is_asking` prevents nesting.
    crate::app::dialogs::begin();

    unsafe {
        let _ = EnableWindow(owner, false);
        let _ = SetForegroundWindow(hwnd);
        let _ = SetFocus(hwnd);
    }

    let mut message = MSG::default();
    while unsafe { GetMessageW(&mut message, HWND::default(), 0, 0) }.as_bool() {
        unsafe {
            let _ = TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    unsafe {
        let _ = EnableWindow(owner, true);
        let _ = SetForegroundWindow(owner);
    }

    // The card's loop swallowed a `WM_QUIT` posted for the editor (its window went away while the
    // question was up), so re-post it when `owner` is gone; otherwise the editor's loop
    // (`src/ui/custom_preview_settings.rs::run`'s `GetMessageW` loop) resumes with no window left to
    // answer and waits forever.
    if !unsafe { IsWindow(owner) }.as_bool() {
        unsafe { PostQuitMessage(0) };
    }

    crate::app::dialogs::end();
    ASKING.with(|asking| asking.set(false));

    ANSWER.with(|answer| answer.take())
}

/// Card state owned by its window: `create` stores `Box<Card>` in `GWLP_USERDATA`, `card_of`
/// borrows it, `WM_NCDESTROY` frees the box. Lives only as long as the card window is up.
struct Card {
    hwnd: HWND,
    /// Owner window (`ask`'s `owner`, also the Win32 owner): foreground returning to it while the
    /// card is active re-raises the card instead of answering (`WM_ACTIVATE`).
    owner: HWND,
    question: Question,
    palette: Palette,
    dpi: i32,
    /// Screen `RECT` of the scrim = owner's client area mapped by `ClientToScreen` (`create`);
    /// used for window creation and `UpdateLayeredWindow` dst.
    frame: RECT,
    /// Scrim size in px; coordinate space of every box in `Card`/`Layout`.
    width: i32,
    height: i32,
    /// Card box in window px (f32); `heading`/`message`/`badge`/`buttons` below are the integer
    /// `RECT`s laid out with it. Measured once by `layout` in `create`: no `WM_SIZE` handling, the
    /// card cannot be resized while up.
    body: Rect,
    heading: RECT,
    message: RECT,
    badge: [i32; 3],
    /// Buttons left-to-right as `[Negative, Affirmative]` (picture order: safe button left of the
    /// destructive one). `Card::button_at` uses `pt_in_rect` (left/top inclusive, right/bottom
    /// exclusive) on these client-area `RECT`s.
    buttons: [(RECT, Decision); 2],
    /// Pointer hover target, mouse-down target (captured until `WM_LBUTTONUP`/`WM_CAPTURECHANGED`),
    /// keyboard-focused button (`create` starts it on `Decision::Negative`).
    hovered: Option<Decision>,
    pressed: Option<Decision>,
    focused: Decision,
    /// True between first `WM_MOUSEMOVE` and `WM_MOUSELEAVE`: whether `TrackMouseEvent(TME_LEAVE)`
    /// is armed for this hover.
    tracking: bool,
    /// True once the card received `WA_ACTIVE`/`WA_CLICKACTIVE`: `WA_INACTIVE` before that is not
    /// the user leaving the question (`ask` shows, then focuses/raises the card).
    activated: bool,
    /// Set by `answer` before `DestroyWindow`. INVARIANT: first answer wins — destroying a window
    /// deactivates it, so the following `WM_ACTIVATE(WA_INACTIVE)` would otherwise answer `Negative`
    /// a second time and overwrite an `Affirmative`.
    answered: bool,
    fonts: Fonts,
}

impl Card {
    /// Button whose `RECT` holds client point `(x, y)` (`pt_in_rect` semantics), `None` if neither.
    fn button_at(&self, x: i32, y: i32) -> Option<Decision> {
        self.buttons
            .iter()
            .find(|(rect, _)| pt_in_rect(*rect, x, y))
            .map(|(_, decision)| *decision)
    }

    /// Button label: `Question::affirmative` for `Affirmative`, `lang::tr!("dialog.cancel")` for
    /// `Negative`.
    fn label(&self, decision: Decision) -> String {
        match decision {
            Decision::Affirmative => self.question.affirmative.clone(),
            Decision::Negative => crate::lang::tr!("dialog.cancel"),
        }
    }
}

/// The three text runs' fonts; `Drop` calls `DeleteObject` on each non-null handle.
struct Fonts {
    heading: HFONT,
    body: HFONT,
    button: HFONT,
}

impl Fonts {
    fn make(dpi: i32) -> Self {
        Self {
            heading: text_font(dpi, HEADING_LOGICAL, FW_SEMIBOLD.0 as i32),
            body: text_font(dpi, BODY_LOGICAL, FW_NORMAL.0 as i32),
            button: text_font(dpi, BUTTON_LOGICAL, FW_NORMAL.0 as i32),
        }
    }
}

/// Font for a text mask (`Canvas::text`): `ANTIALIASED_QUALITY` gives grayscale anti-aliasing,
/// one coverage per pixel, so the max of R/G/B read back from the scratch DIB is glyph coverage.
///
/// WHY: ClearType writes three subpixel channel coverages (e.g. `CLEARTYPE_QUALITY` in
/// `src/text/text_paint.rs`), and max-channel read-back makes such a run heavier/blobbier than the
/// same run drawn with one coverage. UNIT: `size` in logical px at 96 dpi, scaled with
/// `scale(size, dpi)`; `weight` is `FW_NORMAL`/`FW_SEMIBOLD` `.0 as i32`; face is
/// `crate::lang::ui_face()`.
fn text_font(dpi: i32, size: i32, weight: i32) -> HFONT {
    let face = wide(crate::lang::ui_face());
    unsafe {
        CreateFontW(
            -scale(size, dpi),
            0,
            0,
            0,
            weight,
            0,
            0,
            0,
            DEFAULT_CHARSET.0 as u32,
            OUT_DEFAULT_PRECIS.0 as u32,
            CLIP_DEFAULT_PRECIS.0 as u32,
            ANTIALIASED_QUALITY.0 as u32,
            DEFAULT_PITCH.0 as u32,
            PCWSTR(face.as_ptr()),
        )
    }
}

impl Drop for Fonts {
    fn drop(&mut self) {
        for font in [self.heading, self.body, self.button] {
            if !font.0.is_null() {
                unsafe {
                    let _ = DeleteObject(HGDIOBJ(font.0));
                }
            }
        }
    }
}

/// UTF-16 code units with a trailing NUL for Win32 `PCWSTR` calls.
fn wide(text: &str) -> Vec<u16> {
    text.encode_utf16().chain(std::iter::once(0)).collect()
}

/// Borrow the `Card` stored in `GWLP_USERDATA` (`create` stores `Box::into_raw`; `WM_NCDESTROY`
/// frees the box and clears the slot).
///
/// SAFETY: returns `Option<&'static mut Card>` with an unbounded lifetime; valid only while `hwnd`
/// is alive and no other borrow of the same `Card` exists. Callers must not use the reference
/// after `answer`, which destroys the window and frees the box via `WM_NCDESTROY`.
fn card_of(hwnd: HWND) -> Option<&'static mut Card> {
    let raw = unsafe { GetWindowLongPtrW(hwnd, GWLP_USERDATA) } as *mut Card;
    unsafe { raw.as_mut() }
}

/// Make the card's window over `owner` and return its `HWND`; `None` if `CreateWindowExW` fails.
///
/// ORDER: register `CLASS_NAME` once (`CLASS_REGISTERED`), read DPI (`max(96)`), palette
/// (`Palette::of(theme_now())`) and fonts; map the owner's client rect to screen (`frame`); run
/// `layout`; create `WS_POPUP` (`WS_EX_LAYERED | WS_EX_TOOLWINDOW`) owned by `owner` at `frame`;
/// store boxed `Card` in `GWLP_USERDATA` (and `LAST_CARD` under `cfg(test)`);
/// `ShowWindow(SW_SHOWNORMAL)`; raise `HWND_TOP` with `SWP_NOACTIVATE`; `paint_card` once
/// immediately (later repaints come from `WM_PAINT`).
unsafe fn create(owner: HWND, question: &Question) -> Option<HWND> {
    CLASS_REGISTERED.call_once(|| {
        let Ok(hinstance) = (unsafe { GetModuleHandleW(None) }) else {
            return;
        };
        let class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            style: WNDCLASS_STYLES(0),
            lpfnWndProc: Some(card_proc),
            hInstance: hinstance.into(),
            hCursor: unsafe { LoadCursorW(None, IDC_ARROW) }.unwrap_or_default(),
            hbrBackground: HBRUSH(unsafe { GetStockObject(NULL_BRUSH) }.0),
            lpszClassName: CLASS_NAME,
            ..Default::default()
        };
        unsafe { RegisterClassExW(&class) };
    });

    let dpi = (unsafe { GetDpiForWindow(owner) } as i32).max(96);
    let palette = Palette::of(theme_now());
    let fonts = Fonts::make(dpi);

    // Scrim = owner's client area (not its window frame): a question about the window's contents,
    // and a frame-wide scrim would reach past the window it belongs to.
    let mut client = RECT::default();
    let _ = unsafe { GetClientRect(owner, &mut client) };
    let width = (client.right - client.left).max(1);
    let height = (client.bottom - client.top).max(1);
    let mut origin = POINT { x: 0, y: 0 };
    let _ = unsafe { ClientToScreen(owner, &mut origin) };
    let frame = RECT {
        left: origin.x,
        top: origin.y,
        right: origin.x + width,
        bottom: origin.y + height,
    };

    let layout = layout(question, &fonts, dpi, width, height);

    let hwnd = unsafe {
        CreateWindowExW(
            WS_EX_LAYERED | WS_EX_TOOLWINDOW,
            CLASS_NAME,
            w!("Rust Hover Preview"),
            WS_POPUP,
            frame.left,
            frame.top,
            width,
            height,
            owner,
            None,
            None,
            None,
        )
    }
    .ok()?;

    let card = Box::new(Card {
        hwnd,
        owner,
        question: Question::new(&question.title, &question.message, &question.affirmative),
        palette,
        dpi,
        frame,
        width,
        height,
        body: layout.body,
        heading: layout.heading,
        message: layout.message,
        badge: layout.badge,
        buttons: layout.buttons,
        hovered: None,
        pressed: None,
        // Safe answer is the initial keyboard focus (mirrors `MB_DEFBUTTON2` in `src/app/dialogs.rs`).
        focused: Decision::Negative,
        tracking: false,
        activated: false,
        answered: false,
        fonts,
    });
    unsafe { SetWindowLongPtrW(hwnd, GWLP_USERDATA, Box::into_raw(card) as isize) };
    #[cfg(test)]
    LAST_CARD.store(hwnd.0 as isize, std::sync::atomic::Ordering::SeqCst);

    unsafe {
        let _ = ShowWindow(hwnd, SW_SHOWNORMAL);
        let _ = SetWindowPos(
            hwnd,
            HWND_TOP,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
        if let Some(card) = card_of(hwnd) {
            paint_card(card);
        }
    }

    Some(hwnd)
}

/// Card geometry in window px as `f32` (the SDF fills need floats); `Layout`'s integer `RECT`s are
/// the text/button boxes. `pixels` (test) rounds to `RECT` for `pt_in_rect`.
#[derive(Clone, Copy, Debug, PartialEq)]
struct Rect {
    left: f32,
    top: f32,
    right: f32,
    bottom: f32,
}

impl Rect {
    fn around(left: i32, top: i32, right: i32, bottom: i32) -> Self {
        Self {
            left: left as f32,
            top: top as f32,
            right: right as f32,
            bottom: bottom as f32,
        }
    }

    fn width(self) -> f32 {
        (self.right - self.left).max(0.0)
    }

    fn height(self) -> f32 {
        (self.bottom - self.top).max(0.0)
    }

    /// Same box inset by `by` on every edge, clamped so it never inverts.
    fn inset(self, by: f32) -> Self {
        Self {
            left: self.left + by,
            top: self.top + by,
            right: (self.right - by).max(self.left + by),
            bottom: (self.bottom - by).max(self.top + by),
        }
    }

    /// `RECT` rounded from this box, for `pt_in_rect` in layout tests.
    #[cfg(test)]
    fn pixels(self) -> RECT {
        RECT {
            left: self.left.round() as i32,
            top: self.top.round() as i32,
            right: self.right.round() as i32,
            bottom: self.bottom.round() as i32,
        }
    }
}

/// Output of `layout`: card body (`Rect`, f32), heading/message `RECT`s, badge `[cx, cy, r]` in
/// px, and buttons left-to-right `[(RECT, Decision); 2]` = `[Negative, Affirmative]`.
struct Layout {
    body: Rect,
    heading: RECT,
    message: RECT,
    badge: [i32; 3],
    buttons: [(RECT, Decision); 2],
}

/// Measure and place the card centred on the `frame_w` x `frame_h` px scrim; uses
/// `GetDC(HWND::default())` (released before return) with `measure`/`wrap_run`.
///
/// Width: `card_w = min(scale(420), max(frame_w - scale(56), scale(240)), frame_w.max(1)).max(1)`.
/// Height: `pad + 2*badge_r + gap + heading_h + gap + message_h + 1.5*gap + button_h + pad`,
///   clamped to `max(frame_h - scale(40), scale(120))` and `frame_h.max(1)`, min 1.
/// UNIT: logical px scaled via `scale(value, dpi)`: pad 22, gap 14, badge_r `scale(15).max(10)`,
/// button_h 32, button_gap 10, button_pad 40, button_min 96; button width =
/// `max(measured_w + button_pad, button_min)`.
/// Placement: body centred with `.round()`; badge top-left at `body.left/top + pad + badge_r`;
/// heading below badge; message `heading.bottom + gap .. buttons_top - 1.5*gap`; primary
/// `Affirmative` right-aligned at `body.right - pad`, `Negative` immediately left by `button_gap`.
fn layout(question: &Question, fonts: &Fonts, dpi: i32, frame_w: i32, frame_h: i32) -> Layout {
    let screen = unsafe { GetDC(HWND::default()) };
    let pad = scale(22, dpi) as f32;
    let gap = scale(14, dpi) as f32;
    let badge_r = scale(15, dpi).max(10) as f32;
    let button_h = scale(32, dpi) as f32;
    let button_gap = scale(10, dpi) as f32;
    let button_pad = scale(40, dpi) as f32;
    let button_min = scale(96, dpi) as f32;

    let card_w = (scale(CARD_WIDTH_LOGICAL, dpi) as f32)
        .min((frame_w as f32 - scale(56, dpi) as f32).max(scale(240, dpi) as f32))
        .min(frame_w.max(1) as f32)
        .max(1.0);
    let text_w = (card_w - pad * 2.0).max(1.0) as i32;

    let (_, heading_h) = measure(
        screen,
        fonts.heading,
        &question.title,
        text_w,
        DT_SINGLELINE,
    );
    let message_run = wrap_run(screen, fonts.body, &question.message, text_w);
    let (_, message_h) = measure(screen, fonts.body, &message_run, text_w, DT_WORDBREAK);
    let (affirmative_w, _) = measure(
        screen,
        fonts.button,
        &question.affirmative,
        scale(2000, dpi),
        DT_SINGLELINE,
    );
    let cancel = crate::lang::tr!("dialog.cancel");
    let (negative_w, _) = measure(
        screen,
        fonts.button,
        &cancel,
        scale(2000, dpi),
        DT_SINGLELINE,
    );
    let affirmative_w = (affirmative_w as f32 + button_pad).max(button_min);
    let negative_w = (negative_w as f32 + button_pad).max(button_min);
    let _ = unsafe { ReleaseDC(HWND::default(), screen) };

    // Badge is a disc on the card's first row (top-left, inside pad); heading gets its own line
    // below the disc.
    let head_h = heading_h as f32;
    let card_h =
        (pad + badge_r * 2.0 + gap + head_h + gap + message_h as f32 + gap * 1.5 + button_h + pad)
            .min((frame_h as f32 - scale(40, dpi) as f32).max(scale(120, dpi) as f32))
            .min(frame_h.max(1) as f32)
            .max(1.0);

    let left = ((frame_w as f32 - card_w) * 0.5).round();
    let top = ((frame_h as f32 - card_h) * 0.5).round();
    let body = Rect {
        left,
        top,
        right: left + card_w,
        bottom: top + card_h,
    };

    let badge = [
        (body.left + pad + badge_r).round() as i32,
        (body.top + pad + badge_r).round() as i32,
        badge_r.round() as i32,
    ];
    let heading_top = (body.top + pad + badge_r * 2.0 + gap).round() as i32;
    let heading = RECT {
        left: (body.left + pad).round() as i32,
        top: heading_top,
        right: (body.right - pad).round() as i32,
        bottom: heading_top + heading_h,
    };

    let message_top = (heading.bottom as f32 + gap).round() as i32;
    let buttons_top = ((body.bottom - pad - button_h).round() as i32).max(message_top);
    let message = RECT {
        left: heading.left,
        top: message_top,
        right: heading.right,
        bottom: ((buttons_top as f32 - gap * 1.5).round() as i32).max(message_top),
    };

    let primary = RECT {
        left: (body.right - pad - affirmative_w).round() as i32,
        top: buttons_top,
        right: (body.right - pad).round() as i32,
        bottom: (buttons_top as f32 + button_h).round() as i32,
    };
    let secondary = RECT {
        left: (primary.left as f32 - button_gap - negative_w).round() as i32,
        top: buttons_top,
        right: (primary.left as f32 - button_gap).round() as i32,
        bottom: primary.bottom,
    };

    Layout {
        body,
        heading,
        message,
        badge,
        buttons: [
            (secondary, Decision::Negative),
            (primary, Decision::Affirmative),
        ],
    }
}

/// Break the question's message to `width` px for drawing (`DT_WORDBREAK` on the result), one
/// `\n`-separated paragraph at a time.
///
/// GOTCHA: `DT_WORDBREAK` breaks only at spaces, so a program path (one unbroken word) runs off
/// the card and clips; this wraps word-by-word where a candidate fits and breaks an over-wide word
/// inside itself via `break_at`.
/// CONTRACT: `\n` is only inserted at breaks (empty paragraphs survive: `One\n\nTwo` stays); runs
/// of spaces collapse to one; all non-space characters are preserved in order.
fn wrap_run(dc: HDC, font: HFONT, run: &str, width: i32) -> String {
    let width = width.max(1);
    let mut out = String::with_capacity(run.len() + run.len() / 4);
    for (index, paragraph) in run.split('\n').enumerate() {
        if index > 0 {
            out.push('\n');
        }
        let mut line = String::new();
        for word in paragraph.split(' ').filter(|word| !word.is_empty()) {
            let candidate = if line.is_empty() {
                word.to_string()
            } else {
                format!("{line} {word}")
            };
            if fits(dc, font, &candidate, width) {
                line = candidate;
                continue;
            }
            if !line.is_empty() {
                out.push_str(&line);
                out.push('\n');
                line.clear();
            }
            // Word on a line of its own is still too wide: break inside it via `break_at`.
            let mut rest = word;
            while !fits(dc, font, rest, width) {
                let cut = break_at(dc, font, rest, width);
                out.push_str(&rest[..cut]);
                out.push('\n');
                rest = &rest[cut..];
                if rest.is_empty() {
                    break;
                }
            }
            line = rest.to_string();
        }
        out.push_str(&line);
    }
    out
}

/// Whether `run` measures no wider than `width` px at `font`; measured in a `max(2000, width)`-px
/// single-line box so `DT_CALCRECT` never wraps.
fn fits(dc: HDC, font: HFONT, run: &str, width: i32) -> bool {
    measure(dc, font, run, scale(2000, 96).max(width), DT_SINGLELINE).0 <= width
}

/// Byte index where a word wider than `width` px is cut: the last fitting separator (`\`, `/`,
/// `-`, `.`, `_`) when the fitting prefix contains one, else the longest fitting prefix; a word
/// that already fits returns its full length. Never splits a UTF-8 character (falls back to the
/// first character when not even one fits, so `wrap_run` always makes progress).
///
/// GOTCHA: every character, the last included, must satisfy `fits`; a word that overflows only at
/// its last char returns the prefix before it, not `word.len()`, so `wrap_run` never emits an
/// overflowing line. Separator preference picks the last separator inside the fitting prefix, so a
/// leading separator can produce a one-char cut.
fn break_at(dc: HDC, font: HFONT, word: &str, width: i32) -> usize {
    let mut fitting = 0;
    let mut after_a_separator = 0;
    for (index, unit) in word.char_indices() {
        let next = index + unit.len_utf8();
        if !fits(dc, font, &word[..next], width) {
            break;
        }
        fitting = next;
        if matches!(unit, '\\' | '/' | '-' | '.' | '_') {
            after_a_separator = next;
        }
    }
    if fitting == word.len() {
        return fitting;
    }
    if after_a_separator > 0 {
        after_a_separator
    } else if fitting > 0 {
        fitting
    } else {
        word.chars().next().map_or(0, |unit| unit.len_utf8())
    }
}

/// `(width, height)` of `run` drawn at `font` in a `width`-px box, from `DrawTextW` +
/// `DT_CALCRECT` (not an estimate; restores the previous selected object). Returns `(0, 0)` for
/// empty `run`, null `dc` or `width <= 0`; `flags` is OR'ed with `DT_CALCRECT`.
fn measure(dc: HDC, font: HFONT, run: &str, width: i32, flags: DRAW_TEXT_FORMAT) -> (i32, i32) {
    if run.is_empty() || dc.0.is_null() || width <= 0 {
        return (0, 0);
    }

    let mut text: Vec<u16> = run.encode_utf16().collect();
    let mut rect = RECT {
        left: 0,
        top: 0,
        right: width,
        bottom: 0,
    };
    unsafe {
        let old = SelectObject(dc, HGDIOBJ(font.0));
        DrawTextW(dc, &mut text, &mut rect, flags | DT_CALCRECT);
        let _ = SelectObject(dc, old);
    }
    (rect.right - rect.left, rect.bottom - rect.top)
}

/// Destructive (`Affirmative`) button colours: `(top, bottom, border, ink)`.
///
/// Uses `p.danger` rather than `p.accent` so delete reads as destructive. Ink is
/// `p.danger_on_fill`; both themes keep it >= 4.5:1 on both gradient stops in idle/hovered/
/// pressed (`the_card_and_both_of_its_buttons_read_in_both_themes`). `(top, bottom)` mixes:
/// dark (toward white unless noted): idle `8` / `4` (bottom toward black); hovered `18` / `4`;
/// pressed `26` / `10` (dark ink means lightening pressed preserves contrast); light (toward
/// black): idle `20` / `30`, hovered `16` / `24`, pressed `30` / `38`.
/// Border: dark `mix(p.danger, white, 20)`, light `mix(p.danger, black, 40)`.
fn affirmative_colors(
    p: Palette,
    hovered: bool,
    pressed: bool,
) -> (COLORREF, COLORREF, COLORREF, COLORREF) {
    let (top, bottom) = if p.dark {
        if pressed {
            (
                mix(p.danger, rgb(255, 255, 255), 26),
                mix(p.danger, rgb(255, 255, 255), 10),
            )
        } else if hovered {
            (
                mix(p.danger, rgb(255, 255, 255), 18),
                mix(p.danger, rgb(255, 255, 255), 4),
            )
        } else {
            (
                mix(p.danger, rgb(255, 255, 255), 8),
                mix(p.danger, rgb(0, 0, 0), 4),
            )
        }
    } else if pressed {
        (
            mix(p.danger, rgb(0, 0, 0), 30),
            mix(p.danger, rgb(0, 0, 0), 38),
        )
    } else if hovered {
        (
            mix(p.danger, rgb(0, 0, 0), 16),
            mix(p.danger, rgb(0, 0, 0), 24),
        )
    } else {
        (
            mix(p.danger, rgb(0, 0, 0), 20),
            mix(p.danger, rgb(0, 0, 0), 30),
        )
    };
    let border = if p.dark {
        mix(p.danger, rgb(255, 255, 255), 20)
    } else {
        mix(p.danger, rgb(0, 0, 0), 40)
    };
    (top, bottom, border, p.danger_on_fill)
}

/// Secondary (`Negative`) button colours: `(top, bottom, border, ink)`. Mirrors the editor's
/// normal/secondary button states in `src/ui/custom_preview_settings.rs::draw_item`
/// (`button_press`/`button_hover`/`button_bg`, `p.border`), but adds an idle top-highlight
/// gradient and a contrast-adjusted ink.
fn negative_colors(
    p: Palette,
    hovered: bool,
    pressed: bool,
) -> (COLORREF, COLORREF, COLORREF, COLORREF) {
    let (top, bottom) = if pressed {
        (p.button_press, p.button_press)
    } else if hovered {
        (p.button_hover, p.button_hover)
    } else if p.dark {
        (mix(p.button_bg, rgb(255, 255, 255), 4), p.button_bg)
    } else {
        (mix(p.button_bg, rgb(255, 255, 255), 40), p.button_bg)
    };
    // `p.ink` against the lighter idle stop is under the 4.5:1 floor (bundled dark theme ~4.4:1),
    // so dark ink is mixed 45% toward white and light ink 12% toward black; both clear 4.5:1 on
    // both stops in every state (`the_card_and_both_of_its_buttons_read_in_both_themes`).
    let ink = if p.dark {
        mix(p.ink, rgb(255, 255, 255), 45)
    } else {
        mix(p.ink, rgb(0, 0, 0), 12)
    };
    (top, bottom, p.border, ink)
}

/// Compose (`compose`) and present (`present`) the card surface; no-op if `compose` fails (no
/// screen DC).
unsafe fn paint_card(card: &Card) {
    if let Some(canvas) = compose(card) {
        unsafe { present(card, canvas.pixels()) };
    }
}

/// Compose the scrim + card into a `Canvas` of `card.width` x `card.height` px; same path for
/// `paint_card` and the tests through `render_the_card`. `None` if `Canvas::new` fails (no screen DC).
fn compose(card: &Card) -> Option<Canvas> {
    let mut canvas = Canvas::new(card.width, card.height)?;
    let p = card.palette;
    let dpi = card.dpi;
    let s = dpi as f32 / 96.0;

    // Scrim: `p.page` at `SCRIM_SHARE` alpha over the whole client area (window behind reads as
    // behind, not absent); rounded by `CARD_CORNER_LOGICAL` to match the editor's DWM-rounded
    // corners (`DWMWCP_ROUND` in `src/ui/custom_preview_settings.rs::apply_dwm_chrome`), so no
    // square corner paints outside the rounded owner.
    canvas.fill(
        Rect::around(0, 0, card.width, card.height),
        scale(CARD_CORNER_LOGICAL, dpi) as f32,
        p.page,
        SCRIM_SHARE,
    );

    // Card: soft shadow (`CARD_SHADOW_LOGICAL * s` spread, alpha 0.40 dark / 0.16 light),
    // `p.border` fill, then sheen->`p.card` gradient inset by `hairline` (`max(dpi/96, 1)` px).
    let body = card.body;
    let radius = CARD_RADIUS_LOGICAL as f32 * s;
    canvas.shadow(
        body,
        radius,
        CARD_SHADOW_LOGICAL as f32 * s,
        if p.dark { 0.40 } else { 0.16 },
    );
    let (sheen, floor) = if p.dark {
        (mix(p.card, rgb(255, 255, 255), 6), p.card)
    } else {
        (mix(p.card, rgb(255, 255, 255), 40), p.card)
    };
    // Border = fill inside a fill, never a stroked band: both rings share the shape's SDF
    // anti-aliasing, whereas a 1px band along a small arc thins below a pixel and leaves holes.
    let hairline = (s).max(1.0);
    canvas.fill(body, radius, p.border, 1.0);
    canvas.gradient(
        body.inset(hairline),
        (radius - hairline).max(0.0),
        sheen,
        floor,
    );

    // Badge: disc ringed `mix(p.danger, p.card, 45)`, `p.danger_bg` interior inset by `hairline`,
    // and an exclamation mark in `p.danger_text`: bar `cy - 0.48r .. cy + 0.08r`, dot at
    // `cy + 0.38r` (`bar_w = max(scale(3, dpi), 2)`, `dot_r = max(0.7 * bar_w, 1.5)`).
    let [cx, cy, r] = card.badge;
    let (cx, cy, r) = (cx as f32, cy as f32, r as f32);
    let disc = Rect {
        left: cx - r,
        top: cy - r,
        right: cx + r,
        bottom: cy + r,
    };
    canvas.fill(disc, r, mix(p.danger, p.card, 45), 1.0);
    canvas.fill(disc.inset(hairline), r - hairline, p.danger_bg, 1.0);
    let bar_w = (scale(3, dpi) as f32).max(2.0);
    canvas.fill(
        Rect {
            left: cx - bar_w * 0.5,
            top: cy - r * 0.48,
            right: cx + bar_w * 0.5,
            bottom: cy + r * 0.08,
        },
        bar_w * 0.5,
        p.danger_text,
        1.0,
    );
    let dot_r = (bar_w * 0.7).max(1.5);
    canvas.fill(
        Rect {
            left: cx - dot_r,
            top: cy + r * 0.38 - dot_r,
            right: cx + dot_r,
            bottom: cy + r * 0.38 + dot_r,
        },
        dot_r,
        p.danger_text,
        1.0,
    );

    // Buttons: outer fill is the focus ring (`p.accent` when `card.focused == decision`, else the
    // button's border); inset gradient fill follows pointer state (`hovered`/`pressed`); label in
    // the colour fn's `ink`.
    for (rect, decision) in card.buttons {
        let hovered = card.hovered == Some(decision);
        let pressed = card.pressed == Some(decision);
        let (top, bottom, border, ink) = match decision {
            Decision::Affirmative => affirmative_colors(p, hovered, pressed),
            Decision::Negative => negative_colors(p, hovered, pressed),
        };
        let box_ = Rect::around(rect.left, rect.top, rect.right, rect.bottom);
        let button_radius = 7.0 * s;
        canvas.fill(
            box_,
            button_radius,
            if card.focused == decision {
                p.accent
            } else {
                border
            },
            1.0,
        );
        canvas.gradient(
            box_.inset(hairline),
            (button_radius - hairline).max(0.0),
            top,
            bottom,
        );
        canvas.text(
            card.fonts.button,
            rect,
            &card.label(decision),
            ink,
            DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX,
        );
    }
    canvas.text(
        card.fonts.heading,
        card.heading,
        &card.question.title,
        p.label,
        DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX,
    );
    canvas.text(
        card.fonts.body,
        card.message,
        &wrap_run(
            canvas.dc,
            card.fonts.body,
            &card.question.message,
            card.message.right - card.message.left,
        ),
        p.label,
        DT_LEFT | DT_WORDBREAK | DT_NOPREFIX,
    );

    Some(canvas)
}

/// Hand the composed surface to the layered window: copies `pixels` (premultiplied
/// `0xAARRGGBB`, at least `card.width * card.height`) into a top-down 32-bpp DIB and calls
/// `UpdateLayeredWindow(ULW_ALPHA)` at `card.frame.left/top` with `AC_SRC_OVER` / `AC_SRC_ALPHA` /
/// constant alpha 255. Early-returns on invalid size, short `pixels`, or failed DC/DIB/DC; frees
/// DIB, memory DC and screen DC on every path.
unsafe fn present(card: &Card, pixels: &[u32]) {
    let width = card.width;
    let height = card.height;
    if width <= 0 || height <= 0 || pixels.len() < (width as usize) * (height as usize) {
        return;
    }

    let screen = unsafe { GetDC(HWND::default()) };
    if screen.0.is_null() {
        return;
    }

    let mut bits: *mut c_void = ptr::null_mut();
    let dib = unsafe {
        CreateDIBSection(
            screen,
            &top_down_bmi(width, height),
            DIB_RGB_COLORS,
            &mut bits,
            None,
            0,
        )
    };
    let Ok(dib) = dib else {
        let _ = unsafe { ReleaseDC(HWND::default(), screen) };
        return;
    };

    if bits.is_null() {
        unsafe {
            let _ = DeleteObject(HGDIOBJ(dib.0));
            let _ = ReleaseDC(HWND::default(), screen);
        }
        return;
    }

    unsafe {
        std::ptr::copy_nonoverlapping(
            pixels.as_ptr(),
            bits as *mut u32,
            (width as usize) * (height as usize),
        );
    }

    let mem_dc = unsafe { CreateCompatibleDC(screen) };
    if mem_dc.0.is_null() {
        unsafe {
            let _ = DeleteObject(HGDIOBJ(dib.0));
            let _ = ReleaseDC(HWND::default(), screen);
        }
        return;
    }

    let old = unsafe { SelectObject(mem_dc, HGDIOBJ(dib.0)) };
    let dst = POINT {
        x: card.frame.left,
        y: card.frame.top,
    };
    let size = SIZE {
        cx: width,
        cy: height,
    };
    let src = POINT { x: 0, y: 0 };
    let blend = BLENDFUNCTION {
        BlendOp: AC_SRC_OVER as u8,
        BlendFlags: 0,
        SourceConstantAlpha: 255,
        AlphaFormat: AC_SRC_ALPHA as u8,
    };

    unsafe {
        let _ = UpdateLayeredWindow(
            card.hwnd,
            None,
            Some(&dst),
            Some(&size),
            mem_dc,
            Some(&src),
            COLORREF(0),
            Some(&blend),
            ULW_ALPHA,
        );
        let _ = SelectObject(mem_dc, old);
        let _ = DeleteDC(mem_dc);
        let _ = DeleteObject(HGDIOBJ(dib.0));
        let _ = ReleaseDC(HWND::default(), screen);
    }
}

/// 32-bpp `BI_RGB` `BITMAPINFO` with negative `biHeight`: top-down rows so pixel index 0 is the
/// top-left, matching `Canvas::pixels` (`index = y * w + x`) in `present` and `Canvas::text`.
/// UNIT: DIB bytes in memory are B,G,R,A = little-endian `u32` `0xAARRGGBB`, same as `Canvas::pixels`.
fn top_down_bmi(width: i32, height: i32) -> BITMAPINFO {
    BITMAPINFO {
        bmiHeader: BITMAPINFOHEADER {
            biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
            biWidth: width,
            biHeight: -height,
            biPlanes: 1,
            biBitCount: 32,
            biCompression: BI_RGB.0,
            ..Default::default()
        },
        ..Default::default()
    }
}

/// Answer the card and destroy its window: stores `Some(decision == Affirmative)` in `ANSWER`,
/// then `DestroyWindow` (`WM_DESTROY` -> `PostQuitMessage`, ending `ask`'s loop).
///
/// INVARIANT: first answer wins (`answered` guard). Destroying the window deactivates it, so the
/// following `WM_ACTIVATE(WA_INACTIVE)` would otherwise answer `Negative` over an `Affirmative`.
/// SAFETY: `DestroyWindow` re-enters `card_proc_inner` synchronously and `WM_NCDESTROY` frees the
/// boxed `Card` and clears `GWLP_USERDATA`, so the caller's `&mut Card` is dangling on return; all
/// call sites return immediately without touching `card`.
fn answer(card: &mut Card, decision: Decision) {
    if card.answered {
        return;
    }
    card.answered = true;
    ANSWER.with(|answer| answer.set(Some(decision == Decision::Affirmative)));
    unsafe {
        let _ = DestroyWindow(card.hwnd);
    }
}

/// `card_proc_inner` wrapped in `catch_unwind`, for the same reason as the editor's
/// `src/ui/custom_preview_settings.rs::window_proc`: an `extern "system"` proc unwinding aborts
/// the whole process (tray included); a panic here returns `LRESULT(0)`.
unsafe extern "system" fn card_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    std::panic::catch_unwind(|| unsafe { card_proc_inner(hwnd, msg, wparam, lparam) })
        .unwrap_or(LRESULT(0))
}

unsafe fn card_proc_inner(hwnd: HWND, msg: u32, wparam: WPARAM, lparam: LPARAM) -> LRESULT {
    match msg {
        WM_ERASEBKGND => LRESULT(1),
        WM_PAINT => {
            let mut paint = PAINTSTRUCT::default();
            let _ = unsafe { BeginPaint(hwnd, &mut paint) };
            if let Some(card) = card_of(hwnd) {
                unsafe { paint_card(card) };
            }
            let _ = unsafe { EndPaint(hwnd, &paint) };
            LRESULT(0)
        }
        WM_MOUSEMOVE => {
            if let Some(card) = card_of(hwnd) {
                let x = (lparam.0 & 0xFFFF) as i16 as i32;
                let y = ((lparam.0 >> 16) & 0xFFFF) as i16 as i32;
                let next = card.button_at(x, y);
                if next != card.hovered {
                    card.hovered = next;
                    let _ = unsafe { InvalidateRect(hwnd, None, false) };
                }
                if !card.tracking {
                    card.tracking = true;
                    let mut track = TRACKMOUSEEVENT {
                        cbSize: std::mem::size_of::<TRACKMOUSEEVENT>() as u32,
                        dwFlags: TME_LEAVE,
                        hwndTrack: hwnd,
                        dwHoverTime: 0,
                    };
                    let _ = unsafe { TrackMouseEvent(&mut track) };
                }
            }
            LRESULT(0)
        }
        WM_MOUSELEAVE => {
            if let Some(card) = card_of(hwnd) {
                card.tracking = false;
                if card.hovered.take().is_some() {
                    let _ = unsafe { InvalidateRect(hwnd, None, false) };
                }
            }
            LRESULT(0)
        }
        WM_LBUTTONDOWN => {
            if let Some(card) = card_of(hwnd) {
                let x = (lparam.0 & 0xFFFF) as i16 as i32;
                let y = ((lparam.0 >> 16) & 0xFFFF) as i16 as i32;
                if let Some(decision) = card.button_at(x, y) {
                    card.pressed = Some(decision);
                    card.focused = decision;
                    unsafe {
                        SetCapture(hwnd);
                        let _ = InvalidateRect(hwnd, None, false);
                    }
                }
            }
            LRESULT(0)
        }
        WM_LBUTTONUP => {
            if let Some(card) = card_of(hwnd) {
                let pressed = card.pressed.take();
                let _ = unsafe { ReleaseCapture() };
                let x = (lparam.0 & 0xFFFF) as i16 as i32;
                let y = ((lparam.0 >> 16) & 0xFFFF) as i16 as i32;
                let was_pressed = pressed.is_some();
                if let (Some(pressed), Some(released)) = (pressed, card.button_at(x, y)) {
                    if pressed == released {
                        answer(card, released);
                        return LRESULT(0);
                    }
                }
                if was_pressed {
                    let _ = unsafe { InvalidateRect(hwnd, None, false) };
                }
            }
            LRESULT(0)
        }
        WM_CAPTURECHANGED => {
            if let Some(card) = card_of(hwnd) {
                if card.pressed.take().is_some() {
                    let _ = unsafe { InvalidateRect(hwnd, None, false) };
                }
            }
            LRESULT(0)
        }
        WM_SETCURSOR => {
            let over_a_button = card_of(hwnd).is_some_and(|card| card.hovered.is_some());
            if over_a_button {
                let _ = unsafe { SetCursor(LoadCursorW(None, IDC_HAND).unwrap_or_default()) };
                return LRESULT(1);
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }
        WM_KEYDOWN => {
            let Some(card) = card_of(hwnd) else {
                return LRESULT(0);
            };
            let key = wparam.0 as u16;
            match key {
                // `Enter`/`Space` answer `card.focused` (initial `Negative`); `Escape` answers
                // `Negative` regardless of focus (as do `Alt+F4`, `WM_CLOSE`, losing foreground).
                k if k == VK_RETURN.0 || k == VK_SPACE.0 => answer(card, card.focused),
                k if k == VK_ESCAPE.0 => answer(card, Decision::Negative),
                k if k == VK_TAB.0 => {
                    // `_shifted` intentionally unused: with two buttons `Tab` and `Shift+Tab` both
                    // toggle, so the focused button is always the other one.
                    let _shifted = unsafe { GetKeyState(VK_SHIFT.0 as i32) } < 0;
                    card.focused = match card.focused {
                        Decision::Negative => Decision::Affirmative,
                        Decision::Affirmative => Decision::Negative,
                    };
                    let _ = unsafe { InvalidateRect(hwnd, None, false) };
                }
                k if k == VK_LEFT.0 => {
                    card.focused = Decision::Negative;
                    let _ = unsafe { InvalidateRect(hwnd, None, false) };
                }
                k if k == VK_RIGHT.0 => {
                    card.focused = Decision::Affirmative;
                    let _ = unsafe { InvalidateRect(hwnd, None, false) };
                }
                _ => return unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) },
            }
            LRESULT(0)
        }
        WM_ACTIVATE => {
            if let Some(card) = card_of(hwnd) {
                let how = (wparam.0 & 0xFFFF) as u32;
                if how == WA_ACTIVE || how == WA_CLICKACTIVE {
                    card.activated = true;
                } else if how == WA_INACTIVE && card.activated {
                    // `WA_INACTIVE` after the card was activated: ignore when foreground is null or
                    // the card itself (spurious/self deactivation). Foreground == `card.owner`
                    // (clicked: disabled windows can still be activated) re-raises the card and keeps
                    // asking; any other foreground window means the user left -> answer Negative.
                    let foreground = unsafe { GetForegroundWindow() };
                    let is_the_card = foreground.0.is_null() || foreground == card.hwnd;
                    if !is_the_card && foreground == card.owner {
                        let _ = unsafe { SetForegroundWindow(card.hwnd) };
                    } else if !is_the_card {
                        answer(card, Decision::Negative);
                        return LRESULT(0);
                    }
                }
            }
            LRESULT(0)
        }
        WM_SETFOCUS | WM_KILLFOCUS => {
            let _ = unsafe { InvalidateRect(hwnd, None, false) };
            LRESULT(0)
        }
        // GOTCHA: swallow `WM_CHAR`/`WM_SYSCHAR` (return 0) so `DefWindowProcW` does not play the
        // default beep on keys the card has no answer to (message-box behaviour this card avoids).
        WM_CHAR | WM_SYSCHAR => LRESULT(0),
        WM_SYSKEYDOWN => {
            let Some(card) = card_of(hwnd) else {
                return LRESULT(0);
            };
            // `Alt+F4` (`VK_MENU` down + `VK_F4`) answers `Negative`, like `WM_CLOSE`; all other
            // `WM_SYSKEYDOWN` are swallowed (`LRESULT(0)`).
            let alt = unsafe { GetKeyState(VK_MENU.0 as i32) } < 0;
            if alt && wparam.0 as u16 == VK_F4.0 {
                answer(card, Decision::Negative);
                return LRESULT(0);
            }
            LRESULT(0)
        }
        WM_CLOSE => {
            if let Some(card) = card_of(hwnd) {
                answer(card, Decision::Negative);
            }
            LRESULT(0)
        }
        WM_DESTROY => {
            // Ends `ask`'s loop: posts `WM_QUIT` to this thread.
            unsafe { PostQuitMessage(0) };
            LRESULT(0)
        }
        WM_NCDESTROY => {
            let raw = unsafe { GetWindowLongPtrW(hwnd, GWLP_USERDATA) } as *mut Card;
            if !raw.is_null() {
                unsafe {
                    // ORDER: clear the slot before dropping the box so a re-entrant `card_of`
                    // cannot see freed memory.
                    let _ = SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
                    drop(Box::from_raw(raw));
                }
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }
        _ => unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) },
    }
}

/// Signed distance (px; negative inside) to a rounded box centred at `(cx, cy)` with half-extents
/// `hw`/`hh` and corner radius `r` clamped to `0..=min(hw, hh)`.
fn sd_rounded_box(px: f32, py: f32, cx: f32, cy: f32, hw: f32, hh: f32, r: f32) -> f32 {
    let r = r.min(hw).min(hh).max(0.0);
    let qx = (px - cx).abs() - (hw - r);
    let qy = (py - cy).abs() - (hh - r);
    qx.max(0.0).hypot(qy.max(0.0)) + qx.max(qy).min(0.0) - r
}

/// Coverage in `0..=1` for signed distance `d` px from the pixel centre: `(0.5 - d).clamp(0, 1)`.
fn aa_coverage(d: f32) -> f32 {
    (0.5 - d).clamp(0.0, 1.0)
}

/// Four-sample coverage (`0..=1`) of the pixel centred at `(px, py)`: mean of `coverage` at the
/// four quarter-pixel offsets (±0.25).
///
/// WHY: an outline turning inside one pixel (small button arcs) crosses the pixel diagonal, so a
/// single centre sample misclassifies the whole pixel (stair-stepping); four samples resolve it.
fn covered(px: f32, py: f32, coverage: impl Fn(f32, f32) -> f32) -> f32 {
    const QUARTERS: [(f32, f32); 4] = [(0.75, 0.75), (0.25, 0.75), (0.75, 0.25), (0.25, 0.25)];
    let mut total = 0.0;
    for (dx, dy) in QUARTERS {
        total += coverage(px + dx - 0.5, py + dy - 0.5);
    }
    total / QUARTERS.len() as f32
}

/// `COLORREF` (`0x00BBGGRR`) -> `(r, g, b)` bytes; inverse of
/// `src/ui/custom_preview_settings.rs::rgb`'s channel packing.
fn channels(colour: COLORREF) -> (u8, u8, u8) {
    (
        (colour.0 & 0xFF) as u8,
        ((colour.0 >> 8) & 0xFF) as u8,
        ((colour.0 >> 16) & 0xFF) as u8,
    )
}

/// Premultiplied-BGRA canvas for the card in process memory (not a DIB). Shadow and rounded
/// corners live in the alpha byte GDI never writes, so shapes are composited arithmetically and
/// the whole surface goes to `UpdateLayeredWindow` at once (`present`). Text is the only GDI-drawn
/// shape: into a scratch DIB and read back as coverage (`text`); every other shape is a fill
/// (border = fill inside a fill) with 4-sample SDF edges (`covered`).
struct Canvas {
    w: i32,
    h: i32,
    /// Premultiplied BGRA: stored channel = colour * coverage, as a layered window expects.
    /// UNIT: `u32` `0xAARRGGBB` (memory bytes B,G,R,A), row-major `index = y * w + x`; same
    /// packing as the `top_down_bmi` DIB used by `present`/`text`.
    pixels: Vec<u32>,
    /// Screen DC (`GetDC(HWND::default())`) for text masks; released in `Drop`.
    dc: HDC,
}

impl Canvas {
    fn new(w: i32, h: i32) -> Option<Self> {
        let w = w.max(1);
        let h = h.max(1);
        let dc = unsafe { GetDC(HWND::default()) };
        if dc.0.is_null() {
            return None;
        }
        Some(Self {
            w,
            h,
            pixels: vec![0; (w as usize) * (h as usize)],
            dc,
        })
    }

    fn pixels(&self) -> &[u32] {
        &self.pixels
    }

    /// Blend `colour` at `alpha` (UNIT: 0..=1, clamped, quantized to 0..=255) over pixel `(x, y)`,
    /// premultiplied over premultiplied: `out = src*a + dst*(1-a)`, `alpha = a + dst_a*(1-a)`.
    /// Out-of-bounds, `alpha <= 0` or quantized `a == 0` are ignored.
    fn blend(&mut self, x: i32, y: i32, colour: COLORREF, alpha: f32) {
        if alpha <= 0.0 || x < 0 || y < 0 || x >= self.w || y >= self.h {
            return;
        }
        let a = (alpha.min(1.0) * 255.0 + 0.5) as u32;
        if a == 0 {
            return;
        }
        let inv = 255 - a;
        let (sr, sg, sb) = channels(colour);
        let index = (y as usize) * (self.w as usize) + x as usize;
        let under = self.pixels[index];
        let ur = (under >> 16) & 0xFF;
        let ug = (under >> 8) & 0xFF;
        let ub = under & 0xFF;
        let ua = (under >> 24) & 0xFF;
        let r = (u32::from(sr) * a + ur * inv + 127) / 255;
        let g = (u32::from(sg) * a + ug * inv + 127) / 255;
        let b = (u32::from(sb) * a + ub * inv + 127) / 255;
        let out_a = (a + (ua * inv + 127) / 255).min(255);
        self.pixels[index] = (out_a << 24) | (r << 16) | (g << 8) | b;
    }

    /// Half-open pixel bounds `(ix0, iy0, ix1, iy1)` of `bounds` grown by `pad`, floored/ceiled and
    /// clamped to the canvas so the anti-aliased edge is walked as well as the inside.
    fn area(&self, bounds: Rect, pad: f32) -> (i32, i32, i32, i32) {
        (
            ((bounds.left - pad).floor() as i32).max(0),
            ((bounds.top - pad).floor() as i32).max(0),
            ((bounds.right + pad).ceil() as i32).min(self.w),
            ((bounds.bottom + pad).ceil() as i32).min(self.h),
        )
    }

    /// Half-width (px) of the row at `py` wholly inside a rounded box: interior rows are bulk-filled
    /// with `blend` instead of per-pixel SDF samples.
    ///
    /// `past_the_side = |py - cy| - (hh - r)`: returns 0 when `past_the_side >= r - 1`; otherwise
    /// `hw - r + allowance` with `allowance = r - 1` for `past_the_side <= 0` (straight side) and
    /// `sqrt(max(0, (r - 1)^2 - past_the_side^2))` in the corner. WHY `r - 1`: the core keeps a
    /// whole pixel inside the outline, leaving cut pixels (fractional coverage) to the SDF path; a
    /// core reaching closer filled AA corners solid.
    fn covered_half(bounds: Rect, radius: f32, py: f32) -> f32 {
        let hw = bounds.width() * 0.5;
        let hh = bounds.height() * 0.5;
        let r = radius.min(hw).min(hh).max(0.0);

        // `past_the_side`: px past the straight-side boundary (`<= 0` straight part, `> 0` corner arc).
        let past_the_side = (py - (bounds.top + bounds.bottom) * 0.5).abs() - (hh - r);
        let inside = r - 1.0;
        if past_the_side >= inside {
            return 0.0;
        }
        let allowance = if past_the_side <= 0.0 {
            inside
        } else {
            (inside * inside - past_the_side * past_the_side)
                .max(0.0)
                .sqrt()
        };
        (hw - r + allowance).max(0.0)
    }

    /// Fill a rounded box (`radius` clamped to `min(hw, hh)`: a square with half-side radius is a
    /// disc, elongated boxes get stadium ends). Interior columns use `covered_half` bulk fill; the
    /// rest is 4-sample `covered` of `sd_rounded_box` (`aa_coverage`), blended at `coverage * alpha`.
    fn fill(&mut self, bounds: Rect, radius: f32, colour: COLORREF, alpha: f32) {
        let cx = (bounds.left + bounds.right) * 0.5;
        let cy = (bounds.top + bounds.bottom) * 0.5;
        let hw = bounds.width() * 0.5;
        let hh = bounds.height() * 0.5;
        let (ix0, iy0, ix1, iy1) = self.area(bounds, 1.0);
        for y in iy0..iy1 {
            let py = y as f32 + 0.5;
            let core = Self::covered_half(bounds, radius, py);
            let core_x0 = ((cx - core).round() as i32).clamp(ix0, ix1);
            let core_x1 = ((cx + core).round() as i32).clamp(core_x0, ix1);
            for x in core_x0..core_x1 {
                self.blend(x, y, colour, alpha);
            }
            for x in ix0..ix1 {
                if (core_x0..core_x1).contains(&x) {
                    continue;
                }
                let px = x as f32 + 0.5;
                let coverage = covered(px, py, |at_x, at_y| {
                    aa_coverage(sd_rounded_box(at_x, at_y, cx, cy, hw, hh, radius))
                });
                if coverage > 0.0 {
                    self.blend(x, y, colour, coverage * alpha);
                }
            }
        }
    }

    /// Vertical gradient of a rounded box: `mix(top, bottom, (t * 100 + 0.5) as u32)` with
    /// `t = ((py - top) / height.max(1)).clamp(0, 1)`; same `covered_half` core split as `fill`,
    /// opaque (`1.0`) inside and `coverage` at SDF edges.
    fn gradient(&mut self, bounds: Rect, radius: f32, top: COLORREF, bottom: COLORREF) {
        let cx = (bounds.left + bounds.right) * 0.5;
        let cy = (bounds.top + bounds.bottom) * 0.5;
        let hw = bounds.width() * 0.5;
        let hh = bounds.height() * 0.5;
        let span = bounds.height().max(1.0);
        let (ix0, iy0, ix1, iy1) = self.area(bounds, 1.0);
        for y in iy0..iy1 {
            let py = y as f32 + 0.5;
            let t = ((py - bounds.top) / span).clamp(0.0, 1.0);
            let colour = mix(top, bottom, (t * 100.0 + 0.5) as u32);
            let core = Self::covered_half(bounds, radius, py);
            let core_x0 = ((cx - core).round() as i32).clamp(ix0, ix1);
            let core_x1 = ((cx + core).round() as i32).clamp(core_x0, ix1);
            for x in core_x0..core_x1 {
                self.blend(x, y, colour, 1.0);
            }
            for x in ix0..ix1 {
                if (core_x0..core_x1).contains(&x) {
                    continue;
                }
                let px = x as f32 + 0.5;
                let coverage = covered(px, py, |at_x, at_y| {
                    aa_coverage(sd_rounded_box(at_x, at_y, cx, cy, hw, hh, radius))
                });
                if coverage > 0.0 {
                    self.blend(x, y, colour, coverage);
                }
            }
        }
    }

    /// Soft drop shadow under a rounded box: black at `t * t * alpha` where
    /// `t = (1 - max(d, 0) / spread).clamp(0, 1)` and `d = sd_rounded_box(...) < spread`; the field
    /// is shifted down 2 px (`drop`). `d < 0` (inside the box) gives `t = 1`.
    fn shadow(&mut self, bounds: Rect, radius: f32, spread: f32, alpha: f32) {
        let cx = (bounds.left + bounds.right) * 0.5;
        let cy = (bounds.top + bounds.bottom) * 0.5;
        let hw = bounds.width() * 0.5;
        let hh = bounds.height() * 0.5;
        let drop = 2.0;
        let grown = Rect {
            left: bounds.left - spread,
            top: bounds.top - spread,
            right: bounds.right + spread,
            bottom: bounds.bottom + spread + drop,
        };
        let (ix0, iy0, ix1, iy1) = self.area(grown, 1.0);
        for y in iy0..iy1 {
            let py = y as f32 + 0.5;
            for x in ix0..ix1 {
                let px = x as f32 + 0.5;
                let distance = sd_rounded_box(px, py, cx, cy + drop, hw, hh, radius);
                if distance < spread {
                    let t = (1.0 - (distance.max(0.0) / spread)).clamp(0.0, 1.0);
                    self.blend(x, y, rgb(0, 0, 0), t * t * alpha);
                }
            }
        }
    }

    /// Blend a text run in `colour` into `rect` of the canvas (`rect.left/top` offset, `flags` to
    /// `DrawTextW`).
    ///
    /// GOTCHA: GDI leaves the DIB alpha byte at 0, so the run is drawn white-on-black into a
    /// `rect`-sized scratch DIB and read back as coverage = max(R, G, B); `text_font`'s
    /// `ANTIALIASED_QUALITY` makes R=G=B (glyph coverage), while ClearType would put three different
    /// channel coverages in one pixel and max() would overstate the ink. No-op on empty run,
    /// non-positive `rect` or null font; DIB/memory DC are deleted and old font/bitmap restored.
    fn text(
        &mut self,
        font: HFONT,
        rect: RECT,
        run: &str,
        colour: COLORREF,
        flags: DRAW_TEXT_FORMAT,
    ) {
        let w = rect.right - rect.left;
        let h = rect.bottom - rect.top;
        if run.is_empty() || w <= 0 || h <= 0 || font.0.is_null() {
            return;
        }

        let mut bits: *mut c_void = ptr::null_mut();
        let dib = unsafe {
            CreateDIBSection(
                self.dc,
                &top_down_bmi(w, h),
                DIB_RGB_COLORS,
                &mut bits,
                None,
                0,
            )
        };
        let Ok(dib) = dib else {
            return;
        };
        if bits.is_null() {
            unsafe {
                let _ = DeleteObject(HGDIOBJ(dib.0));
            }
            return;
        }

        let mem_dc = unsafe { CreateCompatibleDC(self.dc) };
        if mem_dc.0.is_null() {
            unsafe {
                let _ = DeleteObject(HGDIOBJ(dib.0));
            }
            return;
        }

        unsafe {
            std::ptr::write_bytes(bits, 0, (w as usize) * (h as usize) * 4);
        }

        let old_bitmap = unsafe { SelectObject(mem_dc, HGDIOBJ(dib.0)) };
        let old_font = unsafe { SelectObject(mem_dc, HGDIOBJ(font.0)) };
        unsafe {
            SetBkMode(mem_dc, TRANSPARENT);
            SetTextColor(mem_dc, rgb(255, 255, 255));
        }
        let mut text: Vec<u16> = run.encode_utf16().collect();
        let mut local = RECT {
            left: 0,
            top: 0,
            right: w,
            bottom: h,
        };
        unsafe { DrawTextW(mem_dc, &mut text, &mut local, flags) };

        {
            let mask = unsafe {
                std::slice::from_raw_parts(bits as *const u32, (w as usize) * (h as usize))
            };
            for (index, pixel) in mask.iter().copied().enumerate() {
                let coverage = (pixel & 0xFF)
                    .max((pixel >> 8) & 0xFF)
                    .max((pixel >> 16) & 0xFF);
                if coverage == 0 {
                    continue;
                }
                let x = rect.left + (index as i32 % w);
                let y = rect.top + (index as i32 / w);
                self.blend(x, y, colour, coverage as f32 / 255.0);
            }
        }

        unsafe {
            let _ = SelectObject(mem_dc, old_font);
            let _ = SelectObject(mem_dc, old_bitmap);
            let _ = DeleteDC(mem_dc);
            let _ = DeleteObject(HGDIOBJ(dib.0));
        }
    }
}

impl Drop for Canvas {
    fn drop(&mut self) {
        unsafe {
            let _ = ReleaseDC(HWND::default(), self.dc);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::config::config::TextTheme;

    fn question() -> Question {
        Question::new(
            "Delete this preset?",
            "The preset \"PDF docs\" would be removed.\n\nExtensions: .pdf\n\nProgram: \
             C:\\Program Files\\SumatraPDF\\Another Folder\\SumatraPDF-3.5.2-64.exe\n\nIts \
             section leaves config.ini with the save that follows, and nothing here puts it back. \
             Your other presets and settings are not touched.",
            "Delete",
        )
    }

    fn laid_out(dpi: i32, w: i32, h: i32) -> Layout {
        let fonts = Fonts::make(dpi);
        layout(&question(), &fonts, dpi, w, h)
    }

    /// Build a `Card` without a window, with the pieces `create` uses: `layout`, `Palette::of(theme)`,
    /// `Fonts::make(dpi)`; `hwnd`/`owner`/`frame` default, flags false, `focused: Decision::Negative`.
    fn render_the_card(theme: TextTheme, dpi: i32, w: i32, h: i32) -> Card {
        let fonts = Fonts::make(dpi);
        let layout = layout(&question(), &fonts, dpi, w, h);
        Card {
            hwnd: HWND::default(),
            owner: HWND::default(),
            question: question(),
            palette: Palette::of(theme),
            dpi,
            frame: RECT::default(),
            width: w,
            height: h,
            body: layout.body,
            heading: layout.heading,
            message: layout.message,
            badge: layout.badge,
            buttons: layout.buttons,
            hovered: None,
            pressed: None,
            focused: Decision::Negative,
            tracking: false,
            activated: false,
            answered: false,
            fonts,
        }
    }

    /// IGNORED visual check: composes the card for `Dark` and `Light` at 96 dpi / 920x660 and writes
    /// un-premultiplied RGBA PNGs to `.tmp/ask-card-dark.png` and `.tmp/ask-card-light.png` for the
    /// eye; run by filter (`cargo test -- --ignored the_picture`).
    #[test]
    #[ignore]
    fn the_picture_written_out_for_the_eye() {
        for (theme, name) in [(TextTheme::Dark, "dark"), (TextTheme::Light, "light")] {
            let card = render_the_card(theme, 96, 920, 660);
            let canvas = compose(&card).expect("a screen device context");
            let mut rgba = Vec::with_capacity(canvas.pixels.len() * 4);
            for pixel in canvas.pixels() {
                let a = (pixel >> 24) & 0xFF;
                let un = |channel: u32| -> u8 {
                    channel
                        .checked_mul(255)
                        .and_then(|scaled| scaled.checked_div(a))
                        .map_or(0, |shrunk| shrunk.min(255) as u8)
                };
                rgba.push(un((pixel >> 16) & 0xFF));
                rgba.push(un((pixel >> 8) & 0xFF));
                rgba.push(un(pixel & 0xFF));
                rgba.push(a as u8);
            }
            let image = image::RgbaImage::from_raw(canvas.w as u32, canvas.h as u32, rgba)
                .expect("a picture of the card");
            std::fs::create_dir_all(".tmp").ok();
            image
                .save(format!(".tmp/ask-card-{name}.png"))
                .expect("a file to look at");
        }
    }

    /// IGNORED desktop test (the only test that creates the real window): run
    /// `cargo test -- --ignored the_card_is_answered`. Helper threads poll `LAST_CARD`
    /// (`wait_for_the_card`) and post messages while `ask` blocks, proving the card takes the
    /// keyboard and each answer ends the loop so `ask` returns:
    /// 1. `VK_ESCAPE` -> `Some(false)`; 2. `VK_RIGHT` + `VK_RETURN` -> `Some(true)`;
    /// 3. `WM_LBUTTONDOWN` + `WM_LBUTTONUP` at the centre of `layout.buttons[1]` (`Affirmative`)
    ///    -> `Some(true)`.
    #[test]
    #[ignore = "a card of this app's own, on the desktop: run it by hand"]
    fn the_card_is_answered_by_a_key_or_by_a_click() {
        use windows::Win32::UI::WindowsAndMessaging::{
            CreateWindowExW, DefWindowProcW, DestroyWindow, PostMessageW, RegisterClassExW,
            HWND_MESSAGE, WINDOW_EX_STYLE, WNDCLASSEXW, WNDCLASS_STYLES,
        };
        // GOTCHA: `windows` exposes `DefWindowProcW` as an `unsafe fn`, not a `WNDPROC`, so the test
        // owner's proc wraps it.
        unsafe extern "system" fn owner_proc(
            hwnd: HWND,
            msg: u32,
            wparam: WPARAM,
            lparam: LPARAM,
        ) -> LRESULT {
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        // Message-only owner (`HWND_MESSAGE`), class registered here, 920x660 client size (same as
        // the click thread's layout), never shown.
        let owner = unsafe {
            let class = WNDCLASSEXW {
                cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
                style: WNDCLASS_STYLES(0),
                lpfnWndProc: Some(owner_proc),
                lpszClassName: w!("RustHoverPreviewAskCardTestOwner"),
                ..Default::default()
            };
            RegisterClassExW(&class);
            CreateWindowExW(
                WINDOW_EX_STYLE::default(),
                w!("RustHoverPreviewAskCardTestOwner"),
                w!(""),
                WS_POPUP,
                0,
                0,
                920,
                660,
                HWND_MESSAGE,
                None,
                None,
                None,
            )
            .expect("an owner of the test's own")
        };

        // Round 1: `Escape` = safe answer (`Some(false)`).
        let escape = std::thread::spawn(|| {
            let card = wait_for_the_card();
            unsafe {
                PostMessageW(card, WM_KEYDOWN, WPARAM(VK_ESCAPE.0 as usize), LPARAM(0))
                    .expect("a key to the card");
            }
        });
        let answered = ask(owner, &question());
        escape.join().expect("the thread that answered it");
        assert_eq!(
            answered,
            Some(false),
            "`Escape` did not answer with what changes nothing"
        );

        // Round 2: `Right` focuses `Affirmative`, `Enter` answers it (`Some(true)`).
        let enter = std::thread::spawn(|| {
            let card = wait_for_the_card();
            unsafe {
                PostMessageW(card, WM_KEYDOWN, WPARAM(VK_RIGHT.0 as usize), LPARAM(0))
                    .expect("a key to the card");
                PostMessageW(card, WM_KEYDOWN, WPARAM(VK_RETURN.0 as usize), LPARAM(0))
                    .expect("a key to the card");
            }
        });
        let answered = ask(owner, &question());
        enter.join().expect("the thread that answered it");
        assert_eq!(
            answered,
            Some(true),
            "`Enter` did not answer what the keyboard was on"
        );

        // Round 3: press + release at the centre of the affirmative button (`layout.buttons[1]`),
        // answering `Some(true)`.
        let click = std::thread::spawn(|| {
            let card = wait_for_the_card();
            let fonts = Fonts::make(96);
            let layout = layout(&question(), &fonts, 96, 920, 660);
            let (delete, _) = layout.buttons[1];
            let (x, y) = (
                (delete.left + delete.right) / 2,
                (delete.top + delete.bottom) / 2,
            );
            let point = LPARAM(((y << 16) | (x & 0xFFFF)) as isize);
            unsafe {
                PostMessageW(card, WM_LBUTTONDOWN, WPARAM(0), point).expect("a press on the card");
                PostMessageW(card, WM_LBUTTONUP, WPARAM(0), point).expect("a release on the card");
            }
        });
        let answered = ask(owner, &question());
        click.join().expect("the thread that answered it");
        assert_eq!(
            answered,
            Some(true),
            "a press on Delete did not answer the card"
        );

        unsafe {
            let _ = DestroyWindow(owner);
        }
    }

    /// Poll `LAST_CARD` for a live card (`IsWindow`), 400 * 10 ms (~4 s), then panic. WHY: `ask`
    /// blocks the asking thread until the card is destroyed, so helper threads cannot be handed the
    /// `HWND`.
    fn wait_for_the_card() -> HWND {
        for _ in 0..400 {
            let card = LAST_CARD.load(std::sync::atomic::Ordering::SeqCst);
            if card != 0 {
                let hwnd = HWND(card as *mut c_void);
                if unsafe { windows::Win32::UI::WindowsAndMessaging::IsWindow(hwnd) }.as_bool() {
                    return hwnd;
                }
            }
            std::thread::sleep(std::time::Duration::from_millis(10));
        }
        panic!("no card was put up to answer");
    }

    /// Pixel `(x, y)` of the composed canvas: `pixels[y * w + x]` (`0xAARRGGBB`), unchecked.
    fn pixel(canvas: &Canvas, x: i32, y: i32) -> u32 {
        canvas.pixels[(y as usize) * (canvas.w as usize) + x as usize]
    }

    #[test]
    fn the_picture_is_a_card_on_a_scrim_rather_than_a_box_of_its_own_colour() {
        // Intent: owner stays visible, dimmed, behind the card — an opaque card on an opaque scrim
        // would be the platform's box again.
        let card = render_the_card(TextTheme::Dark, 96, 920, 660);
        let canvas = compose(&card).expect("a screen device context");
        let body = card.body;

        // Scrim pixel (40, h/2): alpha in 100..160 (SCRIM_SHARE 0.56 -> ~143).
        let scrim = pixel(&canvas, 40, canvas.h / 2);
        let alpha = scrim >> 24;
        assert!(
            (100..160).contains(&alpha),
            "the scrim is not a dim over the window: alpha {alpha}"
        );
        // Premultiplied: each channel within 2 of `channels(p.page) * alpha / 255`.
        let (page_r, page_g, page_b) = channels(card.palette.page);
        let scaled = |channel: u8| u32::from(channel) * alpha / 255;
        assert!(
            ((scrim >> 16) & 0xFF).abs_diff(scaled(page_r)) <= 2
                && ((scrim >> 8) & 0xFF).abs_diff(scaled(page_g)) <= 2
                && (scrim & 0xFF).abs_diff(scaled(page_b)) <= 2,
            "the scrim is not the editor's page, dimmed: {scrim:#x} against {page_r}, {page_g}, {page_b}"
        );

        // Card centre: alpha 255; each channel lies between `p.card` and the dark sheen
        // `mix(p.card, white, 6)` (the gradient fill).
        let middle = pixel(
            &canvas,
            (body.left + body.right) as i32 / 2,
            (body.top + body.bottom) as i32 / 2,
        );
        assert_eq!(middle >> 24, 255, "the card is not opaque");
        let (card_r, card_g, card_b) = channels(card.palette.card);
        let (sheen_r, sheen_g, sheen_b) = channels(mix(card.palette.card, rgb(255, 255, 255), 6));
        let band = |got: u32, one: u8, two: u8| {
            let (lo, hi) = (one.min(two), one.max(two));
            (u32::from(lo)..=u32::from(hi)).contains(&got)
        };
        assert!(
            band((middle >> 16) & 0xFF, card_r, sheen_r)
                && band((middle >> 8) & 0xFF, card_g, sheen_g)
                && band(middle & 0xFF, card_b, sheen_b),
            "the card is not its own colour: {middle:#x} against {}, {}, {}",
            card_r,
            card_g,
            card_b
        );

        // Rounded corner: alpha at `(body.left + 1, body.top + 1)` < 240 (scrim shows through);
        // alpha at `(body.left + 2 * CARD_RADIUS_LOGICAL, body.top + 2 * CARD_RADIUS_LOGICAL)` == 255.
        let corner_alpha = pixel(&canvas, body.left as i32 + 1, body.top as i32 + 1) >> 24;
        let inside_alpha = pixel(
            &canvas,
            body.left as i32 + CARD_RADIUS_LOGICAL * 2,
            body.top as i32 + CARD_RADIUS_LOGICAL * 2,
        ) >> 24;
        assert!(
            corner_alpha < 240,
            "the card's corner is not rounded: alpha {corner_alpha}"
        );
        assert_eq!(
            inside_alpha, 255,
            "the card is not opaque inside its corner"
        );

        // Each button: pixel at `(centre x, rect.top + 2)` alpha 255 and blue channel within 6 of
        // `top` from `affirmative_colors`/`negative_colors(p, false, false)`.
        for (rect, decision) in card.buttons {
            let (top, _, _, _) = match decision {
                Decision::Affirmative => affirmative_colors(card.palette, false, false),
                Decision::Negative => negative_colors(card.palette, false, false),
            };
            let (_, _, want) = channels(top);
            let got = pixel(&canvas, (rect.left + rect.right) / 2, rect.top + 2);
            assert_eq!(got >> 24, 255, "a button is not opaque: {decision:?}");
            assert!(
                (got & 0xFF).abs_diff(u32::from(want)) <= 6,
                "a button is not its own colour: {decision:?} is {got:#x}, wanted {want}"
            );
        }
    }

    #[test]
    fn the_card_stands_in_the_middle_of_the_scrim_at_every_scale() {
        for dpi in [96, 120, 144, 192] {
            let frame_w = scale(920, dpi);
            let frame_h = scale(660, dpi);
            let layout = laid_out(dpi, frame_w, frame_h);
            let card_w = layout.body.width();
            let card_h = layout.body.height();

            // Centred: `|body.left - (frame_w - card_w)/2| <= 1.0`, same for top; left/top >= 0.
            assert!(
                (layout.body.left - (frame_w as f32 - card_w) * 0.5).abs() <= 1.0,
                "the card is not centred at {dpi} dpi: {:?}",
                layout.body
            );
            assert!((layout.body.top - (frame_h as f32 - card_h) * 0.5).abs() <= 1.0);
            assert!(layout.body.left >= 0.0 && layout.body.top >= 0.0);

            // heading/message inside body; `cancel` top-left and `delete` (right-1, bottom-1) pass
            // `pt_in_rect(body.pixels(), ...)`; `cancel.right <= delete.left`.
            for part in [layout.heading, layout.message] {
                assert!(
                    part.left >= layout.body.left as i32,
                    "{part:?} is off the card"
                );
                assert!(part.right <= layout.body.right as i32);
                assert!(part.bottom <= layout.body.bottom as i32);
            }
            let [(cancel, _), (delete, _)] = layout.buttons;
            assert!(pt_in_rect(layout.body.pixels(), cancel.left, cancel.top));
            assert!(pt_in_rect(
                layout.body.pixels(),
                delete.right - 1,
                delete.bottom - 1
            ));
            assert!(
                cancel.right <= delete.left,
                "the buttons overlap: {cancel:?} and {delete:?}"
            );

            // Badge disc inside body (`bx - r >= body.left`, `by - r >= body.top`); heading starts
            // below badge bottom (`heading.top >= by + r`) and inside body top.
            let [bx, by, r] = layout.badge;
            assert!(bx - r >= layout.body.left as i32);
            assert!(by - r >= layout.body.top as i32);
            assert!(
                layout.heading.top >= by + r,
                "the badge and the heading share a row: {:?} against {by}",
                layout.heading
            );
            assert!(layout.heading.top >= layout.body.top as i32);
        }
    }

    #[test]
    fn a_window_too_narrow_for_the_card_hugs_both_its_edges() {
        let layout = laid_out(96, 240, 660);
        assert!(layout.body.left >= 0.0);
        assert!(
            layout.body.right <= 240.0,
            "the card runs past the scrim: {:?}",
            layout.body
        );
        assert!(layout.body.width() >= 200.0);
    }

    #[test]
    fn the_answer_that_changes_nothing_is_the_one_the_keyboard_starts_on() {
        // Asserts button array order only: `buttons[0].1 == Negative` (left / Cancel),
        // `buttons[1].1 == Affirmative` (right / Delete). Initial keyboard focus
        // `focused: Decision::Negative` is set in `create`/`render_the_card`, not checked here
        // despite the test name.
        let layout = laid_out(96, 920, 660);
        assert_eq!(layout.buttons[0].1, Decision::Negative);
        assert_eq!(layout.buttons[1].1, Decision::Affirmative);
    }

    #[test]
    fn a_program_too_long_for_the_card_wraps_rather_than_running_off_it() {
        // Body text width at 96 dpi: `scale(CARD_WIDTH_LOGICAL, 96) - scale(44, 96)` (= card_w -
        // 2 * pad). Raw string path: literal backslashes (no escaping).
        let dpi = 96;
        let fonts = Fonts::make(dpi);
        let width = scale(CARD_WIDTH_LOGICAL, dpi) - scale(44, dpi);
        let line = format!(
            "Program: {}",
            r"C:\Program Files\Some Vendor With A Long Name\Another Folder\And Yet More Nesting\the-program-itself-with-a-very-long-name.exe"
        );
        let screen = unsafe { GetDC(HWND::default()) };
        let wrapped = wrap_run(screen, fonts.body, &line, width);
        let (widest, on_one_line) = {
            let mut widest = 0;
            for drawn in wrapped.split('\n') {
                widest = widest.max(measure(screen, fonts.body, drawn, width, DT_SINGLELINE).0);
            }
            let on_one_line = measure(screen, fonts.body, &line, scale(4000, dpi), DT_SINGLELINE).0;
            (widest, on_one_line)
        };
        let (_, wrapped_h) = measure(screen, fonts.body, &wrapped, width, DT_WORDBREAK);

        // Assertions: `on_one_line > width`; every wrapped line `<= width`; wrapped height >
        // `2 * scale(18, dpi)` (broken across lines).
        assert!(
            on_one_line > width,
            "the line was not too wide to begin with: {on_one_line} of {width}"
        );
        assert!(
            widest <= width,
            "a wrapped line is wider than the card: {widest} > {width}"
        );
        assert!(
            wrapped_h > scale(18, dpi) * 2,
            "the path was not broken across lines: {wrapped_h}px"
        );

        // Wrap only inserts line breaks (at spaces, or inside a word via `break_at`) and never
        // drops/adds letters: filtering `\n`, `\r` and spaces from `wrapped` equals the unfiltered
        // `line` filtered the same way.
        let letters = |run: &str| -> String {
            run.chars()
                .filter(|unit| !matches!(unit, '\n' | ' ' | '\r'))
                .collect()
        };
        assert_eq!(
            letters(&wrapped),
            letters(&line),
            "the wrap changed the words it was given"
        );
        // Blank paragraph preserved: `wrap_run("One\n\nTwo")` contains `"One\n\nTwo"`.
        let spaced = wrap_run(screen, fonts.body, "One\n\nTwo", width);
        let _ = unsafe { ReleaseDC(HWND::default(), screen) };
        assert!(spaced.contains("One\n\nTwo"), "{spaced:?}");
    }

    /// `break_at` cuts after the last separator inside the fitting prefix instead of mid-token
    /// when the prefix holds one: `after_a_separator.max(fitting)` previously always returned
    /// `fitting` because both grew together, so separator-preferred breaking never happened.
    #[test]
    fn a_word_too_wide_for_a_line_breaks_at_its_last_fitting_separator() {
        let dpi = 96;
        let fonts = Fonts::make(dpi);
        let screen = unsafe { GetDC(HWND::default()) };
        let word = "alpha-beta-gamma-WWWWWWWW";
        let prefix = "alpha-beta-ga";
        let width = measure(screen, fonts.body, prefix, scale(4000, dpi), DT_SINGLELINE).0;
        let cut = break_at(screen, fonts.body, word, width);
        let prefix_fits = fits(screen, fonts.body, prefix, width);
        let cut_fits = fits(screen, fonts.body, &word[..cut], width);
        let whole_fits = fits(screen, fonts.body, word, width);
        let _ = unsafe { ReleaseDC(HWND::default(), screen) };

        assert!(
            prefix_fits,
            "the measuring prefix does not fit its own width"
        );
        assert!(!whole_fits, "the fixture word already fits: {width}");
        assert!(cut_fits, "the cut prefix overflows the width it was cut to");
        assert_eq!(
            cut,
            "alpha-beta-".len(),
            "the cut is {:?}, not the last fitting separator",
            &word[..cut]
        );
    }

    /// A word that fits up to its last character wraps before that character instead of being
    /// emitted whole: every character, the last included, must satisfy `fits` (`break_at` used to
    /// count `next == word.len()` as fitting unconditionally).
    #[test]
    fn a_word_that_overflows_only_at_its_last_character_wraps_before_it() {
        let dpi = 96;
        let fonts = Fonts::make(dpi);
        let screen = unsafe { GetDC(HWND::default()) };
        let word = "abcdefWWWW";
        let fitting = "abcdefWWW";
        let width = measure(screen, fonts.body, fitting, scale(4000, dpi), DT_SINGLELINE).0;
        let cut = break_at(screen, fonts.body, word, width);
        let wrapped = wrap_run(screen, fonts.body, word, width);
        let widest = wrapped
            .split('\n')
            .map(|drawn| measure(screen, fonts.body, drawn, width, DT_SINGLELINE).0)
            .max()
            .unwrap_or(0);
        let whole_fits = fits(screen, fonts.body, word, width);
        let _ = unsafe { ReleaseDC(HWND::default(), screen) };

        assert!(!whole_fits, "the fixture word already fits: {width}");
        assert_eq!(
            cut,
            fitting.len(),
            "the overflowing final character was counted as fitting"
        );
        assert!(
            widest <= width,
            "a wrapped line overflows the width: {widest} > {width} ({wrapped:?})"
        );
        assert_eq!(wrapped.replace('\n', ""), word, "the wrap changed the word");
    }

    #[test]
    fn a_corner_of_the_card_is_carried_in_the_alpha_byte() {
        // Intent: a solid `fill` at radius 12 keeps corner (10,10) fully transparent (alpha 0),
        // centre opaque, and produces partial alpha along the edge; every pixel stays premultiplied.
        let mut canvas = Canvas::new(60, 60).expect("a screen device context");
        let body = Rect::around(10, 10, 50, 50);
        canvas.fill(body, 12.0, rgb(30, 34, 42), 1.0);

        let corner = canvas.pixels[10 * 60 + 10];
        assert_eq!(corner >> 24, 0, "the corner is not transparent");
        let middle = canvas.pixels[30 * 60 + 30];
        assert_eq!(middle >> 24, 255, "the card is not opaque");
        assert_eq!(middle & 0xFF, 42, "the card is not its own colour");
        assert!(
            canvas
                .pixels
                .iter()
                .any(|pixel| (1..255).contains(&(pixel >> 24))),
            "no edge of the card is anti-aliased"
        );
        // Premultiplied invariant: no channel (R, G, B) above the pixel's alpha.
        for pixel in canvas.pixels() {
            let alpha = (pixel >> 24) & 0xFF;
            assert!(((pixel >> 16) & 0xFF) <= alpha);
            assert!(((pixel >> 8) & 0xFF) <= alpha);
            assert!((pixel & 0xFF) <= alpha);
        }
    }

    /// `Fonts::make(96)` `button` and `body` read back as `LOGFONTW` with `lfWeight == FW_NORMAL`
    /// and `lfQuality == ANTIALIASED_QUALITY`; a `Cancel` run drawn with `fonts.button` has
    /// R == G == B at every pixel (max channel == coverage) and > 40 inked pixels.
    #[test]
    fn a_buttons_word_is_an_unbolded_run_read_back_as_one_coverage() {
        use windows::Win32::Graphics::Gdi::{GetObjectW, LOGFONTW};

        let fonts = Fonts::make(96);
        for font in [fonts.button, fonts.body] {
            let mut logfont = LOGFONTW::default();
            let read = unsafe {
                GetObjectW(
                    HGDIOBJ(font.0),
                    std::mem::size_of::<LOGFONTW>() as i32,
                    Some(&mut logfont as *mut _ as *mut c_void),
                )
            };
            assert_eq!(
                read as usize,
                std::mem::size_of::<LOGFONTW>(),
                "a font of the card's could not be read back"
            );
            assert_eq!(
                logfont.lfWeight, FW_NORMAL.0 as i32,
                "a run of the card's is not normal weight"
            );
            assert_eq!(
                logfont.lfQuality, ANTIALIASED_QUALITY,
                "a run of the card's is not grayscale anti-aliased"
            );
        }

        // Drawn with `fonts.button`: every glyph pixel has R == G == B, so max-channel read-back
        // equals coverage; > 40 inked pixels. ClearType would write three different channel
        // coverages and `Canvas::text`'s max() would overstate the ink.
        let dc = unsafe { GetDC(HWND::default()) };
        let mut bits: *mut c_void = ptr::null_mut();
        let (w, h) = (120, 28);
        let dib = unsafe {
            CreateDIBSection(dc, &top_down_bmi(w, h), DIB_RGB_COLORS, &mut bits, None, 0)
        };
        let Ok(dib) = dib else {
            panic!("a scratch surface");
        };
        unsafe { std::ptr::write_bytes(bits, 0, (w * h) as usize * 4) };
        let mem = unsafe { CreateCompatibleDC(dc) };
        let old_bitmap = unsafe { SelectObject(mem, HGDIOBJ(dib.0)) };
        let old_font = unsafe { SelectObject(mem, HGDIOBJ(fonts.button.0)) };
        unsafe {
            SetBkMode(mem, TRANSPARENT);
            SetTextColor(mem, rgb(255, 255, 255));
        }
        let mut run: Vec<u16> = "Cancel".encode_utf16().collect();
        let mut box_ = RECT {
            left: 0,
            top: 0,
            right: w,
            bottom: h,
        };
        unsafe {
            DrawTextW(
                mem,
                &mut run,
                &mut box_,
                DT_CENTER | DT_VCENTER | DT_SINGLELINE,
            )
        };

        let pixels = unsafe { std::slice::from_raw_parts(bits as *const u32, (w * h) as usize) };
        let mut inked = 0;
        for pixel in pixels.iter().copied() {
            let (red, green, blue) = ((pixel >> 16) & 0xFF, (pixel >> 8) & 0xFF, pixel & 0xFF);
            assert_eq!(
                (red, green),
                (green, blue),
                "a glyph pixel is not one coverage: {pixel:#x}"
            );
            if red > 0 {
                inked += 1;
            }
        }
        assert!(inked > 40, "the run drew almost nothing: {inked} pixels");

        unsafe {
            let _ = SelectObject(mem, old_font);
            let _ = SelectObject(mem, old_bitmap);
            let _ = DeleteDC(mem);
            let _ = DeleteObject(HGDIOBJ(dib.0));
            ReleaseDC(HWND::default(), dc);
        }
    }

    /// Border = fill inside a fill follows the corner arc: at 4 * 91 points along the four
    /// quarter-arc mid-lines, the 3x3 neighborhood sums >= 255 red (one full pixel of ring); the
    /// pixel above the box at `(left + 20, top - 1)` has alpha <= 32; a straight top edge has
    /// `above * 4 < on_edge` and `on_edge > 120`. WHY: a stroked band along a small arc thins below
    /// a pixel and leaves holes.
    #[test]
    fn the_ring_of_a_button_follows_its_corners() {
        let mut canvas = Canvas::new(80, 60).expect("a screen device context");
        let bounds = Rect::around(10, 10, 70, 50);
        let radius = 9.0_f32;
        let hairline = 1.0_f32;
        // White outer fill + black inner fill: the red channel *is* the ring's coverage (255 ring,
        // 0 inside/outside).
        canvas.fill(bounds, radius, rgb(255, 255, 255), 1.0);
        canvas.fill(bounds.inset(hairline), radius - hairline, rgb(0, 0, 0), 1.0);

        // Ring mid-line = outline inset by `hairline * 0.5` (box and corner radius shrunk alike);
        // sampled every 1 degree per quadrant.
        let inner = bounds.inset(hairline * 0.5);
        let arc = radius - hairline * 0.5;
        let (cx, cy) = (
            (inner.left + inner.right) * 0.5,
            (inner.top + inner.bottom) * 0.5,
        );
        let (hw, hh) = (inner.width() * 0.5, inner.height() * 0.5);
        // Each corner's arc centre and quadrant; outward direction is `(sx, sy)`.
        let corners = [
            (cx + (hw - arc), cy + (hh - arc), 1.0, 1.0),
            (cx - (hw - arc), cy + (hh - arc), -1.0, 1.0),
            (cx - (hw - arc), cy - (hh - arc), -1.0, -1.0),
            (cx + (hw - arc), cy - (hh - arc), 1.0, -1.0),
        ];
        let mut walked = 0;
        for (ax, ay, sx, sy) in corners {
            for step in 0..=90 {
                let angle = (step as f32) * std::f32::consts::FRAC_PI_2 / 90.0;
                let px = ax + sx * arc * angle.cos();
                let py = ay + sy * arc * angle.sin();
                // 3x3 box around the sampled point: sum of red >= 255 (one full pixel's worth of
                // ring); a hole would hold almost none.
                let (x0, y0) = (px.floor() as i32, py.floor() as i32);
                let mut ink = 0;
                for y in y0 - 1..=y0 + 1 {
                    for x in x0 - 1..=x0 + 1 {
                        ink += (canvas.pixels[(y * canvas.w + x) as usize] >> 16) & 0xFF;
                    }
                }
                assert!(
                    ink >= 255,
                    "the ring has a hole at ({px:.2}, {py:.2}): {ink} of ink around it"
                );
                walked += 1;
            }
        }
        assert_eq!(walked, 4 * 91);

        // Band is tight: row above the box (`bounds.top - 1`, col `left + 20`) alpha <= 32; centre
        // pixel red == 0 (black inner fill).
        let above =
            canvas.pixels[((bounds.top as i32 - 1) * canvas.w + bounds.left as i32 + 20) as usize];
        assert!(
            (above >> 24) <= 32,
            "the ring is smeared outside the box: alpha {}",
            above >> 24
        );
        let middle = canvas.pixels[((bounds.top + bounds.bottom) as i32 / 2 * canvas.w
            + (bounds.left + bounds.right) as i32 / 2) as usize];
        assert_eq!(
            (middle >> 16) & 0xFF,
            0,
            "the fill is not the button's own colour"
        );

        // Straight edge: `above * 4 < on_edge` (a 1-px AA ramp leaves under a quarter of the edge's
        // ink above it) and `on_edge > 120`.
        let column = bounds.left as i32 + 30;
        let top = bounds.top as i32;
        let above = (canvas.pixels[((top - 1) * canvas.w + column) as usize] >> 16) & 0xFF;
        let on_edge = (canvas.pixels[(top * canvas.w + column) as usize] >> 16) & 0xFF;
        assert!(
            above * 4 < on_edge,
            "the border is smeared off its edge: {above} above against {on_edge} on it"
        );
        assert!(
            on_edge > 120,
            "the top edge is not a pixel of border: {on_edge} (above {above})"
        );
    }

    #[test]
    fn a_scrim_leaves_the_window_behind_it_showing() {
        let mut canvas = Canvas::new(40, 40).expect("a screen device context");
        let p = Palette::of(TextTheme::Dark);
        canvas.fill(Rect::around(0, 0, 40, 40), 0.0, p.page, SCRIM_SHARE);
        let pixel = canvas.pixels[20 * 40 + 20];
        let alpha = ((pixel >> 24) & 0xFF) as f32 / 255.0;
        assert!(
            (alpha - SCRIM_SHARE).abs() < 0.02,
            "the scrim is opaque over the window it belongs to: {alpha}"
        );
    }

    #[test]
    fn the_card_and_both_of_its_buttons_read_in_both_themes() {
        for theme in [TextTheme::Dark, TextTheme::Light] {
            let p = Palette::of(theme);

            // `p.label` vs `p.card` and the card's top sheen (dark `mix(card, white, 6)`, light
            // `mix(card, white, 40)`): >= 7.0:1 on both surfaces.
            let sheen = if theme == TextTheme::Dark {
                mix(p.card, rgb(255, 255, 255), 6)
            } else {
                mix(p.card, rgb(255, 255, 255), 40)
            };
            for surface in [p.card, sheen] {
                assert!(
                    contrast_ratio(p.label, surface) >= 7.0,
                    "{theme:?} heading contrast {:.2} < 7.0",
                    contrast_ratio(p.label, surface)
                );
            }

            // Both buttons' `ink` vs both gradient stops in idle, hovered and pressed (not
            // hover+press) >= 4.5:1.
            for (hovered, pressed) in [(false, false), (true, false), (false, true)] {
                let (top, bottom, _, ink) = affirmative_colors(p, hovered, pressed);
                for stop in [top, bottom] {
                    assert!(
                        contrast_ratio(ink, stop) >= 4.5,
                        "{theme:?} delete ink {:.2} < 4.5 (hov={hovered}, prs={pressed})",
                        contrast_ratio(ink, stop)
                    );
                }
                let (top, bottom, _, ink) = negative_colors(p, hovered, pressed);
                for stop in [top, bottom] {
                    assert!(
                        contrast_ratio(ink, stop) >= 4.5,
                        "{theme:?} cancel ink {:.2} < 4.5 (hov={hovered}, prs={pressed})",
                        contrast_ratio(ink, stop)
                    );
                }
            }

            // Badge mark `p.danger_text` vs disc `p.danger_bg` >= 3.0:1.
            assert!(
                contrast_ratio(p.danger_text, p.danger_bg) >= 3.0,
                "{theme:?} badge mark contrast {:.2} < 3.0",
                contrast_ratio(p.danger_text, p.danger_bg)
            );
        }
    }

    /// WCAG 2.x relative luminance of a sRGB `COLORREF` (linearized, 0.2126/0.7152/0.0722).
    fn relative_luminance(c: COLORREF) -> f32 {
        let lin = |ch: u8| -> f32 {
            let s = f32::from(ch) / 255.0;
            if s <= 0.04045 {
                s / 12.92
            } else {
                ((s + 0.055) / 1.055).powf(2.4)
            }
        };
        let (r, g, b) = channels(c);
        0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)
    }

    fn contrast_ratio(a: COLORREF, b: COLORREF) -> f32 {
        let la = relative_luminance(a);
        let lb = relative_luminance(b);
        let (hi, lo) = if la >= lb { (la, lb) } else { (lb, la) };
        (hi + 0.05) / (lo + 0.05)
    }
}
