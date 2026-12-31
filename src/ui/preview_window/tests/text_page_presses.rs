//! Key presses on a pinned text page: cost and semantics. A caret move reads the held document (no
//! disk stat), a backlog of presses drains into one caret move and at most one repaint, the focus
//! rule (body press focuses the page; caption press unfocuses) decides whether walk keys belong to
//! the page or the folder, and read keys keep working while unfocused.

use super::*;

/// Test page of a real text file, drawn once (`text_preview::render_scrolled`) so the document
/// cache is warm; restores the `CURRENT_MEDIA` slot it replaced on drop.
pub(super) struct PageOfAFile {
    /// Media slot value before this page, put back on drop.
    was: Option<MediaData>,
}

impl PageOfAFile {
    /// Stands a page of `lines` numbered lines at `std::env::temp_dir()/rhp-text-page-presses/<label>.txt`,
    /// drawn at 200x100 in `MarkdownMode::Source`/`TextTheme::Light`/`full_mode` (a screenful is a
    /// handful of lines so a caret reaches the bottom quickly); takes the previous `CURRENT_MEDIA`
    /// slot into the guard.
    pub(super) fn put(label: &str, lines: usize) -> Self {
        let root = std::env::temp_dir().join("rhp-text-page-presses");
        std::fs::create_dir_all(&root).expect("a fixture directory");
        let path = root.join(format!("{label}.txt"));
        let text: String = (0..lines)
            .map(|line| format!("// line {line} of a page a press is measured on\n"))
            .collect();
        std::fs::write(&path, text).expect("a written page");

        let was = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

        let options = TextPreviewOptions {
            theme: TextTheme::Light,
            markdown_mode: MarkdownMode::Source,
            font_scale_percent: 100,
            full_mode: true,
        };
        let frame = text_preview::render_scrolled(
            &path,
            0,
            200,
            100,
            TEST_SCREEN_HEIGHT,
            options,
            None,
            None,
        )
        .expect("a drawn page");

        let mut media = create_loading_media(200, 100);
        media.media_type = MediaType::Text;
        media.frames[0] = Arc::new(ImageFrame::new(frame.pixels, frame.width, frame.height, 0));
        media.text_state = Some(TextPreviewState {
            path: path.clone(),
            options,
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            width: 200,
            height: 100,
            first_line: frame.first_line,
            visible_lines: frame.visible_lines,
            scrollable_lines: frame.scrollable_lines,
            scrollbar: frame.scrollbar,
            dragging: false,
            lines: frame.lines,
            selection: None,
            selecting: false,
            focused: false,
            caret: Some((0, 0)),
            caret_goal: None,
            caret_blink: text_find_field::CaretBlink::default(),
            pending_caret: Vec::new(),
            word_drag: None,
            click_run: None,
            drag_pointer: None,
            find: FindState::default(),
        });

        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            *slot = Some(media);
        }

        let _ = &path;
        Self { was }
    }

    /// Document line of `text_caret::caret_now()`, if any.
    fn caret_line(&self) -> Option<usize> {
        text_caret::caret_now().map(|place| place.0)
    }

    /// Queued caret moves not yet settled (`TextPreviewState::pending_caret.len()`).
    fn queued(&self) -> usize {
        CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| {
                media
                    .as_ref()
                    .and_then(|media| media.text_state.as_ref())
                    .map(|state| state.pending_caret.len())
            })
            .unwrap_or(0)
    }

    /// The page's current selection (`TextPreviewState::selection`), if any.
    fn selection(&self) -> Option<text_preview::Selection> {
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .and_then(|state| state.selection)
        })
    }

    /// Body press — the only way caret keys become the page's: `text_selection::begin_text_selection`
    /// sets `focused = true` and puts the caret at the press point.
    fn press_page(&self, x: i32, y: i32) {
        assert!(
            begin_text_selection(x, y),
            "a press on the page's own text is the page's to answer"
        );
    }

    /// Frame point one pixel inside `place`'s character cell at its vertical middle:
    /// `text_preview::position_in` resolves it back to `place` (`text_preview::caret_rect`).
    fn point_at(&self, place: (usize, usize)) -> (i32, i32) {
        let rect = CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| {
                media.as_ref().and_then(|media| {
                    media
                        .text_state
                        .as_ref()
                        .and_then(|state| text_preview::caret_rect(&state.lines, place))
                })
            })
            .expect("the page draws a character at that place");

        (rect.left + 1, (rect.top + rect.bottom) / 2)
    }

    /// `PinJob::Walk::step` taken from `PIN_JOBS.0`, so the next ask sees an empty slot.
    fn walked_step(&self) -> Option<i32> {
        self.take_the_job().and_then(|job| match job {
            PinJob::Walk { step, .. } => Some(step),
            _ => None,
        })
    }

    /// `PinJob::Walk::to_the_end` taken from `PIN_JOBS.0`: `Some(false)` = playlist start,
    /// `Some(true)` = playlist end, `None` for a step ask.
    fn walked_jump(&self) -> Option<bool> {
        self.take_the_job().and_then(|job| match job {
            PinJob::Walk { to_the_end, .. } => to_the_end,
            _ => None,
        })
    }

    /// Takes the pending planner job from `PIN_JOBS.0` (`PinJob`).
    fn take_the_job(&self) -> Option<PinJob> {
        PIN_JOBS
            .0
            .lock()
            .ok()
            .and_then(|mut pending| pending.take())
    }

    /// First document line the frame shows (`TextPreviewState::first_line`).
    fn first_line(&self) -> Option<usize> {
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| state.first_line)
        })
    }

    /// Queues `PinCommand::CaretDown` the way the pin window does (`ask_pin`).
    fn queue_down(&self) {
        ask_pin(PinCommand::CaretDown);
    }

    /// Runs one `pin_command_request` drain (navigating = true, no anchor) like the tick and
    /// returns its `wait`: `Some(PinWait)` when a walk/jump ask was queued for the planner, `None`
    /// when the focused caret consumed every press (or nothing armed a wait).
    fn answer_left_presses(&self) -> Option<PinWait> {
        let mut request = None;
        let mut wait = None;
        let mut started = None;
        let mut offset = 0.0;
        let mut paused = None;
        unsafe {
            pin_command_request(
                HWND(0x1000 as *mut _),
                &mut request,
                &mut wait,
                &mut started,
                &mut offset,
                &mut paused,
                true,
                None,
            );
        }
        wait
    }

    /// `queue_down` then `answer_left_presses`: one Down press answered at once.
    fn press_down(&self) {
        self.queue_down();
        self.answer_left_presses();
    }

    /// Runs `text_caret::settle` for the fake hwnd 0x1000, as the tick settles queued moves.
    fn settle(&self) {
        unsafe {
            text_caret::settle(HWND(0x1000 as *mut _));
        }
    }
}

impl Drop for PageOfAFile {
    fn drop(&mut self) {
        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            *slot = self.was.take();
        }
    }
}

/// Test pin guard: stands `PinnedPreview::for_test()` (so `pin_command_request`/`pinned()` see a
/// pin up) and restores the previous pin on drop.
struct APinForThePage(Option<PinnedPreview>);

impl APinForThePage {
    fn stand() -> Self {
        let previous = take_pin_for_a_test();
        stand_pin(Some(PinnedPreview::for_test()));
        Self(previous)
    }
}

impl Drop for APinForThePage {
    fn drop(&mut self) {
        stand_pin(self.0.take());
    }
}

/// A caret move on a displayed page reads its held document, not the disk: after the render that
/// put the page up paid the stat, three `CaretDown` presses + settles leave
/// `text_preview::document_stat_count()` unchanged (moves resolve through
/// `src/text/text_preview/document.rs::drawn_lines_held` -> `document_held`, no `fs::metadata`), and
/// the caret moved down (asserted `Some(3)`) so the measured road is the one exercised.
#[test]
fn a_warm_caret_move_reads_nothing_from_the_disk() {
    let _room = the_room_to_itself();
    let page = PageOfAFile::put("stat", 40);
    let _pin = APinForThePage::stand();
    TEXT_PREVIEW_HOLDING.store(true, Ordering::Release);

    // Body press: the only way `page_has_focus()` becomes true; it reads no document stat.
    page.press_page(5, 5);

    // Baseline after `render_scrolled`: everything below must add no document stat.
    let stats = text_preview::document_stat_count();

    for _ in 0..3 {
        page.press_down();
        page.settle();
    }

    assert_eq!(
        page.caret_line(),
        Some(3),
        "the presses moved the caret, so the road below is the one that was measured"
    );
    assert_eq!(
        text_preview::document_stat_count(),
        stats,
        "no press asked the disk whether the file had changed: the page already has its document, \
         and a move is a question about the page"
    );

    TEXT_PREVIEW_HOLDING.store(false, Ordering::Release);
}

/// A backlog of queued presses drains into one caret move and at most one frame repaint: five
/// `CaretDown` commands queued before one `pin_command_request` move the caret five lines in press
/// order, and `settle` adds at most one to `text_preview::frame_render_count()`.
/// WHY: key repeat outpaces drawing; one press answered per tick leaves the caret moving after the
/// hand stops (`pin_command_request` drains caret moves; `text_caret::settle` applies the batch).
#[test]
fn a_backlog_of_presses_is_one_move_of_the_caret_and_one_frame() {
    let _room = the_room_to_itself();
    let page = PageOfAFile::put("backlog", 40);
    let _pin = APinForThePage::stand();
    TEXT_PREVIEW_HOLDING.store(true, Ordering::Release);

    page.press_page(5, 5);

    let frames = text_preview::frame_render_count();
    for _ in 0..5 {
        page.queue_down();
    }
    page.answer_left_presses();
    page.settle();

    assert_eq!(
        page.caret_line(),
        Some(5),
        "five presses are five lines, in the order they were pressed"
    );
    assert!(
        text_preview::frame_render_count() - frames <= 1,
        "and they are drawn as one frame, however many presses made them"
    );

    TEXT_PREVIEW_HOLDING.store(false, Ordering::Release);
}

/// Eight `CaretDown` presses plus settles (at least one scrolls: `first_line > 0`) average under
/// 10 ms — under a 60 Hz frame (16.7 ms). The budget is coarse on purpose (test machine != reader
/// machine), but a press that stats/re-reads the document, restyles it or paints a screenful twice
/// blows past it.
#[test]
fn a_caret_press_costs_less_than_a_frame() {
    let _room = the_room_to_itself();
    let page = PageOfAFile::put("cost", 40);
    let _pin = APinForThePage::stand();
    TEXT_PREVIEW_HOLDING.store(true, Ordering::Release);

    page.press_page(5, 5);

    let mut took = Vec::new();
    for _ in 0..8 {
        let began = Instant::now();
        page.press_down();
        page.settle();
        took.push(began.elapsed());
    }

    let average = took.iter().sum::<Duration>() / took.len() as u32;
    assert!(
        average < Duration::from_millis(10),
        "a press took {average:?} on average, and a page that answers a key a frame late is a \
         caret the reader is waiting for (the presses: {took:?})"
    );

    assert!(
        page.first_line().is_some_and(|first| first > 0),
        "and one of them scrolled the page, which is the press this measures"
    );

    TEXT_PREVIEW_HOLDING.store(false, Ordering::Release);
}

/// A caption chevron (`CaptionButton::Next`) and the card menu's `Next File` row both ask
/// `PinCommand::NextFile` over a text page: the folder walk, never the page caret. Each press arms
/// the loop's walk wait (`answer_left_presses().is_some()`), queues no caret move (`pending_caret`
/// stays 0), and leaves the caret where it was (`PinCommand::NextFile` -> `step_pinned_file` in
/// `src/ui/preview_window/pin_geometry.rs::pin_command_request`).
#[test]
fn a_caption_chevron_and_a_menu_row_step_the_folder_over_a_page_of_text() {
    let _room = the_room_to_itself();
    let page = PageOfAFile::put("walk", 40);
    let _pin = APinForThePage::stand();
    TEXT_PREVIEW_HOLDING.store(true, Ordering::Release);

    // 800 px fits the whole caption row; `pin_chrome::button_boxes` keeps the rightmost buttons
    // and drops `Previous`/`Next` first on a narrow pin.
    let mut pin = PinnedPreview::for_test();
    pin.content = (100, 100, 800, 300);
    stand_pin(Some(pin));

    let queued = || {
        CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| {
                media
                    .as_ref()
                    .and_then(|media| media.text_state.as_ref())
                    .map(|state| state.pending_caret.len())
            })
            .unwrap_or(0)
    };
    // One `pin_command_request` drain per press, as the tick does; returns the walk wait it armed.
    let answer_left_presses = || {
        let mut request = None;
        let mut wait = None;
        let mut started = None;
        let mut offset = 0.0;
        let mut paused = None;
        unsafe {
            pin_command_request(
                HWND(0x1000 as *mut _),
                &mut request,
                &mut wait,
                &mut started,
                &mut offset,
                &mut paused,
                true,
                None,
            );
        }
        wait
    };

    let stood = page.caret_line();

    let (x, y) = super::ws_k_chrome_nav::a_caption_button_point(pin_chrome::CaptionButton::Next);
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the caption's walk is the caption's to answer"
    );
    let window = super::pin_input::CapturingWindow::around(RecordedPinWindow::new(0x1000));
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "and its release asks the step"
    );
    let asked = take_pin_command();
    assert_eq!(
        asked,
        Some(PinCommand::NextFile),
        "a chevron is the folder's, whatever page the pin holds"
    );
    // Re-queue the command the press asked for, as the window does, then drain it.
    ask_pin(asked.expect("the press asked for a step"));
    assert!(
        answer_left_presses().is_some(),
        "so the loop asked the folder for the next file"
    );
    assert_eq!(queued(), 0, "and the press queued no move of the page");

    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }

    // Menu `Next File` row found by label, not row arithmetic.
    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::Body) };
    let paint = pinned_menu_geometry().expect("the menu is up");
    let row = paint
        .rows
        .iter()
        .position(|row| row.label == "Next File")
        .expect("the panel holds the walk's row");
    let band = paint
        .popup
        .bands
        .iter()
        .find(|band| band.answers == row)
        .expect("the row is laid out in a band");
    let (x, y) = (
        (paint.popup.panel.left + paint.popup.panel.right) / 2,
        band.top + band.height / 2,
    );
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the row is the menu's"
    );
    let asked = take_pin_command();
    assert_eq!(
        asked,
        Some(PinCommand::NextFile),
        "and the row is the same walk the chevron asks for"
    );
    ask_pin(asked.expect("the row asked for a step"));
    assert!(
        answer_left_presses().is_some(),
        "which the loop asks the folder for"
    );
    assert_eq!(queued(), 0, "and neither press queued a caret move");
    assert_eq!(page.caret_line(), stood, "so the caret is where it stood");

    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }
    TEXT_PREVIEW_HOLDING.store(false, Ordering::Release);
}

/// First point in the caption that is neither a caption button (`pin_chrome::button_at`) nor a
/// resize edge (`PinnedPreview::resize_edge`): the empty drag area of the title bar, a press that
/// carries the window.
fn a_caption_drag_area_point() -> (i32, i32) {
    let caption = pinned_caption_geometry().expect("a pin with a caption above it");
    let framed = caption.frame != PinFrame::None;

    (0..caption.height)
        .flat_map(|y| (0..caption.width).map(move |x| (x, y)))
        .find(|(x, y)| {
            pin_chrome::button_at(
                *x,
                *y,
                caption.width,
                caption.height,
                caption.dpi,
                framed,
                caption.full_mode_offered,
            )
            .is_none()
                && !pin_state().is_some_and(|pinned| {
                    pinned
                        .pin()
                        .is_some_and(|pin| pin.resize_edge(*x, *y).is_some())
                })
        })
        .expect("this caption draws an empty drag area")
}

/// Midpoint of the page's own scrollbar track, in frame coordinates (`TextPreviewState::scrollbar`).
fn a_scrollbar_point() -> (i32, i32) {
    let scrollbar = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .and_then(|state| state.scrollbar)
        })
        .expect("a page longer than its box draws a scrollbar");
    let (left, top, right, bottom) = scrollbar.track;

    ((left + right) / 2, (top + bottom) / 2)
}

/// An unfocused text page (`text_caret::page_has_focus()` false) walks the folder with every
/// caret-capable key: four arrows (`Next`/`Previous`/`CaretDown`/`CaretUp`), two page keys
/// (`PageOn`/`PageBack`) and two ends (`PageTop`/`PageBottom`). Each arms the loop walk wait, queues
/// a `PinJob::Walk` in `PIN_JOBS` with the expected `step` or `to_the_end`, and leaves
/// `pending_caret` at 0; the caret does not move.
///
/// CONTRACT: `Home`/`End` (`PageTop`/`PageBottom`) are jumps, not steps: `jump_pinned_file` queues
/// `PinJob::Walk { step: 0, to_the_end: Some(false|true) }` because a `-1` step from a wrapping
/// playlist's head lands on the last file (`pin_command_request`).
#[test]
fn an_unfocused_page_walks_the_folder_with_every_walk_key() {
    let _room = the_room_to_itself();
    let page = PageOfAFile::put("walk-unfocused", 40);
    let _pin = APinForThePage::stand();
    TEXT_PREVIEW_HOLDING.store(true, Ordering::Release);

    assert!(
        !text_caret::page_has_focus(),
        "a page that has just been pinned is nobody's focus"
    );

    for (command, step) in [
        (PinCommand::Next, 1),
        (PinCommand::CaretDown, 1),
        (PinCommand::PageOn, 1),
        (PinCommand::Previous, -1),
        (PinCommand::CaretUp, -1),
        (PinCommand::PageBack, -1),
    ] {
        ask_pin(command);
        assert!(
            page.answer_left_presses().is_some(),
            "{command:?} over a page nobody has pressed into is the folder's"
        );
        assert_eq!(
            page.walked_step(),
            Some(step),
            "{command:?} asked the folder for that file"
        );
        assert_eq!(
            page.queued(),
            0,
            "{command:?} queued no move of a page that has no focus"
        );
    }

    // Ends are walk jumps (playlist first/last), not steps along the order.
    for (command, to_the_end) in [(PinCommand::PageTop, false), (PinCommand::PageBottom, true)] {
        ask_pin(command);
        assert!(
            page.answer_left_presses().is_some(),
            "{command:?} over a page nobody has pressed into is the folder's"
        );
        assert_eq!(
            page.walked_jump(),
            Some(to_the_end),
            "{command:?} asked the folder for the end of its playlist"
        );
        assert_eq!(
            page.queued(),
            0,
            "{command:?} queued no move of a page that has no focus"
        );
    }

    assert_eq!(
        page.caret_line(),
        Some(0),
        "and the caret the page was drawn with has not moved"
    );

    TEXT_PREVIEW_HOLDING.store(false, Ordering::Release);
}

/// Focus hand-off: a body press (`begin_text_selection`) makes `page_has_focus()` true so
/// `PinCommand::Next` is consumed by the caret (queued 1, `answer_left_presses()` None); a press on
/// the caption — empty drag area or caption button — calls `text_caret::unfocus_page`, returning
/// `Next` to the folder walk (queued 0, wait Some).
#[test]
fn a_page_press_takes_the_focus_and_a_caption_press_gives_it_back() {
    let _room = the_room_to_itself();
    let page = PageOfAFile::put("focus", 40);
    let _pin = APinForThePage::stand();
    TEXT_PREVIEW_HOLDING.store(true, Ordering::Release);

    // 800 px fits the whole caption row (narrow pins drop `Previous`/`Next` first).
    let mut pin = PinnedPreview::for_test();
    pin.content = (100, 100, 800, 300);
    stand_pin(Some(pin));

    let hwnd = HWND(0x1000 as *mut _);

    // Unfocused at start: `Next` walks the folder, nothing queued for the caret.
    ask_pin(PinCommand::Next);
    assert!(
        page.answer_left_presses().is_some(),
        "an unfocused page walks"
    );
    assert_eq!(page.queued(), 0, "and queues nothing of its own");

    // Body press: the page takes the focus and the arrow with it.
    page.press_page(5, 5);
    assert!(
        text_caret::page_has_focus(),
        "a press in the page is what gives it the focus"
    );
    ask_pin(PinCommand::Next);
    assert!(
        page.answer_left_presses().is_none(),
        "a focused page answers the arrow rather than walking the folder"
    );
    assert_eq!(
        page.queued(),
        1,
        "and what it did was queue a move of the caret"
    );
    page.settle();

    // Caption drag area: focus released, arrow walks again.
    let (x, y) = a_caption_drag_area_point();
    assert!(
        unsafe { pinned_press(hwnd, x, y) },
        "a hand on the caption is the caption's to answer"
    );
    assert!(
        !text_caret::page_has_focus(),
        "a press on the caption gives the page's focus up"
    );
    ask_pin(PinCommand::Next);
    assert!(
        page.answer_left_presses().is_some(),
        "so the arrow is the folder's again"
    );
    assert_eq!(page.queued(), 0, "and the page queued nothing");
    page.walked_step();

    // Caption button: same unfocus on the caption-band press.
    page.press_page(5, 5);
    assert!(text_caret::page_has_focus());
    let (x, y) = super::ws_k_chrome_nav::a_caption_button_point(pin_chrome::CaptionButton::Next);
    assert!(unsafe { pinned_press(hwnd, x, y) });
    assert!(
        !text_caret::page_has_focus(),
        "a caption button gives the focus up too"
    );
    ask_pin(PinCommand::Next);
    assert!(
        page.answer_left_presses().is_some(),
        "and the arrow walks the folder from there"
    );

    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }
    TEXT_PREVIEW_HOLDING.store(false, Ordering::Release);
}

/// Only a caption-band press unfocuses the page (`text_caret::unfocus_page`): a press on the page's
/// scrollbar (declined by `pinned_press`; the window procedure starts a scrollbar drag from
/// `pointer::text_scroll_drag_target`) and a press in the find bar's query (`text_find::press`)
/// leave `page_has_focus()` true, so `Next` stays the caret's (queued 1, wait None).
#[test]
fn a_press_on_the_scrollbar_or_the_find_bar_leaves_the_page_focused() {
    let _room = the_room_to_itself();
    let page = PageOfAFile::put("scroll-and-bar", 40);
    let _pin = APinForThePage::stand();
    TEXT_PREVIEW_HOLDING.store(true, Ordering::Release);

    let mut pin = PinnedPreview::for_test();
    pin.content = (100, 100, 800, 300);
    stand_pin(Some(pin));

    let hwnd = HWND(0x1000 as *mut _);
    page.press_page(5, 5);
    assert!(text_caret::page_has_focus());

    // Frame point on the scrollbar; add the caption band for the client point `pinned_press` takes.
    let (x, y) = a_scrollbar_point();
    let caption = pinned_caption_geometry()
        .expect("a pin with a caption above it")
        .height;
    assert!(
        !unsafe { pinned_press(hwnd, x, y + caption) },
        "a press on the scrollbar is neither the caption's nor the window's to carry"
    );
    assert!(
        text_caret::page_has_focus(),
        "so the page keeps the focus a press in it gave"
    );
    ask_pin(PinCommand::Next);
    assert!(
        page.answer_left_presses().is_none(),
        "and the arrow is still the caret's"
    );
    assert_eq!(page.queued(), 1);
    page.settle();

    // Find bar query; `pin_chrome::find_bar_layout` floats the card at the page's top-right.
    text_find::open_text_find();
    unsafe { text_find::settle(hwnd) };
    let card = text_find::find_bar()
        .expect("the card the bar is drawn in")
        .card;
    let (x, y) = (
        (card.query.left + card.query.right) / 2,
        (card.query.top + card.query.bottom) / 2,
    );
    assert!(text_find::press(x, y), "a press in the query is the bar's");
    assert!(
        text_caret::page_has_focus(),
        "and a press on the bar leaves the page focused"
    );

    // Bar closed again: the arrow is still the focused page's.
    text_find::note(FindEdit::Close);
    unsafe { text_find::settle(hwnd) };
    ask_pin(PinCommand::Next);
    assert!(
        page.answer_left_presses().is_none(),
        "the page answers the arrow it was pressed into for"
    );
    assert_eq!(page.queued(), 1, "which is a move of its caret");

    TEXT_PREVIEW_HOLDING.store(false, Ordering::Release);
}

/// `text_caret::caret_mark()` is `None` while unfocused (fresh page or after a caption press) and
/// draws where the caret stands when focused; unfocus keeps `text_caret::caret_now()`, and a press
/// at the caret's own point (`PageOfAFile::point_at`) re-draws the bar at the same place.
#[test]
fn the_caret_is_drawn_only_while_the_page_has_the_focus() {
    let _room = the_room_to_itself();
    let page = PageOfAFile::put("caret-drawn", 40);
    let _pin = APinForThePage::stand();
    TEXT_PREVIEW_HOLDING.store(true, Ordering::Release);

    let mut pin = PinnedPreview::for_test();
    pin.content = (100, 100, 800, 300);
    stand_pin(Some(pin));

    assert!(
        text_caret::caret_mark().is_none(),
        "a page nobody has pressed into draws no caret, though it holds one"
    );

    page.press_page(5, 5);
    let drawn = text_caret::caret_mark().expect("a focused page draws the caret it holds");
    assert!(drawn.lit, "and it is solid from the press that put it down");

    // Move 8 characters along so the re-press has a moved caret to land on.
    for _ in 0..8 {
        ask_pin(PinCommand::Next);
        page.answer_left_presses();
    }
    page.settle();
    let stood = text_caret::caret_mark()
        .expect("the caret is drawn where the moves left it")
        .at;

    let (x, y) = a_caption_drag_area_point();
    assert!(unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) });
    assert!(
        text_caret::caret_mark().is_none(),
        "a press on the caption draws no caret"
    );
    assert_eq!(
        text_caret::caret_now(),
        Some(stood),
        "and the caret is still the page's, where it was left"
    );

    let (x, y) = page.point_at(stood);
    page.press_page(x, y);
    assert_eq!(
        text_caret::caret_mark()
            .expect("the page draws the caret again")
            .at,
        stood,
        "a press at the caret's own coordinates draws it where it stood"
    );

    TEXT_PREVIEW_HOLDING.store(false, Ordering::Release);
}

/// Read keys ignore `page_has_focus()`: an unfocused page (word selected, then caption press) still
/// answers `F3` (`PinCommand::FindNext` -> `find_next_in_text_preview` selects the next occurrence),
/// `Ctrl`+`A` (`select_all_text_preview` -> anchor `(0, 0)`) and `Ctrl`+`F` (`open_text_find` opens
/// the bar). `Ctrl`+`C` (`text_preview_copy_requested`) is gated on a selection and pin focus, not
/// page focus; not exercised here (real clipboard).
/// XREF: `src/ui/preview_window/text_selection.rs::{find_next_in_text_preview, select_all_text_preview, text_preview_copy_requested}`,
/// `src/ui/preview_window/text_find.rs::{open_text_find, is_open}`.
#[test]
fn a_read_key_is_still_answered_while_the_page_is_unfocused() {
    let _room = the_room_to_itself();
    let page = PageOfAFile::put("read-keys", 40);
    let _pin = APinForThePage::stand();
    TEXT_PREVIEW_HOLDING.store(true, Ordering::Release);

    // 800 px fits the whole caption row (narrow pins drop `Previous`/`Next` first).
    let mut pin = PinnedPreview::for_test();
    pin.content = (100, 100, 800, 300);
    stand_pin(Some(pin));

    let hwnd = HWND(0x1000 as *mut _);

    // Select a word (double body press via `begin_text_selection`), then caption-press to unfocus;
    // the selection survives unfocus and is the needle `F3` searches from.
    let (x, y) = page.point_at((0, 3));
    page.press_page(x, y);
    page.press_page(x, y);
    let taken = page
        .selection()
        .expect("a second press takes the word under it");
    assert!(
        !taken.is_empty(),
        "which is a selection rather than a place"
    );
    let (x, y) = a_caption_drag_area_point();
    assert!(unsafe { pinned_press(hwnd, x, y) });
    assert!(
        !text_caret::page_has_focus(),
        "the caption gave the page's focus up"
    );
    assert_eq!(
        page.selection(),
        Some(taken),
        "and the selection it was left with is untouched"
    );

    // `F3` -> `PinCommand::FindNext` through the loop; find bar closed -> next match ahead.
    ask_pin(PinCommand::FindNext);
    page.answer_left_presses();
    let found = page.selection().expect("the page still holds a selection");
    assert_ne!(
        found, taken,
        "`F3` took the selection to the next place it is found"
    );
    assert!(
        (found.anchor.0, found.anchor.1) > (taken.anchor.0, taken.anchor.1),
        "which is ahead of it in the document, and found with no focus on the page"
    );

    // `Ctrl`+`A` handler the tick calls: whole page selected from `(0, 0)`.
    unsafe { select_all_text_preview(hwnd) };
    assert_eq!(
        page.selection().map(|all| all.anchor),
        Some((0, 0)),
        "the whole page is selected from its beginning"
    );

    // `Ctrl`+`F` handler: the bar opens over the unfocused page.
    text_find::open_text_find();
    assert!(
        text_find::is_open(),
        "the bar comes up over a page nobody has pressed into"
    );

    TEXT_PREVIEW_HOLDING.store(false, Ordering::Release);
}
