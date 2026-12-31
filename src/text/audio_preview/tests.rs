use super::*;
use crate::readers::audio_track::Player;

fn card() -> Card {
    Card {
        name: "Kind of Blue - So What".to_string(),
        facts: vec![
            Fact {
                text: "FLAC".to_string(),
                kind: FactKind::Format,
            },
            Fact {
                text: "44.1 kHz".to_string(),
                kind: FactKind::Reading,
            },
            Fact {
                text: "stereo".to_string(),
                kind: FactKind::Note,
            },
            Fact {
                text: "1006 kbps".to_string(),
                kind: FactKind::Reading,
            },
            Fact {
                text: "12.3 MB".to_string(),
                kind: FactKind::Note,
            },
        ],
        duration: Some(562.0),
        elapsed: Some(67.0),
        name_offset: 0,
        facts_offset: 0,
        beat: 0.0,
        controls: None,
    }
}

/// Pinned card fixture: hover card plus `CardChrome` controls (`detached`/`playing` false,
/// `volume: 40`, `hovered`/`pressed: None`, `window_buttons`/`always_on_top` true).
fn pinned() -> Card {
    Card {
        controls: Some(CardChrome {
            detached: false,
            playing: false,
            volume: 40,
            hovered: None,
            pressed: None,
            window_buttons: true,
            always_on_top: true,
        }),
        ..card()
    }
}

/// Page for `card` at box width `width` with `name_offset = offset` and test `options()`;
/// name runs are clipped to their box and scrolled via `origin`
/// (see `src/text/audio_preview/page.rs::build_page`).
fn scrolled(card: &Card, width: u32, offset: i32) -> Page {
    scrolled_at(card, width, offset, options())
}

/// `scrolled` with explicit `AudioPreviewOptions` (e.g. another share's `font_scale_percent`;
/// XREF: `src/ui/preview_window/dimensions.rs::audio_font_scale_percent`).
fn scrolled_at(card: &Card, width: u32, offset: i32, options: AudioPreviewOptions) -> Page {
    let dc = unsafe { CreateCompatibleDC(None) };
    let metrics = TextMetrics::new(dc, 96, options.font_scale_percent).expect("metrics");
    let theme = text_theme::loaded(options.theme).expect("the bundled theme");
    let mut card = card.clone();
    card.name_offset = offset;

    let page = build_page(&card, theme, &metrics, width, width, options.mark_offset_y);
    unsafe {
        let _ = DeleteDC(dc);
    }

    page
}

fn options() -> AudioPreviewOptions {
    AudioPreviewOptions {
        theme: TextTheme::Dark,
        font_scale_percent: 125,
        mark_offset_y: 0.0,
    }
}

/// `options()` with `font_scale_percent` overridden (share font;
/// XREF: `src/ui/preview_window/dimensions.rs::audio_font_scale_percent`).
fn options_at(font_scale_percent: u32) -> AudioPreviewOptions {
    AudioPreviewOptions {
        theme: TextTheme::Dark,
        font_scale_percent,
        mark_offset_y: 0.0,
    }
}

/// `build_page` width floor at test options: `BODY_LEVEL` advance * `MIN_CONTENT_ADVANCES`
/// + `padding` * 2 (see `src/text/audio_preview/page.rs::build_page`).
fn narrowest_card() -> u32 {
    let dc = unsafe { CreateCompatibleDC(None) };
    let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
    let narrowest =
        (metrics.advance[BODY_LEVEL as usize] * MIN_CONTENT_ADVANCES + metrics.padding * 2) as u32;
    unsafe {
        let _ = DeleteDC(dc);
    }
    narrowest
}

/// Measures `card` in the default 10% share room of a 3440x1440 work area at 96 DPI
/// (374x144; XREF: `src/ui/preview_window/dimensions.rs::audio_box_room`).
fn measured_at_the_default_share(card: &Card) -> (u32, u32) {
    measure(card, 374, 144, 96, options()).expect("a measured card")
}

/// `measure` bounds the card before placement and `render` fills the same box; every pixel is
/// opaque (alpha 255).
#[test]
fn draws_the_card_a_sound_is_previewed_as() {
    let (width, height) = measure(&card(), 4096, 2160, 96, options()).expect("a measured card");
    assert!(
        width > 128 && height > 32,
        "a card is a page with room for a name and a bar in it: {width}x{height}"
    );

    let (pixels, width, height) =
        render(&card(), width, height, 96, options()).expect("a painted card");
    assert_eq!(pixels.len(), (width * height * 4) as usize);
    assert!(
        pixels
            .as_chunks::<4>()
            .0
            .iter()
            .all(|pixel| pixel[3] == 255),
        "a page is a page: what stands behind the card is the card"
    );
}

/// `Card::beat` drives `page::Mark`: ripple ring radii scale with beat, all ripples collapse
/// below the dot at beat 0, and the dot stays fixed (`radius = reach * MARK_DOT_SHARE`).
#[test]
fn a_beat_draws_ripples_around_the_mark() {
    let (width, height) = measured_at_the_default_share(&card());
    let mut loud = card();
    loud.beat = 1.0;
    let mut quiet = card();
    quiet.beat = 0.5;
    let mut quietest = card();
    quietest.beat = 0.25;
    let resting = render(&card(), width, height, 96, options()).expect("a painted card");
    let beating = render(&loud, width, height, 96, options()).expect("a painted card");
    let half = render(&quiet, width, height, 96, options()).expect("a painted card");
    let whisper = render(&quietest, width, height, 96, options()).expect("a painted card");

    // Mark sampled at beat=1.0: dot + widest ripples.
    let page = scrolled(&loud, width, 0);
    let mark = page.mark.expect("a card is drawn with a mark");
    let header_bottom = (page.header_top + page.header_height) as usize;
    let distance = |x: usize, y: usize| {
        let dx = x as f32 + 0.5 - mark.center_x;
        let dy = y as f32 + 0.5 - mark.center_y;
        (dx * dx + dy * dy).sqrt()
    };
    let ink = |painted: &(Vec<u8>, u32, u32), (x, y): (usize, usize)| {
        let index = (y * width as usize + x) * 4;
        [
            painted.0[index],
            painted.0[index + 1],
            painted.0[index + 2],
            painted.0[index + 3],
        ]
    };
    // Page color sampled at bottom-right corner, outside the mark's room.
    let page_color = ink(&resting, (width as usize - 1, height as usize - 1));

    // Mark's room: header rows, x < name_left; ripple assertion also caps y < rule_top.
    let name_left = page.header[0].x as usize;
    let marked = |painted: &(Vec<u8>, u32, u32)| -> Vec<(usize, usize)> {
        (page.header_top as usize..header_bottom)
            .flat_map(|y| (0..name_left).map(move |x| (x, y)))
            .filter(|&point| ink(painted, point) != page_color)
            .collect()
    };
    // Pixels changed by a beat (differs from the resting render).
    let changed = |painted: &(Vec<u8>, u32, u32)| -> Vec<(usize, usize)> {
        (0..height as usize)
            .flat_map(|y| (0..width as usize).map(move |x| (x, y)))
            .filter(|&point| ink(painted, point) != ink(&resting, point))
            .collect()
    };
    let center_of = |points: &[(usize, usize)]| -> (i32, i32) {
        let xs: Vec<usize> = points.iter().map(|&(x, _)| x).collect();
        let ys: Vec<usize> = points.iter().map(|&(_, y)| y).collect();
        (
            ((xs.iter().min().unwrap() + xs.iter().max().unwrap()) / 2) as i32,
            ((ys.iter().min().unwrap() + ys.iter().max().unwrap()) / 2) as i32,
        )
    };
    // (min, max) distance from the mark centre over a pixel set.
    let spread = |points: &[(usize, usize)]| -> (f32, f32) {
        points
            .iter()
            .map(|&(x, y)| distance(x, y))
            .fold((f32::MAX, 0.0f32), |(low, high), out| {
                (low.min(out), high.max(out))
            })
    };

    // At rest the only non-page pixels in the mark room are the dot: all within radius + 1.0.
    let dot = marked(&resting);
    assert!(!dot.is_empty(), "a card at rest is not marked at all");
    assert!(
        dot.iter()
            .all(|&(x, y)| distance(x, y) <= mark.radius + 1.0),
        "a card at rest draws ink outside its own dot, as far out as {}",
        spread(&dot).1
    );

    // Beat=1.0 draws >8 changed pixels in x < name_left and y < rule_top, with distances in
    // [ripples[0] - 1.0, ripples[2] + 1.0].
    let ripples = changed(&beating);
    assert!(
        ripples.len() > 8,
        "a card beating at the top of its scale drew {} pixels the resting card has not",
        ripples.len()
    );
    assert!(
        ripples
            .iter()
            .all(|&(x, y)| x < name_left && y < page.rule_top as usize),
        "the beat drew outside the mark's own room: the header line left of the name"
    );
    assert!(
        ripples.iter().all(|&(x, y)| {
            let out = distance(x, y);
            out >= mark.ripples[0] - 1.0 && out <= mark.ripples[2] + 1.0
        }),
        "the ripples stood outside the room the mark gives them: {:.1}..{:.1}",
        spread(&ripples).0,
        spread(&ripples).1
    );

    // Ripples have changed ink on all four sides of the mark centre.
    let (dot_x, dot_y) = (mark.center_x, mark.center_y);
    for (side, found) in [
        (
            "left",
            ripples.iter().any(|&(x, _)| (x as f32 + 0.5) < dot_x),
        ),
        (
            "right",
            ripples.iter().any(|&(x, _)| (x as f32 + 0.5) > dot_x),
        ),
        (
            "above",
            ripples.iter().any(|&(_, y)| (y as f32 + 0.5) < dot_y),
        ),
        (
            "below",
            ripples.iter().any(|&(_, y)| (y as f32 + 0.5) > dot_y),
        ),
    ] {
        assert!(found, "the ripples are not drawn to the {side} of the mark");
    }

    // Dot radius is MARK_DOT_SHARE (0.2) of reach, so the full-beat front ripple is > 4x dot
    // radius; dot ink and ripple ink share a centre within 1 px.
    assert!(
        mark.radius * 4.0 <= mark.ripples[2],
        "the dot is {:.1} wide around ripples that travel {:.1}",
        mark.radius,
        mark.ripples[2]
    );
    let (dot_center, ripple_center) = (center_of(&dot), center_of(&ripples));
    assert!(
        (dot_center.0 - ripple_center.0).abs() <= 1 && (dot_center.1 - ripple_center.1).abs() <= 1,
        "the dot stands at {dot_center:?} inside ripples centred at {ripple_center:?}"
    );

    // Beat 0.5 puts the outer reach halfway between dot radius and beat 1.0 reach
    // (share = (part - radius) / (whole - radius) in 0.45..=0.55).
    let (whole, part) = (spread(&ripples).1, spread(&changed(&half)).1);
    let share = (part - mark.radius) / (whole - mark.radius);
    assert!(
        (0.45..=0.55).contains(&share),
        "a card at half the beat stood its ripples {share:.2} of the way out"
    );

    // Beat 0.25 emits one visible ring just outside the dot: changed spread <= 2.5 px wide,
    // outer > mark.radius (unreleased ripples stay under the dot).
    let (low, high) = spread(&changed(&whisper));
    assert!(
        high - low <= 2.5,
        "a whisper drew a blur {low:.1}..{high:.1} around the mark rather than one ripple"
    );
    assert!(
        high > mark.radius,
        "a whisper drew nothing outside the dot at all"
    );
}

/// A fall ends on the resting mark: ripple stroke width thins to 0 as a ripple reaches the
/// dot (`Mark::thickness`, `src/text/audio_preview/page.rs::paint`), so rest is not a size jump.
/// CONTRACT: the tested step above rest, `BEAT_REST * e^(AUDIO_NAME_REPAINT / BEAT_FADE)`
/// (`BEAT_REST` 0.01 and `BEAT_FADE` 400 ms in `src/ui/preview_window/audio_meter.rs`;
/// `AUDIO_NAME_REPAINT` 33 ms in `src/ui/preview_window/audio_engine.rs`), reaches within
/// 1 px of the resting dot at font 313% (25% scale, max of `AUDIO_SCALE_CHOICES` in
/// `src/shell/tray/ids.rs`), and reach never increases down the descending beat ladder.
#[test]
fn a_fall_ends_on_the_mark_a_card_at_rest_draws() {
    let options = options_at(313);
    let (width, height) = measure(&card(), 374, 144, 96, options).expect("a measured card");
    let page = scrolled_at(&card(), width, 0, options);
    let mark = page.mark.expect("a card is drawn with a mark");
    let header_bottom = (page.header_top + page.header_height) as usize;
    let name_left = page.header[0].x as usize;
    // Page color sampled at bottom-right corner.
    let page_color = |painted: &(Vec<u8>, u32, u32)| {
        let index = ((height as usize - 1) * width as usize + (width as usize - 1)) * 4;
        [
            painted.0[index],
            painted.0[index + 1],
            painted.0[index + 2],
            painted.0[index + 3],
        ]
    };

    // Furthest non-page pixel from mark centre in the mark room (header rows left of name).
    let reach = |painted: &(Vec<u8>, u32, u32)| -> f32 {
        let color = page_color(painted);
        let mut out = 0.0f32;
        for y in page.header_top as usize..header_bottom {
            for x in 0..name_left {
                let index = (y * width as usize + x) * 4;
                if [
                    painted.0[index],
                    painted.0[index + 1],
                    painted.0[index + 2],
                    painted.0[index + 3],
                ] == color
                {
                    continue;
                }
                let dx = x as f32 + 0.5 - mark.center_x;
                let dy = y as f32 + 0.5 - mark.center_y;
                out = out.max((dx * dx + dy * dy).sqrt());
            }
        }
        out
    };
    let draw_at = |beat: f32| {
        let mut card = card();
        card.beat = beat;
        render(&card, width, height, 96, options).expect("a painted card")
    };

    // One cadence step above BEAT_REST vs beat 0.0: reach differs by <= 1 px.
    let dot = reach(&draw_at(0.0));
    let arriving = reach(&draw_at(0.01 * (0.033f32 / 0.4).exp()));
    assert!(
        arriving - dot <= 1.0,
        "a fall's last frame reached {arriving:.1} where a card at rest reaches {dot:.1}"
    );

    // Reach is non-increasing along the descending beat ladder (tolerance 0.01 px).
    let mut previous = f32::MAX;
    for beat in [1.0f32, 0.6, 0.4, 0.2, 0.1, 0.05, 0.02, 0.01] {
        let out = reach(&draw_at(beat));
        assert!(
            out <= previous + 0.01,
            "a beat of {beat} reached {out:.1}, further than the {previous:.1} above it"
        );
        previous = out;
    }
}

/// Mark dot centre is the header line's ink midpoint (`header_top + (ink_top + ink_bottom + 1) / 2`)
/// and `mark_offset_y` shifts `center_y` additively.
/// XREF: `src/text/audio_preview/page.rs::mark`; config key `audio_mark_offset_y` (UNIT
/// logical px, default 0.0, clamped ±100 by
/// `src/config/config/defaults.rs::sanitize_audio_mark_offset_y`).
#[test]
fn the_mark_is_vertically_centred_on_the_text_line() {
    let (width, height) = measured_at_the_default_share(&card());
    let page = scrolled(&card(), width, 0);
    let (painted, width, _height) =
        render(&card(), width, height, 96, options()).expect("a painted card");
    let mark = page.mark.expect("a mark");

    let theme = text_theme::loaded(options().theme).expect("the bundled theme");
    let page_color = rgb(theme.background());
    let page_ink = [page_color[2], page_color[1], page_color[0], 255];
    let stands_on_the_page = |x: i32, y: i32| {
        let at = (y as usize * width as usize + x as usize) * 4;
        painted[at..at + 4] == page_ink
    };

    // Rows of non-page ink in a (left..right) strip of the header line.
    let ink_rows = |left: i32, right: i32| -> Vec<i32> {
        (page.header_top..page.header_top + page.header_height)
            .filter(|&y| (left..right).any(|x| !stands_on_the_page(x, y)))
            .collect()
    };
    let middle = |rows: &[i32]| (rows[0] + rows[rows.len() - 1] + 1) as f32 / 2.0;

    let dc = unsafe { CreateCompatibleDC(None) };
    let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
    unsafe {
        let _ = DeleteDC(dc);
    }
    let name_left = page.header[0].x;
    let dot = middle(&ink_rows(0, name_left));
    let text_mid = (page.header_top
        + metrics.ink_top[HEADER_LEVEL as usize]
        + page.header_top
        + metrics.ink_bottom[HEADER_LEVEL as usize]
        + 1) as f32
        / 2.0;

    assert!(
        (dot - text_mid).abs() <= 1.0,
        "the mark stands at {dot}, away from the text line centre at {text_mid}"
    );
    assert!(
        dot > mark.center_y - mark.radius && dot < mark.center_y + mark.radius,
        "the mark's own dot is drawn at {} around {dot}",
        mark.center_y,
    );

    // `mark_offset_y = 3.0` shifts `center_y` by exactly 3.0.
    let mut shifted_opts = options();
    shifted_opts.mark_offset_y = 3.0;
    let page_shifted = scrolled_at(&card(), width, 0, shifted_opts);
    let mark_shifted = page_shifted.mark.expect("a mark");
    assert_eq!(mark_shifted.center_y, mark.center_y + 3.0);
}

/// `duration: None` still measures/renders; a box shorter than `padding * 2 + header_height`
/// returns `empty_page`: height 1, width floored at `narrowest_card()`.
#[test]
fn draws_a_sound_whose_length_is_not_known() {
    let mut unknown = card();
    unknown.duration = None;

    let (width, height) = measure(&unknown, 4096, 2160, 96, options()).expect("a measured card");
    let painted = render(&unknown, width, height, 96, options()).expect("a painted card");
    assert_eq!(painted.0.len(), (painted.1 * painted.2 * 4) as usize);

    // 8x8 box: width floored at narrowest_card(), height collapse to empty_page's 1 px.
    let (cramped_width, cramped) = measure(&card(), 8, 8, 96, options()).expect("a measured card");
    assert_eq!(
        cramped_width,
        narrowest_card(),
        "a card with no room is the narrowest card"
    );
    assert_eq!(cramped, 1, "and no page taller than one pixel");
}

/// Card fills measured width (374 px / font 125% -> 374; 188 px / font 63% -> 188; width
/// floor not engaged at 5%); height is content-driven, follows font size but not box height
/// (identical at 2160 px tall and at the room's own height); 125% card taller than 63%.
#[test]
fn a_card_fills_the_room_its_share_gives_it() {
    // 10% room at 3440x1440, 96 DPI: 374x144 at font 125%; 5% room: 188x72 at font 63%.
    let (wide, height) = measure(&card(), 374, 144, 96, options()).expect("a measured card");
    let (narrow, short_height) =
        measure(&card(), 188, 72, 96, options_at(63)).expect("a measured card");

    assert_eq!(wide, 374, "the card fills the room it is measured at");
    assert_eq!(
        narrow, 188,
        "the 5% room is the wider of the room and the narrowest card at the 5% font"
    );

    // Height is identical at a 2160-tall box and at the room height, for both fonts.
    let (_, roomy) = measure(&card(), 4096, 2160, 96, options()).expect("a measured card");
    let (_, short_roomy) =
        measure(&card(), 4096, 2160, 96, options_at(63)).expect("a measured card");
    assert_eq!(height, roomy, "the widest room does not stretch the card");
    assert_eq!(
        short_height, short_roomy,
        "and the 5% share is a one-line strip at its own font too"
    );
    assert!(
        height > short_height,
        "the card's height follows its font: the 10% card is the taller one"
    );
    assert!(
        height > 32,
        "a card is a page with a name and a bar in it: {height}"
    );
}

/// Five of the six `AUDIO_SCALE_CHOICES` shares (5/10/15/20/25%; 7% omitted): each card
/// fills its room width at its own font (188/374/562/748/936 px at font 63/125/188/250/313%),
/// and height tracks font size: `anchor_height * font / 125.0` within 10%.
#[test]
fn every_share_answers_the_anchor_s_card_scaled() {
    let (_, anchor_height) = measure(&card(), 374, 144, 96, options()).expect("the anchor's card");

    for (room, font) in [
        ((188u32, 72u32), 63u32),
        ((374, 144), 125),
        ((562, 216), 188),
        ((748, 288), 250),
        ((936, 360), 313),
    ] {
        let (width, height) =
            measure(&card(), room.0, room.1, 96, options_at(font)).expect("a measured card");
        assert_eq!(
            width, room.0,
            "the {font}% card fills the {font}% room: the floor never engages at a share the menu offers"
        );

        // Height follows font, not room: anchor height scaled by font / 125.0, tolerance 10% for
        // per-line/margin pixel rounding (ignoring font would miss by ~share fraction).
        let expected = anchor_height as f32 * font as f32 / 125.0;
        assert!(
            (height as f32 - expected).abs() / expected < 0.10,
            "the {font}% card's height is the anchor's scaled by its font: {height} against {expected}"
        );
    }
}

/// Box height < `padding * 2 + header_height` returns `empty_page`: height 1, width = room
/// width (374 px here, floor not engaged).
#[test]
fn a_room_too_short_for_a_name_answers_with_nothing() {
    let (width, height) = measure(&card(), 374, 10, 96, options()).expect("a measured card");
    assert_eq!(
        width, 374,
        "the width is the room's own, floored at the narrowest card"
    );
    assert_eq!(
        height, 1,
        "a room with no room for a name is one pixel and no page"
    );
}

/// `facts_of`: Format (codec or uppercased extension), then only Some fields (rate ->
/// Reading, channels -> Note, bitrate -> Reading), then size -> Note (`0.0 MB` if missing).
#[test]
fn writes_the_facts_a_file_has_and_no_others() {
    let track = Track {
        player: Player::Native,
        codec: Some("FLAC".to_string()),
        rate: Some(44_100),
        channels: Some(2),
        bitrate: Some(1_006_000),
        duration: Some(562.0),
    };
    let facts = facts_of(&track, Path::new("C:/music/track.flac"));
    let words: Vec<&str> = facts.iter().map(|fact| fact.text.as_str()).collect();
    assert_eq!(
        words,
        ["FLAC", "44.1 kHz", "stereo", "1006 kbps", "0.0 MB"],
        "the four the probe read, and the room the file takes — which is nothing for a file that is not there"
    );

    let bare = Track {
        player: Player::Ffmpeg,
        codec: None,
        rate: None,
        channels: None,
        bitrate: None,
        duration: None,
    };
    let facts = facts_of(&bare, Path::new("C:/music/track.ape"));
    assert_eq!(facts.len(), 2, "nothing is said that the file did not say");
    assert_eq!(facts[0].text, "APE");
    assert_eq!(facts[0].kind, FactKind::Format);
    assert_eq!(facts[1].text, "0.0 MB");
    assert_eq!(facts[1].kind, FactKind::Note);
}

/// `FactKind` picks ink, not position: Format -> numbers ink (`constant.numeric` readable on
/// page), Reading -> foreground, Note -> `blend(foreground, page_color, 0.45)`.
/// XREF: same mapping in `src/text/pin_chrome/playlist.rs` (`MUTED_INK = 0.45`).
#[test]
fn the_facts_are_inked_by_what_they_say() {
    let (width, _) = measure(&card(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&card(), width, 0);

    // Inks recomputed as build_page does: page, foreground, numeric-readable, 0.45 blend.
    let theme = text_theme::loaded(options().theme).expect("the bundled theme");
    let page_color = rgb(theme.background());
    let foreground = rgb(theme.foreground());
    let number = readable(
        rgb(theme.style_for_scopes(&["constant.numeric"]).foreground),
        page_color,
    );
    let muted = blend(rgb(theme.foreground()), page_color, 0.45);

    let ink_of = |text: &str| {
        page.facts
            .iter()
            .find(|run| run.text == text)
            .unwrap_or_else(|| panic!("a run of {text}"))
            .style
            .foreground
    };

    assert_eq!(
        ink_of("FLAC"),
        number,
        "the format is the one fact the numbers' ink is kept for"
    );
    for reading in ["44.1 kHz", "1006 kbps"] {
        assert_eq!(
            ink_of(reading),
            foreground,
            "{reading} is what the sound is, and is set in the ink the name is"
        );
    }
    for note in ["stereo", "12.3 MB"] {
        assert_eq!(
            ink_of(note),
            muted,
            "{note} is a note about the file, and a note is muted"
        );
    }
}

/// `name_of`: file stem without extension; extensionless name kept whole; dotfile like
/// `.flac` kept whole (`file_stem` non-empty, fallback to `file_name`).
#[test]
fn the_card_is_headed_with_the_name_and_not_the_extension() {
    assert_eq!(
        name_of(Path::new("C:/music/Kind of Blue - So What.flac")),
        "Kind of Blue - So What",
        "the extension is the format fact's to say, not the name's"
    );
    assert_eq!(
        name_of(Path::new("C:/music/no-extension")),
        "no-extension",
        "a name with no extension is the whole of the name"
    );
    assert_eq!(
        name_of(Path::new("C:/music/.flac")),
        ".flac",
        "and a name that is only an extension is kept whole rather than left empty"
    );
}

/// Facts are laid in the room the actual clock readout leaves (`facts_right` = content_right -
/// clock width - `TIME_GAP_ADVANCES` * body advance): a card sized for line + readout + gap +
/// padding draws all 12 runs whole; on `narrowest_card()` every fact run ends <= clock_x - gap.
#[test]
fn the_facts_have_the_room_the_clock_leaves_them() {
    let card = card();
    let advance = body_advance();
    let style = super::page::body_style();
    let scale = metrics_scale();
    let line = text_width(
        &style,
        "FLAC · 44.1 kHz · stereo · 1006 kbps · 12.3 MB",
        advance,
        scale,
    );
    let readout = text_width(&style, "1:07 / 9:22", advance, scale);

    // Card width = facts line + actual readout "1:07 / 9:22" + gap + padding * 2.
    let width = (line + readout + advance * TIME_GAP_ADVANCES + metrics_padding() * 2) as u32;
    let page = scrolled(&card, width, 0);
    let drawn: Vec<&str> = page.facts.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(
        drawn,
        [
            "FLAC",
            " · ",
            "44.1 kHz",
            " · ",
            "stereo",
            " · ",
            "1006 kbps",
            " · ",
            "12.3 MB",
            "1:07",
            " / ",
            "9:22"
        ],
        "every fact is drawn whole beside the clock, and the clock comes after the last of them"
    );

    // Narrow card: facts end at actual readout width + `TIME_GAP_ADVANCES` gap, not a fixed reserve.
    let narrow = narrowest_card();
    let page = scrolled(&card, narrow, 0);
    let facts = page.facts.len() - 3;
    let room_right = page.facts[facts].x - advance * TIME_GAP_ADVANCES;
    assert_eq!(
        room_right,
        narrow as i32 - metrics_padding() - readout - advance * TIME_GAP_ADVANCES,
        "the facts end where the readout the clock really draws begins, less the gap"
    );
    for run in &page.facts[..facts] {
        assert!(
            run.x + run.width <= room_right,
            "{:?} is drawn into the clock's own room",
            run.text
        );
    }
}

/// Facts overflow scrolls like the name: `facts_scroll` travel = facts line width - box width
/// (`facts_edge - padding`); offset applied via `Card::facts_offset`; at `travel` the last fact
/// ("12.3 MB") is visible, runs stay inside `padding..room_right`, never over the clock.
#[test]
fn the_facts_line_is_scrolled_where_the_room_has_no_place_for_it() {
    let narrow = narrowest_card();
    let advance = body_advance();
    let padding = metrics_padding();
    let style = super::page::body_style();
    let scale = metrics_scale();
    let line = text_width(
        &style,
        "FLAC · 44.1 kHz · stereo · 1006 kbps · 12.3 MB",
        advance,
        scale,
    );
    let readout = text_width(&style, "1:07 / 9:22", advance, scale);
    // Box width = `facts_edge` (last whole fact that fits) - padding; travel = line - box.
    let box_width = facts_edge(
        &card().facts,
        padding,
        narrow as i32 - padding - readout - advance * TIME_GAP_ADVANCES,
        advance,
        scale,
    ) - padding;

    let scroll = facts_scroll(&card(), narrow, 96, options());
    assert!(
        scroll.moves(),
        "the line is wider than the room the clock leaves for it"
    );
    assert_eq!(scroll.offset(), 0, "it starts at the start");
    assert_eq!(
        scroll.travel,
        line - box_width,
        "the travel is what the line runs past the box that is drawn for it"
    );

    // At offset == travel: drawn text ends with "12.3 MB" and every run stays in the box.
    let mut scrolled_card = card();
    scrolled_card.facts_offset = scroll.travel;
    let page = scrolled(&scrolled_card, narrow, 0);
    let facts = page.facts.len() - 3;
    let room_right = page.facts[facts].x - advance * TIME_GAP_ADVANCES;
    let drawn: String = page.facts[..facts]
        .iter()
        .map(|run| run.text.as_str())
        .collect();
    assert!(
        drawn.ends_with("12.3 MB"),
        "the end of the line comes into sight: {drawn:?}"
    );
    for run in &page.facts[..facts] {
        assert!(
            run.x >= padding && run.x + run.width <= room_right,
            "{:?} is drawn outside the room the clock leaves it",
            run.text
        );
    }

    // Wide card (line + readout + gap + padding*2): `facts_scroll.moves()` is false.
    let wide = (line + readout + advance * TIME_GAP_ADVANCES + padding * 2) as u32;
    assert!(
        !facts_scroll(&card(), wide, 96, options()).moves(),
        "a facts line that fits never moves"
    );
}

/// Unengaged at offset 0: `moves()` false, `advance` no-op. Re-engaging sets `moves()` true
/// and advances only after `NAME_HOLD`.
#[test]
fn a_facts_line_let_go_of_rests_at_its_start() {
    let step = Duration::from_millis(33);
    let mut scroll = facts_scroll(&card(), narrowest_card(), 96, options());
    assert!(
        scroll.travel > 0,
        "the line is one the card has no room for"
    );

    scroll.set_engaged(false);
    assert!(!scroll.moves(), "a line nothing is on it is a card at rest");
    for _ in 0..10 {
        scroll.advance(Instant::now(), step);
    }
    assert_eq!(scroll.offset(), 0, "it steps nowhere while it rests");

    // Re-engage: moves() true; after NAME_HOLD a step leaves offset 0.
    scroll.set_engaged(true);
    assert!(scroll.moves(), "a line a pointer is on is one that travels");
    let after_the_hold = Instant::now() + NAME_HOLD + Duration::from_millis(1);
    scroll.advance(after_the_hold, step);
    assert!(
        scroll.offset() > 0,
        "it goes out from its resting place: {}",
        scroll.offset()
    );
}

/// Released mid-travel (`0 < offset < travel`), the scroll winds straight back to 0 (no turn,
/// no hold) and stays: `offset == 0`, `moves()` false, further `advance` no-op.
#[test]
fn a_facts_line_let_go_of_winds_back_from_wherever_it_stands() {
    let mut scroll = facts_scroll(&card(), narrowest_card(), 96, options());
    let step = Duration::from_millis(33);
    let then = Instant::now() + NAME_HOLD + Duration::from_millis(1);
    while scroll.offset() < scroll.travel / 2 {
        scroll.advance(then, step);
    }
    let halfway = scroll.offset();
    assert!(
        halfway > 0 && halfway < scroll.travel,
        "the line is part way along itself: {halfway}"
    );

    scroll.set_engaged(false);
    for _ in 0..halfway + 2 {
        scroll.advance(then, step);
    }
    assert_eq!(scroll.offset(), 0, "the line is home");
    assert!(!scroll.moves(), "and asks for no repaint once it is there");

    for _ in 0..10 {
        scroll.advance(then, step);
    }
    assert_eq!(scroll.offset(), 0, "and stays where it is left");
}

/// `facts_rect` equals the page's facts band: top = `page.facts_top`, height =
/// `page.facts_height`, left = `padding`, right = `facts_right(card, width - padding, ...)`.
#[test]
fn the_facts_row_is_the_band_the_line_is_drawn_in() {
    let card = card();
    let narrow = narrowest_card();
    let page = scrolled(&card, narrow, 0);
    let rect = facts_rect(&card, narrow, 96, options()).expect("a card with a facts line");

    assert_eq!(rect.top, page.facts_top, "the row the page sets it in");
    assert_eq!(rect.bottom - rect.top, page.facts_height, "as tall as it");
    assert_eq!(rect.left, metrics_padding(), "from the content box's edge");
    assert_eq!(
        rect.right,
        facts_right(
            &card,
            narrow as i32 - metrics_padding(),
            body_advance(),
            metrics_scale()
        ),
        "to the room the clock leaves"
    );

    // Resting facts runs are clipped inside the rect (right <= facts_right).
    let clock_runs = 3;
    let facts = page.facts.len() - clock_runs;
    for run in &page.facts[..facts] {
        assert!(
            run.x >= rect.left && run.x + run.width <= rect.right,
            "{:?} is drawn outside the row a pointer engages",
            run.text
        );
    }
}

/// Label formatters: `clock` (`m:ss`, `h:mm:ss` past an hour), `rate_label` (`44.1`/`48`/
/// `22.05 kHz`), `channel_label` (`mono`/`stereo`/`5.1`), `bitrate_label` (`kbps` if >= 1000,
/// else `bps`).
#[test]
fn writes_a_position_the_way_a_player_does() {
    assert_eq!(clock(0.0), "0:00");
    assert_eq!(clock(67.4), "1:07");
    assert_eq!(clock(562.0), "9:22");
    assert_eq!(clock(3723.0), "1:02:03");
    assert_eq!(rate_label(44_100), "44.1 kHz");
    assert_eq!(rate_label(48_000), "48 kHz");
    assert_eq!(rate_label(22_050), "22.05 kHz");
    assert_eq!(channel_label(1), "mono");
    assert_eq!(channel_label(2), "stereo");
    assert_eq!(channel_label(6), "5.1");
    assert_eq!(bitrate_label(320_000), "320 kbps");
    assert_eq!(bitrate_label(320), "320 bps");
}

/// `fill_span`: played share of `duration` clamped to bar width; `duration: None` draws the
/// chasing block (`bar_width / CHASE_DIVISOR`, phase over `CHASE_SECONDS`); `elapsed: None` -> (0, 0).
#[test]
fn fills_the_bar_by_where_the_sound_is() {
    let mut known = card();
    known.duration = Some(100.0);
    known.elapsed = Some(25.0);
    assert_eq!(fill_span(&known, 400, 1.0), (0, 100));

    known.elapsed = Some(562.0);
    assert_eq!(
        fill_span(&known, 400, 1.0),
        (0, 400),
        "a position past the end is the whole of the bar and no more"
    );

    known.duration = None;
    let (_, width) = fill_span(&known, 400, 1.0);
    assert!(
        width > 0 && width < 400,
        "a sound whose length is not known is a block crossing the track: {width}"
    );

    known.elapsed = None;
    assert_eq!(
        fill_span(&known, 400, 1.0),
        (0, 0),
        "and a card at no volume at all is a bar with nothing in it"
    );
}

/// `clock_runs`: `elapsed / duration` when both (`duration > 0`); `elapsed` alone if duration
/// missing/non-positive; `duration` alone if `elapsed: None` and `duration > 0`; empty otherwise;
/// total width <= `right` room.
#[test]
fn writes_the_clock_the_card_is_drawn_with() {
    let mut card = card();
    let colors = ([0, 0, 0], [1, 1, 1]);

    let runs = clock_runs(&card, 400, 8, metrics_scale(), colors.0, colors.1);
    let text: String = runs.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(text, "1:07 / 9:22");
    assert!(
        runs.iter().map(|run| run.width).sum::<i32>() <= 400,
        "the readout is drawn inside the room it was given"
    );

    card.duration = None;
    let text: String = clock_runs(&card, 400, 8, metrics_scale(), colors.0, colors.1)
        .iter()
        .map(|run| run.text.as_str())
        .collect();
    assert_eq!(
        text, "1:07",
        "a file that does not say how long it is has no whole"
    );

    card.elapsed = None;
    assert!(
        clock_runs(&card, 400, 8, metrics_scale(), colors.0, colors.1).is_empty(),
        "and a card with no player behind it has nothing to say about time"
    );
}

/// `measure` at 4096x2160: width comes from box room, not name length (`long` and `short` get
/// the same box); at 374 px width the long name scrolls and "2.flac" fits.
#[test]
fn a_name_that_does_not_fit_does_not_widen_the_card() {
    let mut long = card();
    long.name = "18 - The Longest Track Name On This Album (Remastered, 2026).flac".to_string();
    let mut short = card();
    short.name = "2.flac".to_string();

    let long_box = measured_at_the_default_share(&long);
    let short_box = measured_at_the_default_share(&short);
    assert_eq!(
        long_box, short_box,
        "the card is the size its facts ask for whatever its name is"
    );

    // 374 px width: long name `NameScroll::moves()`, "2.flac" does not.
    let (width, _) = long_box;
    assert!(
        NameScroll::of(&long.name, width, 96, options()).moves(),
        "the name the test is about is one the card cannot fit"
    );
    assert!(
        !NameScroll::of(&short.name, width, 96, options()).moves(),
        "and one it can is left where it is"
    );
}

/// Name runs carry full `text` (never truncated) and scroll by `origin = x - name_offset`;
/// clipping box (`x`, `width`) is unchanged by offset.
#[test]
fn draws_the_whole_name_where_the_offset_puts_it() {
    let mut long = card();
    long.name = "18 - The Longest Track Name On This Album (Remastered, 2026).flac".to_string();
    let (width, _) = measure(&long, 4096, 2160, 96, options()).expect("a measured card");

    let resting = scrolled(&long, width, 0);
    let name = resting.header.last().expect("the run the name is drawn in");
    assert_eq!(
        name.text, long.name,
        "the name is drawn whole, not cut short"
    );
    assert_eq!(
        name.origin, name.x,
        "a name at rest starts at the left edge of the box the mark leaves it"
    );
    assert!(
        name.x + name.width <= width as i32,
        "and that box is the card's own content box: it ends inside the card"
    );

    let moved = scrolled(&long, width, 40);
    let name = moved.header.last().expect("the run the name is drawn in");
    assert_eq!(
        name.text, long.name,
        "a scrolled name is still the whole name"
    );
    assert_eq!(name.origin, name.x - 40, "the offset is what moves it");
    assert_eq!(
        (
            resting.header.last().expect("the name").x,
            resting.header.last().expect("the name").width
        ),
        (name.x, name.width),
        "and the box it is clipped to stays where it is"
    );
}

/// `NameScroll` ping-pong: starts at offset 0, holds `NAME_HOLD`, travels to `travel`, holds
/// `NAME_HOLD`, returns to 0; rendered page mirrors offset via `origin = x - offset`.
#[test]
fn scrolls_the_name_from_one_end_of_itself_to_the_other_and_back() {
    let mut long = card();
    long.name = "18 - The Longest Track Name On This Album (Remastered, 2026).flac".to_string();
    let (width, _) = measured_at_the_default_share(&long);
    let step = Duration::from_millis(33);

    let mut scroll = NameScroll::of(&long.name, width, 96, options());
    assert!(
        scroll.moves() && scroll.offset() == 0,
        "it starts at the start"
    );

    // Inside initial NAME_HOLD: advance leaves offset at 0.
    scroll.advance(Instant::now(), step);
    assert_eq!(
        scroll.offset(),
        0,
        "the name rests before it begins to move"
    );

    let first_end = scroll.travel;
    assert!(first_end > 0, "the name has an end past the box to reach");

    // Advance past hold until offset == travel: stops at travel and holds.
    let arrival = Instant::now() + NAME_HOLD + Duration::from_millis(1);
    for _ in 0..first_end + 1 {
        scroll.advance(arrival, step);
    }
    assert_eq!(
        scroll.offset(),
        first_end,
        "the name stops at the end of itself"
    );
    scroll.advance(arrival, step);
    assert_eq!(
        scroll.offset(),
        first_end,
        "and holds there rather than turning at once"
    );

    let far = scrolled(&long, width, scroll.offset());
    let name = far.header.last().expect("the run the name is drawn in");
    assert_eq!(
        name.origin,
        name.x - first_end,
        "the far end of the ping-pong is the whole name shown"
    );

    // After far-end hold: advance returns offset to 0.
    let returning = arrival + NAME_HOLD + Duration::from_millis(1);
    for _ in 0..first_end {
        scroll.advance(returning, step);
    }
    assert_eq!(
        scroll.offset(),
        0,
        "the name comes back to where it started"
    );

    let home = scrolled(&long, width, scroll.offset());
    let name = home.header.last().expect("the run the name is drawn in");
    assert_eq!(name.origin, name.x, "and the near end is its resting place");
}

/// `bar_share_at(controls=false)` on hover card: band is `bar_band` (bar row + gap above +
/// `BAR_REACH_PIXELS` below, clamped to card bottom) across margin..margin; share = 0.0 at
/// `bar.left`, 0.5 at midpoint, >0.99 at last pixel; outside band/margins -> None.
#[test]
fn a_press_on_the_bar_is_answered_where_the_bar_is_drawn() {
    let (width, _) = measure(&card(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&card(), width, 0);
    let bar = page.bar;
    assert!(bar.width > 0 && bar.height > 0, "there is a bar to press");

    let at = |x: i32, y: i32| bar_share_at(x, y, width, 96, options(), false);
    // Aim at the bar row's vertical centre (`bar.top + bar.height / 2`).
    let centre = bar.top + bar.height / 2;

    // Across the bar: left edge 0.0, midpoint 0.5, last pixel > 0.99.
    assert_eq!(
        at(bar.left, centre),
        Some(0.0),
        "the margin is the beginning"
    );
    assert_eq!(
        at(bar.left + bar.width / 2, centre),
        Some(0.5),
        "the middle of the bar is half way through the file"
    );
    let far = at(bar.left + bar.width - 1, centre).expect("the far end is the bar too");
    assert!(
        far > 0.99,
        "and the last pixel of it is the end of the file: {far}"
    );

    // Band includes the `BAR_GAP_PIXELS` gap above the bar; 4x that above lands in the facts line (None).
    assert!(
        at(bar.left + bar.width / 2, bar.top - 1).is_some(),
        "the line just above the bar is still the bar's row"
    );
    assert_eq!(
        at(bar.left + bar.width / 2, bar.top - BAR_GAP_PIXELS * 4),
        None,
        "while the facts line above the gap is a line of text and not a control"
    );

    // Margins: one px left of `bar.left` and `bar.left + bar.width` answer None.
    assert_eq!(
        at(bar.left - 1, centre),
        None,
        "left of it is the card's margin"
    );
    assert_eq!(
        at(bar.left + bar.width, centre),
        None,
        "and right of it is the other one"
    );
}

/// Press band also extends `BAR_REACH_PIXELS` (scaled) below the bar row (`bar_band` clamps
/// at card bottom = row bottom + padding): rows up to reach - 1 answer, row at reach and the
/// card's bottom edge answer None.
/// WHY: a hand aiming up at a 3 px line misses as often below; clamp keeps the window-carry margin.
#[test]
fn the_bar_press_reaches_below_it_and_stops_at_the_card_edge() {
    let (width, height) = measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&pinned(), width, 0);
    let bar = page.bar;
    let at = |x: i32, y: i32| bar_share_at(x, y, width, 96, options(), true);

    let scale = metrics_scale();
    let reach = scaled(BAR_REACH_PIXELS, scale);
    let middle = bar.left + bar.width / 2;

    // Row inside reach below the bar: still the bar.
    assert!(
        at(middle, bar.top + bar.height).is_some(),
        "the row just under the bar is still the bar's row"
    );
    assert!(
        at(middle, bar.top + bar.height + reach - 1).is_some(),
        "and so is the last row of the reach"
    );
    assert_eq!(
        at(middle, bar.top + bar.height + reach),
        None,
        "while a row past it is a hand on the card rather than on the bar"
    );

    // Row at reach and the card's bottom edge (`height as i32`) both answer None.
    assert_eq!(
        at(middle, height as i32),
        None,
        "and past the card there is nothing at all"
    );
}

/// `TextMetrics::scale` at test options (card drawn at 125%); computed, not hard-coded.
fn metrics_scale() -> f32 {
    let dc = unsafe { CreateCompatibleDC(None) };
    let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
    unsafe {
        let _ = DeleteDC(dc);
    }

    metrics.scale
}

/// `TextMetrics::padding` at test options; computed, not hard-coded.
fn metrics_padding() -> i32 {
    let dc = unsafe { CreateCompatibleDC(None) };
    let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
    unsafe {
        let _ = DeleteDC(dc);
    }

    metrics.padding
}

/// `TextMetrics::advance[BODY_LEVEL].max(1)` at test options; computed, not hard-coded.
fn body_advance() -> i32 {
    let dc = unsafe { CreateCompatibleDC(None) };
    let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
    unsafe {
        let _ = DeleteDC(dc);
    }

    metrics.advance[BODY_LEVEL as usize].max(1)
}

/// Pinned card: each row control (`Previous`, `Play`, `Next`, `Seek`, `Volume`) answers its
/// own centre; the five row-control boxes are pairwise distinct; `CardBoxes::rect(Volume)` and
/// bar edges match `control_box`/`Page::bar` (single layout source shared by paint and hit test).
#[test]
fn a_pinned_card_carries_its_five_controls_where_they_are_drawn() {
    let (width, _) = measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    let boxes = control_boxes_for(&pinned(), width);

    for control in [
        CardControl::Previous,
        CardControl::Play,
        CardControl::Next,
        CardControl::Seek,
        CardControl::Volume,
    ] {
        let rect = control_box(control, width, 96, options(), true).expect("a box to press");
        let centre = ((rect.left + rect.right) / 2, (rect.top + rect.bottom) / 2);
        assert_eq!(
            control_at(centre.0, centre.1, width, 96, options(), true),
            Some(control),
            "the middle of {control:?} is {control:?}"
        );

        // Every other control's box differs from this one's (assert_ne; no overlap check).
        for other in [
            CardControl::Previous,
            CardControl::Play,
            CardControl::Next,
            CardControl::Seek,
            CardControl::Volume,
        ] {
            if other == control {
                continue;
            }
            let other_box = control_box(other, width, 96, options(), true).expect("a box");
            assert_ne!(
                rect, other_box,
                "{control:?} and {other:?} are drawn in the same box"
            );
        }
    }

    // Page-drawn boxes match hit-test boxes: `rect(Volume)` and bar left/right edges.
    let drawn = scrolled(&pinned(), width, 0);
    let page_boxes = drawn.boxes.as_ref().expect("a card that carries controls");
    assert_eq!(
        page_boxes.rect(CardControl::Volume),
        control_box(CardControl::Volume, width, 96, options(), true),
        "the volume button is drawn where it is pressed"
    );
    assert_eq!(page_boxes.bar.left, drawn.bar.left);
    assert_eq!(page_boxes.bar.right, drawn.bar.left + drawn.bar.width);

    let _ = boxes;
}

/// Pinned card window buttons: all four hit boxes (`always_on_top`, `detach`, `minimize`,
/// `close`) answer `Some(control)` at their centres via both `window_button_at` and
/// `control_at(controls=true)`; the mark cell (padding..header[0].x) centre answers None;
/// inter-button gaps and left margin answer None.
/// XREF: pin menu opens from right-click: `src/ui/preview_window/pin_menu.rs::open_pin_menu`.
#[test]
fn the_four_window_buttons_are_answered_in_their_own_boxes() {
    let (width, _) = measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&pinned(), width, 0);
    let boxes = page.boxes.as_ref().expect("a card that carries controls");

    // Mark cell: padding..header[0].x over header rows; its centre answers no control.
    let cell = RECT {
        left: page.padding,
        top: page.header_top,
        right: page.header[0].x,
        bottom: page.header_top + page.header_height,
    };
    let centre = ((cell.left + cell.right) / 2, (cell.top + cell.bottom) / 2);
    assert_eq!(
        control_at(centre.0, centre.1, width, 96, options(), true),
        None,
        "the cell the mark is drawn in answers for nothing"
    );

    // Window buttons answer via `window_button_at` and `control_at` irrespective of
    // `CardChrome::window_buttons` (control_boxes only checks `controls` presence).
    for (control, button) in [
        (CardControl::AlwaysOnTop, &boxes.always_on_top),
        (CardControl::Detach, &boxes.detach),
        (CardControl::Minimize, &boxes.minimize),
        (CardControl::Close, &boxes.close),
    ] {
        let middle = (
            (button.drawn.left + button.drawn.right) / 2,
            (button.drawn.top + button.drawn.bottom) / 2,
        );
        assert_eq!(
            boxes.window_button_at(middle.0, middle.1),
            Some(control),
            "the middle of {control:?} is {control:?} and nothing beside it"
        );
        assert_eq!(
            control_at(middle.0, middle.1, width, 96, options(), true),
            Some(control),
            "and the card answers for it there"
        );
    }

    // Midpoints of each adjacent pair gap and x=0 on the button row all answer None.
    let middle_row = (boxes.minimize.drawn.top + boxes.minimize.drawn.bottom) / 2;
    for gap in [
        (boxes.always_on_top.drawn.right + boxes.detach.drawn.left) / 2,
        (boxes.detach.drawn.right + boxes.minimize.drawn.left) / 2,
        (boxes.minimize.drawn.right + boxes.close.drawn.left) / 2,
    ] {
        assert_eq!(
            boxes.window_button_at(gap, middle_row),
            None,
            "the gap between two buttons is no button's: ({gap}, {middle_row})"
        );
    }
    assert_eq!(
        boxes.window_button_at(0, middle_row),
        None,
        "the margin to the left of the leftmost button is the card's own"
    );
}

/// Pinned card has the same measure box as the hover card: controls live in the bar's row,
/// carved out of the card, not added to it.
/// CONTRACT: `page.height == bar_row.top + bar_row.height + padding` (card's own arithmetic);
/// all row controls stay inside the card; `previous` is taller than the bar row and stays <=
/// that edge; bar band top above the row and bottom <= card height.
#[test]
fn a_pinned_card_is_the_size_a_hovers_card_is_and_its_controls_stay_inside_it() {
    let (width, height) = measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    let (hover_width, hover_height) =
        measure(&card(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&pinned(), width, 0);

    let dc = unsafe { CreateCompatibleDC(None) };
    let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
    let row = bar_row(&metrics);
    let row_top = row.top;
    let row_bottom = row.top + row.height;
    let edge = row.top + row.height + metrics.padding;
    let boxes = page.boxes.as_ref().expect("a card that carries controls");
    let band = bar_band(row, boxes.bar.left, boxes.bar.right, &metrics);
    unsafe {
        let _ = DeleteDC(dc);
    }

    assert_eq!(
        (width, height),
        (hover_width, hover_height),
        "a card carrying its controls is drawn in the box a hover's is: a pin's window is \
         the hover's window"
    );
    assert_eq!(
        page.height, edge as u32,
        "the card runs to the end of the bar's own row and one margin below it"
    );
    assert_eq!(
        height, page.height,
        "and the take-up measures the card at the height it is drawn at"
    );

    // All five row controls (incl. Seek = bar rect) lie inside page bounds.
    for control in [
        CardControl::Previous,
        CardControl::Play,
        CardControl::Next,
        CardControl::Seek,
        CardControl::Volume,
    ] {
        let rect = boxes
            .rect(control)
            .expect("a box on a card that carries controls");
        assert!(rect.left >= 0 && rect.top >= 0, "{control:?} at {rect:?}");
        assert!(
            rect.right <= page.width as i32 && (rect.bottom as u32) <= page.height,
            "{control:?} at {rect:?} against a card of {}x{}",
            page.width,
            page.height
        );
    }

    // `previous` extends above row top and below row bottom, but bottom <= edge (inside card).
    let previous = boxes.previous;
    assert!(
        previous.top < row_top && previous.bottom > row_bottom,
        "a button is centred on the bar and reaches beyond it: {previous:?} against a row at \
         {row_top}"
    );
    assert!(
        previous.bottom <= edge,
        "and no further than the margin under the row holds: {previous:?} against {edge}"
    );

    // Bar band top above row, bottom <= edge and <= page height (inside card).
    assert!(
        band.top < row_top && band.bottom <= edge && (band.bottom as u32) <= page.height,
        "the band a press on the bar is answered against is on the card: {}..{} against {edge}",
        band.top,
        band.bottom
    );
}

/// Hover card (`controls: None`): `page.boxes` and `page.chrome` None; `control_at(..., false)`
/// None on sampled grid including inside the bar; bar spans padding..width-padding, height =
/// scaled(`BAR_PIXELS`).
#[test]
fn the_hover_card_is_the_card_it_has_always_been() {
    let (plain, _) = measure(&card(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&card(), plain, 0);

    assert!(
        page.boxes.is_none(),
        "a hover's card carries no controls at all"
    );
    assert!(page.chrome.is_none());

    // Sampled grid (step 3/7): control_at false is None everywhere, including the bar.
    for y in (0..page.height as i32).step_by(3) {
        for x in (0..plain as i32).step_by(7) {
            assert_eq!(
                control_at(x, y, plain, 96, options(), false),
                None,
                "a point on a hover's card is on no control: ({x}, {y})"
            );
        }
    }

    // Bar spans margin..margin and height == scaled(BAR_PIXELS, metrics_scale()).
    let dc = unsafe { CreateCompatibleDC(None) };
    let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
    let padding = metrics.padding;
    unsafe {
        let _ = DeleteDC(dc);
    }

    assert_eq!(
        page.bar.left, padding,
        "the bar begins at the card's own margin"
    );
    assert_eq!(
        page.bar.left + page.bar.width,
        plain as i32 - padding,
        "and ends at the other one"
    );
    assert_eq!(
        page.bar.height,
        scaled(BAR_PIXELS, metrics_scale()),
        "and the row is the height the bar always was: a hover's card is not taller for the \\
         controls a pinned card carries"
    );
}

/// `bar_share_at(controls=true)` on pinned card: seek is measured across `bar.left`..
/// `bar.left + bar.width` only; left edge -> 0.0, last pixel -> >0.99, one px outside either
/// edge -> None; volume box sits right of the bar and its centre answers `Volume`, not `Seek`.
#[test]
fn a_seek_is_measured_across_the_bar_and_not_across_the_buttons() {
    let (width, _) = measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&pinned(), width, 0);
    let bar = page.bar;
    let centre = bar.top + bar.height / 2;

    let at = |x: i32, y: i32| bar_share_at(x, y, width, 96, options(), true);

    // Bar edges: left edge 0.0, last pixel >0.99, outside left/right None.
    assert_eq!(at(bar.left, centre), Some(0.0));
    let far = at(bar.left + bar.width - 1, centre).expect("the far end of the bar");
    assert!(far > 0.99, "and the last pixel of it is the end: {far}");
    assert_eq!(
        at(bar.left - 1, centre),
        None,
        "while the row to the left of the bar is the button standing in it"
    );
    assert_eq!(at(bar.left + bar.width, centre), None);

    // Volume button centre answers `Volume`; `volume.left >= bar.left + bar.width`.
    let volume =
        control_box(CardControl::Volume, width, 96, options(), true).expect("a box to press");
    assert_eq!(
        control_at(
            (volume.left + volume.right) / 2,
            (volume.top + volume.bottom) / 2,
            width,
            96,
            options(),
            true
        ),
        Some(CardControl::Volume),
        "the button at the row's right edge is the volume button and not the end of the file"
    );
    assert!(
        volume.left >= bar.left + bar.width,
        "and it stands outside the bar rather than over it: {:?} against {bar:?}",
        volume
    );
}

/// Row controls are carved out of the bar, not the card: pinned and hover cards measure the
/// same box (4096 room, with full or single-fact content); bar width = content width -
/// 4*scaled(`CONTROL_SIDE_PIXELS`) - 4*scaled(`CONTROL_GAP_PIXELS`) and stays > 0.
#[test]
fn the_controls_are_carved_out_of_the_bar_rather_than_out_of_the_card() {
    // 4096 room: full-facts card measures identically with and without controls.
    let (plain, plain_height) =
        measure(&card(), 4096, 2160, 96, options()).expect("a measured card");
    let (with, with_height) =
        measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    assert_eq!(
        (with, with_height),
        (plain, plain_height),
        "a card with buttons is exactly the card it would have been without them"
    );

    // Single-fact card at 4096 room: same width with/without `CardChrome::default()`.
    let narrow = |controls| Card {
        facts: vec![Fact {
            text: "FLAC".to_string(),
            kind: FactKind::Format,
        }],
        controls,
        ..card()
    };
    let (narrow_plain, _) =
        measure(&narrow(None), 4096, 2160, 96, options()).expect("a measured card");
    let (narrow_with, _) = measure(
        &narrow(Some(CardChrome::default())),
        4096,
        2160,
        96,
        options(),
    )
    .expect("a measured card");
    assert_eq!(
        narrow_with, narrow_plain,
        "a narrow card is not widened by four buttons on it: {narrow_with} vs {narrow_plain}"
    );

    // Bar edges: left = padding + 3*side + 3*gap, right = width - padding - side - gap.
    let side = scaled(CONTROL_SIDE_PIXELS, metrics_scale());
    let gap = scaled(CONTROL_GAP_PIXELS, metrics_scale());
    let padding = metrics_padding();
    let page = scrolled(&narrow(Some(CardChrome::default())), narrow_with, 0);
    assert_eq!(
        page.bar.left,
        padding + side * 3 + gap * 3,
        "the bar begins after the three buttons at the left of the row and the gaps between them"
    );
    assert_eq!(
        page.bar.left + page.bar.width,
        narrow_with as i32 - padding - side - gap,
        "and ends before the volume button at the row's right edge"
    );
    assert_eq!(
        narrow_with as i32 - 2 * padding - side * 4 - gap * 4,
        page.bar.width,
        "so the four buttons and their four gaps cost the bar's width and nothing else"
    );
    assert!(
        page.bar.width > 0,
        "and a card with buttons still has a bar to take a sound to a second of it"
    );
}

/// Returns `Page::boxes` for `card` at `width` — the `CardBoxes` that `build_page` lays out
/// and paint/hit test read (`control_boxes`).
fn control_boxes_for(card: &Card, width: u32) -> Option<CardBoxes> {
    scrolled(card, width, 0).boxes
}

/// `pinned()` with explicit `hovered` and `pressed` controls for paint tests.
fn lit(hovered: Option<CardControl>, pressed: Option<CardControl>) -> Card {
    Card {
        controls: Some(CardChrome {
            detached: false,
            playing: false,
            volume: 40,
            hovered,
            pressed,
            window_buttons: true,
            always_on_top: true,
        }),
        ..pinned()
    }
}

/// `lit` card with `CardChrome::detached = true` (window of its own;
/// XREF: `src/text/audio_preview/card.rs::CardChrome`).
fn detached(hovered: Option<CardControl>, pressed: Option<CardControl>) -> Card {
    let mut card = lit(hovered, pressed);
    if let Some(chrome) = card.controls.as_mut() {
        chrome.detached = true;
    }
    card
}

/// Window buttons sit in the top right corner over the name line: drawn boxes start `gap =
/// scaled(WINDOW_BUTTON_GAP_PIXELS)` from top/right, side = 2*(padding - 2*gap), reaching into
/// the name line's rows; order left->right `always_on_top`, `detach`, `minimize`, `close` with
/// `gap` between each; name box and scroll match the hover card.
#[test]
fn the_window_buttons_stand_in_the_top_corner_over_the_name_line() {
    let (width, _) = measured_at_the_default_share(&pinned());
    let page = scrolled(&pinned(), width, 0);
    let boxes = page.boxes.as_ref().expect("a card that carries controls");

    let dc = unsafe { CreateCompatibleDC(None) };
    let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
    let gap = scaled(WINDOW_BUTTON_GAP_PIXELS, metrics.scale);
    unsafe {
        let _ = DeleteDC(dc);
    }

    // Header ink is centred between y=0 and rule: header_top + ink_top == rule_top - (header_top + ink_bottom) - 1.
    let ink_top = metrics.ink_top[HEADER_LEVEL as usize];
    let ink_bottom = metrics.ink_bottom[HEADER_LEVEL as usize];
    assert_eq!(
        page.header_top + ink_top,
        page.rule_top - (page.header_top + ink_bottom) - 1,
        "the name line's ink is centred between the window's top border and the rule"
    );

    // Each drawn box: top = gap, side = margin_side * 2 where margin_side = padding - gap * 2;
    // close right = width - gap; minimize/detach/always_on_top each gap left of the next.
    let margin_side = metrics.padding - gap * 2;
    for button in [
        &boxes.always_on_top,
        &boxes.detach,
        &boxes.minimize,
        &boxes.close,
    ] {
        assert_eq!(
            button.drawn.top, gap,
            "a drawn box stood back by the gap from the window's own top edge: {:?}",
            button.drawn
        );
        assert_eq!(
            button.drawn.bottom,
            gap + margin_side * 2,
            "and reaching into the name line's own rows, where a button twice the \
             margin's own side ends: {:?}",
            button.drawn
        );
        assert_eq!(
            button.drawn.right - button.drawn.left,
            margin_side * 2,
            "a drawn side twice what the margin alone holds: {:?}",
            button.drawn
        );
        assert!(
            button.drawn.left >= 0 && button.drawn.right <= page.width as i32,
            "and inside the card: {:?} against a card {} wide",
            button.drawn,
            page.width
        );
    }
    assert_eq!(
        boxes.close.drawn.right,
        page.width as i32 - gap,
        "the close stands back from the card's right border by the gap"
    );
    assert_eq!(
        boxes.minimize.drawn.right,
        boxes.close.drawn.left - gap,
        "and the minimize stands beside the close with the same gap between the two"
    );
    assert_eq!(
        boxes.detach.drawn.right,
        boxes.minimize.drawn.left - gap,
        "and the detach stands beside the minimize, the window buttons reading left to right \
         along the corner as one row of the same gap"
    );
    assert_eq!(
        boxes.always_on_top.drawn.right,
        boxes.detach.drawn.left - gap,
        "with the always_on_top at the far end of it, beside the detach"
    );

    // Name box (x, width) equals the hover card's: content box minus mark cell.
    let name = page.header.last().expect("the run the name is drawn in");
    let plain = scrolled(&card(), width, 0);
    let plain_name = plain.header.last().expect("the run the name is drawn in");
    assert_eq!(
        (name.x, name.width),
        (plain_name.x, plain_name.width),
        "the name's box is the box it has always been"
    );
    let long = "18 - The Longest Track Name On This Album (Remastered, 2026).flac";
    assert!(
        NameScroll::of(long, width, 96, options()).moves(),
        "and a name the card has no room for still has a runway to scroll along"
    );
}

/// While `window_buttons` are up, each drawn box is cleared to page color before its mark is
/// painted, hiding a scrolled name under it: at offset = name text width - name box width
/// (end of runway), every row of `minimize.drawn` from header_top + ink_top to drawn.bottom is
/// page_color while up; with `window_buttons: false` no mark is in the box's middle row and
/// name ink is present in that corner.
#[test]
fn the_name_runs_underneath_the_window_buttons_while_they_are_up() {
    let long = "18 - The Longest Track Name On This Album (Remastered, 2026).flac";
    let mut named = card();
    named.name = long.to_string();
    named.controls = Some(CardChrome {
        detached: false,
        playing: false,
        volume: 40,
        hovered: None,
        pressed: None,
        window_buttons: true,
        always_on_top: true,
    });

    let (width, height) = measured_at_the_default_share(&named);
    let page = scrolled(&named, width, 0);
    let boxes = page.boxes.as_ref().expect("a card that carries controls");
    let name_run = page.header.last().expect("the run the name is drawn in");

    // Scroll offset to end of runway: last glyphs flush with the name box's right edge.
    let dc = unsafe { CreateCompatibleDC(None) };
    let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
    let header_advance = metrics.advance[HEADER_LEVEL as usize];
    unsafe {
        let _ = DeleteDC(dc);
    }
    let offset = super::page::text_width(
        &super::page::name_style(),
        long,
        header_advance,
        metrics_scale(),
    ) - name_run.width;

    let mut up = named.clone();
    up.name_offset = offset;
    let mut down = named;
    down.name_offset = offset;
    let chrome = down.controls.expect("a card that carries controls");
    down.controls = Some(CardChrome {
        detached: false,
        window_buttons: false,
        ..chrome
    });

    let up_painted = render(&up, width, height, 96, options()).expect("a painted card");
    let down_painted = render(&down, width, height, 96, options()).expect("a painted card");

    // Paint colors recomputed: page_color = theme.background, foreground = theme.foreground;
    // name and resting window marks share foreground, so pixels are told apart by row.
    let theme = text_theme::loaded(options().theme).expect("the bundled theme");
    let page_color = rgb(theme.background());
    let foreground = rgb(theme.foreground());

    // Pixel buffer is BGRA; `ink()` reverses RGB to match.
    let pixel = |painted: &(Vec<u8>, u32, u32), x: i32, y: i32| -> [u8; 4] {
        let index = (y as usize * width as usize + x as usize) * 4;
        [
            painted.0[index],
            painted.0[index + 1],
            painted.0[index + 2],
            painted.0[index + 3],
        ]
    };
    let ink = |color: [u8; 3]| [color[2], color[1], color[0], 255];

    // `minimize.drawn` box and its middle row (mark row, above name ink).
    let drawn = boxes.minimize.drawn;
    let middle_row = (drawn.top + drawn.bottom) / 2;
    // Rows of the name's ink the minimize box reaches: header_top + ink_top .. drawn.bottom.
    let name_rows = page.header_top + metrics.ink_top[HEADER_LEVEL as usize]..drawn.bottom;

    // Buttons up: minimize mark ink appears in middle_row; every name ink row in the box is
    // page_color (name painted first, then `fill_rect(button.drawn, page_color)` clears it).
    assert!(
        (drawn.left..drawn.right).any(|x| pixel(&up_painted, x, middle_row) == ink(foreground)),
        "the minimize's dash is drawn in the box's middle row while it is up"
    );
    for y in name_rows {
        for x in drawn.left..drawn.right {
            assert_eq!(
                pixel(&up_painted, x, y),
                ink(page_color),
                "the name is cleared out of the box at ({x}, {y})"
            );
        }
    }

    // Buttons down: middle row is all page_color and some non-page ink appears in the box rows
    // from the name's trailing glyphs.
    assert!(
        (drawn.left..drawn.right).all(|x| pixel(&down_painted, x, middle_row) == ink(page_color)),
        "no mark is drawn in the box's middle row while they are down"
    );
    assert!(
        (page.header_top..drawn.bottom).any(|y| (drawn.left..drawn.right).any(|x| pixel(
            &down_painted,
            x,
            y
        ) != ink(
            page_color
        ))),
        "and the name's ink stands in the corner where the button stood"
    );
}

/// Window-button hit boxes: `hit.top == 0` (window top row); drawn-box middle and top row
/// answer; rows through `hit.bottom - 1` answer; `hit.bottom` answers None; `hit.bottom ==
/// drawn.bottom + drawn.top + scaled(1)` (gap + 1 px leading cushion at this scale).
#[test]
fn a_window_button_is_answered_where_its_glyph_is_and_a_little_beyond_it() {
    let (width, _) = measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&pinned(), width, 0);
    let boxes = page.boxes.as_ref().expect("a card that carries controls");

    // Midpoint of `minimize.drawn.right..close.drawn.left` gap: answers None.
    let between = (boxes.minimize.drawn.right + boxes.close.drawn.left) / 2;

    for (control, button) in [
        (CardControl::AlwaysOnTop, &boxes.always_on_top),
        (CardControl::Detach, &boxes.detach),
        (CardControl::Minimize, &boxes.minimize),
        (CardControl::Close, &boxes.close),
    ] {
        let drawn = button.drawn;
        let hit = boxes.rect(control).expect("a box to press");
        let middle = (drawn.left + drawn.right) / 2;
        let at = |x: i32, y: i32| control_at(x, y, width, 96, options(), true);

        // Drawn box middle and window top row (y=0): both answer this control.
        assert_eq!(
            at(middle, (drawn.top + drawn.bottom) / 2),
            Some(control),
            "the middle of the drawn box is {control:?}"
        );
        assert_eq!(
            at(middle, 0),
            Some(control),
            "and so is the window's own top row, where the cushion reaches"
        );

        // Rows drawn.bottom .. hit.bottom - 1 answer; hit.bottom is None.
        assert_eq!(
            at(middle, drawn.bottom),
            Some(control),
            "a row under the drawn box is still {control:?}"
        );
        assert_eq!(
            at(middle, hit.bottom - 1),
            Some(control),
            "and so is the cushion's last row"
        );
        assert_eq!(
            at(middle, hit.bottom),
            None,
            "while a row past it is nothing at all"
        );

        // Cushion check: hit.bottom == drawn.bottom + drawn.top + scaled(1, scale)
        // (top = gap; gap + 1 px leading == scaled(WINDOW_BUTTON_CUSHION_PIXELS) at 125%).
        let dc = unsafe { CreateCompatibleDC(None) };
        let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
        let scale = metrics.scale;
        unsafe {
            let _ = DeleteDC(dc);
        }
        assert_eq!(
            hit.bottom,
            drawn.bottom + drawn.top + scaled(1, scale),
            "the cushion is the gap above the button plus a pixel of the leading"
        );

        // x=0 margin and gap midpoint at the button row: both None.
        assert_eq!(
            at(0, (drawn.top + drawn.bottom) / 2),
            None,
            "the margin the buttons do not stand in is the card's own"
        );
        assert_eq!(
            at(between, (drawn.top + drawn.bottom) / 2),
            None,
            "and so is the gap between the minimize and the close"
        );
    }
}

/// Window buttons draw only their marks: at rest the stateful `AlwaysOnTop` uses numbers ink
/// and `detach`/`minimize`/`close` use foreground; hovered/pressed non-stateful uses accent;
/// rows < header_top outside the four drawn boxes are page_color in every state (no wash/fill/box).
#[test]
fn the_window_buttons_are_drawn_as_ink_on_the_corner_and_nothing_else() {
    let (width, height) = measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&pinned(), width, 0);
    let boxes = page.boxes.as_ref().expect("a card that carries controls");

    // Paint inks recomputed: page_color, foreground, accent (`support.function` readable), number.
    let theme = text_theme::loaded(options().theme).expect("the bundled theme");
    let page_color = rgb(theme.background());
    let foreground = rgb(theme.foreground());
    let accent = readable(
        rgb(theme.style_for_scopes(&["support.function"]).foreground),
        page_color,
    );
    // Numbers ink (`constant.numeric` readable) = AlwaysOnTop on-state ink.
    let number = readable(
        rgb(theme.style_for_scopes(&["constant.numeric"]).foreground),
        page_color,
    );

    let resting = render(&pinned(), width, height, 96, options()).expect("a painted card");
    let hovered = render(
        &lit(Some(CardControl::Minimize), None),
        width,
        height,
        96,
        options(),
    )
    .expect("a painted card");
    let held = render(
        &lit(None, Some(CardControl::Close)),
        width,
        height,
        96,
        options(),
    )
    .expect("a painted card");

    // Pixel buffer is BGRA; `ink()` reverses RGB.
    let pixel = |painted: &(Vec<u8>, u32, u32), x: i32, y: i32| -> [u8; 4] {
        let index = (y as usize * width as usize + x as usize) * 4;
        [
            painted.0[index],
            painted.0[index + 1],
            painted.0[index + 2],
            painted.0[index + 3],
        ]
    };
    let ink = |color: [u8; 3]| [color[2], color[1], color[0], 255];
    let holds = |painted: &(Vec<u8>, u32, u32), box_: RECT, want: [u8; 4]| -> bool {
        (box_.top..box_.bottom)
            .any(|y| (box_.left..box_.right).any(|x| pixel(painted, x, y) == want))
    };

    // At rest: detach/minimize/close use foreground; always_on_top (on) uses number ink.
    for button in [&boxes.detach, &boxes.minimize, &boxes.close] {
        assert!(
            holds(&resting, button.drawn, ink(foreground)),
            "a resting button is drawn in the card's own ink: {:?}",
            button.drawn
        );
    }
    assert!(
        holds(&resting, boxes.always_on_top.drawn, ink(number)),
        "an active always_on_top button is drawn in the numbers' ink: {:?}",
        boxes.always_on_top.drawn
    );

    // Hovered Minimize uses accent, hovered Close keeps foreground; held Close uses accent.
    assert!(
        holds(&hovered, boxes.minimize.drawn, ink(accent)),
        "a hovered button is drawn in the accent"
    );
    assert!(
        holds(&hovered, boxes.close.drawn, ink(foreground)),
        "and the one beside it keeps the card's ink"
    );
    assert!(
        holds(&held, boxes.close.drawn, ink(accent)),
        "and a held button is drawn in the accent as well"
    );

    // Rows 0..header_top outside all four drawn boxes are page_color for resting/hovered/held.
    for painted in [&resting, &hovered, &held] {
        for y in 0..page.header_top {
            for x in 0..width as i32 {
                let on_a_button = [
                    &boxes.always_on_top.drawn,
                    &boxes.detach.drawn,
                    &boxes.minimize.drawn,
                    &boxes.close.drawn,
                ]
                .iter()
                .any(|drawn| {
                    x >= drawn.left && x < drawn.right && y >= drawn.top && y < drawn.bottom
                });
                if on_a_button {
                    continue;
                }
                assert_eq!(
                    pixel(painted, x, y),
                    ink(page_color),
                    "the corner is the page's own color at ({x}, {y})"
                );
            }
        }
    }

    // Minimize ink spans 1 row; close and detach span >1 row.
    let rows_of_ink = |painted: &(Vec<u8>, u32, u32), box_: RECT| -> Vec<i32> {
        (box_.top..box_.bottom)
            .filter(|&y| (box_.left..box_.right).any(|x| pixel(painted, x, y) != ink(page_color)))
            .collect()
    };
    assert_eq!(
        rows_of_ink(&resting, boxes.minimize.drawn).len(),
        1,
        "the minimize is one dash, one pixel row thick"
    );
    assert!(
        rows_of_ink(&resting, boxes.close.drawn).len() > 1,
        "and the close is two strokes crossing, more than one row of them"
    );
    assert!(
        rows_of_ink(&resting, boxes.detach.drawn).len() > 1,
        "and the detach is two windows, more than one row of them"
    );

    // Detach marks two windows: box centre is page_color (clear interior), left+inset column is foreground.
    let drawn = boxes.detach.drawn;
    let inset = (drawn.right - drawn.left) / 4;
    let middle = (
        (drawn.left + drawn.right) / 2,
        (drawn.top + drawn.bottom) / 2,
    );
    assert_eq!(
        pixel(&resting, middle.0, middle.1),
        ink(page_color),
        "the window in front of the detach is an outline, its own inside left clear"
    );
    assert_eq!(
        pixel(&resting, drawn.left + inset, middle.1),
        ink(foreground),
        "and its outline is drawn in the ink the buttons beside it wear"
    );
}

/// Detach button states: pin detach uses foreground; detached window detach uses numbers ink
/// (same as AlwaysOnTop on-state) and `blend(number, white, 0.35)` on hover, never accent;
/// AlwaysOnTop keeps number ink in both cards.
/// XREF: `src/text/audio_preview/card.rs::CardChrome` (`detached`).
#[test]
fn the_detach_of_a_window_of_its_own_wears_the_pin_s_own_ink() {
    let (width, height) = measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&pinned(), width, 0);
    let boxes = page.boxes.as_ref().expect("a card that carries controls");

    // Paint inks recomputed as paint does: page_color, foreground, number, accent, lit_number.
    let theme = text_theme::loaded(options().theme).expect("the bundled theme");
    let page_color = rgb(theme.background());
    let foreground = rgb(theme.foreground());
    let number = readable(
        rgb(theme.style_for_scopes(&["constant.numeric"]).foreground),
        page_color,
    );
    let accent = readable(
        rgb(theme.style_for_scopes(&["support.function"]).foreground),
        page_color,
    );
    // Lit stateful ink: `blend(number, white, 0.35)` (paint's lit stateful branch).
    let lit_number = crate::text::text_paint::blend(number, [255, 255, 255], 0.35);

    let pin = render(&pinned(), width, height, 96, options()).expect("a painted card");
    let own = render(&detached(None, None), width, height, 96, options()).expect("a painted card");
    let own_lit = render(
        &detached(Some(CardControl::Detach), None),
        width,
        height,
        96,
        options(),
    )
    .expect("a painted card");

    // Pixel buffer is BGRA.
    let ink = |color: [u8; 3]| [color[2], color[1], color[0], 255];
    let holds = |painted: &(Vec<u8>, u32, u32), box_: RECT, want: [u8; 4]| -> bool {
        (box_.top..box_.bottom).any(|y| {
            (box_.left..box_.right).any(|x| {
                let index = (y as usize * width as usize + x as usize) * 4;
                [
                    painted.0[index],
                    painted.0[index + 1],
                    painted.0[index + 2],
                    painted.0[index + 3],
                ] == want
            })
        })
    };

    // Pin: detach = foreground; always_on_top (on) = number ink (states distinct at rest).
    assert!(
        holds(&pin, boxes.detach.drawn, ink(foreground)),
        "a pin's detach is drawn in the card's own ink: {:?}",
        boxes.detach.drawn
    );
    assert!(
        holds(&pin, boxes.always_on_top.drawn, ink(number)),
        "and the pin that is kept on top in the numbers' ink"
    );

    // Detached: detach = number ink; hovered detach = lit_number; accent never used for it.
    assert!(
        holds(&own, boxes.detach.drawn, ink(number)),
        "a window of its own draws its detach in the pin's own ink: {:?}",
        boxes.detach.drawn
    );
    assert!(
        holds(&own_lit, boxes.detach.drawn, ink(lit_number)),
        "and lights it a step toward white while the hand is on it"
    );
    assert!(
        !holds(&own_lit, boxes.detach.drawn, ink(accent)),
        "not the accent, which a window of its own has no state to be drawn in"
    );
    assert!(
        holds(&own, boxes.always_on_top.drawn, ink(number)),
        "and the pin beside it keeps the ink its own state is read in"
    );
}

/// `window_button_span` covers `always_on_top.drawn.left - reveal .. close.drawn.right +
/// reveal` (reveal = scaled(`WINDOW_BUTTON_REVEAL_PIXELS`) on each end), so detach lies inside
/// both ends; `window_button_band` == `boxes.close.hit.bottom` (hit box height).
#[test]
fn the_detach_stays_inside_the_span_the_buttons_are_asked_for_in() {
    let (width, _) = measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&pinned(), width, 0);
    let boxes = page.boxes.as_ref().expect("a card that carries controls");

    let (left, right) = window_button_span(96, options(), width as i32);
    assert!(
        left < boxes.always_on_top.drawn.left && boxes.detach.drawn.left > left,
        "the span reaches past the always_on_top's own left, which is where it begins: {left}"
    );
    assert_eq!(
        boxes.always_on_top.drawn.left - left,
        right - boxes.close.drawn.right,
        "and keeps the same margin past each end of the cluster it began and ended at"
    );
    assert!(
        right > boxes.close.drawn.right && boxes.detach.drawn.right < right,
        "ending past the close's own right, with the detach inside it: {right}"
    );

    assert_eq!(
        window_button_band(96, options()),
        boxes.close.hit.bottom,
        "and the band a hand asks the buttons for is as tall as their own hit boxes, \
         whatever the row holds"
    );
}

/// AlwaysOnTop pin mark spans the same ink rows (first..last) as the close cross at
/// 96/144/192 DPI and 125/200% text (`src/text/audio_preview/page.rs::paint_window_button`).
#[test]
fn the_pin_stands_the_height_of_the_cross_beside_it() {
    for (dpi, options) in [
        (96, options()),
        (96, options_at(200)),
        (144, options()),
        (192, options()),
    ] {
        let (width, height) =
            measure(&pinned(), 4096, 2160, dpi, options).expect("a measured card");
        let dc = unsafe { CreateCompatibleDC(None) };
        let metrics = TextMetrics::new(dc, dpi, options.font_scale_percent).expect("metrics");
        let theme = text_theme::loaded(options.theme).expect("the bundled theme");
        let page = build_page(
            &pinned(),
            theme,
            &metrics,
            width,
            height,
            options.mark_offset_y,
        );
        unsafe {
            let _ = DeleteDC(dc);
        }
        let boxes = page.boxes.as_ref().expect("a card that carries controls");
        let painted = render(&pinned(), width, height, dpi, options).expect("a painted card");

        // Page color = `theme.background` in BGRA; paint clears each drawn box to it before the mark.
        let clear = {
            let color = rgb(theme.background());
            [color[2], color[1], color[0], 255]
        };
        let rows_of_ink = |box_: RECT| -> Vec<i32> {
            (box_.top..box_.bottom)
                .filter(|&y| {
                    (box_.left..box_.right).any(|x| {
                        let index = (y as usize * width as usize + x as usize) * 4;
                        painted.0[index..index + 4] != clear
                    })
                })
                .collect()
        };

        let pin = rows_of_ink(boxes.always_on_top.drawn);
        let cross = rows_of_ink(boxes.close.drawn);
        assert!(
            !pin.is_empty() && !cross.is_empty(),
            "both marks are drawn at {dpi} dpi and {}% text",
            options.font_scale_percent
        );
        assert_eq!(
            (pin.first(), pin.last()),
            (cross.first(), cross.last()),
            "the pin stands the cross's own rows at {dpi} dpi and {}% text",
            options.font_scale_percent
        );
    }
}

/// AlwaysOnTop ink states across Dark/Light themes: on = numbers ink; off = foreground (same
/// as resting close); hovered off = accent (same as hovered close); hovered on =
/// `blend(numbers, white, 0.35)` and brighter than resting on; on/off differ in both states.
#[test]
fn the_pin_says_it_is_on_top_in_the_ink_the_numbers_are_read_in() {
    let (width, height) = measure(&pinned(), 4096, 2160, 96, options()).expect("a measured card");
    let page = scrolled(&pinned(), width, 0);
    let boxes = page.boxes.as_ref().expect("a card that carries controls");

    use crate::text::text_paint::luminance;

    for theme in [TextTheme::Dark, TextTheme::Light] {
        let options = AudioPreviewOptions { theme, ..options() };
        let loaded = text_theme::loaded(theme).expect("the bundled theme");
        let clear = {
            let color = rgb(loaded.background());
            [color[2], color[1], color[0], 255]
        };
        let pixel = |painted: &(Vec<u8>, u32, u32), x: i32, y: i32| -> [u8; 4] {
            let index = (y as usize * width as usize + x as usize) * 4;
            [
                painted.0[index],
                painted.0[index + 1],
                painted.0[index + 2],
                painted.0[index + 3],
            ]
        };
        let distance = |color: [u8; 4]| {
            (0..3)
                .map(|channel| (color[channel] as i32 - clear[channel] as i32).abs())
                .sum::<i32>()
        };

        // Mark ink = pixel in the drawn box farthest (L1) from page color: stroke centres, not anti-aliased edges.
        let ink_in = |always_on_top: bool, hovered: Option<CardControl>, rect: RECT| -> [u8; 4] {
            let card = Card {
                controls: Some(CardChrome {
                    detached: false,
                    playing: false,
                    volume: 40,
                    hovered,
                    pressed: None,
                    window_buttons: true,
                    always_on_top,
                }),
                ..card()
            };
            let painted = render(&card, width, height, 96, options).expect("a painted card");

            (rect.left..rect.right)
                .flat_map(|x| (rect.top..rect.bottom).map(move |y| (x, y)))
                .map(|(x, y)| pixel(&painted, x, y))
                .max_by_key(|color| distance(*color))
                .expect("a drawn mark")
        };

        let pin = boxes.always_on_top.drawn;
        let close = boxes.close.drawn;
        let on = ink_in(true, None, pin);
        let on_hovered = ink_in(true, Some(CardControl::AlwaysOnTop), pin);
        let off = ink_in(false, None, pin);
        let off_hovered = ink_in(false, Some(CardControl::AlwaysOnTop), pin);
        let close_hovered = ink_in(false, Some(CardControl::Close), close);

        let numbers = {
            let ink = readable(
                rgb(loaded.style_for_scopes(&["constant.numeric"]).foreground),
                rgb(loaded.background()),
            );
            [ink[2], ink[1], ink[0], 255]
        };

        assert_eq!(
            on, numbers,
            "{theme:?}: a pin kept on top is read in the numbers' ink"
        );
        assert_eq!(
            off,
            ink_in(false, None, close),
            "{theme:?}: and one that is not in the ink of the close beside it"
        );
        assert_ne!(
            on, off,
            "{theme:?}: so the two states are told apart at rest"
        );
        assert_eq!(
            off_hovered, close_hovered,
            "{theme:?}: an off pin under the hand wears the accent the close wears"
        );
        assert_ne!(
            on, on_hovered,
            "{theme:?}: a hand on a pin kept on top is seen on it"
        );
        assert_ne!(
            off, off_hovered,
            "{theme:?}: and a hand on one that is not is seen on it too"
        );
        assert_ne!(
            on_hovered, off_hovered,
            "{theme:?}: the two states are told apart while the hand is on the pin"
        );
        assert_ne!(
            on, off_hovered,
            "{theme:?}: and the accent is not the pin at rest"
        );
        assert!(
            luminance([on_hovered[2], on_hovered[1], on_hovered[0]])
                > luminance([on[2], on[1], on[0]]),
            "{theme:?}: and the hand lights the pin it holds rather than dimming it"
        );
    }
}

/// Empty fact text (`channel_label(0) -> ""`) is dropped with its separator: drawn line is
/// the 4 non-empty facts + 3 separators; `facts_scroll.travel == facts_width - box_width`.
#[test]
fn a_facts_line_is_no_wider_than_the_runs_it_draws() {
    let mut card = card();
    card.facts[2].text = channel_label(0);
    assert!(
        card.facts[2].text.is_empty(),
        "a sound that states no channels says nothing"
    );

    let narrow = narrowest_card();
    let advance = body_advance();
    let box_width = facts_edge(
        &card.facts,
        metrics_padding(),
        facts_right(
            &card,
            narrow as i32 - metrics_padding(),
            advance,
            metrics_scale(),
        ),
        advance,
        metrics_scale(),
    ) - metrics_padding();
    let scroll = facts_scroll(&card, narrow, 96, options());
    assert!(
        scroll.moves(),
        "the line is wider than the room the clock leaves for it"
    );

    // Wide card (want + 2*padding + 40 advances): facts drawn = 4 facts + 3 marks; sum(width) == want.
    let want = scroll.travel + box_width;
    let wide = (want + metrics_padding() * 2 + body_advance() * 40) as u32;
    let page = scrolled(&card, wide, 0);
    let facts = page.facts.len() - 3;
    let drawn: Vec<&str> = page.facts[..facts]
        .iter()
        .map(|run| run.text.as_str())
        .collect();
    assert_eq!(
        drawn,
        [
            "FLAC",
            " · ",
            "44.1 kHz",
            " · ",
            "1006 kbps",
            " · ",
            "12.3 MB"
        ],
        "an empty fact leaves one mark between the facts either side of it, not two"
    );
    let width: i32 = page.facts[..facts].iter().map(|run| run.width).sum();
    assert_eq!(
        width, want,
        "the travel is the box short of the width of the runs the line draws"
    );
}

/// At every offset 0..=travel, drawn facts text is non-empty, does not end with a space, and
/// never ends with the `" · "` separator (separator emitted only when its following fact is laid).
#[test]
fn a_scrolled_facts_line_never_ends_on_a_parting_mark() {
    let card = card();
    let narrow = narrowest_card();
    let scroll = facts_scroll(&card, narrow, 96, options());
    assert!(
        scroll.travel > 0,
        "the line is one the card has no room for"
    );

    for offset in 0..=scroll.travel {
        let mut scrolled_card = card.clone();
        scrolled_card.facts_offset = offset;
        let page = scrolled(&scrolled_card, narrow, 0);
        let facts = page.facts.len() - 3;
        let drawn: String = page.facts[..facts]
            .iter()
            .map(|run| run.text.as_str())
            .collect();
        assert!(
            !drawn.ends_with(" · "),
            "at {offset} the line ends on a mark of a fact out of sight: {drawn:?}"
        );
        assert!(
            !drawn.is_empty() && !drawn.ends_with(' '),
            "at {offset} the line ends on a character of a fact: {drawn:?}"
        );
    }
}

/// Resting facts box ends at last whole fact (`facts_edge`): drawn text is a shorter prefix of
/// the full `" · "`-joined line, never trailing a separator; each drawn run keeps full
/// `text_width`; last run right == `facts_edge` == padding + width(drawn) <= room; Opus vs
/// Ogg Vorbis first facts produce different edges.
#[test]
fn a_resting_facts_line_ends_where_its_last_whole_fact_does() {
    let advance = body_advance();
    let padding = metrics_padding();
    let band = 400u32;
    let room = |card: &Card| facts_right(card, band as i32 - padding, advance, metrics_scale());
    let mut edges = Vec::new();
    let mut texts = Vec::new();

    for format in ["Opus", "Ogg Vorbis"] {
        let mut card = card();
        card.facts[0].text = format.to_string();
        card.facts[1].text = "48 kHz".to_string();
        card.facts[3].text = "132 kbps".to_string();
        card.facts[4].text = "3.3 MB".to_string();

        let page = scrolled(&card, band, 0);
        let facts = page.facts.len() - 3;
        let drawn: String = page.facts[..facts]
            .iter()
            .map(|run| run.text.as_str())
            .collect();
        let whole: String = card
            .facts
            .iter()
            .map(|fact| fact.text.as_str())
            .collect::<Vec<_>>()
            .join(" · ");
        let edge = facts_edge(&card.facts, padding, room(&card), advance, metrics_scale());

        assert!(
            whole.starts_with(&drawn) && drawn.len() < whole.len(),
            "at rest the line is the start of the facts and not the whole of them: {drawn:?}"
        );
        assert!(
            !drawn.ends_with(" · "),
            "and not the mark of the fact the box has no room for: {drawn:?}"
        );
        for run in &page.facts[..facts] {
            assert_eq!(
                run.width,
                text_width(
                    &super::page::body_style(),
                    &run.text,
                    advance,
                    metrics_scale()
                ),
                "{:?} is drawn whole rather than cut by the box",
                run.text
            );
        }
        assert_eq!(
            page.facts[facts - 1].x + page.facts[facts - 1].width,
            edge,
            "{drawn:?} ends on the last whole fact the room holds"
        );
        assert_eq!(
            edge,
            padding + text_width(&super::page::body_style(), &drawn, advance, metrics_scale()),
            "the edge is the end of the facts drawn, with nothing kept off it"
        );
        assert!(edge <= room(&card), "the box never reaches the clock");

        edges.push(edge);
        texts.push(drawn);
    }

    assert_ne!(
        edges[0], edges[1],
        "a wider first fact ends its line further out: {texts:?} at {edges:?}"
    );
}

/// When `room >= facts_width`, `facts_edge` returns `room` itself: all 5 facts + 4 separators
/// drawn (`facts.len() - 3 == 2*n - 1`) and `facts_scroll.moves()` is false.
#[test]
fn a_facts_line_the_room_holds_whole_is_drawn_in_the_whole_room() {
    let advance = body_advance();
    let padding = metrics_padding();
    let band = 800u32;
    let card = card();
    let right = facts_right(&card, band as i32 - padding, advance, metrics_scale());
    assert!(
        right - padding >= facts_width(&card.facts, advance, metrics_scale()),
        "the room holds the whole line"
    );
    assert_eq!(
        facts_edge(&card.facts, padding, right, advance, metrics_scale()),
        right,
        "a line that fits is drawn in the whole room"
    );

    let page = scrolled(&card, band, 0);
    assert_eq!(
        page.facts.len() - 3,
        card.facts.len() * 2 - 1,
        "every fact and the mark between each two of them"
    );
    assert!(
        !facts_scroll(&card, band, 96, options()).moves(),
        "and a line that fits never travels"
    );
}

/// Scroll travel = `facts_width - (facts_edge - padding)`; resting page hides "12.3 MB";
/// at offset = travel drawn text ends with "12.3 MB", omits first fact ("FLAC"), and last
/// run's right edge == `facts_edge`.
#[test]
fn a_scrolled_facts_line_lays_the_facts_at_rest_left_out() {
    let card = card();
    let narrow = narrowest_card();
    let advance = body_advance();
    let padding = metrics_padding();
    let edge = facts_edge(
        &card.facts,
        padding,
        facts_right(&card, narrow as i32 - padding, advance, metrics_scale()),
        advance,
        metrics_scale(),
    );
    let scroll = facts_scroll(&card, narrow, 96, options());
    assert!(scroll.moves(), "the line is one the card has no room for");
    assert_eq!(
        scroll.travel,
        facts_width(&card.facts, advance, metrics_scale()) - (edge - padding),
        "the travel is the line the box is short of"
    );

    let rest = scrolled(&card, narrow, 0);
    let rest_facts = rest.facts.len() - 3;
    let rest_text: String = rest.facts[..rest_facts]
        .iter()
        .map(|run| run.text.as_str())
        .collect();
    assert!(
        !rest_text.contains("12.3 MB"),
        "at rest the last fact is past the box: {rest_text:?}"
    );

    let mut moved_card = card.clone();
    moved_card.facts_offset = scroll.travel;
    let moved = scrolled(&moved_card, narrow, 0);
    let moved_facts = moved.facts.len() - 3;
    let drawn: String = moved.facts[..moved_facts]
        .iter()
        .map(|run| run.text.as_str())
        .collect();
    assert!(
        drawn.ends_with("12.3 MB"),
        "the facts a resting line had no room for are in the box once it has moved: {drawn:?}"
    );
    assert!(
        !drawn.contains(&card.facts[0].text),
        "and the start of the line is under the box's left edge: {drawn:?}"
    );
    let last = &moved.facts[moved_facts - 1];
    assert_eq!(
        last.x + last.width,
        edge,
        "the end of the line comes to rest flush with the box's edge"
    );
}

/// When not even the first fact fits whole, `facts_edge` returns the full room (`right`) and
/// `fact_runs` clips the first fact to `right`: 1 fact run, full text, width < `text_width`,
/// `x + width == right`.
#[test]
fn a_room_too_narrow_for_the_first_fact_still_draws_it() {
    let mut card = card();
    card.facts[0].text = "FLAC 24-bit 96 kHz stereo".to_string();
    let narrow = narrowest_card();
    let advance = body_advance();
    let right = facts_right(
        &card,
        narrow as i32 - metrics_padding(),
        advance,
        metrics_scale(),
    );

    let page = scrolled(&card, narrow, 0);
    let facts = page.facts.len() - 3;
    assert_eq!(facts, 1, "the one fact the room has no place for is drawn");

    let run = &page.facts[0];
    assert_eq!(run.text, "FLAC 24-bit 96 kHz stereo", "the fact itself");
    assert!(
        run.width
            < text_width(
                &super::page::body_style(),
                &run.text,
                advance,
                metrics_scale()
            ),
        "cut to the room rather than drawn whole"
    );
    assert_eq!(
        run.x + run.width,
        right,
        "and cut where the clock's room begins"
    );
}

/// Width is measured, not counted per char: CJK glyphs come from a wider fallback font, so a
/// `"中"` name of `room / advance` chars exceeds the room when measured (`drawn > counted`),
/// and `NameScroll::of` scrolls it with `travel == drawn - room`; same-count Latin (`"x"`)
/// has travel 0.
#[test]
fn a_name_the_face_has_no_glyph_for_is_scrolled_rather_than_clipped() {
    let advance = {
        let dc = unsafe { CreateCompatibleDC(None) };
        let metrics = TextMetrics::new(dc, 96, options().font_scale_percent).expect("metrics");
        unsafe {
            let _ = DeleteDC(dc);
        }
        metrics.advance[HEADER_LEVEL as usize].max(1)
    };
    let scale = metrics_scale();
    let style = super::page::name_style();

    // `characters = room / advance` (>= 6): counted width fits, measured width exceeds room.
    let width = narrowest_card();
    let room = width as i32 - metrics_padding() * 2 - advance * super::card::MARK_CELL_ADVANCES;
    let characters = (room / advance).max(6) as usize;
    let name: String = "中".repeat(characters);

    let counted = name.chars().count() as i32 * advance;
    let drawn = text_width(&style, &name, advance, scale);
    assert!(
        drawn > counted,
        "a Chinese name is wider than the same count of characters ({drawn} > {counted})"
    );

    let scroll = NameScroll::of(&name, width, 96, options());
    assert!(
        scroll.moves(),
        "the name is wider than the room the card leaves it, so it is scrolled: {drawn} > {room}"
    );
    assert_eq!(
        scroll.travel,
        drawn - room,
        "and its travel is what it runs past that room, measured rather than counted"
    );

    // Same count of "x" fits: `NameScroll::of` travel == 0 (fixed advance exact for face glyphs).
    let latin = "x".repeat(characters);
    assert!(
        NameScroll::of(&latin, width, 96, options()).travel == 0,
        "a Latin name of the same length is one cell a character and fits"
    );
}
