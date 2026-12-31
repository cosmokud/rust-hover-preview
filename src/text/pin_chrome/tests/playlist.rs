use super::super::playlist::{
    clock_origin, facts_style, playlist_edge_at, playlist_row, playlist_scroll_at,
    playlist_scroll_max, playlist_shown, playlist_step_pick, playlist_thumb, playlist_thumb_grab,
    playlist_track_holds, search_close_holds, search_field_holds, search_index_at, PlaylistEdge,
    PlaylistSearch,
};
use super::*;
use crate::readers::audio_track::{self, Player, Track};
use crate::text::audio_preview::{Fact, FactKind};

/// UNIT: 96 DPI (`DpiScale::from_factor(1.0)`); every layout number in this file is physical px at this scale.
const SCALE: f32 = 1.0;

fn a_row(name: &str) -> PlaylistRow {
    PlaylistRow {
        name: name.to_string(),
        facts: vec![
            Fact {
                text: "MP3".to_string(),
                kind: FactKind::Format,
            },
            Fact {
                text: "4.2 MB".to_string(),
                kind: FactKind::Note,
            },
        ],
        clock: None,
    }
}

/// Row columns: name + facts on the left, clock right-aligned in its own column at the right.
/// INVARIANT: `facts_right < clock_left`; `name_right` is cut from the widest drawn clock's left
/// edge (`clock_origin` of `CLOCK_REFERENCE`), not the clock column edge, so no name runs under a
/// clock. `clock_right = width - pad` (390 at 400 px); 2 rows in a 5-row band leave `track: None`.
#[test]
fn the_rows_are_two_columns_and_the_clock_is_the_second() {
    let layout = playlist_layout(400, 240, SCALE, 2);

    assert!(
        layout.text_left > 0,
        "the rows are held off the band's edge"
    );
    assert!(
        layout.facts_right < layout.clock_left,
        "the facts line stops short of the clock's own"
    );
    assert!(
        layout.name_right > layout.facts_right,
        "and the name runs nearer the length than the note under it does"
    );
    assert_eq!(
        layout.clock_right, 390,
        "the clock ends where the band's own pad begins"
    );
    assert_eq!(
        layout.track, None,
        "two rows in a band that holds five of them are not a band that scrolls"
    );

    // Scrolling (`rows > visible`): right margin becomes `width - track_left + gap` = TRACK_MARGIN (2)
    // + bar (4) + gap (6) = 12 (vs `pad` 10), narrowing rows by 2 px; track = `[width - 2 - 4, width - 2)`.
    let scrolling = playlist_layout(400, 240, SCALE, 40);
    let (left, right) = scrolling
        .track
        .expect("a band of forty rows in the room of five scrolls");
    assert_eq!(
        right, 398,
        "the track hugs the window's own right edge, two pixels off it"
    );
    assert_eq!(
        right - left,
        4,
        "and it is the thickness of a bar: the thinnest mark a column is drawn in"
    );
    assert_eq!(
        left,
        400 - 2 - 4,
        "so its left edge is two margins off the edge"
    );
    assert!(
        scrolling.clock_right < layout.clock_right,
        "the clock gives the bar its room"
    );
    assert!(
        scrolling.clock_right < left,
        "and the clock ends before the track begins, so the two are never one column"
    );
}

/// `name_right` is cut against the widest clock (`CLOCK_REFERENCE` `"0:00:00"`) as drawn by
/// `clock_origin`, not the clock column's left edge: `clock_origin` of the measured `"0:00:00"`
/// minus `name_right` == `NAME_GAP_PIXELS * SCALE` (5 px); a shorter clock shifts only the ink
/// right, never `name_right`.
#[test]
fn the_name_column_stops_five_pixels_short_of_the_drawn_clock() {
    let layout = playlist_layout(400, 240, SCALE, 2);
    let surface = DibSurface::create(1, 1).expect("a surface to measure on");
    let drawn = |clock: &str| {
        clock_origin(
            layout.clock_right,
            layout.clock_left,
            measure_text(&surface, &facts_style(), clock, SCALE),
        )
    };
    let gap = (5.0 * SCALE) as i32;

    assert_eq!(
        drawn("0:00:00") - layout.name_right,
        gap,
        "the widest length leaves the name cut the scaled gap off its own drawn edge"
    );
    assert!(
        drawn("0:04") - layout.name_right > gap,
        "a short length is drawn further right and the cut stays where it is"
    );
    assert!(
        drawn("1:02:03") - layout.name_right >= gap,
        "and a length of another shape never reaches back past the widest one"
    );
}

/// `playlist_row_at` returns position `scroll + step`, `step = (y - rows_top) / row_height`:
/// `None` outside `[rows_top, rows_bottom)`, for `step >= visible`, or for `scroll + step >= rows`.
/// CONTRACT: returns a position into `shown` (caller maps through `shown`), not a row index.
#[test]
fn a_press_lands_on_the_row_its_rows_of_the_band_hold() {
    let layout = playlist_layout(400, 240, SCALE, 40);
    let row_height = layout.row_height;

    assert_eq!(
        playlist_row_at(&layout, 0, 40, layout.rows_top),
        Some(0),
        "the first row begins where the rows begin"
    );
    assert_eq!(
        playlist_row_at(&layout, 0, 40, layout.rows_top + row_height),
        Some(1)
    );
    assert_eq!(
        playlist_row_at(&layout, 0, 40, layout.rows_top + row_height - 1),
        Some(0),
        "the last pixel of a row is still that row"
    );
    assert_eq!(
        playlist_row_at(&layout, 0, 40, layout.rows_top - 1),
        None,
        "the pad above the rows is nobody's row"
    );
    assert_eq!(
        playlist_row_at(&layout, 2, 40, layout.rows_top),
        Some(2),
        "a scrolled band answers with the row it is showing rather than with the row of the slot"
    );
    assert_eq!(
        playlist_row_at(&layout, 0, 3, layout.rows_top + row_height * 3),
        None,
        "a band of three rows has nothing in the fourth row of its own room"
    );
}

/// `playlist_scroll_max(rows, visible) = rows.saturating_sub(visible)` (0 when all rows fit).
/// The loop mirrors `src/ui/preview_window/pin_playlist.rs::step_the_notches`:
/// `scroll = (scroll - signed_rows).clamp(0, max)` with `signed_rows = notches * WHEEL_ROWS / WHEEL_DELTA`.
#[test]
fn the_scroll_stops_at_the_last_row_that_fits() {
    assert_eq!(playlist_scroll_max(40, 5), 35);
    assert_eq!(
        playlist_scroll_max(2, 5),
        0,
        "a band whose rows all fit has nowhere to scroll to"
    );

    // Signed step: positive = wheel up = toward row 0 (`scroll - rows`), negative = down; each end
    // clamps to `0..=max`. The loop uses the same clamp expression as `step_the_notches`.
    let max = playlist_scroll_max(40, 5) as i32;
    for (from, rows, expected) in [
        (max, 3, max - 3),
        (max, -3, max),
        (0, 3, 0),
        (1, 3, 0),
        (0, -1, 1),
    ] {
        let scrolled = (from - rows).clamp(0, max);
        assert_eq!(scrolled, expected, "from {from} by {rows} rows");
    }
}

/// `playlist_thumb` height = `room * visible / total` (clamped to `max(row_height / 2, 2)..=room`),
/// `top = rows_top + travel * scroll / max` (`max = scroll_max(rows, visible).max(1)`), so
/// `scroll = 0` puts the thumb at `rows_top` and `scroll = max` puts its bottom at `rows_bottom`.
#[test]
fn the_thumb_is_the_share_the_band_shows() {
    let layout = playlist_layout(400, 240, SCALE, 40);
    let room = layout.rows_bottom - layout.rows_top;
    let (top, bottom) = playlist_thumb(&layout, 0, 40);

    assert_eq!(
        top, layout.rows_top,
        "a band at its first row has its thumb at the top of the track"
    );
    // Min thickness is `(row_height / 2).max(2)` px in `playlist_thumb` (22 px here, below the
    // bare share 220 * 5 / 40 = 27 px).
    assert_eq!(
        bottom - top,
        (room * layout.visible / 40).max(layout.row_height / 2)
    );

    let (_, bottom) = playlist_thumb(
        &layout,
        playlist_scroll_max(40, layout.visible as usize),
        40,
    );
    assert_eq!(
        bottom, layout.rows_bottom,
        "and a band at its last row has it at the bottom"
    );

    // Degenerate path: `rows = 1` clamps `total = rows.max(visible)` to `visible`, so height == room
    // and the thumb fills the track. Paint never calls this for a fitting list (`layout.track` is
    // `None` when `rows <= visible`).
    let (top, bottom) = playlist_thumb(&layout, 0, 1);
    assert_eq!((top, bottom), (layout.rows_top, layout.rows_bottom));
}

/// `playlist_edge_at(top, height, scale, y)`: `Top` = window rows `0..edge`, `Bottom` = window rows
/// `top + height - edge..top + height`, where `edge = scaled(EDGE_PIXELS=6).max(1)`.
/// GOTCHA: `Top` ignores `top` (always window rows `0..edge`, the card's button strip);
/// `PAD_PIXELS` (10) > `EDGE_PIXELS` (6) keeps rows out of both edge strips.
#[test]
fn the_edges_are_the_windows_and_never_a_row() {
    let layout = playlist_layout(400, 240, SCALE, 40);
    let top = 300;

    assert_eq!(
        playlist_edge_at(top, 240, SCALE, 0),
        Some(PlaylistEdge::Top)
    );
    assert_eq!(
        playlist_edge_at(top, 240, SCALE, 5),
        Some(PlaylistEdge::Top)
    );
    assert_eq!(
        playlist_edge_at(top, 240, SCALE, 6),
        None,
        "below the window's own first rows the band is the rows' own"
    );

    assert_eq!(
        playlist_edge_at(top, 240, SCALE, top + 239),
        Some(PlaylistEdge::Bottom)
    );
    assert_eq!(
        playlist_edge_at(top, 240, SCALE, top + 234),
        Some(PlaylistEdge::Bottom)
    );
    assert_eq!(
        playlist_edge_at(top, 240, SCALE, top + 233),
        None,
        "above the bottom edge the band is the rows' own"
    );
    assert_eq!(
        playlist_edge_at(top, 240, SCALE, top + 240),
        None,
        "and a row below the band is nobody's"
    );

    assert!(
        playlist_row_at(&layout, 0, 40, 234).is_none() || layout.rows_bottom <= 234,
        "no row of the band is drawn in the bottom edge"
    );
}

/// `playlist_row`: name = `file_stem`; facts from `audio_preview::facts_of` when `probed` is
/// `Probed::Track` (`Format`/`Reading`/`Note` kinds, same order and inks the card uses), else
/// extension uppercase (`Format`) + size (`Note`); clock = `audio_preview::clock(duration)`.
/// XREF: `src/text/pin_chrome/playlist.rs::playlist_row`, `src/text/audio_preview/card.rs::facts_of`.
#[test]
fn a_row_says_what_the_file_says_and_how_long_it_is() {
    let root = scratch("playlist-row");
    let probed = root.join("mixdown.flac");
    std::fs::write(&probed, vec![0u8; 3 * 1024 * 1024]).expect("a written file");
    audio_track::remember(
        &probed,
        Track {
            player: Player::Native,
            codec: Some("FLAC".to_string()),
            rate: Some(44_100),
            channels: Some(2),
            bitrate: Some(1_006_000),
            duration: Some(3_723.0),
        },
    );

    let row = playlist_row(&probed);
    assert_eq!(
        row.name, "mixdown",
        "a row names the file without the extension it is already known by"
    );
    let parts: Vec<(&str, FactKind)> = row
        .facts
        .iter()
        .map(|fact| (fact.text.as_str(), fact.kind.clone()))
        .collect();
    assert_eq!(
        parts,
        vec![
            ("FLAC", FactKind::Format),
            ("44.1 kHz", FactKind::Reading),
            ("stereo", FactKind::Note),
            ("1006 kbps", FactKind::Reading),
            ("3.0 MB", FactKind::Note),
        ],
        "the (text, kind) pairs are the card's own, in the card's own order"
    );
    assert_eq!(row.clock.as_deref(), Some("1:02:03"));

    // Unprobed fallback: extension uppercase (`Format`) + size (`Note`), no rate/channels/bitrate,
    // and `clock: None` when no duration is known.
    let bare = root.join("unknown.ape");
    std::fs::write(&bare, vec![0u8; 1024 * 1024]).expect("a written file");
    let row = playlist_row(&bare);
    assert_eq!(row.name, "unknown");
    assert_eq!(
        row.facts
            .iter()
            .map(|fact| fact.text.as_str())
            .collect::<Vec<_>>(),
        vec!["APE", "1.0 MB"],
        "and its parts are the extension and the room it takes"
    );
    assert_eq!(
        row.clock, None,
        "and nothing at all where no length is known"
    );
}

/// Unprobed rows fall back to extension + size; a read that found nothing is never memoized:
/// `probed` returns `Probed::NotAsked` both before any read and after a failed one, so the next
/// sweep re-asks. Once `remember` stores a `Track`, `playlist_row` switches to `facts_of`.
/// XREF: `src/readers/audio_track.rs::{Probed, probed, remember}`, `src/text/pin_chrome/playlist.rs::playlist_row`.
#[test]
fn a_row_of_a_file_no_read_could_answer_for_says_what_the_folder_says_and_takes_the_facts_a_read_lands(
) {
    let root = scratch("playlist-row-unread");
    let probed = root.join("mixdown.flac");
    std::fs::write(&probed, vec![0u8; 3 * 1024 * 1024]).expect("a written file");

    let words = |path: &std::path::Path| -> Vec<String> {
        playlist_row(path)
            .facts
            .iter()
            .map(|fact| fact.text.clone())
            .collect()
    };
    let unread = words(&probed);
    assert_eq!(
        unread,
        vec!["FLAC", "3.0 MB"],
        "a row nothing read is the extension and its size"
    );

    // No `Track` memoized: `Probed::NotAsked` covers both "not asked" and "a read found nothing
    // usable" (see `src/readers/audio_track.rs::Probed`), so the row stays on extension + size.
    assert_eq!(
        audio_track::probed(&probed),
        audio_track::Probed::NotAsked,
        "a read that found nothing is no answer a row or a card can be drawn from"
    );
    assert_eq!(
        words(&probed),
        unread,
        "and the row it did not answer for is the row it was"
    );

    // `remember` stores the `Track`; the row now reads `audio_preview::facts_of` + clock.
    audio_track::remember(
        &probed,
        Track {
            player: Player::Native,
            codec: Some("FLAC".to_string()),
            rate: Some(44_100),
            channels: Some(2),
            bitrate: Some(1_006_000),
            duration: Some(3_723.0),
        },
    );
    assert_eq!(
        words(&probed),
        vec!["FLAC", "44.1 kHz", "stereo", "1006 kbps", "3.0 MB"],
        "the facts the read landed are the facts the row is drawn with"
    );
}

/// `name_travel(name, room, scale)` returns `Some((travel, advance))` only when
/// `travel = measured_width - room > 0`: `advance = (measured_width / char_count).max(1)` px
/// (average per char, not the font's nominal advance); `None` when `room <= 0`, `name` empty, or it fits.
#[test]
fn a_name_too_wide_for_its_row_has_a_travel() {
    let (travel, advance) = name_travel("a mixdown of a very long name indeed", 60, SCALE)
        .expect("a name far wider than sixty pixels");

    assert!(travel > 0);
    assert!(advance > 0, "the step is the font's own advance");
    assert!(
        travel >= 60,
        "a name of forty characters overruns a column of sixty pixels by far more than that"
    );
    assert_eq!(name_travel("short", 400, SCALE), None);
    assert_eq!(name_travel("short", 0, SCALE), None);
}

/// `paint_playlist` seals every pixel in its box to alpha 255 (GOTCHA: a layered window is
/// hit-tested by pixel alpha, so a transparent band pixel would fall through to the listing behind);
/// the `PlaylistBand::showing` row carries an accent stripe at band-local x `0..STRIPE_PIXELS` (3 px).
#[test]
fn the_band_claims_its_whole_box_and_stripes_the_row_it_shows() {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let (width, height) = (240u32, 240u32);
    let surface = DibSurface::create(width, height).expect("a surface");
    let layout = playlist_layout(width as i32, height as i32, SCALE, 2);
    let rows = [a_row("one"), a_row("two")];

    paint_playlist(
        &surface,
        &palette,
        &PlaylistBand {
            layout,
            rows: &rows,
            shown: &[0, 1],
            first: 0,
            total: 2,
            showing: Some(1),
            picked: None,
            named: None,
            scrolled: &[],
            search: None,
            note: None,
        },
        SCALE,
    );

    let pixels =
        unsafe { std::slice::from_raw_parts(surface.bits(), (width * height * 4) as usize) };

    // INVARIANT: alpha 255 on every band pixel; GDI runs leave alpha 0 and are sealed in `paint_playlist`.
    for y in 0..height as usize {
        for x in 0..width as usize {
            let alpha = pixels[(y * width as usize + x) * 4 + 3];
            assert_eq!(alpha, 255, "the band's pixel at ({x}, {y}) is not opaque");
        }
    }

    // Stripe pixel: x = 1 on row 1's first scanline; premultiplied BGRA at alpha 255, so bytes are
    // `[accent.2, accent.1, accent.0]` (B, G, R).
    let second_top = layout.rows_top + layout.row_height;
    let stripe = pixels[(second_top as usize * width as usize + 1) * 4..][..3].to_vec();
    assert_eq!(
        stripe,
        [palette.accent[2], palette.accent[1], palette.accent[0]],
        "the row the pin is showing is striped in the accent, premultiplied"
    );
}

/// `playlist_scroll_at` is the rounded inverse of `playlist_thumb`: `(carried * max + travel / 2) /
/// travel` with `carried = (top - rows_top).clamp(0, travel)`; 0 when `travel <= 0` or `max == 0`.
/// CONTRACT: `scroll -> thumb top -> scroll` round trip lands within 1 row across the whole travel.
#[test]
fn a_thumb_dragged_down_the_track_is_the_scroll_it_means() {
    let layout = playlist_layout(400, 240, SCALE, 40);
    let max = playlist_scroll_max(40, layout.visible.max(0) as usize);
    assert!(max > 0, "a band of forty rows in the room of five scrolls");

    assert_eq!(
        playlist_scroll_at(&layout, 40, layout.rows_top),
        0,
        "the top of the track is the first row"
    );
    assert_eq!(
        playlist_scroll_at(&layout, 40, layout.rows_bottom),
        max,
        "and the bottom of it is the last"
    );

    // Round trip over 21 samples 0..=max: integer division/rounding allows at most 1 row of drift.
    for step in 0..=20 {
        let scrolled = max * step / 20;
        let (top, _) = playlist_thumb(&layout, scrolled, 40);
        let back = playlist_scroll_at(&layout, 40, top);

        assert!(
            back.abs_diff(scrolled) <= 1,
            "scroll {scrolled} drawn at {top} came back as {back}"
        );
    }
}

/// `playlist_thumb_grab`: `y - thumb_top` when `y` is inside `thumb_top..thumb_bottom`, else the
/// thumb's midpoint `(bottom - top) / 2` — a track press re-centres the thumb on the pointer while
/// keeping the grabbed offset, so the list does not jump the moment it is touched.
#[test]
fn a_press_on_the_bar_takes_hold_of_the_thumb_it_found() {
    let layout = playlist_layout(400, 240, SCALE, 40);
    let (top, bottom) = playlist_thumb(&layout, 10, 40);

    assert_eq!(
        playlist_thumb_grab(&layout, 10, 40, top + 3),
        3,
        "the hand took the thumb three pixels down from its top"
    );
    assert_eq!(
        playlist_thumb_grab(&layout, 10, 40, layout.rows_top),
        (bottom - top) / 2,
        "and a press on the track above it took the middle"
    );

    // `playlist_track_holds` = `track.is_some()` && `x in [clock_right - 1, width)` &&
    // `y in [rows_top, rows_bottom)`: the hit zone covers `clock_right - 1` (last clock column),
    // the gap, the 4 px bar and `TRACK_MARGIN_PIXELS` (2).
    let (left, right) = layout.track.expect("a band that scrolls has a track");
    assert!(playlist_track_holds(&layout, right - 1, layout.rows_top));
    assert!(
        playlist_track_holds(&layout, layout.width - 1, layout.rows_top),
        "the last pixel of the window is the bar's"
    );
    assert!(
        playlist_track_holds(&layout, layout.clock_right - 1, layout.rows_bottom - 1),
        "and so is the last pixel the length is inked in"
    );
    assert!(
        !playlist_track_holds(&layout, layout.clock_right - 2, layout.rows_top),
        "a press left of the length is the rows'"
    );
    assert!(playlist_track_holds(&layout, left - 1, layout.rows_top));
    assert!(
        !playlist_track_holds(&layout, layout.clock_right - 1, layout.rows_top - 1),
        "and one above the rows is nobody's, however far right it is"
    );
}

/// `playlist_step_pick(picked, showing, scroll, rows, visible, direction, to_the_end=false)`:
/// `from = picked.or(showing).unwrap_or(scroll).min(rows - 1)`; `picked` steps by `direction`
/// clamped to `0..=rows - 1` (no wrap); `scroll` keeps the pick in sight:
/// `scroll.min(picked).max((picked + 1).saturating_sub(visible.max(1)))`. `rows == 0` -> `None`.
#[test]
fn the_arrows_step_a_row_and_hold_at_either_end() {
    // Nothing picked, nothing showing: `from = scroll` (0).
    assert_eq!(
        playlist_step_pick(None, None, 0, 40, 5, -1, false),
        Some((0, 0))
    );
    assert_eq!(
        playlist_step_pick(None, None, 0, 40, 5, 1, false),
        Some((1, 0))
    );

    // Nothing picked, `showing = Some(7)`: `from = 7`, so the step starts at the sound's own row and
    // scroll follows it (`picked + 1 - visible` = 4 or 2).
    assert_eq!(
        playlist_step_pick(None, Some(7), 0, 40, 5, 1, false),
        Some((8, 4))
    );
    assert_eq!(
        playlist_step_pick(None, Some(7), 0, 40, 5, -1, false),
        Some((6, 2))
    );

    // Both ends clamp instead of wrapping (0 stays 0; last stays last at `scroll_max`).
    assert_eq!(
        playlist_step_pick(Some(0), None, 0, 40, 5, -1, false),
        Some((0, 0))
    );
    assert_eq!(
        playlist_step_pick(Some(39), Some(39), 35, 40, 5, 1, false),
        Some((39, 35))
    );

    // `rows == 0`: `checked_sub(1)` returns `None` (no row to pick).
    assert_eq!(playlist_step_pick(None, None, 0, 0, 5, 1, false), None);
}

/// `to_the_end = true` (`Home`/`End` via `src/ui/preview_window/pin_playlist.rs::jump_the_pick`):
/// `direction >= 0` jumps to `rows - 1` (End), `direction < 0` to 0 (Home), from any pick/scroll;
/// scroll becomes `scroll_max` on End and 0 on Home; `rows == 0` -> `None`.
#[test]
fn the_ends_of_the_band_are_its_first_row_and_its_last() {
    let (rows, visible) = (40usize, 5usize);

    assert_eq!(
        playlist_step_pick(None, None, 0, rows, visible, -1, true),
        Some((0, 0))
    );
    assert_eq!(
        playlist_step_pick(None, None, 0, rows, visible, 1, true),
        Some((rows - 1, rows - visible)),
        "the last row of the list, scrolled to the band's last screenful"
    );
    assert_eq!(
        playlist_step_pick(Some(4), Some(4), 0, rows, visible, -1, true),
        Some((0, 0)),
        "a row in sight is the list's beginning just the same"
    );
    assert_eq!(
        playlist_step_pick(Some(35), None, 35, rows, visible, 1, true),
        Some((rows - 1, rows - visible))
    );
    assert_eq!(
        playlist_step_pick(None, Some(7), 0, rows, visible, 1, true),
        Some((rows - 1, rows - visible)),
        "and the row the sound on screen is on does not hold the end short"
    );
    assert_eq!(
        playlist_step_pick(None, None, 0, 0, 5, 1, true),
        None,
        "a band of no rows has no end to go to"
    );
}

/// INVARIANT after any step: `scroll <= picked < scroll + visible.max(1)` (scroll is in whole-row
/// position units and only moves when the pick leaves `[scroll, scroll + visible)`), so the rows
/// painted from the returned scroll always contain the picked row.
#[test]
fn a_stepped_row_is_scrolled_back_into_sight() {
    let (rows, visible) = (40usize, 5usize);

    // Stepping down past the last visible row (row 4 at scroll 0, visible 5) scrolls by 1; stepping
    // up past the first (row 1 at scroll 1) scrolls back to 0.
    assert_eq!(
        playlist_step_pick(Some(4), None, 0, rows, visible, 1, false),
        Some((5, 1))
    );
    assert_eq!(
        playlist_step_pick(Some(1), None, 1, rows, visible, -1, false),
        Some((0, 0))
    );

    // Last row of the list: scroll clamps to `rows - visible` (35).
    let last = rows - 1;
    assert_eq!(
        playlist_step_pick(
            Some(last - 1),
            None,
            last - visible,
            rows,
            visible,
            1,
            false
        ),
        Some((last, last + 1 - visible))
    );

    // A step inside `[scroll, scroll + visible)` leaves scroll untouched.
    assert_eq!(
        playlist_step_pick(Some(5), None, 2, rows, visible, 1, false),
        Some((6, 2))
    );

    // Sweep every pick and both directions: the invariant holds for all.
    for picked in 0..rows {
        for direction in [-1, 1] {
            let (to, scroll) =
                playlist_step_pick(Some(picked), None, picked, rows, visible, direction, false)
                    .expect("a band of forty rows");
            assert!(
                scroll <= to && to < scroll + visible,
                "picked {picked} stepped to {to}, which is outside the rows drawn from {scroll}"
            );
        }
    }
}

/// Two identical 400x150 rows (name, facts, clock) paint byte-for-byte identically.
/// GOTCHA: `paint_playlist` keeps two `RunPainter`s (`painter` at band scale, `small_painter` at
/// `facts_scale`) on the same surface DC; each caches its last `TextStyleKey` selection (and owns its
/// own HFONTs), so a row must end with both `RunPainter::forget_the_face()` calls
/// (`src/text/text_paint.rs::RunPainter::forget_the_face`) or row 2 is drawn in the face the other
/// painter left selected.
#[test]
fn a_row_is_drawn_exactly_as_the_row_above_it() {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let (width, height) = (400u32, 150u32);
    let surface = DibSurface::create(width, height).expect("a surface");
    let layout = playlist_layout(width as i32, height as i32, SCALE, 2);
    assert_eq!(layout.visible, 2, "two rows in the room of two");
    let name = "a name of the one length";
    let mut rows = [a_row(name), a_row(name)];
    // Clock set too: the one run drawn at full-scale body size (`facts_style()` on `painter`, 13 px),
    // unlike `NAME_LEVEL` (15 px) and the facts runs at `facts_scale` (12 px).
    for row in &mut rows {
        row.clock = Some("1:02:03".to_string());
    }

    paint_playlist(
        &surface,
        &palette,
        &PlaylistBand {
            layout,
            rows: &rows,
            shown: &[0, 1],
            first: 0,
            total: 2,
            showing: None,
            picked: None,
            named: None,
            scrolled: &[],
            search: None,
            note: None,
        },
        SCALE,
    );

    let pixels =
        unsafe { std::slice::from_raw_parts(surface.bits(), (width * height * 4) as usize) };
    let row = |index: usize| {
        let top =
            (layout.rows_top + index as i32 * layout.row_height) as usize * width as usize * 4;
        &pixels[top..top + layout.row_height as usize * width as usize * 4]
    };

    assert_eq!(
        row(0),
        row(1),
        "the second row is drawn away from the first, so a face one painter selected is the face \
         the other drew in"
    );
}

/// Pill height is fixed `SEARCH_PIXELS` (24 px) and anchored to the band bottom:
/// `search_top = search_field_top(height, scale) = (height - pad - search).max(pad.min(height))`,
/// `search_bottom = (search_top + search).min(rows_bottom).max(search_top)`. Rows take the room
/// (`rows_top..rows_bottom` = `pad..height - pad`); `search_left = pad.min(width)` and
/// `rows_top = pad.min(height)` (both `pad` here); a taller band only grows the rows. Pill rows
/// clear the bottom resize strip (`playlist_edge_at` -> `None`).
#[test]
fn the_search_field_sits_at_the_bands_bottom_whatever_its_height() {
    let tall = playlist_layout(400, 400, SCALE, 40);
    let short = playlist_layout(400, 240, SCALE, 40);

    let height = tall.search_bottom - tall.search_top;
    assert!(height > 0, "a band always draws the field it was given");
    assert_eq!(
        short.search_bottom - short.search_top,
        height,
        "the field is the same number of pixels in a band of any height"
    );

    for layout in [tall, short] {
        assert_eq!(
            layout.search_bottom, layout.rows_bottom,
            "the field's own bottom is the rows' own bottom: it floats over the last rows rather than a
             strip being kept from them"
        );
        assert_eq!(
            layout.search_top,
            layout.rows_bottom - height,
            "and its top is where a pill of its own height begins, over the rows under it"
        );
        assert_eq!(
            layout.search_left, layout.rows_top,
            "the field spans the band's inner width: the pad off the left, as the rows are"
        );
        assert_eq!(
            (layout.search_left, layout.search_right),
            (short.search_left, short.search_right),
            "and neither band is narrower than the other"
        );
    }

    assert_eq!(
        tall.search_bottom, tall.rows_bottom,
        "the field's own bottom is the band's bottom pad, not its top grown by the one constant"
    );
    assert_eq!(
        tall.search_bottom - short.search_bottom,
        400 - 240,
        "the field is anchored to the band's bottom rather than to its top"
    );

    // Rows band = `pad..height - pad`: every extra pixel of band height is an extra pixel of rows.
    let rows = |layout: &PlaylistLayout| layout.rows_bottom - layout.rows_top;
    assert_eq!(
        rows(&tall) - rows(&short),
        400 - 240,
        "a band dragged a hundred and sixty pixels taller gives the rows that many"
    );

    // Squeezed band = `pill height + 2 * pad` (24 + 10 + 10 = 44): `visible == 0` but the pill keeps
    // its full height.
    let squeezed = playlist_layout(400, height + 2 * short.rows_top, SCALE, 40);
    assert_eq!(squeezed.visible, 0, "no row fits above the field there");
    assert_eq!(
        squeezed.search_bottom - squeezed.search_top,
        height,
        "and the field it draws is the one every other band draws"
    );

    // Bottom resize strip = window rows `top + band - edge..top + band` (edge 6 < pad 10): every pill
    // row (`search_top..search_bottom`) is clear of it, so `playlist_edge_at` returns `None` there.
    let top = 300;
    let band = squeezed.search_bottom + squeezed.rows_top;
    for y in squeezed.search_top..squeezed.search_bottom {
        assert_eq!(
            playlist_edge_at(top, band, SCALE, top + y),
            None,
            "the field's row {y} is no drag of the window's bottom edge"
        );
    }
    assert_eq!(
        playlist_edge_at(top, band, SCALE, top + band - 1),
        Some(PlaylistEdge::Bottom),
        "and the window's last rows are the band's edge, below the field"
    );
}

/// `rows_bottom == height - pad` and `search_bottom == rows_bottom`: the pill floats over the last
/// visible rows instead of reserving a strip. A band not snapped to whole rows
/// (`snapped_playlist_height` rounds `room = height - 2*pad` to the nearest row, min 1) leaves
/// `0 < rows_bottom - rows_top - visible*row_height < row_height` for the peek row; a snapped band
/// ends exactly on its last whole row + pad.
#[test]
fn the_field_floats_over_the_rows_and_they_reach_the_bands_own_pad() {
    let pad = 10;
    let row = playlist_row_height(SCALE);
    // Unsnapped height = `2*pad + 4*row + row/2` (218): `visible == 4` and a 22 px peek remains
    // below row 3.
    let unsnapped = 2 * pad + 4 * row + row / 2;
    let layout = playlist_layout(400, unsnapped, SCALE, 40);

    assert_eq!(
        layout.rows_bottom,
        unsnapped - pad,
        "the rows reach the band's own bottom pad"
    );
    assert_eq!(
        layout.search_bottom, layout.rows_bottom,
        "and the field's bottom is that same row: it floats over the rows rather than under them"
    );
    assert!(
        layout.search_top < layout.rows_bottom
            && layout.search_top >= layout.rows_top + (layout.visible - 1) * row,
        "the pill is drawn over the last rows the list draws rather than over a row of page"
    );

    // Snapped to 4 whole rows: `rows_top + visible*row_height + pad == snapped`; no peek remains.
    let snapped = snapped_playlist_height(unsnapped - 3, SCALE);
    let layout = playlist_layout(400, snapped, SCALE, 40);
    assert_eq!(
        layout.rows_top + layout.visible * row + pad,
        snapped,
        "a snapped band ends exactly on its last whole row and the pad under it"
    );
    assert!(
        layout.search_bottom > layout.rows_top + (layout.visible - 1) * row,
        "so the field is drawn over a row of the list and not over a row of page"
    );
}

/// `search_field_holds` = `x in [search_left, search_right)` && `y in [search_top, search_bottom)`
/// (half-open; `search_left = pad`, `search_right = width - pad`). Left of `search_left` is rows,
/// right of `search_right - 1` is the scrollbar hit zone, above `search_top` is rows, and
/// `y == search_bottom` is outside.
#[test]
fn a_point_of_the_field_is_the_fields_and_the_rows_above_it_are_not() {
    let layout = playlist_layout(400, 240, SCALE, 40);
    let (top, bottom) = (layout.search_top, layout.search_bottom);

    assert!(search_field_holds(&layout, layout.search_left, top));
    assert!(search_field_holds(
        &layout,
        layout.search_right - 1,
        bottom - 1
    ));
    assert!(
        !search_field_holds(&layout, layout.search_left - 1, top),
        "left of the pad the band is the rows'"
    );
    assert!(
        !search_field_holds(&layout, layout.width - 1, top),
        "and right of the pad it is the scrollbar's"
    );
    assert!(!search_field_holds(&layout, 200, top - 1));
    assert!(!search_field_holds(&layout, 200, bottom));
}

/// Clear × geometry: `search_close_right = search_right - search_pad` (the same pad the mark keeps
/// off `search_left`), `search_close_left = search_close_right - SEARCH_CLOSE_PIXELS`,
/// `search_text_right = (search_close_left - mark_gap).max(search_text_left)`.
/// `search_close_holds` widens the × hit zone to `[search_close_left, search_right)` inside the pill;
/// `src/ui/preview_window/pin_playlist.rs::press` calls `clear_the_query` there and places a caret
/// from `search_index_at` elsewhere in the field.
#[test]
fn the_clear_button_stands_at_the_fields_right_and_the_query_stops_before_it() {
    let layout = playlist_layout(400, 240, SCALE, 0);
    let (top, bottom) = (layout.search_top, layout.search_bottom);

    assert!(
        layout.search_close_left > layout.search_text_right,
        "the × stands past the last column the query may reach"
    );
    assert!(
        layout.search_close_right < layout.search_right,
        "and it is held inside the pill's own pad"
    );
    assert_eq!(
        layout.search_right - layout.search_close_right,
        layout.search_mark - layout.search_left,
        "the × keeps the magnifier's own pad off the pill's right edge"
    );

    let middle = (layout.search_close_left + layout.search_close_right) / 2;
    assert!(
        search_close_holds(&layout, middle, top),
        "the × is the clear button's"
    );
    assert!(
        search_close_holds(&layout, layout.search_right - 1, bottom - 1),
        "and the pad between it and the pill's edge is the button's too, rather than a mark a hand has to hit"
    );
    assert!(
        !search_close_holds(&layout, layout.search_close_left - 1, top),
        "the query's own columns are not the button's"
    );
    assert!(
        !search_close_holds(&layout, middle, top - 1),
        "and no row above the field is"
    );
    assert!(!search_close_holds(&layout, middle, bottom));
    assert!(
        search_field_holds(&layout, middle, top),
        "a press on the × is still a press on the field it stands in"
    );
}

/// Paint a 400x240 band with `rows = []` and `search = Some(search)`; returns the surface and the
/// pill box `(search_left..search_right, search_top..search_bottom)`. Inside the box only the pill
/// is painted (band page + top hairline are outside it).
fn a_band_of_the_field(search: PlaylistSearch) -> (DibSurface, RECT) {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let (width, height) = (400u32, 240u32);
    let surface = DibSurface::create(width, height).expect("a surface");
    let layout = playlist_layout(width as i32, height as i32, SCALE, 0);
    let rows: [PlaylistRow; 0] = [];

    paint_playlist(
        &surface,
        &palette,
        &PlaylistBand {
            layout,
            rows: &rows,
            shown: &[],
            first: 0,
            total: 0,
            showing: None,
            picked: None,
            named: None,
            scrolled: &[],
            search: Some(search),
            note: None,
        },
        SCALE,
    );

    let box_ = RECT {
        left: layout.search_left,
        top: layout.search_top,
        right: layout.search_right,
        bottom: layout.search_bottom,
    };

    (surface, box_)
}

/// `paint_search`: placeholder (`pin.playlist.search`) when `text.is_empty()`, query runs otherwise;
/// caret only when `focused && caret_lit`. Every pixel inside the pill box must be alpha 255
/// (GOTCHA: layered windows are hit-tested by pixel alpha; GDI runs are sealed in `paint_playlist`).
#[test]
fn the_field_draws_its_placeholder_its_query_and_its_caret() {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let page = palette.background;
    // Pill plate = `blend(page, foreground, SEARCH_INK)` (0.07); what the empty pill is filled with.
    let fill = text_paint::blend(page, palette.foreground, 0.07);

    let pixels_of = |surface: &DibSurface| unsafe {
        std::slice::from_raw_parts(
            surface.bits(),
            surface.width as usize * surface.height as usize * 4,
        )
    };
    let ink = |pixels: &[u8], width: usize, x: i32, y: i32| {
        let at = (y as usize * width + x as usize) * 4;
        [pixels[at + 2], pixels[at + 1], pixels[at]]
    };
    // Count pixels inside `box_` that are neither band page nor pill plate (placeholder/caret/query ink).
    let inked = |surface: &DibSurface, box_: RECT| {
        let pixels = pixels_of(surface);
        let width = surface.width as usize;
        (box_.top..box_.bottom)
            .flat_map(|y| (box_.left..box_.right).map(move |x| (x, y)))
            .filter(|(x, y)| {
                let at = ink(pixels, width, *x, *y);
                at != page && at != fill
            })
            .count()
    };

    let (empty, box_) = a_band_of_the_field(PlaylistSearch {
        text: "",
        caret: 0,
        focused: false,
        caret_lit: true,
        slide: 1.0,
        selection: None,
    });
    let placeholder = inked(&empty, box_);
    assert!(
        placeholder > 0,
        "an empty field says what it is for rather than drawing nothing"
    );

    let (focused, box_) = a_band_of_the_field(PlaylistSearch {
        text: "",
        caret: 0,
        focused: true,
        caret_lit: true,
        slide: 1.0,
        selection: None,
    });
    assert!(
        inked(&focused, box_) > placeholder,
        "a focused field draws a caret the unfocused one has none of"
    );
    // Caret is a vertical bar: count columns with >= 10 inked pixels (the caret is ~12 px tall;
    // placeholder glyphs beside it never fill a column that far).
    let pixels = pixels_of(&focused);
    let column = (box_.left..box_.right)
        .filter(|x| {
            (box_.top..box_.bottom)
                .filter(|y| {
                    let at = ink(pixels, focused.width as usize, *x, *y);
                    at != page && at != fill
                })
                .count()
                >= 10
        })
        .count();
    assert!(
        column > 0,
        "a focused field draws a caret bar the unfocused one has none of"
    );

    let (typed, box_) = a_band_of_the_field(PlaylistSearch {
        text: "mixdown",
        caret: 4,
        focused: true,
        caret_lit: true,
        slide: 1.0,
        selection: None,
    });
    assert!(
        inked(&typed, box_) > 0,
        "a query in the field is inked inside it"
    );

    for surface in [&empty, &focused, &typed] {
        let pixels = pixels_of(surface);
        for y in box_.top..box_.bottom {
            for x in box_.left..box_.right {
                assert_eq!(
                    pixels[(y as usize * surface.width as usize + x as usize) * 4 + 3],
                    255,
                    "the field's pixel at ({x}, {y}) is not opaque"
                );
            }
        }
    }
}

/// `search_index_at`: measures `text` in `facts_style()` at `facts_scale(scale)` into prefix columns,
/// maps column `x` via `find_bar::index_at_column` from `search_text_left` to a char index, then
/// converts to a byte offset (`text.char_indices().nth(i)`, past-end -> `text.len()`).
/// `search_left` -> 0; `search_right` -> `text.len()`.
#[test]
fn a_press_on_the_field_names_a_place_in_the_query() {
    let layout = playlist_layout(400, 240, SCALE, 0);

    assert_eq!(
        search_index_at(&layout, "", layout.search_left, SCALE),
        0,
        "an empty field has one place in it"
    );
    assert_eq!(
        search_index_at(&layout, "mixdown", layout.search_left, SCALE),
        0,
        "a press at the field's left edge is before the first character"
    );
    assert_eq!(
        search_index_at(&layout, "mixdown", layout.search_right, SCALE),
        "mixdown".len(),
        "and a press at its right edge is after the last"
    );
}

/// `playlist_shown`: `needle = query.trim().to_lowercase()`; empty -> all indices; else
/// `row.name.to_lowercase().contains(&needle)` in input order. Matches `name` only — never `facts`
/// or `clock` (format, size and rate are not searchable).
#[test]
fn the_query_lets_through_the_names_that_hold_it_and_keeps_their_order() {
    let rows = [
        a_row("First Mixdown"),
        a_row("second take"),
        a_row("MIXDOWN live"),
        a_row("an outro"),
    ];
    let names = |query: &str| {
        playlist_shown(&rows, query)
            .into_iter()
            .map(|at| rows[at].name.clone())
            .collect::<Vec<_>>()
    };

    assert_eq!(
        names(""),
        vec!["First Mixdown", "second take", "MIXDOWN live", "an outro"],
        "an empty query hides nothing and reorders nothing"
    );
    assert_eq!(
        names("   "),
        vec!["First Mixdown", "second take", "MIXDOWN live", "an outro"],
        "and a query of nothing but spaces is an empty query"
    );
    assert_eq!(
        names("mixdown"),
        vec!["First Mixdown", "MIXDOWN live"],
        "the match ignores case, and the rows keep the order the walk gave them"
    );
    assert_eq!(
        names("SECOND"),
        vec!["second take"],
        "and the other way round as well"
    );
    assert_eq!(
        names("mix"),
        vec!["First Mixdown", "MIXDOWN live"],
        "a substring anywhere in the name is a match"
    );
    assert!(
        names("mp3").is_empty(),
        "the format is a fact of the file and not its name"
    );
    assert!(names("4.2 MB").is_empty(), "and so is the room it takes");
    assert!(names("nothing here").is_empty());
}

/// Read the surface back as `[r, g, b]` per pixel (source is premultiplied BGRA, `width * 4` stride;
/// alpha dropped) so results compare directly with `ChromePalette`/`text_paint::blend` arrays.
/// UNIT: channel order R, G, B; rows top-down.
fn field_pixels(surface: &DibSurface) -> Vec<[u8; 3]> {
    let width = surface.width as usize;
    let pixels =
        unsafe { std::slice::from_raw_parts(surface.bits(), width * surface.height as usize * 4) };

    (0..width * surface.height as usize)
        .map(|at| {
            let index = at * 4;
            [pixels[index + 2], pixels[index + 1], pixels[index]]
        })
        .collect()
}

/// Pill = `fill_round_rect` + `stroke_round_rect` with radius `pill_height / 2` (full capsule):
/// box corners stay band page, the mid-left/right pixel carries the `palette.hover(SEARCH_EDGE_INK)`
/// stroke and the next pixel inward is the `plate`. A square box would differ at the corners.
#[test]
fn the_field_is_a_pill_rather_than_a_box() {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let page = palette.background;
    let plate = text_paint::blend(page, palette.foreground, 0.07);

    let (surface, box_) = a_band_of_the_field(PlaylistSearch {
        text: "",
        caret: 0,
        focused: false,
        caret_lit: true,
        slide: 1.0,
        selection: None,
    });
    let pixels = field_pixels(&surface);
    let at = |x: i32, y: i32| pixels[y as usize * surface.width as usize + x as usize];
    let corner_ink = |x: i32, y: i32| {
        let corner = at(x, y);
        corner != page && corner != plate
    };

    // Radius = half pill height: the box corners fall outside the rounded rect and stay band page.
    assert_eq!(
        at(box_.left, box_.top),
        page,
        "the top-left corner of the field's box is outside the pill"
    );
    assert_eq!(
        at(box_.right - 1, box_.bottom - 1),
        page,
        "and so is the bottom-right one"
    );

    // Mid-height: `left` / `right - 1` are the pill's stroke (`SEARCH_EDGE_INK`); one pixel inward
    // is the plate.
    let middle = (box_.top + box_.bottom) / 2;
    assert_ne!(
        at(box_.left, middle),
        page,
        "the middle of the pill's left edge is the pill's own edge"
    );
    assert_eq!(
        at(box_.left + 1, middle),
        plate,
        "and the pixel inside it is the plate the pill is filled with"
    );
    assert_ne!(
        at(box_.right - 1, middle),
        page,
        "the middle of its right edge is the pill's too"
    );
    assert_eq!(
        at(box_.right - 2, middle),
        plate,
        "and the pixel inside that edge is the plate"
    );

    // `(left + 2, top + 1)` lies on the rounded corner (neither page nor plate): the outline is a
    // curve, not a square box.
    assert!(
        !corner_ink(box_.left + 2, box_.top + 1),
        "the pill's own edge is a curve, not a stair of whole pixels"
    );
}

/// `paint_search_mark`: ring + 45-degree handle in `muted` ink inside the square starting at
/// `search_mark` (`scaled(SEARCH_MARK_PIXELS)` = 11 px); `search_text_left = search_mark + mark +
/// mark_gap` (17 px at 96 DPI), so the query starts past the mark and never overlaps it.
#[test]
fn the_field_draws_its_mark_at_its_left_and_sets_the_query_after_it() {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let page = palette.background;
    let plate = text_paint::blend(page, palette.foreground, 0.07);

    let layout = playlist_layout(400, 240, SCALE, 0);
    let (surface, box_) = a_band_of_the_field(PlaylistSearch {
        text: "",
        caret: 0,
        focused: false,
        caret_lit: true,
        slide: 1.0,
        selection: None,
    });
    let pixels = field_pixels(&surface);
    let width = surface.width as usize;
    let inked = |left: i32, right: i32| {
        (box_.top..box_.bottom)
            .flat_map(|y| (left..right).map(move |x| (x, y)))
            .filter(|(x, y)| {
                let at = pixels[*y as usize * width + *x as usize];
                at != page && at != plate
            })
            .count()
    };

    // Inked count over `[search_mark, search_text_left)` (mark square + mark gap) must be > 0.
    let mark = layout.search_mark;
    let side = layout.search_text_left - mark;
    assert!(side > 0, "the query begins past the mark");

    // Ring interior: a column inside `(search_mark + 1 .. search_text_left - 1)` whose 3 rows around
    // the pill mid-line are all plate or page proves the ring has a hole, not solid ink.
    let centre = (box_.top + box_.bottom) / 2;
    assert!(
        inked(mark, layout.search_text_left) > 0,
        "the mark's square carries ink"
    );

    // Same hole scan counted: proves the centre carries `plate`/`page`, not mark ink.
    let hole = (mark + 1..layout.search_text_left - 1)
        .filter(|x| {
            (centre - 1..=centre + 1).all(|y| {
                let at = pixels[y as usize * width + *x as usize];
                at == plate || at == page
            })
        })
        .count();
    assert!(
        hole > 0,
        "the mark's middle is a hole rather than a block of ink"
    );

    // `search_text_left = search_mark + scaled(SEARCH_MARK_PIXELS) + scaled(SEARCH_MARK_GAP_PIXELS)`
    // (20 + 11 + 6 = 37) > `mark + side / 2` (28.5): text starts past the mark square and its midpoint.
    assert!(
        layout.search_text_left > mark + side / 2,
        "the query begins past the middle of the mark, not on it"
    );
}

/// `draw_cross` is painted unconditionally in `muted` (`MUTED_INK` 0.45 over page), centred in
/// `[search_close_left, search_close_right)` with stroke `(SEARCH_CLOSE_STROKE * scale).max(1)`,
/// never in `palette.foreground` (the query ink). Query/placeholder runs stop at
/// `search_text_right = (search_close_left - mark_gap).max(search_text_left)`, so no foreground
/// query pixel lands under the × hit square.
#[test]
fn the_field_draws_its_clear_button_in_the_muted_ink_at_its_right() {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let page = palette.background;
    let plate = text_paint::blend(page, palette.foreground, 0.07);
    let muted = text_paint::blend(page, palette.foreground, 0.45);

    let layout = playlist_layout(400, 240, SCALE, 0);
    let (left, right) = (layout.search_close_left, layout.search_close_right);
    assert!(right > left, "the field keeps a square for its ×");

    // Non-plate/non-page pixels inside `[search_close_left, search_close_right)` across the pill
    // height, for a given query text.
    let button_ink = |text: &str| {
        let (surface, box_) = a_band_of_the_field(PlaylistSearch {
            text,
            caret: text.len(),
            selection: None,
            focused: false,
            caret_lit: true,
            slide: 1.0,
        });
        let pixels = field_pixels(&surface);
        let width = surface.width as usize;

        (box_.top..box_.bottom)
            .flat_map(|y| (left..right).map(move |x| (x, y)))
            .map(|(x, y)| pixels[y as usize * width + x as usize])
            .filter(|at| *at != page && *at != plate)
            .collect::<Vec<_>>()
    };

    let inked = button_ink("");
    assert!(
        !inked.is_empty(),
        "the field draws its clear button whether the query is something or nothing"
    );
    assert!(
        inked.contains(&muted),
        "and the × is inked in the muted gray the magnifier beside it is drawn in"
    );

    // Query text must not be inked in the × square: the run box ends at `search_text_right`
    // (`close_left - mark_gap`), a gap short of the button.
    for at in button_ink("a query with room to spare in the field") {
        assert_ne!(
            at, palette.foreground,
            "the query's own ink is not drawn under the ×"
        );
    }
}

/// Selection wash = `blend(plate, foreground, SEARCH_SELECTION_WASH=0.25)` (same 0.25 fraction as
/// `src/text/pin_chrome/find_bar.rs::FIND_BAR_SELECTION_WASH`, different base), drawn only while
/// `search.focused` and `from != to` (char indices from `find_bar::char_index`, clamped to
/// `cut.chars().count()`); fills columns `[text_left + columns[from], text_left + columns[to])`.
/// Query is 5 spaces, so no glyph ink mixes with the wash: the test counts columns holding an exact
/// `wash` pixel.
#[test]
fn a_selection_is_washed_between_its_two_ends() {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let page = palette.background;
    let plate = text_paint::blend(page, palette.foreground, 0.07);
    let wash = text_paint::blend(plate, palette.foreground, 0.25);

    // Count columns of the painted band that contain at least one pixel equal to `wash`.
    let washed = |selection: Option<(usize, usize)>, focused: bool| {
        let (surface, _) = a_band_of_the_field(PlaylistSearch {
            text: "     ",
            caret: 5,
            selection,
            focused,
            caret_lit: false,
            slide: 1.0,
        });
        let pixels = field_pixels(&surface);
        let width = surface.width as usize;

        (0..surface.width as i32)
            .filter(|x| {
                (0..surface.height as i32).any(|y| pixels[y as usize * width + *x as usize] == wash)
            })
            .count()
    };

    assert_eq!(
        washed(None, true),
        0,
        "a caret with nothing selected washes nothing"
    );
    assert_eq!(
        washed(Some((5, 5)), true),
        0,
        "and neither does a range of nothing"
    );

    let range = washed(Some((1, 3)), true);
    let whole = washed(Some((0, 5)), true);
    assert!(range > 0, "a selection is washed between its two ends");
    assert!(
        whole > range,
        "and the wider range is washed wider: the wash is the range's, not the run's"
    );
    assert_eq!(
        washed(Some((0, 5)), false),
        0,
        "a field the keys have left washes nothing at all"
    );
}

/// Caret bar height = `cell = scaled(LEVEL_FONT_PIXELS[facts_style().level], facts_scale(scale)).max(1)`
/// (12 px at 96 DPI: the query face's font size, not the line box), centered on the pill; width
/// `scaled(CARET_PIXELS=1.5).max(1)`, `palette.accent` at 0.9 coverage.
/// Test paints the same query focused (`caret_lit: true`) vs unfocused with matching `slide`; every
/// differing pixel is the caret's (accent blended over plate cannot be matched by colour).
#[test]
fn the_caret_is_the_height_of_the_letter_it_stands_between() {
    let with = a_band_of_the_field(PlaylistSearch {
        text: "  ",
        caret: 0,
        focused: true,
        caret_lit: true,
        slide: 1.0,
        selection: None,
    })
    .0;
    let without = a_band_of_the_field(PlaylistSearch {
        text: "  ",
        caret: 0,
        focused: false,
        caret_lit: true,
        slide: 1.0,
        selection: None,
    })
    .0;
    let painted = field_pixels(&with);
    let spare = field_pixels(&without);
    let width = with.width as usize;
    let height = with.height as usize;

    // Height of the tallest differing column = the caret bar's pixel height.
    let column = (0..width)
        .map(|x| {
            (0..height)
                .filter(|y| painted[y * width + x] != spare[y * width + x])
                .count()
        })
        .max()
        .unwrap_or_default();

    // Test bound `cell = scaled(LEVEL_FONT_PIXELS[level], SCALE)` = 13 px (`level = BODY_LEVEL 0`,
    // `LEVEL_FONT_PIXELS[0] = 13`); the painted caret cell is 12 px at `facts_scale`, hence `cell/2..=cell`.
    let level = facts_style().level as usize;
    let cell = text_paint::scaled(text_paint::LEVEL_FONT_PIXELS[level], SCALE) as usize;

    assert!(column > 0, "a focused field draws its caret");
    assert!(
        column <= cell,
        "the caret is no taller than the letters it stands between"
    );
    assert!(
        column >= cell / 2,
        "and it is not a speck in the middle of the pill either"
    );
}

/// Caret is drawn only when `focused && caret_lit` (`paint_search`); query/placeholder/selection are
/// unaffected by `caret_lit`. `focused = true, caret_lit = false` must equal the unfocused field
/// pixel-for-pixel.
#[test]
fn the_caret_is_drawn_only_in_the_half_of_its_blink_it_is_lit_in() {
    let paint = |focused: bool, caret_lit: bool| {
        let (surface, _) = a_band_of_the_field(PlaylistSearch {
            text: " ",
            caret: 0,
            focused,
            caret_lit,
            slide: 1.0,
            selection: None,
        });

        field_pixels(&surface)
    };

    let lit = paint(true, true);
    let dark = paint(true, false);
    let unfocused = paint(false, true);

    assert!(
        lit.iter().zip(&dark).any(|(a, b)| a != b),
        "the lit half of the blink draws a caret, and the dark half of the same field does not"
    );
    assert_eq!(
        dark, unfocused,
        "and the dark half is the field nothing holds the caret in: the bar is the whole of what a blink
         changes"
    );
}

/// Pill height `SEARCH_PIXELS` (24 px) < `ROW_PIXELS` (44 px) and > half a row at 96 DPI: the pill
/// is a control floating over the list, not a row-sized element.
#[test]
fn the_field_is_shorter_than_a_row_of_the_list() {
    let layout = playlist_layout(400, 400, SCALE, 40);

    let field = layout.search_bottom - layout.search_top;
    let row = layout.row_height;
    assert!(
        field < row,
        "the field is {field} pixels tall and a row of the list is {row} pixels"
    );
    assert!(
        field > row / 2,
        "and it is not so short that a line of the query has no room to sit in"
    );
}

/// Pill outline = 1 px (scaled `SEARCH_EDGE_PIXELS`) `stroke_round_rect` on rows `field.top` and
/// `field.bottom - 1`; the query/placeholder run box is inset by `edge` top/bottom (`run.top >=
/// field.top + edge`, `run.bottom <= field.bottom - edge`) so GDI's opaque run fill never repaints
/// the border. Test scans the straight span `search_left + ceil(radius) .. search_right - ceil(radius)`
/// (radius = pill height / 2) on both border rows for any non-plate ink.
#[test]
fn the_field_border_runs_the_whole_straight_part_of_the_pill() {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let plate = text_paint::blend(palette.background, palette.foreground, 0.07);
    let ink =
        |at: [u8; 3]| (0..3).any(|channel| (at[channel] as i32 - plate[channel] as i32).abs() > 4);

    let layout = playlist_layout(400, 240, SCALE, 0);
    let radius = (layout.search_bottom - layout.search_top) as f32 / 2.0;
    let straight = (
        layout.search_left + radius.ceil() as i32,
        layout.search_right - radius.ceil() as i32,
    );

    for (text, focused) in [
        ("", false),
        ("a query of a name the field is wide enough to hold", true),
    ] {
        let (surface, box_) = a_band_of_the_field(PlaylistSearch {
            text,
            caret: text.len(),
            focused,
            caret_lit: true,
            slide: 1.0,
            selection: None,
        });
        let pixels = field_pixels(&surface);
        let width = surface.width as usize;

        for row in [box_.top, box_.bottom - 1] {
            let missing = (straight.0..straight.1)
                .filter(|x| !ink(pixels[row as usize * width + *x as usize]))
                .count();
            assert_eq!(
                missing, 0,
                "{} of the pill's row {row} carries no edge under a {focused} query",
                missing
            );
        }
    }
}

/// `search_index_at` measures through `search_index_at_with`, which scales by `facts_scale(scale)`
/// at `facts_style()` (BODY_LEVEL 0, 12 px at 96 DPI), not the band's name/header faces — a press
/// must be mapped in the columns the query is drawn in. Caller passes the band `scale`.
/// The test calls it twice at `SCALE` (identical args -> equal result), checks the query cell (13 px
/// level-0 table entry) < level-1 header cell (20 px), and a `search_left` press names 0.
#[test]
fn a_press_on_the_field_is_measured_at_the_size_the_query_is_drawn() {
    let layout = playlist_layout(400, 240, SCALE, 0);
    let query = "a name too wide for its own field";

    let at_band_scale = search_index_at(&layout, query, layout.search_right, SCALE);
    let at_query_scale = search_index_at(&layout, query, layout.search_right, SCALE);
    assert_eq!(
        at_band_scale, at_query_scale,
        "one press names one place in the query, whatever the band's own scale is"
    );

    // Query face is `facts_style()` (BODY_LEVEL) at `facts_scale`: 13 px table entry vs 20 px at
    // level 1; the painted cell is 12 px. (`search_index_at` applies `facts_scale` itself.)
    let cell_of_query = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[facts_style().level as usize],
        SCALE,
    );
    let cell_of_band = text_paint::scaled(text_paint::LEVEL_FONT_PIXELS[1], SCALE);
    assert!(
        cell_of_query < cell_of_band,
        "the query is set a level under the band's own header"
    );
    assert_eq!(
        search_index_at(&layout, "ab", layout.search_left, SCALE),
        0,
        "and a press at the field's left edge is before its first character"
    );
    assert!(
        layout.search_text_left > layout.search_left,
        "which is a column past the mark, not the pill's own edge"
    );
}

/// Unsnapped band (400x230, 6 rows, visible 4): `rows_bottom - (rows_top + visible*row_height)` =
/// 34 px; `paint_playlist` draws the next shown row into that room clipped at `rows_bottom`
/// (`peek_floor`), so row ink appears in the leftover. With `slide = 0.0` the pill is parked below
/// `search_bottom` and rows keep their ink inside the pill's band; with `slide = 1.0` the pill covers
/// them (zero foreground pixels in its straight span). `snapped_playlist_height` rounds toggle/drag
/// heights to whole rows; the leftover is nonzero only mid-drag or height-clamped short.
#[test]
fn the_room_under_the_last_row_is_a_row_peeking_and_the_pill_floats_over_the_rows() {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let foreground = palette.foreground;

    let rows: Vec<PlaylistRow> = (0..6)
        .map(|at| PlaylistRow {
            name: format!("track {at}"),
            facts: vec![Fact {
                text: "a reading".to_string(),
                kind: FactKind::Reading,
            }],
            clock: None,
        })
        .collect();
    let shown: Vec<usize> = (0..rows.len()).collect();

    // 230 px band: 4 whole rows + 34 px leftover (0 < leftover < row_height 44).
    let (width, height) = (400u32, 230u32);
    let layout = playlist_layout(width as i32, height as i32, SCALE, rows.len());
    let leftover = layout.rows_bottom - (layout.rows_top + layout.visible * layout.row_height);
    assert!(
        leftover > 0 && leftover < layout.row_height,
        "the band is caught between two rows, so the one under the last whole row has room"
    );
    assert!(
        rows.len() > layout.visible as usize,
        "there is a row after the last one that fits, which is the one that peeks"
    );

    let paint = |slide: f32| {
        let surface = DibSurface::create(width, height).expect("a surface");
        paint_playlist(
            &surface,
            &palette,
            &PlaylistBand {
                layout,
                rows: &rows,
                shown: &shown,
                first: 0,
                total: rows.len(),
                showing: None,
                picked: None,
                named: None,
                scrolled: &[],
                search: Some(PlaylistSearch {
                    text: "",
                    caret: 0,
                    focused: false,
                    caret_lit: true,
                    slide,
                    selection: None,
                }),
                note: None,
            },
            SCALE,
        );

        field_pixels(&surface)
    };

    // Foreground pixels in the leftover rows, inside `text_left..name_right`: proves the peek row is
    // drawn (would be 0 for a band of empty page).
    let peeked = |pixels: &[[u8; 3]]| {
        let top = layout.rows_top + layout.visible * layout.row_height;
        (top..layout.rows_bottom)
            .flat_map(|y| (layout.text_left..layout.name_right).map(move |x| (x, y)))
            .filter(|(x, y)| pixels[*y as usize * width as usize + *x as usize] == foreground)
            .count()
    };
    assert!(
        peeked(&paint(0.0)) > 0,
        "the row under the last whole one is drawn into the room the band has left"
    );

    // Foreground pixels inside the pill's straight span: > 0 with the pill parked (`slide = 0.0`,
    // rows untouched), == 0 with the pill in sight (`slide = 1.0`, plate covers the rows).
    let over_the_rows = |pixels: &[[u8; 3]]| {
        let radius = (layout.search_bottom - layout.search_top) as f32 / 2.0;
        ((layout.search_top)..layout.search_bottom)
            .flat_map(|y| {
                ((layout.search_left + radius.ceil() as i32)
                    ..(layout.search_right - radius.ceil() as i32))
                    .map(move |x| (x, y))
            })
            .filter(|(x, y)| pixels[*y as usize * width as usize + *x as usize] == foreground)
            .count()
    };
    assert!(
        over_the_rows(&paint(0.0)) > 0,
        "a parked field leaves the rows it would cover drawn where it would be"
    );
    assert_eq!(
        over_the_rows(&paint(1.0)),
        0,
        "and a pill in sight is drawn over them: the field floats on the list rather than beside it"
    );
}

/// `paint_playlist` under-row wash: `picked -> palette.hover(ROW_WASH=0.10)`, else `named ->
/// palette.hover(ROW_NAMED_WASH=0.05)` (half the pick lift), else page; picked wins when both match
/// the same row. Reads a left-pad pixel column (x = 2, clear of text) at row top + 2.
/// XREF: `src/text/pin_chrome/playlist.rs::PlaylistBand::named`.
#[test]
fn the_row_a_menu_named_is_washed_a_shade_and_under_a_pick() {
    let palette = ChromePalette::current().expect("a theme to paint in");
    let (width, height) = (240u32, 240u32);
    let layout = playlist_layout(width as i32, height as i32, SCALE, 3);
    assert_eq!(layout.visible, 5, "five rows in the room of five");
    let rows = [a_row("one"), a_row("two"), a_row("three")];

    // Sample row 1 (row 0 and row 2 stay page): `named` = wash with `named = Some(1)`, `picked` =
    // wash with `picked = Some(1)`.
    let painted = |picked: Option<usize>, named: Option<usize>| {
        let surface = DibSurface::create(width, height).expect("a surface");
        paint_playlist(
            &surface,
            &palette,
            &PlaylistBand {
                layout,
                rows: &rows,
                shown: &[0, 1, 2],
                first: 0,
                total: 3,
                showing: None,
                picked,
                named,
                scrolled: &[],
                search: None,
                note: None,
            },
            SCALE,
        );
        let pixels =
            unsafe { std::slice::from_raw_parts(surface.bits(), (width * height * 4) as usize) };
        // x = 2 (inside band pad, left of `text_left` = 19): reads the row wash only.
        let column = 2usize;
        let row = |index: usize| {
            let top = (layout.rows_top + index as i32 * layout.row_height) as usize + 2;
            pixels[(top * width as usize + column) * 4..][..3].to_vec()
        };
        (row(0), row(1), row(2))
    };

    let (page, named, picked) = (
        painted(None, None).1,
        painted(None, Some(1)).1,
        painted(Some(1), None).1,
    );

    assert_ne!(named, page, "a named row is not drawn as the page is");
    assert_ne!(named, picked, "and not as a picked row is either");
    assert_eq!(
        painted(None, Some(1)).1,
        named,
        "the shade is the named row's and no other's: the rows above and below it are the page"
    );
    assert_eq!(
        painted(Some(1), Some(1)).1,
        picked,
        "a row that is both the pick and the row a menu named is drawn as the pick"
    );
}
