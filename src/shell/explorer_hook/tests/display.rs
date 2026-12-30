use super::*;

/// `window_state::class_is_menu_popup_chrome` (class-name half of `window_is_menu_popup_chrome`)
/// matches lowercase substrings: `#32768`, `sitebridge`, `popup`, `flyout`, `menu`. Chrome classes
/// are refused; listing/frame/view/own-preview classes pass so presses keep answering for the
/// listing beneath.
#[test]
fn a_popup_class_is_chrome_and_a_listing_class_is_not() {
    for chrome in [
        "Microsoft.UI.Content.PopupWindowSiteBridge",
        "Microsoft.UI.Content.DesktopChildSiteBridge",
        "#32768",
        "Xaml_WindowedPopupClass",
        "Windows.UI.Core.CoreWindowFlyout",
        "MenuHostWindow",
    ] {
        assert!(
            class_is_menu_popup_chrome(chrome),
            "{chrome} is a menu or a flyout"
        );
    }

    for listing in [
        // List row host and the shell view's DirectUI host (`SHELLDLL_DefView` -> `DirectUIHWND`
        // or `SysListView32`, see `window_classes::file_dialog_class_matches`).
        "SysListView32",
        "DirectUIHWND",
        // Explorer folder frames (`window_classes::explorer_class_matches`).
        "CabinetWClass",
        "ExplorerWClass",
        // This app's own preview class (`src/ui/preview_window/event_loop.rs::PREVIEW_CLASS`); a
        // click landing on it is read as a click on the listing underneath
        // (`window_state::is_our_own_window`), so its name must not read as popup chrome.
        "RustHoverPreviewWindow",
        // Synthetic class strings for no window / unreadable class
        // (`probe_trace::window_class_of`).
        "none",
        "unreadable",
    ] {
        assert!(
            !class_is_menu_popup_chrome(listing),
            "{listing} is a window a listing can be read under"
        );
    }
}

/// Build a `DisplaySignature` of `(dpi, primary)` pairs, every entry sharing the fixed
/// `(0, 0, 1920, 1080)` rect: tests isolate per-display scale/primary changes, which a union of
/// display bounds would hide (`views::DisplaySignature`).
fn signed(displays: &[(u32, bool)]) -> DisplaySignature {
    DisplaySignature {
        displays: displays
            .iter()
            .map(|(dpi, primary)| DisplayEntry {
                rect: (0, 0, 1920, 1080),
                dpi: *dpi,
                primary: *primary,
            })
            .collect(),
    }
}

/// `probe_trace::display_signature_changed` compares whole `DisplaySignature`s: any per-display
/// rect/dpi/primary change is a change (a union rect would miss a rescale), an identical
/// signature is not, and a `None` previous (first look) is never a change.
#[test]
fn a_display_change_is_a_rescale_or_another_primary_display() {
    let before = signed(&[(96, true), (96, false)]);

    assert!(
        !display_signature_changed(Some(&before), &signed(&[(96, true), (96, false)])),
        "the same desktop is not a change"
    );
    assert!(
        display_signature_changed(Some(&before), &signed(&[(144, true), (96, false)])),
        "the primary display rescaled to 150% is one"
    );
    assert!(
        display_signature_changed(Some(&before), &signed(&[(96, true), (144, false)])),
        "and so is the second display rescaled, which the desktop's bounds do not show"
    );
    assert!(
        display_signature_changed(Some(&before), &signed(&[(96, false), (96, true)])),
        "and another display becoming the primary one"
    );

    assert!(
        !display_signature_changed(None, &before),
        "the first look at a desktop is not a change"
    );
}

/// Build `ExplorerWindowCounts` directly; `explorer_state_from_counts` reads only
/// `total`/`visible`/`reachable` plus its flags, never `cover`.
fn counts(
    total: usize,
    visible: usize,
    reachable: usize,
    cover: Option<RECT>,
) -> ExplorerWindowCounts {
    ExplorerWindowCounts {
        total,
        visible,
        reachable,
        cover,
    }
}

/// Stand-in `cover` rect: a 1920x1080 region at the origin (a maximized window on the primary
/// display). Tests supply the resulting `reachable` count directly; production
/// `window_state::window_is_behind_cover` is what reads `cover`.
fn primary_display() -> Option<RECT> {
    Some(RECT {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    })
}

/// A maximized window covering one display leaves an Explorer window on another display
/// reachable (`reachable == 1`), so the state must be `VisibleNotFocused` — the row that keeps
/// probing the pointer. Answering `HiddenByForeground` hid the preview and slept, so a pointer
/// crossing to the second display showed nothing until Explorer was clicked.
#[test]
fn a_window_beside_the_one_in_front_leaves_explorer_reachable() {
    assert_eq!(
        explorer_state_from_counts(&counts(1, 1, 1, primary_display()), false, false, false),
        ExplorerState::VisibleNotFocused
    );
}

/// With reachable Explorer windows, `pin_up` yields `ActiveFocus` (the fast row). The
/// `visible == 0` and `reachable == 0` rows are decided before `pin_up` is consulted, so a pin
/// cannot change a minimized or covered Explorer.
#[test]
fn a_pin_over_a_reachable_listening_is_the_active_arrangement() {
    assert_eq!(
        explorer_state_from_counts(&counts(1, 1, 1, None), true, false, false),
        ExplorerState::ActiveFocus,
        "a pin in front of a listing is that listing in use"
    );

    // `ActiveFocus` is paced by the tick's own clock; the rows `pin_up` cannot affect are
    // decided before it is consulted.
    let active = explorer_pace(ExplorerState::ActiveFocus, 15);
    assert_eq!(
        explorer_pace(
            explorer_state_from_counts(&counts(1, 1, 1, None), true, false, false),
            15
        ),
        active,
        "a pinned tick is asked on the tick's own clock"
    );
    assert_eq!(active.0, 15, "which is the tick setting, not a constant");

    for counts in [
        counts(2, 0, 0, primary_display()),
        counts(2, 2, 0, primary_display()),
    ] {
        assert_eq!(
            explorer_state_from_counts(&counts, true, false, false),
            explorer_state_from_counts(&counts, false, false, false),
            "minimized, or behind a window that covers it, a pin changes nothing"
        );
    }
}

/// `foreground_is_a_listing` table for `window_state::explorer_state_from_counts`: any listing in
/// front (`a_listing_is_previewed`: Explorer frame, dialog, Everything, Q-Dir, GPU-drawn manager,
/// visible desktop icon view) returns `ActiveFocus` before counts or `pin_up` are read.
/// WHY: a `#32770` dialog registers no Explorer window, so the counts read `NoExplorerWindows`
/// and the loop slept without probing the pointer — a file in a program's `Ctrl`+`O` dialog got
/// no preview. `foreground_cover_rect` answers `None` for a dialog/listing via
/// `focus_items::is_explorer_window` (not via `a_foreground_of_this_class_covers_what_is_behind`,
/// which is the class-only `Progman`/`WorkerW` gate), so a dialog cannot reach
/// `HiddenByForeground`.
/// A non-listing foreground leaves the counts/pin rows unchanged; with a reachable Explorer
/// window present it stays `VisibleNotFocused` (the pointer row), not a deep pace.
#[test]
fn a_dialog_in_front_is_the_active_arrangement() {
    // Dialog in front, no pin, no Explorer window open: still `ActiveFocus` (the pointer row), the
    // case a `#32770` was invisible to the counts in.
    assert_eq!(
        explorer_state_from_counts(&counts(0, 0, 0, None), false, true, false),
        ExplorerState::ActiveFocus,
        "a dialog is a listing with or without a folder window behind it"
    );

    // Pin up too: `pin_up` is not consulted once the foreground is a listing.
    assert_eq!(
        explorer_state_from_counts(&counts(0, 0, 0, None), true, true, false),
        ExplorerState::ActiveFocus,
        "a pin over a dialog is the pin over a listing it followed"
    );

    // Dialog in front with `reachable == 0` (`cover` supplied): the listing answer precedes the
    // `reachable` check.
    assert_eq!(
        explorer_state_from_counts(&counts(2, 2, 0, None), false, true, false),
        ExplorerState::ActiveFocus,
        "no window covers anything while the listing itself is in front"
    );

    // `foreground_is_a_listing == false`: every counts/pin row is unchanged.
    for (counts, expected) in [
        (counts(0, 0, 0, None), ExplorerState::NoExplorerWindows),
        (
            counts(2, 0, 0, primary_display()),
            ExplorerState::AllMinimized,
        ),
        (
            counts(2, 2, 0, primary_display()),
            ExplorerState::HiddenByForeground,
        ),
        (
            counts(1, 1, 1, primary_display()),
            ExplorerState::VisibleNotFocused,
        ),
        (
            counts(1, 1, 0, the_desktop_in_front()),
            ExplorerState::HiddenByForeground,
        ),
    ] {
        assert_eq!(
            explorer_state_from_counts(&counts, false, false, false),
            expected,
            "a window that is no listing leaves the rows as they were"
        );
    }

    // Pace follows the state: a dialog's `ActiveFocus` == the tick's own pace.
    let active = explorer_pace(ExplorerState::ActiveFocus, 15);
    assert_eq!(
        explorer_pace(
            explorer_state_from_counts(&counts(0, 0, 0, None), false, true, false),
            15
        ),
        active,
        "a dialog is paced like a folder window, and not like a program nobody is in"
    );
}

/// `foreground_is_ours` (a window of this app's — `window_state::is_our_own_window` preview, pin
/// menu, engine window/child — or a tracked pin window) answers before the counts:
/// `VisibleNotFocused` without a pin (the row that keeps probing the pointer), `ActiveFocus` with
/// `pin_up`.
/// WHY: counts cover Explorer folder windows + the visible desktop icon view only — Arke,
/// rustyfiles, Everything, Q-Dir and dialogs are in none of them — so a detached window in front
/// over a closed/minimized Explorer read `NoExplorerWindows`/`AllMinimized` and slept, disabling
/// hovers in those listings until a folder window opened.
/// ORDER: `foreground_is_a_listing` is checked before `foreground_is_ours`; all-false leaves
/// the rows unchanged (`NoExplorerWindows`).
#[test]
fn a_window_of_ours_in_front_asks_where_the_pointer_is() {
    for counts in [
        counts(0, 0, 0, None),
        counts(2, 0, 0, primary_display()),
        counts(2, 2, 0, primary_display()),
        counts(1, 1, 1, None),
    ] {
        assert_eq!(
            explorer_state_from_counts(&counts, false, false, true),
            ExplorerState::VisibleNotFocused,
            "a detached window in front is a window the pointer may leave for a listing behind it"
        );
    }

    assert_eq!(
        explorer_state_from_counts(&counts(0, 0, 0, None), true, false, true),
        ExplorerState::ActiveFocus,
        "a pin's own window in front is still the active arrangement"
    );
    assert_eq!(
        explorer_state_from_counts(&counts(0, 0, 0, None), false, true, true),
        ExplorerState::ActiveFocus,
        "and a listing in front is read as the listing, whichever else answers"
    );
    assert_eq!(
        explorer_state_from_counts(&counts(0, 0, 0, None), false, false, false),
        ExplorerState::NoExplorerWindows,
        "another program in front leaves the rows as they were"
    );

    let pointer_row = explorer_pace(
        explorer_state_from_counts(&counts(0, 0, 0, None), false, false, true),
        15,
    );
    assert_eq!(
        pointer_row,
        explorer_pace(ExplorerState::VisibleNotFocused, 15),
        "the row is the medium pointer check, not a deep sleep that never reads the pointer"
    );
}

/// Every visible Explorer window behind a covering foreground (`reachable == 0`) is
/// `HiddenByForeground`: the state that may sleep without probing the pointer, since nothing is
/// reachable.
#[test]
fn every_window_behind_the_one_in_front_is_hidden() {
    assert_eq!(
        explorer_state_from_counts(&counts(2, 2, 0, primary_display()), false, false, false),
        ExplorerState::HiddenByForeground
    );
}

/// Stand-in cover rect for a foreground desktop: the whole primary display `(0, 0, 1920, 1080)`,
/// the box that once made `Progman` read as a fullscreen window over every listing on it.
fn the_desktop_in_front() -> Option<RECT> {
    primary_display()
}

/// Desktop classes never cover a listing: `a_foreground_of_this_class_covers_what_is_behind`
/// rejects `Progman`/`WorkerW` case-insensitively and accepts every other class (including an
/// empty class). WHY: the desktop spans the whole display, so reading it as an ordinary
/// fullscreen foreground answered every Explorer window as hidden and the loop slept — the state
/// left when a player of this app's is killed while it holds the foreground.
/// Final assert shows the counts rule itself: a cover rect over every listing still gives
/// `HiddenByForeground`; only the class gate keeps the desktop from supplying one.
#[test]
fn the_desktop_in_front_hides_no_listing() {
    for desktop in ["Progman", "WorkerW", "progman"] {
        assert!(
            !a_foreground_of_this_class_covers_what_is_behind(desktop),
            "{desktop} is the desktop, and the desktop covers no listing"
        );
    }

    // Any other class is a window that may hide what is behind it.
    for window in [
        "CabinetWClass",
        "Chrome_WidgetWin_1",
        "ApplicationFrameWindow",
        "",
    ] {
        assert!(
            a_foreground_of_this_class_covers_what_is_behind(window),
            "{window} is a window, and a window in front may hide what is behind it"
        );
    }

    // What the counts rule does with the region: the desktop's own rect, read as a cover, gives
    // `HiddenByForeground` — which is why the class gate must reject it.
    assert_eq!(
        explorer_state_from_counts(&counts(1, 1, 0, the_desktop_in_front()), false, false, false),
        ExplorerState::HiddenByForeground,
        "a region over every listing is hidden, which is what the desktop's box must never be read as"
    );
}

/// With no covering foreground (`reachable == 1`), visible Explorer windows are
/// `VisibleNotFocused`.
#[test]
fn a_window_that_hides_nothing_leaves_explorer_visible() {
    assert_eq!(
        explorer_state_from_counts(&counts(1, 1, 1, None), false, false, false),
        ExplorerState::VisibleNotFocused
    );
}

/// With an ordinary foreground (`foreground_is_a_listing == false`,
/// `foreground_is_ours == false`), `counts.total == 0` returns `NoExplorerWindows` before
/// `visible`, `reachable` or `pin_up` are read. (A listing or own window in front is answered
/// earlier — see the other tests.)
#[test]
fn no_window_is_answered_before_the_window_in_front() {
    assert_eq!(
        explorer_state_from_counts(&counts(0, 0, 0, primary_display()), false, false, false),
        ExplorerState::NoExplorerWindows
    );
}

/// `counts.visible == 0` returns `AllMinimized` (before `reachable`/`pin_up`) when the foreground
/// is neither a listing nor ours.
#[test]
fn every_window_minimized_is_answered_as_minimized() {
    assert_eq!(
        explorer_state_from_counts(&counts(2, 0, 0, primary_display()), false, false, false),
        ExplorerState::AllMinimized
    );
}

/// `window_state::rect_contains` is inclusive rectangle containment: an inner rect equal to
/// `outer` or strictly inside holds; a rect beside it or reaching past an edge does not. What a
/// window in front hides is what its own rectangle holds.
#[test]
fn a_region_holds_only_what_is_inside_it() {
    let display = RECT {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let inside = RECT {
        left: 120,
        top: 90,
        right: 900,
        bottom: 700,
    };
    let covering = RECT {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let beside = RECT {
        left: 1920,
        top: 0,
        right: 3840,
        bottom: 1080,
    };
    let reaching = RECT {
        left: 1600,
        top: 0,
        right: 2400,
        bottom: 1080,
    };

    assert!(rect_contains(display, inside));
    assert!(
        rect_contains(display, covering),
        "a window covering the region is on it"
    );
    assert!(
        !rect_contains(display, beside),
        "the display beside it is outside it"
    );
    assert!(
        !rect_contains(display, reaching),
        "a window reaching past its edge is outside it"
    );
}

/// `probe_trace::flush_probe_counts` appends one line to `path` at most once per 1000 ms (gate
/// on `last`), carrying the named counters + per-kind slowest ms, then swaps the counters to 0;
/// it writes nothing when `walks`/`items`/`points` are all 0. The `RHP_HOOK_TRACE` gate
/// (`hook_trace_path`) lives in the caller; this test calls it directly with a temp file.
/// Single test rather than two: the `PROBE_*` statics are process-wide, and the ignored probe
/// test below also increments `PROBE_VIEW_WALKS`/`PROBE_VIEW_SETS_KEPT`, so assertions are floors
/// (`>=`), not exact totals.
#[test]
fn the_probe_counts_are_written_once_a_second_where_the_trace_asks() {
    let path = std::env::temp_dir().join(format!("rhp-hook-trace-{}.log", std::process::id()));
    let _ = std::fs::remove_file(&path);

    PROBE_VIEW_WALKS.fetch_add(2, Ordering::Relaxed);
    PROBE_VIEW_WINDOWS.fetch_add(7, Ordering::Relaxed);
    PROBE_VIEW_SETS_KEPT.fetch_add(4, Ordering::Relaxed);
    PROBE_VIEW_ANCHORED.fetch_add(3, Ordering::Relaxed);
    PROBE_ITEM_MEMO_HITS.fetch_add(6, Ordering::Relaxed);
    PROBE_POINTER_RESOLUTIONS.fetch_add(1, Ordering::Relaxed);
    note_probe_ms(&PROBE_VIEW_SLOWEST_MS, Duration::from_millis(9));
    note_probe_ms(&PROBE_ITEM_SLOWEST_MS, Duration::from_millis(11));

    let now = Instant::now();
    let mut last = now - Duration::from_secs(5);
    flush_probe_counts(now, &mut last, &path);

    let first = std::fs::read_to_string(&path).expect("the counts are written");

    /// Parse the number after `label` in the trace line; fields are named, not positional, so an
    /// added field cannot shift another's number. Trims `,`/`)`/`ms`.
    fn written(line: &str, label: &str) -> u64 {
        line.split(label)
            .nth(1)
            .and_then(|rest| rest.split_whitespace().next())
            .map(|value| value.trim_end_matches([',', ')']))
            .and_then(|value| value.trim_end_matches("ms").parse().ok())
            .unwrap_or_else(|| panic!("the line carries {label:?}: {line}"))
    }

    assert!(written(&first, "points ") >= 1, "points: {first}");
    assert!(written(&first, "view walks ") >= 2, "view walks: {first}");
    assert!(written(&first, "windows ") >= 7, "windows: {first}");
    assert!(written(&first, "sets kept ") >= 4, "sets kept: {first}");
    assert!(written(&first, "anchored ") >= 3, "anchored: {first}");
    assert!(written(&first, "item memo ") >= 6, "item memo: {first}");
    // Two slowest figures read by name: item walks `(slowest 11ms)` first, view walks
    // `(windows 7, slowest 9ms)` second.
    assert!(
        first.contains("(slowest 11ms)"),
        "the item walks are timed apart from the view walks: {first}"
    );
    assert!(
        first.contains("slowest 9ms)"),
        "the view walks carry their own slowest: {first}"
    );

    // A second flush within the same second writes nothing (one line per second, not per tick).
    PROBE_VIEW_WALKS.fetch_add(1, Ordering::Relaxed);
    flush_probe_counts(now, &mut last, &path);

    let second = std::fs::read_to_string(&path).expect("the counts are still written");
    let _ = std::fs::remove_file(&path);

    assert_eq!(second.lines().count(), 1, "one line a second: {second}");
}

/// Ignored manual probe against the real desktop shell: a real `IShellWindows` collection, the
/// views a real window holds, and `anchored_view_context` for the window under the pointer.
/// The only ignored test under `src/shell/explorer_hook/tests/`; needs a desktop. Run with
/// `cargo test -- --ignored the_probe_reads_the_place`.
///
/// Asserts probe shape, not the machine-specific answer: any `Some` context names a non-zero view
/// window; a second probe of the same place either reuses the kept view set (no new view walk,
/// `PROBE_VIEW_SETS_KEPT` up) or, when the first walk found no view, walks again
/// (`PROBE_VIEW_WALKS` up) rather than answering from an empty set.
#[test]
#[ignore = "reads the shell of the desktop it runs on"]
fn the_probe_reads_the_place_out_of_the_window_the_pointer_is_in() {
    // Every call on this path is Shell COM, so the thread needs an STA apartment — the same
    // `hook_session::ComGuard::init_sta()` the hook thread takes; neither pumps messages.
    if unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) }.is_err() {
        println!("no apartment: nothing could be asked of the shell");
        return;
    }

    let mut resolver = ItemResolver::new(None);
    resolver.rebuild_shell();

    let Some(pointer) = read_pointer() else {
        println!("no pointer to ask about");
        return;
    };
    let Some(window) = item_window_of(pointer.window) else {
        println!("no item window to ask about");
        return;
    };

    let kept = PROBE_VIEW_SETS_KEPT.load(Ordering::Relaxed);
    let context = anchored_view_context(&mut resolver, window, true);
    let walks = PROBE_VIEW_WALKS.load(Ordering::Relaxed);

    // An answer names a view, and a view is a window: zero `shell_view_hwnd` would mean an
    // answer that came from no view (`views::ItemWindow::view_holding` requires `view_hwnd != 0`).
    if let Some(context) = &context {
        assert_ne!(context.shell_view_hwnd, 0, "an answer names a window");
    }

    // Second probe of the same place: a non-empty set kept by the first call
    // (`resolver.window_views`, window live, registration count unchanged) is reused by
    // `shell_views::frame_views` — no new `PROBE_VIEW_WALKS`, `PROBE_VIEW_SETS_KEPT` increments.
    // A walk that found no view is not kept (`frame_views` stores `(!views.is_empty())`), so the
    // second probe walks again and `PROBE_VIEW_WALKS` increments instead.
    let held_views = resolver
        .window_views
        .as_ref()
        .map(|set| set.views.len())
        .unwrap_or(0);

    let _ = anchored_view_context(&mut resolver, window, true);

    if held_views > 0 {
        assert_eq!(
            PROBE_VIEW_WALKS.load(Ordering::Relaxed),
            walks,
            "a probe of the same place reads no view set again"
        );
        assert!(
            PROBE_VIEW_SETS_KEPT.load(Ordering::Relaxed) > kept,
            "and the set the first probe read is what answered it"
        );
    } else {
        assert!(
            PROBE_VIEW_WALKS.load(Ordering::Relaxed) > walks,
            "a walk that found no view is not an answer to keep"
        );
    }

    // Printed, not only asserted: when the pointer is in no Shell view the assertions can pass
    // (`held_views == 0` -> re-walk) without describing anything; the numbers tell the cases apart.
    match &context {
        Some(context) => println!(
            "the pointer is in view {} with folder {:?} (view walks {walks} before it)",
            context.shell_view_hwnd, context.folder_path
        ),
        None => println!("the pointer is in no view a Shell window holds"),
    }

    unsafe { CoUninitialize() };
}
