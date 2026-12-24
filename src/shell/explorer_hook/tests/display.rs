use super::*;

/// What the chrome rule refuses, and the windows it must leave alone: the class name is the
/// only thing that tells a popup from the listing it covers, and the listing's own windows
/// are the ones a press has to keep answering for.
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
        // The view itself, and the DirectUI frame the toolbar and the rows are drawn in.
        "SysListView32",
        "DirectUIHWND",
        // The frame and the file list, under whatever Explorer is showing.
        "CabinetWClass",
        "ExplorerWClass",
        // This app's own, standing over the listing — a press on it *is* a press on the
        // listing, so a name of our own must not be mistaken for a popup's.
        "RustHoverPreviewWindow",
        // What a tick that read no window, or could not read one, is logged as.
        "none",
        "unreadable",
    ] {
        assert!(
            !class_is_menu_popup_chrome(listing),
            "{listing} is a window a listing can be read under"
        );
    }
}

/// A signature of one display, which is all the tests here need: what is compared
/// is a display's own place and scale, not what the desktop adds up to.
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

/// What the signature is for: a display rescaled, or another one made the primary,
/// rearranges everything Explorer is drawing without moving the desktop's own
/// bounds — so both are changes, and a desktop that did not change is not.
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

/// One state's counts, from the numbers `explorer_state_from_counts` decides by.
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

/// The region a maximized window on the primary display covers, which is what a
/// hidden answer is measured against.
fn primary_display() -> Option<RECT> {
    Some(RECT {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    })
}

/// The case this was fixed for: a maximized window on one display leaves an
/// Explorer window on the display beside it reachable, so the state has to be the
/// one that keeps asking where the cursor is. Answered as hidden, the loop hides
/// the preview and sleeps without ever asking, and a pointer that crossed over to
/// the second display shows nothing at all until the click that focuses Explorer.
#[test]
fn a_window_beside_the_one_in_front_leaves_explorer_reachable() {
    assert_eq!(
        explorer_state_from_counts(&counts(1, 1, 1, primary_display()), false, false, false),
        ExplorerState::VisibleNotFocused
    );
}

/// A pin standing over a listing is that listing being worked in, so the loop is paced as it
/// is rather than as a window nobody is in. What it is *not* is an answer for a minimized
/// Explorer or one behind a maximized window: those keep the deep and long rows.
#[test]
fn a_pin_over_a_reachable_listening_is_the_active_arrangement() {
    assert_eq!(
        explorer_state_from_counts(&counts(1, 1, 1, None), true, false, false),
        ExplorerState::ActiveFocus,
        "a pin in front of a listing is that listing in use"
    );

    // Which is what the ladder reads as the fast row, and only on the fast row: the two
    // states a pin cannot make anything of are asked before the pin is looked at, so they
    // are the same with and without one.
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

/// **The table a Common Item Dialog walks**, which is the whole of what the listing argument of
/// `explorer_state_from_counts` is: a dialog in front is a listing in use whichever of the two holds
/// the keyboard, and every other arrangement is the one it was.
///
/// The dialog answers `ActiveFocus` with no folder window open at all, which is the row the fix is for:
/// a `#32770` is no Explorer window, so the counts read `NoExplorerWindows` and the loop hid the
/// preview and never asked where the pointer was — a hover of a file in Chrome's or Notepad's `Ctrl`+`O`
/// could not happen at all, and the file the user was looking at was one no preview was ever put up for.
///
/// A foreground that is neither — Chrome's own window, a message box, a program's settings page —
/// keeps the rows it had, and there is nothing to add here: it is not a window this loop can read a
/// file in, and where an Explorer window is reachable beside it the pointer may still cross to that
/// window, so the row stays the one that asks where the pointer is rather than dropping to the deep
/// pace. What cannot happen is a dialog reaching `HiddenByForeground`: a listing covers nothing, so
/// `foreground_cover_rect` answers `None` for one (see `a_foreground_of_this_class_covers_what_is_behind`).
#[test]
fn a_dialog_in_front_is_the_active_arrangement() {
    // A dialog in front, no pin, no folder window open: the row the pointer has to be read on, and the
    // case the `#32770` was invisible to.
    assert_eq!(
        explorer_state_from_counts(&counts(0, 0, 0, None), false, true, false),
        ExplorerState::ActiveFocus,
        "a dialog is a listing with or without a folder window behind it"
    );

    // And with a pin up, which is the arrangement a pick in the dialog leaves: the pin is over a listing
    // the user is working in, exactly as it is over a folder view.
    assert_eq!(
        explorer_state_from_counts(&counts(0, 0, 0, None), true, true, false),
        ExplorerState::ActiveFocus,
        "a pin over a dialog is the pin over a listing it followed"
    );

    // A dialog in front of a folder window which a maximized window would otherwise have been read as
    // covered: the dialog is what the user is in, and that is the row, not the covered one.
    assert_eq!(
        explorer_state_from_counts(&counts(2, 2, 0, None), false, true, false),
        ExplorerState::ActiveFocus,
        "no window covers anything while the listing itself is in front"
    );

    // Every row a foreground that is no listing can reach is unchanged: the two answered before the
    // counts, the hidden row, and the two that ask where the pointer is.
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

    // And the pace each row is answered with, read through the same table: a dialog's row is the tick's
    // own, which is what makes the hover machinery run at all while one is in front.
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

/// **A window of this app's own in front asks where the pointer is instead of counting Explorer
/// windows.** A detached window takes the foreground without being a listing, and every listing
/// that is not Explorer's own — Arke, rustyfiles, Everything, Q-Dir — is in none of the counts.
/// Reading those counts while a detached window holds the foreground made a closed or minimized
/// File Explorer answer `NoExplorerWindows`/`AllMinimized`, which sleeps without ever reading the
/// pointer: a hover in one of those listings did nothing at all until a File Explorer window was
/// opened. The pointer row is the one that keeps asking; a pin's own window keeps the active row.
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

/// Every window Explorer has showing behind the window in front is the one case
/// that may sleep without asking: there is nothing left for the pointer to reach.
#[test]
fn every_window_behind_the_one_in_front_is_hidden() {
    assert_eq!(
        explorer_state_from_counts(&counts(2, 2, 0, primary_display()), false, false, false),
        ExplorerState::HiddenByForeground
    );
}

/// The region the desktop covers when it is the window in front: the whole display, which is what
/// made it read as a fullscreen window over every listing on it.
fn the_desktop_in_front() -> Option<RECT> {
    primary_display()
}

/// **A desktop left in front is no window over the listing.** `Progman` and `WorkerW` are drawn over
/// the whole display, so a gate that reads the window in front by its rectangle alone answers every
/// Explorer window as hidden behind it — and the loop then hides the preview and sleeps, which is a
/// hover that does nothing at all until the user clicks some other window. That is the state a
/// player of this app's leaves behind when it is killed while it holds the foreground.
#[test]
fn the_desktop_in_front_hides_no_listing() {
    for desktop in ["Progman", "WorkerW", "progman"] {
        assert!(
            !a_foreground_of_this_class_covers_what_is_behind(desktop),
            "{desktop} is the desktop, and the desktop covers no listing"
        );
    }

    // The same box under any other class is a window over the listing, which is the whole of what
    // the two classes above are kept out of.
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

    // And what the gate does with the region: the desktop's own rectangle, read as a window's, is the
    // answer the state went hidden on.
    assert_eq!(
        explorer_state_from_counts(&counts(1, 1, 0, the_desktop_in_front()), false, false, false),
        ExplorerState::HiddenByForeground,
        "a region over every listing is hidden, which is what the desktop's box must never be read as"
    );
}

/// A foreground window that hides nothing — an ordinary one — leaves every
/// Explorer window reachable, whatever display it is on.
#[test]
fn a_window_that_hides_nothing_leaves_explorer_visible() {
    assert_eq!(
        explorer_state_from_counts(&counts(1, 1, 1, None), false, false, false),
        ExplorerState::VisibleNotFocused
    );
}

/// No Explorer window at all is answered before anything the window in front
/// does: there is nothing to be hidden and nothing to ask about.
#[test]
fn no_window_is_answered_before_the_window_in_front() {
    assert_eq!(
        explorer_state_from_counts(&counts(0, 0, 0, primary_display()), false, false, false),
        ExplorerState::NoExplorerWindows
    );
}

/// Every Explorer window minimized is minimized whatever the window in front is.
#[test]
fn every_window_minimized_is_answered_as_minimized() {
    assert_eq!(
        explorer_state_from_counts(&counts(2, 0, 0, primary_display()), false, false, false),
        ExplorerState::AllMinimized
    );
}

/// A region holds a window that is inside it — including one that covers it whole —
/// and does not hold one on the display beside it, or one that reaches past its
/// edge: what a window in front hides is what its own rectangle holds.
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

/// The counts a run is measured by are written where it asked for them, once a
/// second rather than once a probe, and the line carries the numbers themselves
/// rather than only being evidence that something ran — see
/// `flush_probe_counts`.
///
/// One test rather than two: the counters are process-wide, and two tests adding
/// to them at the same time would be asserting about each other's numbers. What
/// is asserted is a floor for the same reason — the probe test beside this one
/// walks a real shell and adds to some of the same counters, so a run holding
/// both would otherwise be reading the other test's totals.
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

    /// The number written after one label of the line, which is the whole of what
    /// this is reading: the fields are named rather than positional so that one
    /// being added does not silently shift another one's number into its place.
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
    // Two slowest figures, and the first of them belongs to the item walks: read
    // by name so that one field being added cannot shift another's number into
    // its place.
    assert!(
        first.contains("(slowest 11ms)"),
        "the item walks are timed apart from the view walks: {first}"
    );
    assert!(
        first.contains("slowest 9ms)"),
        "the view walks carry their own slowest: {first}"
    );

    // A second flush inside the same second writes nothing more: what a run being
    // measured costs is a line a second, not a line a tick.
    PROBE_VIEW_WALKS.fetch_add(1, Ordering::Relaxed);
    flush_probe_counts(now, &mut last, &path);

    let second = std::fs::read_to_string(&path).expect("the counts are still written");
    let _ = std::fs::remove_file(&path);

    assert_eq!(second.lines().count(), 1, "one line a second: {second}");
}

/// The probe against the shell the machine is actually running — the part of this
/// no unit test reaches: a real window collection, the views a real window holds, and
/// what the view the pointer is in is then asked.
///
/// Ignored because it needs a desktop, which is the same reason the other probes
/// here are. Run by hand: `cargo test -- --ignored the_probe_reads_the_place`.
///
/// What it asserts is about the shape of the probe rather than about the answer,
/// because the answer is whatever this machine happens to have under its pointer:
/// that a place is read out of the views the pointed-at window holds, and that a
/// second probe of the same place reads no view set again — the property the whole
/// arrangement is for, and the one an argument cannot settle.
#[test]
#[ignore = "reads the shell of the desktop it runs on"]
fn the_probe_reads_the_place_out_of_the_window_the_pointer_is_in() {
    // Every call on this path is a Shell object's, so the thread needs an
    // apartment before any of it is asked for — the same one the hook thread
    // takes, which never pumps either.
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

    // An answer names a view, and a view is a window: an answer with no window
    // behind it would be one that came from somewhere no view was ever found.
    if let Some(context) = &context {
        assert_ne!(context.shell_view_hwnd, 0, "an answer names a window");
    }

    // The second probe of an unmoved pointer is answered out of the set the first
    // one read: a window's views are its own until a tab or a window is opened or
    // closed, and reading them again for every probe is the cost that grows with
    // how many tabs are open. What is not kept is a walk that found no view at all —
    // the shell met between two of them — and there the second probe reads again
    // rather than being answered from a set that has nothing in it (see `frame_views`).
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

    // Said out loud rather than only asserted: a run whose pointer is in none of the
    // Shell windows passes the assertions above without describing anything, and the
    // numbers are how that is told apart from a run that answered.
    match &context {
        Some(context) => println!(
            "the pointer is in view {} with folder {:?} (view walks {walks} before it)",
            context.shell_view_hwnd, context.folder_path
        ),
        None => println!("the pointer is in no view a Shell window holds"),
    }

    unsafe { CoUninitialize() };
}
