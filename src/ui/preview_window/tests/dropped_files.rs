use super::*;
use windows::Win32::System::Memory::GMEM_ZEROINIT;
use windows::Win32::UI::Shell::DROPFILES;

/// A synthetic drop list (`HDROP`) shaped like the one the Shell hands a `WM_DROPFILES` window: a
/// `GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT)` block starting with `DROPFILES`, followed by every
/// name as NUL-terminated UTF-16 (`fWide = true`) and a final NUL. `pFiles` is the byte offset of
/// the names from the block start (`size_of::<DROPFILES>()`), not a pointer. The window reads
/// entry 0 with `DragQueryFileW` and returns the list with `DragFinish`.
///
/// SAFETY: the caller owns the returned `HDROP` and must pass it to `DragFinish` exactly once (the
/// `src/ui/preview_window/pin_drop.rs::take_drop` road does); the block is unlocked before return.
/// CONTRACT: the returned `HDROP` is `block`, the `GlobalAlloc` handle (what a `WM_DROPFILES`
/// window receives and what `DragQueryFileW`/`DragFinish` are handed), not `base`, the
/// `GlobalLock` pointer: for `GMEM_MOVEABLE` the two are different addresses.
unsafe fn a_file_list(names: &[&Path]) -> HDROP {
    // UTF-16 names, each NUL-terminated, then one more NUL ending the list.
    let mut units: Vec<u16> = Vec::new();
    for name in names {
        units.extend(name.as_os_str().encode_wide());
        units.push(0);
    }
    units.push(0);

    // ORDER: `DROPFILES` header at offset 0, UTF-16 name units at `head`. `GMEM_ZEROINIT` zeroes
    // the block so a short name cannot read stale bytes; the allocation is moveable global memory,
    // the kind the Shell's drop list uses. UNIT: `pFiles` is a byte offset from the block start.
    let head = std::mem::size_of::<DROPFILES>();
    let bytes = head + units.len() * std::mem::size_of::<u16>();
    let block = GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT, bytes)
        .expect("a block the Shell's list lives in");
    let base = GlobalLock(block) as *mut u8;
    let files = DROPFILES {
        pFiles: head as u32,
        pt: POINT { x: 0, y: 0 },
        fNC: false.into(),
        fWide: true.into(),
    };
    std::ptr::write(base as *mut DROPFILES, files);
    std::ptr::copy_nonoverlapping(units.as_ptr() as *const u8, base.add(head), units.len() * 2);
    // ORDER: `GlobalUnlock` takes the `GlobalAlloc` handle `block`, and so does the `HDROP`
    // returned: `DragQueryFileW` and `DragFinish` are handed that handle, not `base`, the
    // `GlobalLock` pointer (a different address for `GMEM_MOVEABLE`).
    let _ = GlobalUnlock(block);
    HDROP(block.0)
}

/// A test-owned folder (recreated under the temp dir) with the entries a drop is judged by:
/// `a.png` and `b.png` (showable), `run.exe` (no list claims it) and subfolder `a folder` (refused
/// as not a file, not stepped over).
fn a_folder_of_drops(name: &str) -> PathBuf {
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-pin-drop-tests")
        .join(name);
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(folder.join("a folder")).expect("a folder a test can write to");

    for (file, bytes) in [
        ("a.png", vec![0u8; 8]),
        ("b.png", vec![0u8; 8]),
        ("run.exe", vec![0u8; 8]),
    ] {
        std::fs::write(folder.join(file), bytes).expect("a file a test can write");
    }

    folder
}

/// A standing `PinnedPreview` at a 100x100 box on `path` with all chrome, so a drop is answered
/// against a pin that is showing something.
fn a_pin_on(path: &Path) -> PinnedPreview {
    PinnedPreview {
        path: path.to_path_buf(),
        ..overlay_pin((0, 0, 100, 100), PinChrome::always())
    }
}

/// INVARIANT: `pin_drop::the_pin_can_show` decides by name and `is_file()` stat only, never by
/// content (it runs on the UI thread): a `.png` is claimed by a list, a `.exe` by none, a folder is
/// not a file and is refused (its listing is not the pin's window), and a missing path is refused.
/// XREF: `src/ui/preview_window/pin_drop.rs::{the_pin_can_show, take_drop}`.
#[test]
fn a_drop_is_supported_by_its_name_and_refused_for_a_folder_or_a_kind_nothing_shows() {
    let folder = a_folder_of_drops("support");

    assert!(
        pin_drop::the_pin_can_show(&folder.join("a.png")),
        "a picture is what a pin is shown, and the image list's own name claims it"
    );
    assert!(
        !pin_drop::the_pin_can_show(&folder.join("run.exe")),
        "a program is no kind of preview, so there is nothing to show and nothing to say"
    );
    assert!(
        !pin_drop::the_pin_can_show(&folder.join("a folder")),
        "a folder is not a file, and the listing it would be is not this window's"
    );
    assert!(
        !pin_drop::the_pin_can_show(&folder.join("nothing here.png")),
        "and a file that is not there is no file to show"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// CONTRACT: a multi-file drop yields one pick, entry 0, carried as a single `PathBuf` through
/// `pin_drop::PIN_DROP` (`DroppedOn` has no list field), so the loop takes one pick, not a queue.
/// Proved here by seeding `PIN_DROP` and running the loop's take (`pin_walk::take_pin_pick`); the
/// list-to-slot half (entry 0 only) is proved in
/// `a_drop_is_read_off_the_list_the_message_carried_and_the_list_is_given_back`.
#[test]
fn a_drop_of_several_files_leaves_one_pick_and_the_first_of_them() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let folder = a_folder_of_drops("several");

    let first = folder.join("a.png");
    let second = folder.join("b.png");
    if let Ok(mut slot) = pin_drop::PIN_DROP.lock() {
        *slot = Some(pin_drop::DroppedOn {
            path: first.clone(),
            put_away: false,
        });
    }

    let mut pin = a_pin_on(&second);
    pin.path = second.clone();
    stand_pin(Some(pin));

    let mut pin_pick = None;
    let mut pin_held_pick = None;
    let mut pin_swap_requested = None;
    let mut pin_walk = Some(PinStep {
        at: second.clone(),
        from: second.clone(),
        direction: 1,
        to_the_end: None,
        order: vec![second.clone()],
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Images),
    });
    if let Some(drop) = pin_drop::take_dropped_on() {
        pin_walk = None;
        pin_swap_requested = drop.put_away.then(|| drop.path.clone());
        pin_pick = Some(drop.path);
    }

    let Some((path, walk, _user_named)) = take_pin_pick(
        &mut pin_pick,
        &mut pin_held_pick,
        &mut pin_swap_requested,
        &mut pin_walk,
        false,
    ) else {
        panic!("a drop the window took is a pick the loop has");
    };
    assert_eq!(
        path, first,
        "the file the hand dragged first is the file the pin is shown"
    );
    assert!(
        walk.is_none(),
        "and the walk it was stepping is gone with it: the next press re-anchors on the dropped file"
    );
    assert!(
        pin_pick.is_none(),
        "the slot is emptied by the take, so the tick after this one has nothing of the drop"
    );

    stand_pin(None);
    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// CONTRACT: `pin_drop::take_drop` reads the file name from the `HDROP` list (`DragQueryFileW`,
/// entry 0 via `read_dropped_file`) and calls `DragFinish` on every road (accepted, refused,
/// empty); a list the window still holds after answering is one the Shell never gets back.
/// XREF: `src/ui/preview_window/pin_drop.rs::{take_drop, read_dropped_file, the_pin_can_show}`.
#[test]
fn a_drop_is_read_off_the_list_the_message_carried_and_the_list_is_given_back() {
    let folder = a_folder_of_drops("reading");
    let picture = folder.join("a.png");
    let program = folder.join("run.exe");

    // SAFETY: each `HDROP` is made by `a_file_list` on this thread and consumed exactly once by
    // `take_drop` (which calls `DragFinish`).
    let accepted = unsafe { pin_drop::take_drop(a_file_list(&[picture.as_path()])) };
    assert_eq!(
        accepted.as_deref(),
        Some(picture.as_path()),
        "the file a pin can show comes back as the file it names"
    );

    let refused = unsafe { pin_drop::take_drop(a_file_list(&[program.as_path()])) };
    assert!(
        refused.is_none(),
        "and a file no kind previews is read and refused, rather than left to be refused unread"
    );

    // Several entries: only entry 0 is queried (`read_dropped_file`); later entries are never read.
    let several = unsafe {
        pin_drop::take_drop(a_file_list(&[
            picture.as_path(),
            folder.join("b.png").as_path(),
        ]))
    };
    assert_eq!(
        several.as_deref(),
        Some(picture.as_path()),
        "one drop is one file, and it is the first of the list"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// CONTRACT: a bubble drop carries `DroppedOn { put_away: true }`; the loop calls
/// `restore_pin(&Win32PinWindow, PinRestore::Update)` (the update road, no focus steal; not the
/// key's `PinRestore::Key` or the stand-in press's `PinRestore::Pressed`) before installing the
/// file by the ordinary pick road.
/// XREF: `src/ui/preview_window/pin_drop.rs::DroppedOn::put_away`,
/// `src/ui/preview_window/pin_bubble.rs::{restore_pin, PinRestore}`,
/// `src/ui/preview_window/event_loop.rs::run_preview_window`.
#[test]
fn a_drop_on_a_bubble_brings_the_pin_back_on_the_file_it_names() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let folder = a_folder_of_drops("bubble");

    let showing = folder.join("a.png");
    let dropped = folder.join("b.png");
    let mut pin = a_pin_on(&showing);
    pin.path = showing.clone();
    pin.collapsed = true;
    stand_pin(Some(pin));
    assert!(
        pin_is_collapsed(),
        "the pin is away in its bubble, which is the window the drop lands on"
    );

    if let Ok(mut slot) = pin_drop::PIN_DROP.lock() {
        *slot = Some(pin_drop::DroppedOn {
            path: dropped.clone(),
            put_away: true,
        });
    }

    let Some(drop) = pin_drop::take_dropped_on() else {
        panic!("the drop the window took is the loop's to find");
    };
    assert!(
        drop.put_away,
        "the file was dropped on the bubble, so the pin has to come back for it"
    );
    // The restore is the loop's answer to `put_away`; nothing else here touches the collapse, so
    // `!pin_is_collapsed()` afterwards is what the restore did.
    restore_pin(&Win32PinWindow, PinRestore::Update);
    assert!(
        !pin_is_collapsed(),
        "a drop on the bubble is the pin put back up rather than a file with no window to show it in"
    );

    stand_pin(None);
    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// CONTRACT: with `Pin Mode → Update Preview → Follow Selection` (`config.pin_update_enabled`) off,
/// a drop is still taken: the pick-arm gate in
/// `src/ui/preview_window/event_loop.rs::run_preview_window` is `pin_pick_dropped ||
/// pin_update_enabled() || !user_named` (pin up), and a drop sets `pin_pick_dropped` because the
/// file was handed to the window itself rather than picked behind it in the listing. Proved against
/// a local copy of that gate, not a loop run.
#[test]
fn a_drop_is_taken_with_the_update_setting_off() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let folder = a_folder_of_drops("gate");

    let showing = folder.join("a.png");
    let dropped = folder.join("b.png");
    let mut pin = a_pin_on(&showing);
    pin.path = showing.clone();
    stand_pin(Some(pin));

    // `pin_update_enabled` forced off for this test and restored on drop through a poison-tolerant
    // lock read, so a test running beside this one is not answered with this test's setting (same
    // guard pattern as `src/ui/preview_window/tests/walk.rs::WalkEveryFile`).
    struct TheRowOff(bool);
    impl TheRowOff {
        fn now() -> Self {
            let mut config = CONFIG.lock().expect("the configuration");
            let was = config.pin_update_enabled;
            config.pin_update_enabled = false;
            TheRowOff(was)
        }
    }
    impl Drop for TheRowOff {
        fn drop(&mut self) {
            // Poison-tolerant read: a test that failed while holding the CONFIG lock leaves it
            // poisoned, and the row this guard put down must come back up anyway.
            let mut config = CONFIG
                .lock()
                .unwrap_or_else(|poisoned| poisoned.into_inner());
            config.pin_update_enabled = self.0;
        }
    }
    let _off = TheRowOff::now();
    assert!(!pin_update_enabled(), "the row this test is about is off");

    if let Ok(mut slot) = pin_drop::PIN_DROP.lock() {
        *slot = Some(pin_drop::DroppedOn {
            path: dropped.clone(),
            put_away: false,
        });
    }

    // ORDER (mirrors `src/ui/preview_window/event_loop.rs::run_preview_window`): take the drop,
    // clear `pin_walk`, set `pin_pick_dropped`, put the path in `pin_pick`.
    let mut pin_pick = None;
    let mut pin_held_pick = None;
    let mut pin_swap_requested = None;
    let mut pin_walk = Some(PinStep {
        at: showing.clone(),
        from: showing.clone(),
        direction: 1,
        to_the_end: None,
        order: vec![showing.clone()],
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Images),
    });
    let mut dropped_pick = false;
    if let Some(drop) = pin_drop::take_dropped_on() {
        pin_walk = None;
        dropped_pick = true;
        pin_pick = Some(drop.path);
    }
    assert!(
        dropped_pick,
        "the drop is the loop's, and the walk it was stepping is gone with it"
    );
    assert!(
        pin_walk.is_none(),
        "so the next press re-anchors on the dropped file rather than the folder it came from"
    );

    let taken = take_pin_pick(
        &mut pin_pick,
        &mut pin_held_pick,
        &mut pin_swap_requested,
        &mut pin_walk,
        false,
    );
    let Some((path, walk, user_named)) = taken else {
        panic!("a drop the window took is a pick the loop has");
    };
    assert_eq!(
        path, dropped,
        "the file a hand dropped is the file asked for"
    );
    assert!(walk.is_none(), "and it is nobody's step of a walk");
    assert!(
        user_named,
        "a drop arrives as a file the user named, which is what the row below would refuse"
    );
    // GOTCHA: this closure mirrors the pick-arm gate in
    // `src/ui/preview_window/event_loop.rs::run_preview_window` (`pin_pick_dropped ||
    // pin_update_enabled() || !user_named`); a change to that gate must be mirrored here. With the
    // row off, the drop flag still admits the file; without the flag the same pick (`user_named`
    // true) is refused.
    let gate = |dropped: bool| dropped || pin_update_enabled() || !user_named;
    assert!(
        gate(true),
        "a file dragged onto the window is answered with the row that gates a pick behind it off"
    );
    assert!(
        !gate(false),
        "and the same file picked behind the window is what that row refuses"
    );

    stand_pin(None);
    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// CONTRACT: an unshowable drop (`the_pin_can_show` false) writes nothing: no `DroppedOn` in
/// `PIN_DROP`, no pick, no walk change, and the pin keeps its file. Refusal happens at arrival in
/// `take_drop`, not at pick time, because a pick refusal steps the walk over the file
/// (`pin_step_off`) and a drop is not a walk step.
/// XREF: `src/ui/preview_window/pin_drop.rs::take_drop`,
/// `src/ui/preview_window/pin_walk.rs::take_pin_pick`.
#[test]
fn a_refused_drop_leaves_the_pick_the_walk_and_the_pins_file_alone() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let folder = a_folder_of_drops("refused");

    let showing = folder.join("a.png");
    let mut pin = a_pin_on(&showing);
    pin.path = showing.clone();
    stand_pin(Some(pin));
    let held = PinStep {
        at: showing.clone(),
        from: showing.clone(),
        direction: 1,
        to_the_end: None,
        order: vec![showing.clone(), folder.join("b.png")],
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Images),
    };
    stand_pin_walk(Some(held.clone()));

    // Refusal is decided in `take_drop` before anything reaches `PIN_DROP`, so asking the filter
    // predicate directly proves the arrival refusal; `take_drop`'s refused road is covered in
    // `a_drop_is_read_off_the_list_the_message_carried_and_the_list_is_given_back`.
    for refused in [folder.join("run.exe"), folder.join("a folder")] {
        assert!(
            !pin_drop::the_pin_can_show(&refused),
            "a drop the pin cannot show is one it says nothing about and writes down nowhere"
        );
    }
    assert!(
        pin_drop::take_dropped_on().is_none(),
        "and the loop finds nothing where the window left nothing"
    );

    let mut pin_pick = None;
    let mut pin_held_pick = None;
    let mut pin_swap_requested = None;
    let mut walk = take_pin_walk();
    // `awaiting = true` suppresses the parked walk as a pick source (`take_pin_pick`): with the pick
    // slots empty and the walk not consulted, only a drop-written pick could answer.
    assert!(
        take_pin_pick(
            &mut pin_pick,
            &mut pin_held_pick,
            &mut pin_swap_requested,
            &mut walk,
            true,
        )
        .is_none(),
        "so there is no pick, and the pin is not asked for another file"
    );
    assert_eq!(
        pinned_path().as_deref(),
        Some(showing.as_path()),
        "the file on the window is the file it was showing"
    );
    if let Some(mut state) = pin_state() {
        if let Some(standing) = state.walk_mut() {
            *standing = Some(held);
        }
    }

    stand_pin(None);
    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}
