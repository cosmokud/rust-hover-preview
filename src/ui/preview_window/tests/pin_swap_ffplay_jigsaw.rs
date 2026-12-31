use super::*;
use std::time::{Duration, Instant};

// Env-gated repro loop for the ffplay portrait->landscape pick (native-engine sibling:
// `src/ui/preview_window/tests/pin_swap_ffplay_native.rs`): drives the real swap between two
// real ffplay players and screenshots the desktop every tick, to see the tiled/scrambled
// picture the fast case leaves where the two shapes disagree.
//
// GOTCHA: the fixture stands an overlay pin with no film host, so `swap_pinned_media` takes the
// take-down + launch road and answers `PinSwap::Ready`; `PinSwap::Holding` is the hosted road's
// answer (`pin_film_host::the_picture_stands_to_keep`) and this fixture does not reproduce it.
//
// Stderr log (`jigsaw ...`): `hold_out`, `VIDEO_PID`/`VIDEO_HWND`, and every visible top-level
// window of player A (outgoing) and B (incoming) read off the desktop (`EnumWindows`), largest
// first. Shots: `std::env::temp_dir()/jigsaw/jigsaw_<tag>.bmp` (`shoot`). `RHP_REPRO_JIGSAW`
// names a folder holding `portrait.mp4` and `landscape.mp4`; without it the test prints what to
// set and returns. Build the pair with straight FFmpeg:
//
//   ffmpeg -f lavfi -i testsrc2=size=240x320:rate=30:duration=4 -pix_fmt yuv420p portrait.mp4
//   ffmpeg -f lavfi -i testsrc2=size=640x360:rate=30:duration=4 -pix_fmt yuv420p landscape.mp4
fn jigsaw_files() -> Option<(PathBuf, PathBuf)> {
    let dir = std::env::var("RHP_REPRO_JIGSAW").ok().map(PathBuf::from)?;
    let portrait = dir.join("portrait.mp4");
    let landscape = dir.join("landscape.mp4");
    (portrait.is_file() && landscape.is_file()).then_some((portrait, landscape))
}

/// Film boxes `(left, top, right, bottom)` in screen pixels, both anchored at `(100, 80)` the way
/// two picks out of one listing land: portrait 360x480, landscape 960x540, so the two overlap.
const PORTRAIT_BOX: (i32, i32, i32, i32) = (100, 80, 460, 560);
const LANDSCAPE_BOX: (i32, i32, i32, i32) = (100, 80, 1060, 620);

/// Screenshot crop `(x, y, width, height)` in screen pixels: both boxes with 40 px margin on the
/// left/top and 60 px on the right/bottom (x 60..1120, y 40..680).
const SHOT: (i32, i32, i32, i32) = (60, 40, 1060, 640);

/// One visible unowned top-level window found on the desktop: its `hwnd` as `isize` and its
/// `(left, top, right, bottom)` rect.
struct SeenWindow {
    hwnd: isize,
    rect: (i32, i32, i32, i32),
}

struct Collect {
    pid: u32,
    found: Vec<SeenWindow>,
}

/// `EnumWindows` callback for `visible_windows_for_pid`: pushes every visible, unowned, non-empty
/// top-level window owned by `collect.pid`; never stops the walk (`BOOL(1)`). Sorting is the
/// caller's (`visible_windows_for_pid`, largest area first).
unsafe extern "system" fn collect_windows(
    hwnd: HWND,
    lparam: LPARAM,
) -> windows::Win32::Foundation::BOOL {
    use windows::Win32::Foundation::BOOL;
    let collect = &mut *(lparam.0 as *mut Collect);
    let mut window_pid: u32 = 0;
    GetWindowThreadProcessId(hwnd, Some(&mut window_pid));
    if window_pid != collect.pid {
        return BOOL(1);
    }
    if !IsWindowVisible(hwnd).as_bool() {
        return BOOL(1);
    }
    if let Ok(owner) = GetWindow(hwnd, GW_OWNER) {
        if !owner.is_invalid() {
            return BOOL(1);
        }
    }
    let mut rect = RECT::default();
    if GetWindowRect(hwnd, &mut rect).is_err() {
        return BOOL(1);
    }
    if rect.right <= rect.left || rect.bottom <= rect.top {
        return BOOL(1);
    }
    collect.found.push(SeenWindow {
        hwnd: hwnd.0 as isize,
        rect: (rect.left, rect.top, rect.right, rect.bottom),
    });
    BOOL(1)
}

/// Visible unowned top-level windows of `pid` (`0` -> empty), largest area first.
fn visible_windows_for_pid(pid: u32) -> Vec<SeenWindow> {
    if pid == 0 {
        return Vec::new();
    }
    let mut collect = Collect {
        pid,
        found: Vec::new(),
    };
    unsafe {
        let _ = EnumWindows(
            Some(collect_windows),
            LPARAM(&mut collect as *mut Collect as isize),
        );
    }
    collect.found.sort_by_key(|seen| {
        -((seen.rect.2 - seen.rect.0) as i64 * (seen.rect.3 - seen.rect.1) as i64)
    });
    collect.found
}

/// Print one `jigsaw <tag>` line: `hold_out`, published `VIDEO_PID`/`VIDEO_HWND`, and every visible
/// window of `pid_a` (A) and the published pid (B) with rects; a non-zero pid with no window prints
/// `[no visible window]`.
fn log_switch(tag: &str, pid_a: u32, hold_out: bool) {
    let pid_b = VIDEO_PID.load(Ordering::SeqCst);
    let hwnd = VIDEO_HWND.load(Ordering::SeqCst);
    let mut line =
        format!("jigsaw {tag}: hold_out={hold_out} VIDEO_PID={pid_b} VIDEO_HWND={hwnd:#x}");
    for (name, pid) in [("A", pid_a), ("B", pid_b)] {
        for seen in visible_windows_for_pid(pid) {
            let (l, t, r, b) = seen.rect;
            line.push_str(&format!(" {name}[hwnd={:#x} {l},{t},{r},{b}]", seen.hwnd));
        }
        if pid != 0 && visible_windows_for_pid(pid).is_empty() {
            line.push_str(&format!(" {name}[no visible window]"));
        }
    }
    eprintln!("{line}");
}

/// Write a 32-bit BMP screenshot of `SHOT` to `std::env::temp_dir()/jigsaw/jigsaw_<tag>.bmp`
/// and print its path; reads the desktop straight off the screen DC with GDI `BitBlt`/`GetDIBits`
/// (no crate). File header height is positive (bottom-up BMP); the DIB is requested top-down
/// (`biHeight = -height`) and the row copy reverses it to bottom-up BGRX (X = unused alpha byte).
fn shoot(tag: &str) {
    let (x, y, width, height) = SHOT;
    let path = std::env::temp_dir()
        .join("jigsaw")
        .join(format!("jigsaw_{tag}.bmp"));
    let _ = std::fs::create_dir_all(path.parent().expect("a shot has a folder"));
    unsafe {
        use windows::Win32::Graphics::Gdi::*;
        let screen = GetDC(HWND(std::ptr::null_mut()));
        let mem = CreateCompatibleDC(screen);
        let bitmap = windows::Win32::Graphics::Gdi::CreateCompatibleBitmap(screen, width, height);
        let old = windows::Win32::Graphics::Gdi::SelectObject(mem, bitmap);
        let blitted =
            windows::Win32::Graphics::Gdi::BitBlt(mem, 0, 0, width, height, screen, x, y, SRCCOPY)
                .is_ok();
        windows::Win32::Graphics::Gdi::SelectObject(mem, old);
        let mut bits = vec![0u8; (width as usize) * (height as usize) * 4];
        let mut read = false;
        if blitted {
            let mut info = BITMAPINFO {
                bmiHeader: BITMAPINFOHEADER {
                    biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
                    biWidth: width,
                    biHeight: -height,
                    biPlanes: 1,
                    biBitCount: 32,
                    biCompression: BI_RGB.0,
                    biSizeImage: 0,
                    biXPelsPerMeter: 0,
                    biYPelsPerMeter: 0,
                    biClrUsed: 0,
                    biClrImportant: 0,
                },
                bmiColors: [Default::default()],
            };
            read = windows::Win32::Graphics::Gdi::GetDIBits(
                mem,
                bitmap,
                0,
                height as u32,
                Some(bits.as_mut_ptr() as *mut core::ffi::c_void),
                &mut info,
                DIB_RGB_COLORS,
            ) > 0;
        }
        let _ = DeleteObject(bitmap);
        let _ = windows::Win32::Graphics::Gdi::DeleteDC(mem);
        let _ = windows::Win32::Graphics::Gdi::ReleaseDC(HWND(std::ptr::null_mut()), screen);

        if !read {
            eprintln!("jigsaw shot {tag}: the desktop would not be read");
            return;
        }
        // GDI hands back top-down rows (`biHeight = -height`); write them reversed so the BMP's
        // positive height and bottom-up row order match, BGRX as returned (alpha byte unused).
        let stride = (width as usize) * 4;
        let mut file = vec![0u8; 54 + bits.len()];
        file[0] = b'B';
        file[1] = b'M';
        let size = file.len() as u32;
        file[2..6].copy_from_slice(&size.to_le_bytes());
        file[10] = 54;
        file[14..18].copy_from_slice(&40u32.to_le_bytes());
        file[18..22].copy_from_slice(&(width as u32).to_le_bytes());
        file[22..26].copy_from_slice(&(height as u32).to_le_bytes());
        file[26..28].copy_from_slice(&1u16.to_le_bytes());
        file[28..30].copy_from_slice(&32u16.to_le_bytes());
        for row in 0..(height as usize) {
            let from = row * stride;
            let to = 54 + (height as usize - 1 - row) * stride;
            file[to..to + stride].copy_from_slice(&bits[from..from + stride]);
        }
        if std::fs::write(&path, &file).is_ok() {
            eprintln!("jigsaw shot {tag}: {}", path.display());
        } else {
            eprintln!("jigsaw shot {tag}: unwritable");
        }
    }
}

/// Play the no-activate monitor's pass by hand (`ffplay_window.rs::try_apply_noactivate_style`):
/// test builds keep no monitor thread (`ensure_noactivate_monitor` returns immediately), so a
/// test must call this to style the player's window, return its foreground, publish `VIDEO_HWND`
/// and place it in the pin's order (`apply_noactivate_to_hwnd`).
fn monitor_pass(pid: u32) {
    if pid == 0 {
        return;
    }
    unsafe {
        let _ = try_apply_noactivate_style(pid);
    }
}

/// Poll `visible_windows_for_pid(pid)` every 50 ms until a window appears or `deadline` passes;
/// logs `jigsaw: NO window ...` on timeout and returns whether the window came up.
fn wait_for_player_window(pid: u32, what: &str, deadline: Duration) -> bool {
    let started = Instant::now();
    while started.elapsed() < deadline {
        if !visible_windows_for_pid(pid).is_empty() {
            return true;
        }
        std::thread::sleep(Duration::from_millis(50));
    }
    eprintln!(
        "jigsaw: NO window for {what} (pid={pid}) in {} ms",
        started.elapsed().as_millis()
    );
    false
}

/// Env-gated portrait->landscape ffplay pick: real `swap_pinned_media`/`settle_pin_swap` ticks with
/// desktop logs and screenshots under `std::env::temp_dir()/jigsaw/`; returns early without
/// `RHP_REPRO_JIGSAW`.
///
/// GOTCHA: the pin is an overlay pin with no film host registered, so the pick answers
/// `PinSwap::Ready` (the take-down + launch road); `PinSwap::Holding` needs a standing film host
/// (`pin_film_host::the_picture_stands_to_keep`, `swap_pinned_media`).
#[test]
fn a_portrait_to_landscape_pick_on_ffplay() {
    let Some((portrait, landscape)) = jigsaw_files() else {
        println!(
            "set RHP_REPRO_JIGSAW to a folder holding portrait.mp4 (portrait) and \
             landscape.mp4 (landscape) to run this"
        );
        return;
    };
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    // `spawn_real_player(true)`: test builds otherwise only note the launch command
    // (`video_playback.rs::spawn_player`); this loop needs real ffplay processes and windows.
    spawn_real_player(true);

    let mut failure: Option<String> = None;

    // Prime the geometry cache for both films (`probe_video_geometry`): the player launches and
    // host placement read box/crop/subtitle facts off the cached `ProbedGeometry`.
    match probe_video_geometry(&portrait) {
        ProbedGeometry::Measured(g) => {
            eprintln!("jigsaw: portrait probe measured {}x{}", g.width, g.height)
        }
        ProbedGeometry::Unmeasurable => eprintln!("jigsaw: portrait probe UNMEASURABLE"),
    }
    match probe_video_geometry(&landscape) {
        ProbedGeometry::Measured(g) => {
            eprintln!("jigsaw: landscape probe measured {}x{}", g.width, g.height)
        }
        ProbedGeometry::Unmeasurable => eprintln!("jigsaw: landscape probe UNMEASURABLE"),
    }

    // Overlay pin on the portrait film (no film host registered, `PIN_IS_ITS_OWN_WINDOW` default),
    // and the film's player launched directly with `start_video_playback` at `PORTRAIT_BOX`
    // (start 0.0, no hold, volume 0, no subtitle, kind `None`).
    let (ax, ay, ar, ab) = PORTRAIT_BOX;
    stand_pin(Some(overlay_pin((ax, ay, ar, ab), PinChrome::always())));
    let mut standing = create_loading_media(360, 480);
    standing.media_type = MediaType::Video;
    let process_a = start_video_playback(
        &portrait,
        ax,
        ay,
        ar - ax,
        ab - ay,
        0.0,
        false,
        0,
        None,
        None,
    );
    let pid_a = process_a.as_ref().map(PlayerProcess::id).unwrap_or(0);
    eprintln!("jigsaw: portrait ffplay pid={pid_a}");
    if process_a.is_none() {
        failure = Some("the portrait film's player would not begin".to_string());
    } else {
        standing.video_process = process_a;
    }
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(standing);
    }
    let mut pid_b: u32 = 0;

    if failure.is_none() {
        if !wait_for_player_window(pid_a, "portrait", Duration::from_secs(10)) {
            failure = Some("the portrait player never put a window up".to_string());
        } else {
            monitor_pass(pid_a);
            // 800 ms for the first frame decode: the shot catches ffplay's bare window before it
            // and the film after.
            std::thread::sleep(Duration::from_millis(800));
            log_switch("a_playing", pid_a, false);
            shoot("a_playing");
        }
    }

    // The pick: `swap_pinned_media` on the landscape file at `LANDSCAPE_BOX` (ffplay route stood
    // in; no film host registered). `swap_pinned_media` returns `Holding` only when
    // `pin_film_host::the_picture_stands_to_keep()` (a film host is standing); with none it takes
    // the take-down + launch road and returns `Ready`, which is this overlay fixture's answer and
    // is accepted as an install at once.
    if failure.is_none() {
        let (bx, by, br, bb) = LANDSCAPE_BOX;
        let mut media = create_loading_media((br - bx) as u32, (bb - by) as u32);
        media.media_type = MediaType::Video;
        let swap = swap_pinned_media(PinAnswer {
            path: landscape.clone(),
            update: PinUpdate {
                content: (bx, by, br, bb),
                dpi: 96,
                screen_height: TEST_SCREEN_HEIGHT,
                volume: 0,
            },
            media: Some(media),
            walk: None,
            arc: PinArc::new(),
        });
        let mut hold = None;
        abandon_pin_swap(&mut hold);
        let mut installed = false;
        match swap {
            PinSwap::Holding(held) => {
                hold = Some(held);
                eprintln!("jigsaw: the pick is held for the landscape window");
            }
            PinSwap::Ready(_) => {
                // The unhosted overlay road: the pick installed at once (take-down + launch).
                installed = true;
                eprintln!("jigsaw: the pick installed at once, with no film host standing");
            }
            PinSwap::Refused { .. } => {
                failure = Some("the pick refused the landscape film".to_string());
            }
        }
        pid_b = VIDEO_PID.load(Ordering::SeqCst);
        eprintln!("jigsaw: landscape ffplay pid={pid_b}");
        log_switch("after_pick", pid_a, true);
        shoot("after_pick");

        // Tick loop (50 ms, 8 s cap): `monitor_pass` on the published pid,
        // `ensure_pinned_sibling_box(LANDSCAPE_BOX)` once installed, `settle_pin_swap`, then log +
        // shot each pass; stops after 5 post-install ticks or on `Refused`. `load` stays `None`, so
        // only a hold can settle; a pick already `Ready` runs the loop installed from the start
        // (the settle returns `None`).
        let mut load = None;
        let settled = Instant::now();
        let mut shot = 0;
        let mut after_install = 0;
        while settled.elapsed() < Duration::from_secs(8) {
            monitor_pass(VIDEO_PID.load(Ordering::SeqCst));
            // Once installed, place the sibling window at `LANDSCAPE_BOX` each tick
            // (`pin_lifecycle.rs::ensure_pinned_sibling_box`): a hosted player moves the film host,
            // an unhosted one moves the ffplay window (`ensure_video_window_topmost`).
            if installed {
                ensure_pinned_sibling_box(LANDSCAPE_BOX);
            }
            match settle_pin_swap(&mut hold, &mut load) {
                Some(PinSwap::Ready(_)) => {
                    installed = true;
                }
                Some(PinSwap::Refused { .. }) => {
                    failure = Some("the held landscape film was refused".to_string());
                    break;
                }
                Some(PinSwap::Holding(held)) => {
                    hold = Some(held);
                }
                None => {}
            }
            shot += 1;
            log_switch(&format!("settle_{shot}"), pid_a, hold.is_some());
            shoot(&format!("settle_{shot:02}"));
            if installed {
                after_install += 1;
                // Mimic the install's pin-state write: the test drives `swap_pinned_media`
                // directly, so the loop's own write of the answer's box never ran; set
                // `pin.content = LANDSCAPE_BOX` on the first installed tick.
                if after_install == 1 {
                    if let Some(mut pinned) = pin_state() {
                        if let Some(pin) = pinned.pin_mut() {
                            pin.content = LANDSCAPE_BOX;
                        }
                    }
                }
                if after_install >= 5 {
                    break;
                }
            }
            std::thread::sleep(Duration::from_millis(50));
        }
        log_switch("end", pid_a, hold.is_some());
        if failure.is_none() && !installed {
            failure = Some("the swap never installed in 8 s".to_string());
        }
        if let Some(held) = hold.take() {
            abandon_pin_swap(&mut Some(held));
        }
    }

    // Teardown: terminate any live A/B player (`is_player_pid_alive` then `terminate_player_pid`,
    // image-checked against `video_process_image_for`), clear the pending pinned relaunch, restore
    // globals, media and stand-ins, then assert no failure.
    for pid in [pid_a, pid_b] {
        if pid != 0 && is_player_pid_alive(pid) {
            terminate_player_pid(pid);
        }
    }
    clear_pending_pinned_relaunch();
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    spawn_real_player(false);

    assert!(failure.is_none(), "jigsaw loop failed: {failure:?}");
}
