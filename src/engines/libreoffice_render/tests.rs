use super::*;

/// `libre_formats::engine_page_kind` is `None` for names owned by other readers/lists:
/// `[design]` (`poster.psd`, `painting.kra`, `design.sketch`, `art.procreate`), `[vector]`
/// (`icon.svg`), and `.swf` — the engine's filter chain spins a core without writing a page on
/// a Flash file rather than failing, so it must never reach the engine.
/// XREF: `src/formats/libre_formats.rs::engine_page_kind`,
/// `src/formats/lists/built_ins.rs::DEFAULT_LIBRE_EXTENSIONS`.
#[test]
fn asks_the_engine_only_about_the_names_it_reads() {
    for name in [
        "poster.psd",
        "painting.kra",
        "design.sketch",
        "art.procreate",
        "icon.svg",
        "animation.swf",
    ] {
        assert!(
            !crate::formats::libre_formats::engine_page_kind(Path::new(name)).is_some(),
            "`{name}` is not one of its formats"
        );
    }
}

/// `request("animation.swf")` queues nothing: `request`/`request_whole_for_hover` return early
/// when `libre_formats::engine_page_kind(path)` is `None`, even before `available()`. The
/// one-slot `WORKER` stays empty.
#[test]
fn queues_nothing_for_a_name_it_does_not_read() {
    assert!(
        !WORKER.take_queued(),
        "the slot is empty before anything is asked of the engine"
    );

    request(Path::new("animation.swf"));

    assert!(
        !WORKER.take_queued(),
        "the engine is not asked about a name no list of its own holds"
    );
}

/// `end_hung_engine` ends the recorded stand-in once the run outruns `engine_give_up()`, freeing
/// the engine seat/core for the document behind it:
/// 1. fresh `supervisor::begin(Adapter::LibreOffice, ..)` + `end_hung_engine()` ->
///    `supervisor::hung` is `None`, `ping.exe` stays alive;
/// 2. `supervisor::end_hung(Adapter::LibreOffice, Duration::ZERO)` makes it outrun, then
///    `end_hung_engine()` finds the pid and calls `terminate_owned` (verified by recorded image
///    + start time) -> process gone.
///
/// Stand-in `ping.exe -n 30` holds `engine_processes::STAND_IN` and
/// `supervisor::IN_FLIGHT_TAKEN` (process-wide test locks). The real bound is `engine_give_up()`
/// / `supervisor::outran`; this test only checks the decision reaches the process.
#[test]
fn ends_the_engine_only_once_its_conversion_has_outrun_the_give_up() {
    let _stand_in = crate::app::engine_processes::STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    let _in_flight = crate::engines::supervisor::IN_FLIGHT_TAKEN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    let mut engine = crate::app::engine_processes::hidden_command("ping")
        .args(["-n", "30", "127.0.0.1"])
        .stdout(std::process::Stdio::null())
        .spawn()
        .expect("a process to stand in for the engine");
    let pid = engine.id();

    assert!(
        crate::app::engine_processes::processes_named("ping.exe").contains(&pid),
        "the stand-in runs the image the record below names it by"
    );
    crate::app::engine_processes::record("ping.exe", pid);

    // Fresh run, not yet over the bound: engine left alone.
    supervisor::begin(Adapter::LibreOffice, Path::new("drawing.cdr"), pid);
    end_hung_engine();
    assert!(
        crate::app::engine_processes::is_running(pid),
        "a conversion that has just started is not an engine to end"
    );

    // Duration::ZERO: run outrun; end_hung_engine ends launcher + engine behind it.
    supervisor::end_hung(Adapter::LibreOffice, Duration::ZERO);
    end_hung_engine();
    assert!(
        !crate::app::engine_processes::is_running(pid),
        "the engine a conversion has outrun is ended"
    );

    supervisor::stop(Adapter::LibreOffice);
    let _ = engine.wait();
}

/// `engine_page_kind` is `Some` for `[libre]` formats regardless of case: CorelDRAW
/// `.cdr`/`.cmx` (libcdr), Publisher `.pub` (libmspub), Visio `.vsd` (libvisio).
#[test]
fn reads_coreldraw_and_the_formats_beside_it() {
    for name in [
        "logo.cdr",
        "drawing.CDR",
        "artwork.cmx",
        "poster.pub",
        "plan.vsd",
    ] {
        assert!(
            crate::formats::libre_formats::engine_page_kind(Path::new(name)).is_some(),
            "`{name}` is one of its formats"
        );
    }
}

/// `convert_filter`: hover (`false`) requests page 1 via the typed-JSON option form
/// `pdf:draw_pdf_Export:{"PageRange":{"type":"string","value":"1"}}`; pin/whole (`true`) uses
/// plain `pdf:draw_pdf_Export`. The typed-JSON form is required because the plain forms
/// (`{"PageRange":"1"}`, `PageRange=1`) are silently ignored and the whole document is
/// converted anyway. One filter serves every family, spreadsheets included (verified on a
/// two-sheet workbook).
#[test]
fn a_hover_asks_for_the_first_page_and_a_pin_for_the_whole_document() {
    assert_eq!(
        convert_filter(false),
        "pdf:draw_pdf_Export:{\"PageRange\":{\"type\":\"string\",\"value\":\"1\"}}",
        "the hover's conversion stops at page 1"
    );
    assert_eq!(
        convert_filter(true),
        "pdf:draw_pdf_Export",
        "a pin's conversion is the whole document"
    );
}

/// `wait_until_ready_for(pid, holder, bound)`: returns `true` as soon as LibreOffice's lock
/// file `.~lock.<name>#` exists beside `holder` (`lock_file`); `false` at `bound` or as soon as
/// `pid` is not running (`engine_processes::is_running`). `write_holder` writes
/// `HOLDER_DOCUMENT` into `HOLDER_NAME`.
/// Cases: lock + live pid (this process) -> true in < 1 s; no lock, live pid, 200 ms bound ->
/// false after >= 200 ms; killed pid, 30 s bound -> false in < 2 s (dead process not waited
/// for).
#[test]
fn waits_for_a_kept_engine_until_its_document_is_open() {
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-libre-tests")
        .join("ready");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let holder = folder.join(HOLDER_NAME);
    write_holder(&holder).expect("a written stub");
    assert_eq!(
        std::fs::read_to_string(&holder).expect("the stub"),
        HOLDER_DOCUMENT,
        "and what it holds is the document the engine is given"
    );

    // Lock file present + live pid (this process): true at once, not at the bound.
    std::fs::write(lock_file(&holder), b"").expect("a written lock file");
    let started = Instant::now();
    assert!(wait_until_ready_for(
        std::process::id(),
        &holder,
        Duration::from_secs(30)
    ));
    assert!(
        started.elapsed() < Duration::from_secs(1),
        "the wait ends when the engine is ready rather than at the bound"
    );

    // No lock file: waits out the 200 ms bound and returns false.
    std::fs::remove_file(lock_file(&holder)).expect("the lock file removed");
    let started = Instant::now();
    assert!(!wait_until_ready_for(
        std::process::id(),
        &holder,
        Duration::from_millis(200)
    ));
    assert!(started.elapsed() >= Duration::from_millis(200));

    // Dead pid: returns false immediately without paying the 30 s bound.
    let mut gone = crate::app::engine_processes::hidden_command("ping")
        .args(["-n", "30", "127.0.0.1"])
        .stdout(std::process::Stdio::null())
        .spawn()
        .expect("a process to stand in for an engine that is gone");
    let pid = gone.id();
    let _ = gone.kill();
    let _ = gone.wait();

    let started = Instant::now();
    assert!(!wait_until_ready_for(pid, &holder, Duration::from_secs(30)));
    assert!(
        started.elapsed() < Duration::from_secs(2),
        "an engine whose process is gone is not waited for, and the bound is not paid"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `kept_idle()` returns `None` exactly for `EngineIdle::Seconds(0)` (`Never (0 seconds)`,
/// second from bottom in the tray's `ENGINE_IDLE_CHOICES` list, above `Until Away`); every
/// other value (`Away`, `Indefinite`, positive `Seconds`) keeps an engine. Reads live
/// `CONFIG.office_engine_idle`, so this asserts the relation, not a fixed machine value.
#[test]
fn a_setting_of_no_seconds_keeps_no_engine() {
    let keep = kept_idle().is_some();
    let configured = CONFIG
        .lock()
        .map(|config| config.office_engine_idle)
        .expect("the configuration");

    assert_eq!(
        keep,
        configured != EngineIdle::Seconds(0),
        "an engine is kept exactly where the idle setting is not `0 seconds`"
    );
}

/// `program_in(&config)`: `libreoffice_path` (trimmed, non-empty) that exists wins over
/// detection (covers installs outside the searched folders); a path that does not exist falls
/// back to `detected_program()`. Test writes a dummy `soffice.exe` (never run) and a
/// nonexistent path.
#[test]
fn a_pointed_at_program_wins_over_what_is_installed() {
    let folder = std::env::temp_dir().join("rust-hover-preview-libreoffice-tests");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let picked = folder.join("soffice.exe");
    std::fs::write(&picked, b"a program this test never runs").expect("a written program");

    let config = AppConfig {
        libreoffice_path: picked.to_string_lossy().into_owned(),
        ..AppConfig::default()
    };
    assert_eq!(
        program_in(&config),
        Some(picked.clone()),
        "the pointed-at program is the one run"
    );

    let gone = folder.join("gone.exe");
    let config = AppConfig {
        libreoffice_path: gone.to_string_lossy().into_owned(),
        ..AppConfig::default()
    };
    assert_eq!(
        program_in(&config),
        detected_program(),
        "a path that has gone is not run, and what is installed answers instead"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// Manual probe (starts the installed LibreOffice), prints only — no assertions: converts the
/// same `.fodt` source with nothing kept (`let_go()`), then again with the kept engine (only the
/// page is forgotten), printing duration/success; reports whether launcher (`kept_pid`) and
/// engine child (`engine_child`) are gone after `let_go()`; finally sets
/// `office_engine_idle = Seconds(0)` and checks `let_go_if_expired()` releases a running
/// engine (idle hook runs on the engine thread every `KEPT_IDLE_TICK` = 1 s), restoring
/// `EngineIdle::Away`.
/// Run: `cargo test -- --ignored --nocapture engine_warmth_probe`.
#[test]
#[ignore = "starts the installed LibreOffice"]
fn engine_warmth_probe() {
    let Some(program) = soffice() else {
        println!("no LibreOffice installed: nothing to measure");
        return;
    };
    let Some(holder) = holder_document() else {
        println!("no folder for the stub document");
        return;
    };
    let Some(folder) = workspace() else {
        println!("no folder for the engine to work in");
        return;
    };
    std::fs::create_dir_all(&folder).ok();

    let source = folder.join("probe-source.fodt");
    std::fs::write(&source, HOLDER_DOCUMENT).ok();

    // Baseline: engine released (let_go) and page forgotten -> full launch.
    document_cache::forget(&source, OfficeEngine::LibreOffice.as_str());
    let_go();
    let started = Instant::now();
    let first = convert(&program, &source, true);
    println!(
        "first document: {} in {:?} — the engine started and handed the page",
        first.is_some(),
        started.elapsed()
    );

    // Same document again with the engine kept; only the page is forgotten.
    document_cache::forget(&source, OfficeEngine::LibreOffice.as_str());
    let started = Instant::now();
    let next = convert(&program, &source, true);
    println!(
        "next document: {} in {:?} — the engine kept, the page handed to it",
        next.is_some(),
        started.elapsed()
    );

    let launcher = kept_pid();
    let child = launcher.and_then(engine_child);
    println!("kept launcher {launcher:?}, engine behind it {child:?}");

    let_go();

    // Reported check is `engine_processes::is_running`, not mere pid lookup.
    let gone = |pid: u32| !crate::app::engine_processes::is_running(pid);
    println!(
        "left after letting go: launcher gone {}, engine gone {}",
        launcher.map(gone).unwrap_or(true),
        child.map(gone).unwrap_or(true),
    );

    // `Seconds(0)` (`Never (0 seconds)`): `kept_idle()` -> `None`, so `let_go_if_expired()`
    // releases an already running engine at the next idle-hook tick (1 s on the engine thread).
    let Some(pid) = keep_engine(&program) else {
        println!("no engine started for the last check");
        return;
    };
    wait_until_ready(pid);
    if let Ok(mut config) = CONFIG.lock() {
        config.office_engine_idle = EngineIdle::Seconds(0);
    }
    let_go_if_expired();
    println!("0 seconds: engine gone {}", gone(pid));
    if let Ok(mut config) = CONFIG.lock() {
        config.office_engine_idle = EngineIdle::Away;
    }

    document_cache::forget(&source, OfficeEngine::LibreOffice.as_str());
    std::fs::remove_file(&source).ok();
    std::fs::remove_file(lock_file(&holder)).ok();
}

/// `hover_asks_whole_in(config)` = `config.pinned_document_starts_full()`: true when a fresh
/// pin starts in Full Mode, so one whole-document conversion serves both the hover's first page
/// and the pin; false when `pdf_full_mode` is off or in solo pin mode without `solo_pin_mode`
/// (`PinOnly` + `pin_enabled`, `solo_pin_mode: false` -> `pinned_document_starts_full()` false;
/// `solo_pin_mode: true` -> `pdf_full_mode` decides again).
#[test]
fn a_hover_asks_for_the_whole_document_where_pins_start_in_full_mode() {
    let defaults = AppConfig::default();
    assert!(
        defaults.pdf_full_mode,
        "Full Mode is on where the app starts"
    );
    assert!(
        hover_asks_whole_in(&defaults),
        "a ranged hover whose pin starts whole asks for the whole document once"
    );

    let page_only = AppConfig {
        pdf_full_mode: false,
        ..AppConfig::default()
    };
    assert!(
        !hover_asks_whole_in(&page_only),
        "with Full Mode off the hover keeps its ranged first page"
    );

    // Solo pin mode starts pins as the single page unless its own Full Mode row
    // (`solo_pin_mode`) is on.
    let solo = AppConfig {
        preview_mode: crate::config::config::PreviewMode::PinOnly,
        pin_enabled: true,
        solo_pin_mode: false,
        ..AppConfig::default()
    };
    assert!(!solo.pinned_document_starts_full());
    assert!(!hover_asks_whole_in(&solo));
    let solo_full = AppConfig {
        solo_pin_mode: true,
        ..solo
    };
    assert!(solo_full.pinned_document_starts_full());
    assert!(hover_asks_whole_in(&solo_full));
}

/// `hover_asks_whole_for` excludes every family `office_condense::family_of` claims
/// (`report.docx`, `book.xlsx`, `deck.pptx`, `legacy.doc`): even in Full Mode their hover stays
/// on the ranged first page (condensed), and the pin commissions the whole document on take-up
/// (`src/engines/libreoffice_render.rs::rendered_whole_for_hover`). Formats no condense reader
/// covers (`drawing.cdr`, `paper.odt`) keep the one-conversion Full Mode hover.
#[test]
fn a_condensable_office_document_keeps_its_hover_on_the_first_page() {
    let defaults = AppConfig::default();
    for name in ["report.docx", "book.xlsx", "deck.pptx", "legacy.doc"] {
        assert!(
            hover_asks_whole_in(&defaults),
            "{name} would ask whole in Full Mode without condensing"
        );
        assert!(
            !hover_asks_whole_for(&defaults, Path::new(name)),
            "{name} is condensed for a hover, never asked whole"
        );
    }
    assert!(
        hover_asks_whole_for(&defaults, Path::new("drawing.cdr")),
        "a format the condense path does not cover keeps the one-conversion hover"
    );
    assert!(
        hover_asks_whole_for(&defaults, Path::new("paper.odt")),
        "an OpenDocument format keeps the one-conversion hover"
    );
}

/// `rendered_page` answer order: ranged page (`artifact_engine(false)`) if `usable`, else the
/// `-full` whole artifact (`artifact_engine(true)`); `whole_rendered_page` answers only the
/// `-full` artifact. Both check the `%PDF-` header (`usable`). A stored whole PDF stands in
/// for the hover page until a ranged first page is stored; the ranged page is preferred once
/// both exist, while the pin still gets the whole.
#[test]
fn the_whole_artifact_stands_in_for_the_hover_page() {
    let folder = std::env::temp_dir().join("rust-hover-preview-libreoffice-whole-hover-page");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let source = folder.join("drawing.cdr");
    std::fs::write(&source, b"a document").expect("a written document");

    let first_name = artifact_engine(false);
    let whole_name = artifact_engine(true);
    document_cache::forget(&source, &first_name);
    document_cache::forget(&source, &whole_name);

    let whole = document_cache::store(
        &source,
        &whole_name,
        PageKind::Pdf,
        b"%PDF-1.7 the whole document",
    )
    .expect("a kept whole document");
    assert_eq!(
        rendered_page(&source),
        Some(whole.path.clone()),
        "the hover's page is the first page of the whole PDF"
    );
    assert_eq!(
        whole_rendered_page(&source),
        Some(whole.path.clone()),
        "and the pin opens the same artifact"
    );

    let first = document_cache::store(
        &source,
        &first_name,
        PageKind::Pdf,
        b"%PDF-1.7 the first page",
    )
    .expect("a kept first page");
    assert_eq!(
        rendered_page(&source),
        Some(first.path.clone()),
        "the engine's own ranged page is preferred where both are kept"
    );
    assert_eq!(
        whole_rendered_page(&source),
        Some(whole.path.clone()),
        "while the whole document stays the pin's"
    );

    document_cache::forget(&source, &first_name);
    document_cache::forget(&source, &whole_name);
    let _ = std::fs::remove_file(&source);
}

/// `refused_in(config, path)`: `false` if `rendered_page(path).is_some()`; otherwise
/// `hover_asks_whole_for(config, path)` -> `refused(first) && refused(whole)`, else just
/// `refused(first)`.
/// Cases: `.cdr` (whole hover) needs both marks — a whole mark alone leaves the first-page
/// fallback to try; a stored first page answers the hover regardless of the whole mark; with
/// `pdf_full_mode: false` only the first-page mark decides; `condensable.docx` never asks whole
/// (`hover_asks_whole_for` false), so a whole mark is ignored.
#[test]
fn a_whole_refusal_alone_does_not_turn_the_hover_down() {
    let folder = std::env::temp_dir().join("rust-hover-preview-libreoffice-whole-refusal");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let first_name = artifact_engine(false);
    let whole_name = artifact_engine(true);
    let full_on = AppConfig::default();
    let full_off = AppConfig {
        pdf_full_mode: false,
        ..AppConfig::default()
    };
    let clear = |source: &Path| {
        for name in [first_name.as_str(), whole_name.as_str()] {
            document_cache::store(source, name, PageKind::Pdf, b"%PDF-1.7 clear")
                .expect("a kept clearing page");
            document_cache::forget(source, name);
        }
    };

    let refused_both = folder.join("refused-both.cdr");
    std::fs::write(&refused_both, b"a document").expect("a written document");
    clear(&refused_both);
    assert!(!refused_in(&full_on, &refused_both));
    document_cache::refuse(&refused_both, &whole_name);
    assert!(
        !refused_in(&full_on, &refused_both),
        "a whole refused alone leaves the first-page fallback still to try"
    );
    document_cache::refuse(&refused_both, &first_name);
    assert!(
        refused_in(&full_on, &refused_both),
        "both turned down is the hover turned down"
    );
    document_cache::store(
        &refused_both,
        &first_name,
        PageKind::Pdf,
        b"%PDF-1.7 a kept first page",
    )
    .expect("a kept first page");
    assert!(
        !refused_in(&full_on, &refused_both),
        "a first page in hand answers the hover whatever the whole conversion said"
    );
    clear(&refused_both);
    let _ = std::fs::remove_file(&refused_both);

    let refused_whole_only = folder.join("refused-whole-only.cdr");
    std::fs::write(&refused_whole_only, b"a document").expect("a written document");
    clear(&refused_whole_only);
    document_cache::refuse(&refused_whole_only, &whole_name);
    assert!(
        !refused_in(&full_off, &refused_whole_only),
        "with Full Mode off, a whole refusal is not the hover's question"
    );
    document_cache::refuse(&refused_whole_only, &first_name);
    assert!(
        refused_in(&full_off, &refused_whole_only),
        "the hover's own ranged conversion turned down is the hover turned down"
    );
    clear(&refused_whole_only);
    let _ = std::fs::remove_file(&refused_whole_only);

    let condensable = folder.join("condensable.docx");
    std::fs::write(&condensable, b"a document").expect("a written document");
    clear(&condensable);
    document_cache::refuse(&condensable, &whole_name);
    assert!(
        !refused_in(&full_on, &condensable),
        "a condensed Office hover never asks whole, so a whole refusal is not its answer"
    );
    document_cache::refuse(&condensable, &first_name);
    assert!(
        refused_in(&full_on, &condensable),
        "its ranged first page turned down is the hover turned down"
    );
    clear(&condensable);
    let _ = std::fs::remove_file(&condensable);
}

/// `the_kept_engine_is_let_go(idle, idle_for)` = `afk::engine_is_idle(idle, idle_for)` &&
/// !(idle == Away && `local_preview_uses_libreoffice()`). With `afk_timer_seconds = 60` and
/// activity backdated 60 s (run is away), a local hover showing `letter.odt` spares the engine
/// under `Away`; `Seconds(60)`/60 s still lets go (only `Away` consults the preview); hovering
/// `photo.png` or no hover lets go; `Seconds(0)` always lets go; `Indefinite` never does.
#[test]
fn the_away_timer_spares_the_kept_engine_while_a_local_hover_shows_its_document() {
    use crate::app::afk;
    use crate::app::seam;
    use crate::ui::preview_window;

    let _room = preview_window::tests::the_room_to_itself();
    let timer = CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap();
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }

    preview_window::tests::stand_the_local_pin_showing(None);
    preview_window::note_the_shown_hover(Some(Path::new("letter.odt")));
    afk::note_activity_at_tick_ms(seam::tick_millis().saturating_sub(60_000));

    assert!(
        !the_kept_engine_is_let_go(EngineIdle::Away, Duration::ZERO),
        "the engine is spared while its document is on screen"
    );
    assert!(
        the_kept_engine_is_let_go(EngineIdle::Seconds(60), Duration::from_secs(60)),
        "a time still counts its own idle time with a document on screen"
    );

    preview_window::note_the_shown_hover(Some(Path::new("photo.png")));
    assert!(
        the_kept_engine_is_let_go(EngineIdle::Away, Duration::ZERO),
        "and let go once the hover shows another kind"
    );

    preview_window::note_the_shown_hover(Some(Path::new("letter.odt")));
    preview_window::note_the_shown_hover(None);
    assert!(
        the_kept_engine_is_let_go(EngineIdle::Away, Duration::ZERO),
        "and once the hover has gone"
    );

    assert!(the_kept_engine_is_let_go(
        EngineIdle::Seconds(0),
        Duration::ZERO
    ));
    assert!(!the_kept_engine_is_let_go(
        EngineIdle::Indefinite,
        Duration::from_secs(365 * 24 * 60 * 60)
    ));

    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = timer;
    }
    afk::reset_activity_for_test();
}

/// Same rule as the hover test, with the local preview being a pin
/// (`stand_the_local_pin_showing`): a pin on `letter.odt` spares the engine under `Away`;
/// closing it (`None`) lets the engine go.
#[test]
fn the_away_timer_spares_the_kept_engine_while_a_local_pin_shows_its_document() {
    use crate::app::afk;
    use crate::app::seam;
    use crate::ui::preview_window;

    let _room = preview_window::tests::the_room_to_itself();
    let timer = CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap();
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }

    preview_window::note_the_shown_hover(None);
    preview_window::tests::stand_the_local_pin_showing(Some(Path::new("letter.odt")));
    afk::note_activity_at_tick_ms(seam::tick_millis().saturating_sub(60_000));

    assert!(
        !the_kept_engine_is_let_go(EngineIdle::Away, Duration::ZERO),
        "the engine is spared while the pin's document is on screen"
    );

    preview_window::tests::stand_the_local_pin_showing(None);
    assert!(
        the_kept_engine_is_let_go(EngineIdle::Away, Duration::ZERO),
        "and let go once the pin has closed"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = timer;
    }
    afk::reset_activity_for_test();
}

/// Under `Away` while the user is present (`afk::note_activity()`):
/// `engine_is_idle(Away, t)` is `t >= afk_timer_seconds` (60 s), so hovering unrelated files
/// cannot keep the engine forever. A local hover on `letter.odt` still spares it; `Seconds(30)`
/// expires at >= 30 s and not at 29 s; `Indefinite` never expires.
#[test]
fn the_away_timer_caps_the_kept_engine_while_the_user_is_present() {
    use crate::app::afk;
    use crate::ui::preview_window;

    let _room = preview_window::tests::the_room_to_itself();
    let timer = CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap();
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }

    preview_window::tests::stand_the_local_pin_showing(None);
    preview_window::note_the_shown_hover(None);
    afk::note_activity();

    assert!(
        !the_kept_engine_is_let_go(EngineIdle::Away, Duration::from_secs(59)),
        "an engine inside the cap is kept while the user is present"
    );
    assert!(
        the_kept_engine_is_let_go(EngineIdle::Away, Duration::from_secs(60)),
        "an engine idle for the away timer is let go while the user is present"
    );

    preview_window::note_the_shown_hover(Some(Path::new("letter.odt")));
    assert!(
        !the_kept_engine_is_let_go(EngineIdle::Away, Duration::from_secs(60)),
        "and the local preview of its document still spares it"
    );
    preview_window::note_the_shown_hover(None);
    assert!(the_kept_engine_is_let_go(
        EngineIdle::Away,
        Duration::from_secs(60)
    ));

    assert!(the_kept_engine_is_let_go(
        EngineIdle::Seconds(30),
        Duration::from_secs(30)
    ));
    assert!(!the_kept_engine_is_let_go(
        EngineIdle::Seconds(30),
        Duration::from_secs(29)
    ));
    assert!(!the_kept_engine_is_let_go(
        EngineIdle::Indefinite,
        Duration::from_secs(365 * 24 * 60 * 60)
    ));

    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = timer;
    }
    afk::reset_activity_for_test();
}
