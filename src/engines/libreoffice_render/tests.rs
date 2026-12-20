use super::*;

/// The engine is never started for a name its own filters do not read. A Photoshop
/// document, a Krita project, a Sketch file and a Procreate document are this app's
/// own readers' business, and asking an office suite about one would cost a launch and
/// answer nothing. A Flash animation is the case that made the rule worth stating: the
/// engine spins on one rather than failing, so a name like that must not reach it at
/// all (see `libre_formats`).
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

/// And a name it does not read is not queued either: nothing about a document is asked
/// of the engine that its list has not claimed.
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

/// And the give-up is not a decision on its own: what it names is ended, which is what
/// frees the seat and the core the engine was holding and lets the document behind it be
/// drawn. A process that stays up stands in for the engine — a test is not going to make
/// LibreOffice spin on a file — recorded the way the engine is, by image name, which is
/// the check that keeps an id from being acted on by itself.
///
/// The bound is the one this engine gives itself rather than the one the give-up is
/// decided by (`supervisor`): what is being asked here is that the two ends of the
/// decision reach the process, and the number that decides is that module's business and
/// tested there.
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

    // A conversion that has just started is a document being drawn, and is left to it.
    supervisor::begin(Adapter::LibreOffice, Path::new("drawing.cdr"), pid);
    end_hung_engine();
    assert!(
        crate::app::engine_processes::is_running(pid),
        "a conversion that has just started is not an engine to end"
    );

    // One that has outrun the give-up is an engine that has stopped answering. A bound of
    // nothing is the shortest a run can be outrun by, which says the same thing about
    // the decision without waiting half a minute to say it.
    supervisor::end_hung(Adapter::LibreOffice, Duration::ZERO);
    end_hung_engine();
    assert!(
        !crate::app::engine_processes::is_running(pid),
        "the engine a conversion has outrun is ended"
    );

    supervisor::stop(Adapter::LibreOffice);
    let _ = engine.wait();
}

/// And the names it does read are the CorelDRAW family and the formats of the same
/// libraries, whatever case they are written in.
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

/// A hover asks the engine for its first page only, and a pin for the whole document: the
/// range is the typed-JSON option form, because the plain forms are silently ignored and
/// convert the whole document anyway — a range nobody can tell did not range.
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

/// What a kept engine is waited for is the document it holds being *open* — the lock file
/// LibreOffice writes beside it — and a wait answers as soon as that is there.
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

    // The lock file is what says the engine has its document open: with one there the
    // wait is answered at once rather than at its bound. The wait is on this process,
    // which is running, so what is measured is the lock file and nothing else.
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

    // Without it, the wait is the bound and no more — an engine that has not opened its
    // document yet is waited for, and one that never does is not waited for forever.
    std::fs::remove_file(lock_file(&holder)).expect("the lock file removed");
    let started = Instant::now();
    assert!(!wait_until_ready_for(
        std::process::id(),
        &holder,
        Duration::from_millis(200)
    ));
    assert!(started.elapsed() >= Duration::from_millis(200));

    // And a process that is gone is not waited for at all: what that costs is a launch
    // for the document at hand, which is what a machine without an engine pays anyway.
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

/// The idle setting is what says whether an engine is kept at all, and `0 seconds` — the
/// bottom of the tray's list — is the setting that keeps none: every document is the
/// launch it has always been. It is read through the app's own configuration, so what is
/// asserted here is the shape of the answer rather than the value a machine holds.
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

/// A program the user pointed at is the one run, whatever is installed — an installation
/// outside the folders detection searches included; a path that has gone is not run, and
/// what is installed answers instead.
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

/// What the idle setting buys, measured: the same document converted with nothing kept,
/// and then again with the engine the first one started. Ignored because it starts the
/// installed LibreOffice, and run when that setting is being looked at:
/// `cargo test -- --ignored --nocapture engine_warmth_probe`.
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

    // Nothing is kept to begin with, so the first row is the launch every document paid
    // for on its own before there was a setting.
    document_cache::forget(&source, OfficeEngine::LibreOffice.as_str());
    let_go();
    let started = Instant::now();
    let first = convert(&program, &source, true);
    println!(
        "first document: {} in {:?} — the engine started and handed the page",
        first.is_some(),
        started.elapsed()
    );

    // And the same document again, with the engine the first one started.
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

    // A process that has been terminated is still in the process table for a moment, so
    // what is reported is the check that matters: whether it is still running.
    let gone = |pid: u32| !crate::app::engine_processes::is_running(pid);
    println!(
        "left after letting go: launcher gone {}, engine gone {}",
        launcher.map(gone).unwrap_or(true),
        child.map(gone).unwrap_or(true),
    );

    // And the bottom row of the setting: `0 seconds` keeps no engine, so one that is
    // running when it is chosen is let go of at the next look — which is this call, made
    // from the engine thread once a second while it waits for documents.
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

/// A LibreOffice hover asks for the whole document where a pin of it would start in Full Mode
/// — one conversion serving the hover's page and the pin's document — and for the ranged first
/// page wherever Full Mode is off or the pin starts as the page (a solo pin mode without its
/// own Full Mode row).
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

    // A solo pin mode starts its pins as the page unless its own Full Mode row is on.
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

/// An Office family the condense path covers keeps its hover on the ranged first page even
/// where a pin starts in Full Mode: condensing only makes the hover faster, and the whole
/// document is the pin's own conversion on take-up. A format no condense reader covers keeps
/// the one-conversion Full Mode hover.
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

/// The whole artifact a one-conversion hover keeps under the `-full` name is the hover's page
/// too: `rendered_page` answers with it where the engine's own ranged name holds nothing, and
/// prefers the ranged page where both are kept, while the pin's `whole_rendered_page` always
/// answers the whole document.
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

/// A hover that asked for the whole document is only refused once both the whole conversion
/// and the first-page fallback beside it have been turned down: a whole refused alone leaves
/// the first page to try, and a page still standing answers the hover however the whole
/// conversion went. With Full Mode off the first-page refusal is the hover's answer on its own.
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

/// Under `Away`, the kept LibreOffice engine is spared while a local hover is showing a document
/// it draws, and let go once the hover shows another kind or goes. `Seconds` and `Indefinite`
/// keep their own answers unchanged.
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
    afk::note_activity_at_unix_ms(seam::unix_millis().saturating_sub(60_000));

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

/// And a local pin showing a LibreOffice document spares the engine the same way, letting it go
/// once the pin has closed.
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
    afk::note_activity_at_unix_ms(seam::unix_millis().saturating_sub(60_000));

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

/// Under `Away`, the kept engine is capped by its own idle time even while the user is present,
/// so hovering unrelated files does not keep it alive forever. A local preview of its document
/// still spares it, and `Seconds` and `Indefinite` keep their own answers.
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
