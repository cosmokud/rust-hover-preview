use super::*;

/// Covers all four `Entries` rules over the shared `sanitized_list`: trim, leading-dot strip,
/// lowercase, drop empty/invalid entries, dedup. Cases lock each rule's difference: `Bare`
/// rejects `tar.gz` and `C#`, `Compound` keeps `tar.gz`, `Hashed` keeps `c#`, `Name` strips the
/// leading dot and keeps interior dots.
#[test]
fn an_entry_is_read_by_the_rule_its_list_names() {
    assert_eq!(
        Entries::Bare.sanitize(".ZIP, ttf ,nonsense*,,woff2"),
        vec!["zip", "ttf", "woff2"],
        "a typed extension is what a user means, and an entry with a character in it that \
         cannot be one is dropped rather than matched against"
    );

    assert_eq!(
        Entries::Bare.sanitize("tar.gz"),
        Vec::<String>::new(),
        "a bare list has no compound name to keep, and drops the entry rather than splitting \
         one name into two extensions — which is the archive list's whole difference"
    );

    assert_eq!(
        Entries::Compound.sanitize(".ZIP, tar.gz ,nonsense*,,docx"),
        vec!["zip", "tar.gz", "docx"],
        "the archive list keeps the compound a tarball is claimed by"
    );

    assert_eq!(
        Entries::Hashed.sanitize("cs,cshtml,C#"),
        vec!["cs", "cshtml", "c#"],
        "the text list admits a hash so a C# project is a text file"
    );

    assert_eq!(
        Entries::Bare.sanitize("cs,C#"),
        vec!["cs"],
        "and no other list does, so a hash is a stray entry there"
    );

    assert_eq!(
        Entries::Name.sanitize(".gitignore,Makefile,cmakelists.txt,.env.example"),
        vec!["gitignore", "makefile", "cmakelists.txt", "env.example"],
        "a name list reads the dot as part of the name, at the front of one and inside another"
    );
}

/// Dedup happens after trim/lowercase: `TTF, ttf ,ttf` -> `["ttf"]`, preserving first-seen order.
#[test]
fn a_name_typed_twice_is_one_name() {
    assert_eq!(
        Entries::Bare.sanitize("TTF, ttf ,ttf"),
        vec!["ttf"],
        "the case an entry was typed in is not part of the name it is looked up by"
    );
}

/// Every `before` snapshot of every `repaired` row is rewritten by `repair_older_lists` to
/// canonical `built_in()` text, and the call returns `true`.
/// Driven from `LISTS` so new `before` rows are covered automatically; `seen > 0` guards against
/// an empty scan.
#[test]
fn every_older_list_this_app_shipped_is_brought_up_to_the_list_of_now() {
    let mut seen = 0;

    for list in LISTS.iter().filter(|list| list.repaired) {
        let canonical = list.built_in();
        assert!(
            !canonical.is_empty(),
            "a list holds nothing to bring a file up to"
        );

        for older in list.before {
            let mut ini = Ini::new();
            ini.set(list.section, list.key, Some(older.to_string()));

            assert!(
                repair_older_lists(&mut ini),
                "a file holding the older `[{}]` list was not brought up",
                list.section
            );
            assert_eq!(
                ini.get(list.section, list.key).as_deref(),
                Some(canonical.join(",").as_str()),
                "a file holding the older `[{}]` list is not the list of now",
                list.section
            );
            seen += 1;
        }
    }

    assert!(
        seen > 0,
        "no row is repaired, so no list this app changed is brought up"
    );
}

/// A `repaired` row whose file list carries an extra entry (`mine`) is the user's: kept verbatim
/// and `repair_older_lists` returns `false`.
#[test]
fn a_list_a_person_edited_is_theirs_and_is_left_exactly_as_it_is() {
    for list in LISTS.iter().filter(|list| list.repaired) {
        let mut ini = Ini::new();
        let edited = format!("{},mine", list.defaults);
        ini.set(list.section, list.key, Some(edited.clone()));

        assert!(
            !repair_older_lists(&mut ini),
            "`[{}]` holds a name this app never shipped and the repair rewrote it",
            list.section
        );
        assert_eq!(
            ini.get(list.section, list.key).as_deref(),
            Some(edited.as_str())
        );
    }
}

/// INVARIANT: `repaired: false` rows have empty `before`, and the rows that arrived with their
/// kind — sections `font`, `audio`, `office`, `ebook`, and `text` (`extensions` + `names` rows) —
/// stay non-repaired. Guards against a row silently gaining `repaired`/`before`, which would let
/// repair overwrite a user's list or order.
#[test]
fn a_section_that_arrived_with_its_kind_is_not_walked() {
    for list in LISTS.iter().filter(|list| !list.repaired) {
        assert!(
            list.before.is_empty(),
            "`[{}]` is not walked and has an older list, so nothing ever reads it",
            list.section
        );
    }

    // F3D is not one of them any more: `dxf` was added after files existed, so F3D is walked
    // with `F3D_EXTENSIONS_BEFORE_DXF` as its older snapshot.
    for name in ["font", "audio", "office", "ebook", "text"] {
        assert!(
            LISTS
                .iter()
                .any(|list| list.section == name && !list.repaired),
            "a kind that arrived with its section is not walked by the repair"
        );
    }
}

/// Locks the shape `DEFAULT_F3D_EXTENSIONS` has after subtracting names other rows claim:
/// sorted, deduplicated, lowercase, length > 1, and claimed by no other section's built-in list
/// — except `dxf`, which `[libre]` also carries. `src/formats/model_formats/dxf.rs` settles 2D
/// vs 3D by file content (render engine draws the 2D sheet, f3d the 3D model).
/// `models.len() > 20` guards against an empty/truncated list.
#[test]
fn the_model_list_is_sorted_and_holds_no_name_another_list_claims() {
    let config = AppConfig::default();
    let models = F3D.entries(&config);

    assert!(
        models.len() > 20,
        "the engine opens far more names than this, so the list is not being read"
    );

    let mut sorted = models.to_vec();
    sorted.sort_unstable();
    sorted.dedup();
    assert_eq!(models, &sorted[..], "the list is written unsorted or twice");

    assert!(
        models.iter().any(|entry| entry == "dxf"),
        "the drawing is a name the viewer is asked about"
    );

    for entry in models {
        assert!(
            entry.len() > 1,
            "`{entry}` is one character long, which is too broad a claim for a file manager"
        );
        assert_eq!(*entry, entry.to_lowercase(), "`{entry}` is not lowercase");

        let claiming: Vec<&str> = LISTS
            .iter()
            .filter(|other| other.section != F3D.section)
            .filter(|other| other.built_in().iter().any(|held| held == entry))
            .map(|other| other.section)
            .collect();

        if entry == "dxf" {
            assert_eq!(
                claiming,
                vec!["libre"],
                "the drawing is the one name in two lists, and the render engine's is the other"
            );
            continue;
        }

        assert!(
            claiming.is_empty(),
            "`{entry}` is in `[{}]` and in {claiming:?}, so which kind claims it is the order's \
             answer rather than the name's",
            F3D.section
        );
    }
}

/// `write_all` then `read_all` round-trips every row's configured list: each row is set to
/// `built_in()` + `rhn-test` (valid under all four `Entries` rules), written, read into a fresh
/// `AppConfig::default`, and compared through `held`.
/// WHY: settings reset re-saves config after restoring lists; any row not round-tripping would
/// mutate a user's lists on the next load.
#[test]
fn a_list_written_out_of_the_configuration_is_the_list_read_back_from_it() {
    let mut config = AppConfig::default();
    for list in LISTS {
        let mut list_as_held = list.built_in();
        list_as_held.push("rhn-test".to_string());
        (list.set)(&mut config, list_as_held);
    }

    let mut ini = Ini::new();
    write_all(&config, &mut ini);

    let mut read_back = AppConfig::default();
    read_all(&ini, &mut read_back);

    for list in LISTS {
        assert_eq!(
            (list.held)(&read_back),
            (list.held)(&config),
            "`[{}]` came back as something other than what was written",
            list.section
        );
    }
}

/// `reset_built_in` restores every row's `AppConfig` field to `List::built_in()`, wiping a set
/// `rhn-test` value.
#[test]
fn the_lists_reset_puts_the_built_in_lists_back() {
    let mut config = AppConfig::default();
    for list in LISTS {
        (list.set)(&mut config, vec!["rhn-test".to_string()]);
    }

    reset_built_in(&mut config);

    for list in LISTS {
        assert_eq!(
            (list.held)(&config),
            &list.built_in()[..],
            "`[{}]` was not put back as the built-in list",
            list.section
        );
    }
}

/// Mirrors `reset_to_recommended`'s list preservation: snapshot with `held`, replace config with
/// `AppConfig::default` (keeping `is_first_run`), restore via `put`, and assert every row's held
/// list matches the snapshot.
#[test]
fn the_settings_reset_leaves_the_lists_exactly_as_they_are() {
    let mut config = AppConfig::default();
    for list in LISTS {
        (list.set)(&mut config, vec!["rhn-test".to_string()]);
    }
    let edited = held(&config);

    let taken = held(&config);
    let is_first_run = config.is_first_run;
    config = AppConfig::default();
    config.is_first_run = is_first_run;
    put(&mut config, taken);

    assert_eq!(
        held(&config),
        edited,
        "a reset of the settings moved a list"
    );
}

/// Every row's `held` accessor points at an `AppConfig` field whose default equals that row's
/// `built_in()` list; a row wired to the wrong field (or a field not populated by
/// `with_built_in_lists`) fails.
/// GOTCHA: a list field with no row at all is not detected here (it stays empty from `Default`);
/// see `held` in `src/formats/lists/list_store.rs`.
#[test]
fn every_row_names_a_list_a_fresh_configuration_holds() {
    let config = AppConfig::default();

    for list in LISTS {
        assert_eq!(
            (list.held)(&config),
            &list.built_in()[..],
            "`[{}]` starts as something other than its built-in list, so the row does not name \
             the field the configuration holds it in",
            list.section
        );
    }
}

/// `(section, key)` pairs in `LISTS` are unique; `text` is the only section shared by two rows
/// (`TEXT` key `extensions`, `NAMES` key `names`).
#[test]
fn a_list_is_keyed_by_its_section_and_its_key() {
    let mut keys: Vec<(&str, &str)> = LISTS.iter().map(|list| (list.section, list.key)).collect();
    let count = keys.len();
    keys.sort_unstable();
    keys.dedup();
    assert_eq!(
        keys.len(),
        count,
        "two rows are written under one section and key"
    );

    let shared: Vec<&str> = LISTS
        .iter()
        .map(|list| list.section)
        .collect::<std::collections::BTreeSet<_>>()
        .into_iter()
        .filter(|section| LISTS.iter().filter(|list| list.section == *section).count() > 1)
        .collect();
    assert_eq!(
        shared,
        vec!["text"],
        "one section holds two lists and it is the text one"
    );
}

/// Entries removed from a built-in list and claimed by no other list now, grouped by the
/// `[section]` they were removed from.
///
/// WHY: `repair_older_lists` rewrites any file holding a `before` snapshot to the current built-in
/// list, so a removed entry disappears from every existing `config.ini`. An entry moved to another
/// list still previews; one that went nowhere is intentionally retired (e.g. `[libre]`'s older
/// list named documents LibreOffice cannot import, so keeping one would offer a preview that never
/// comes). `an_entry_an_older_list_names_is_still_claimed_by_a_list_of_now` requires each `before`
/// entry to be in the row's built-in list, moved to another row, or listed here; retired entries
/// still present in the row's built-in list also fail there.
const RETIRED_ENTRIES: &[(&str, &[&str])] = &[(
    "libre",
    &[
        "agd", "fhd", "jtd", "jtt", "plt", "pm3", "pm4", "pm5", "pxl", "qxp", "rl", "sdp", "sgf",
        "sgl", "uof", "uop", "uos", "uot", "vor", "vssm", "vstm", "vtx", "vsx",
    ],
)];

/// Every entry in every `before` snapshot must be accounted for: in the row's current
/// `built_in()`, in another row's `built_in()` (moved kind), or in `RETIRED_ENTRIES` for this
/// section. Also fails when a retired entry is back in the row's current list (otherwise it would
/// mask a later removal). Walked from `LISTS` so new `before` rows are covered; `checked > 20`
/// guards against an empty scan.
#[test]
fn an_entry_an_older_list_names_is_still_claimed_by_a_list_of_now() {
    let mut checked = 0;

    for list in LISTS {
        let canonical = list.built_in();
        let retired = RETIRED_ENTRIES
            .iter()
            .find(|(section, _)| *section == list.section)
            .map(|(_, entries)| *entries)
            .unwrap_or(&[]);

        for older in list.before {
            for entry in list.entries.sanitize(older) {
                checked += 1;

                let moved_to = LISTS.iter().any(|other| {
                    (other.section, other.key) != (list.section, list.key)
                        && other.built_in().contains(&entry)
                });

                assert!(
                    canonical.contains(&entry) || moved_to || retired.contains(&entry.as_str()),
                    "`{entry}` is in the `[{}]` list this app shipped and in no list of now, so \
                     the repair takes it out of every `config.ini` that holds it and no hover \
                     meets the format again. Put it back in the built-in list, name the row that \
                     claims it now, or write down in `RETIRED_ENTRIES` why this app does not \
                     offer it",
                    list.section
                );
            }
        }

        // A retired entry that is claimed again must leave `RETIRED_ENTRIES`, or it would mask a
        // later removal of the same entry.
        for entry in retired {
            assert!(
                !canonical.iter().any(|held| held.as_str() == *entry),
                "`{entry}` is in the `[{}]` list of now and is still written down as retired: \
                 take it out of `RETIRED_ENTRIES`",
                list.section
            );
        }
    }

    assert!(
        checked > 20,
        "this app shipped more than twenty older list entries and this found {checked}, so the \
         table is not being read"
    );
}
