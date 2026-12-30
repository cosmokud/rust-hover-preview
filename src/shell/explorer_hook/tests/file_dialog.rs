use super::*;

/// Fresh per-process scratch folder under `std::env::temp_dir()` (`%TEMP%`): name includes
/// `std::process::id()`, old copy removed, then recreated. Private to this test file (the Everything
/// copy in `src/shell/explorer_hook/tests/everything.rs` uses its own prefix); never touches a
/// machine folder.
fn a_folder_of_our_own(name: &str) -> PathBuf {
    let folder = std::env::temp_dir().join(format!(
        "rust-hover-preview-dialog-{}-{name}",
        std::process::id()
    ));
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a folder of the test's own");
    folder
}

/// Writes the 8-byte PNG signature into `folder/name`: content sniffing (`crate::formats::head::Facts`
/// -> `is_media_file_with_facts` in `src/shell/explorer_hook/probe_trace.rs`) gates previewability,
/// not the extension; the file is not a decodable image.
fn a_picture(folder: &Path, name: &str) -> PathBuf {
    let path = folder.join(name);
    std::fs::write(&path, b"\x89PNG\x0d\x0a\x1a\x0a").expect("a picture");
    path
}

/// Only the `Address: ` prefix (ASCII-case-insensitive, trimmed) makes a breadcrumb an address:
/// automation id `1001` is the address toolbar in an `Open` but the name edit in a `Save As`, and
/// a name edit can hold a bare path the user typed. Without the prefix `address_from_breadcrumb`
/// returns `None` rather than treating a path as the dialog's folder.
#[test]
fn an_address_is_only_an_address_with_its_prefix() {
    assert_eq!(
        address_from_breadcrumb("Address: X:\\dir"),
        Some(PathBuf::from("X:\\dir")),
        "the address toolbar's own name is its folder"
    );
    assert_eq!(
        address_from_breadcrumb("  address:  X:\\dir  "),
        Some(PathBuf::from("X:\\dir")),
        "the prefix is the System's own label, and its case and spacing are not the place"
    );

    for not_an_address in [
        "X:\\dir",
        "Address:",
        "Address: nothing at all",
        "Folder: X:\\dir",
        "Name: X:\\dir",
        "",
    ] {
        assert_eq!(
            address_from_breadcrumb(not_an_address),
            None,
            "{not_an_address:?} is not an address, and is not stripped into one"
        );
    }
}

/// A name that is a whole path resolves through `resolve_media_path_from_text` before
/// `dialog_folder` is read: an item carrying its own path needs no folder, so `dialog_item_path`
/// answers with `ItemResolver::default()` and a zero `frame`.
#[test]
fn a_name_that_is_a_whole_path_is_the_file_it_names() {
    let folder = a_folder_of_our_own("rooted");
    let picture = a_picture(&folder, "a-picture.png");
    let picture = std::fs::canonicalize(&picture).expect("the file the test made");

    // `frame: 0` means `dialog_folder` can answer nothing; this proves the name path resolved
    // before any folder read.
    let window = ItemWindow {
        frame: 0,
        drawn_in: 0,
        listing: Listing::Dialog,
    };
    let item = a_dialog_item(&picture.to_string_lossy());

    assert_eq!(
        dialog_item_path(&mut ItemResolver::default(), &window, &item),
        Some(picture),
        "a name that is a whole path is the file it names"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `item_path_in_folder` joins the displayed name onto the dialog's folder and lets the file's own
/// entry vouch for it (`normalize_media_path`): a name no file answers (`not-there.png`) and a
/// non-previewable file (`notes.bin`) answer `None`; a hit returns the canonicalized path.
#[test]
fn a_name_joined_onto_the_folder_is_the_file_only_where_one_is_there() {
    let folder = a_folder_of_our_own("joined");
    let picture = a_picture(&folder, "a-picture.png");
    let picture = std::fs::canonicalize(&picture).expect("the file the test made");
    std::fs::write(folder.join("notes.bin"), b"\x00\x01\x02nothing names this").expect("a file");

    assert_eq!(
        item_path_in_folder(&folder, "a-picture.png"),
        Some(picture),
        "the item's display name inside the folder the dialog shows"
    );
    assert_eq!(
        item_path_in_folder(&folder, "not-there.png"),
        None,
        "a name nothing answers is no file"
    );
    assert_eq!(
        item_path_in_folder(&folder, "notes.bin"),
        None,
        "and a file no kind previews is no preview either"
    );

    // A folder row: `item_path_in_folder` checks `folder.join(name).is_dir()` first -> `None`, so it
    // cannot fall through to a same-stem sibling match.
    std::fs::create_dir_all(folder.join("a-folder")).expect("a folder");
    assert_eq!(item_path_in_folder(&folder, "a-folder"), None);

    let _ = std::fs::remove_dir_all(&folder);
}

/// Hidden-extension rows: an extensionless name matches the sole media file of that stem
/// (`sole_media_file_of_stem`, ASCII-case-insensitive stem compare; non-media same-stem files are
/// ignored by `normalize_media_path`). Two media files of the stem (`holiday.png` + `holiday.gif`)
/// name neither, so the answer is `None`.
#[test]
fn a_name_with_no_extension_is_the_one_file_of_that_stem() {
    let folder = a_folder_of_our_own("stem");
    let only = a_picture(&folder, "holiday.png");
    let only = std::fs::canonicalize(&only).expect("the file the test made");

    assert_eq!(
        item_path_in_folder(&folder, "holiday"),
        Some(only.clone()),
        "one media file of the stem is the file the row stands for"
    );
    assert_eq!(
        item_path_in_folder(&folder, "HOLIDAY"),
        Some(only),
        "and the name is matched the way Windows reads one"
    );
    assert_eq!(
        item_path_in_folder(&folder, "not-a-stem"),
        None,
        "a stem no file has is no file"
    );

    // Second previewable file of the same stem -> ambiguous name -> `None`.
    std::fs::write(folder.join("holiday.gif"), b"GIF89a\x01\x00\x01\x00")
        .expect("a second picture");
    assert_eq!(
        item_path_in_folder(&folder, "holiday"),
        None,
        "two candidates is a name that names no one file"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// Dialog `HoveredItem` as `uia_item_from_point` (`src/shell/explorer_hook/ui_elements.rs`) reports
/// one: display name + box, `index: None`, no value/description/text (`native_window: 0`). The
/// missing position is the fact the dialog route exists for.
fn a_dialog_item(name: &str) -> HoveredItem {
    HoveredItem {
        index: None,
        name: name.to_string(),
        value: None,
        description: None,
        bounds: RECT {
            left: 0,
            top: 0,
            right: 200,
            bottom: 20,
        },
        text: None,
        native_window: 0,
        active_pane_vouched: false,
    }
}
