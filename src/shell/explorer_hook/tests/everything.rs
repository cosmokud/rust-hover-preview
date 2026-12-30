use super::*;

/// Fresh per-process scratch folder under `std::env::temp_dir()` (`%TEMP%`): name includes
/// `std::process::id()`, old copy removed, then recreated. Never touches a machine folder (contrast
/// the app-folder guards under Test isolation in `ARCHITECTURE.md`).
///
/// Shared: `pub(super)` so `src/shell/explorer_hook/tests/q_dir.rs` can import it.
pub(super) fn a_folder_of_our_own(name: &str) -> PathBuf {
    let folder = std::env::temp_dir().join(format!(
        "rust-hover-preview-everything-{}-{name}",
        std::process::id()
    ));
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a folder of the test's own");
    folder
}

/// Writes the 8-byte PNG signature into `folder/name`: content sniffing (`crate::formats::head::Facts`
/// -> `is_media_file_with_facts` in `src/shell/explorer_hook/probe_trace.rs`) gates previewability,
/// not the extension; the file is not a decodable image.
pub(super) fn a_picture(folder: &Path, name: &str) -> PathBuf {
    let path = folder.join(name);
    std::fs::write(&path, b"\x89PNG\x0d\x0a\x1a\x0a").expect("a picture");
    path
}

/// Synthetic Everything `Details` row cells: `[name, folder, size, date, date]` (size/date values
/// arbitrary; `row_file` ignores cells that are not absolute directories).
fn a_row(folder: &Path, name: &str) -> Vec<String> {
    vec![
        name.to_string(),
        folder.to_string_lossy().into_owned(),
        "35,131 KB".to_string(),
        "7/5/2026 9:25 PM".to_string(),
        "7/5/2026 9:25 PM".to_string(),
    ]
}

/// The row's own cells are the only witness: cell 0 name + the folder cell resolve to the file
/// (`row_file` in `src/shell/explorer_hook/everything.rs`).
#[test]
fn the_name_and_the_folder_cells_name_the_file() {
    let folder = a_folder_of_our_own("name-and-folder");
    let picture = a_picture(&folder, "holiday.png");

    assert_eq!(
        row_file(&a_row(&folder, "holiday.png")),
        normalize_media_path(picture),
        "a name and the folder it is in is the file the row stands for"
    );
}

/// A row naming a directory has nothing to preview: `normalize_media_path` rejects it (`Facts::is_file`
/// false), even when a picture sits inside it.
#[test]
fn a_folder_row_answers_nothing() {
    let folder = a_folder_of_our_own("folder-row");
    let inside = folder.join("album");
    std::fs::create_dir_all(&inside).expect("a folder of the test's own");
    a_picture(&inside, "holiday.png");

    assert_eq!(
        row_file(&a_row(&folder, "album")),
        None,
        "a folder is not a file this app previews"
    );
}

/// Only a cell that is an absolute existing directory counts as the folder: size/date cells, empty
/// cells, relative cells (`.`) and rows with no folder cell all answer `None` rather than joining the
/// name onto a non-path.
#[test]
fn a_size_or_a_date_is_never_taken_for_the_folder() {
    let folder = a_folder_of_our_own("no-folder-cell");
    a_picture(&folder, "holiday.png");

    for cells in [
        vec![
            "holiday.png".to_string(),
            "35,131 KB".to_string(),
            "7/5/2026 9:25 PM".to_string(),
        ],
        vec!["holiday.png".to_string()],
        vec!["holiday.png".to_string(), "".to_string()],
        // A relative cell is not a place: `Path::is_absolute` rejects it, so it is never resolved
        // against this process's current folder.
        vec!["holiday.png".to_string(), ".".to_string()],
    ] {
        assert_eq!(
            row_file(&cells),
            None,
            "{cells:?} names no folder, so it names no file"
        );
    }
}

/// Folder cell position is user-configurable: `row_file` scans every later cell for the first
/// absolute directory, so the folder at cell 2 still resolves.
#[test]
fn the_folder_is_found_wherever_the_columns_put_it() {
    let folder = a_folder_of_our_own("folder-not-second");
    let picture = a_picture(&folder, "holiday.png");

    let cells = vec![
        "holiday.png".to_string(),
        "35,131 KB".to_string(),
        folder.to_string_lossy().into_owned(),
        "7/5/2026 9:25 PM".to_string(),
    ];
    assert_eq!(row_file(&cells), normalize_media_path(picture));
}

/// Non-ASCII name resolves verbatim: Everything's cell 0 name is joined as-is, with no escaping or
/// decoding, and the filesystem accepts it.
#[test]
fn a_unicode_name_resolves() {
    let folder = a_folder_of_our_own("unicode");
    let picture = a_picture(&folder, "naïve — 日本語 (.png");

    assert_eq!(
        row_file(&a_row(&folder, "naïve — 日本語 (.png")),
        normalize_media_path(picture),
        "the name is taken as the list draws it, and nothing is escaped or decoded"
    );
}

/// A row whose name has no file behind it answers `None` (`normalize_media_path` gates the join on
/// the file's own entry).
/// GOTCHA: `notes.txt` is written as a non-previewable control but never asserted here; only the
/// missing `gone.png` row is checked.
#[test]
fn a_row_naming_no_previewable_file_answers_nothing() {
    let folder = a_folder_of_our_own("nothing-to-preview");
    std::fs::write(folder.join("notes.txt"), b"a note").expect("a file of the test's own");

    assert_eq!(
        row_file(&a_row(&folder, "gone.png")),
        None,
        "a name with no file behind it is no file"
    );
}

/// `LVM_HITTEST` names a row whether or not the point is on one (measured phantoms: a point above
/// the first row reports `iItem` 0; a point below the last drawn row reports that row), so the hit
/// answer is taken only where the candidate's own box holds the point (`row_held_by` in
/// `src/shell/explorer_hook/list_view.rs`).
#[test]
fn only_a_row_whose_own_box_holds_the_point_answers_it() {
    // Row n's box as measured on the live list: 19 px tall, first row top at 26 px.
    let box_of_row = |index: i32| {
        Some(RECT {
            left: 0,
            top: 26 + index * 19,
            right: 1961,
            bottom: 45 + index * 19,
        })
    };

    // Header strip: the hit test answers row 0, but row 0's box starts at y=26 and does not hold
    // y=10.
    assert_eq!(
        row_held_by(POINT { x: 5, y: 10 }, 0, 0, 100, box_of_row),
        None,
        "a point above the first row is on no row, whatever the hit test names"
    );

    // Unscrolled list: point (5, 54) is inside row 1's box [45, 64).
    assert_eq!(
        row_held_by(POINT { x: 5, y: 54 }, 1, 0, 100, box_of_row),
        Some(1),
        "the row the hit test named, where its box holds the point"
    );

    // Same point, list scrolled down 10 rows: `top = 10`, so candidates are `hit` 1 and `hit + top`
    // 11. Scrolled row 1's box is above the window (-145..-126); row 11's box [45, 64) holds the point
    // -> `Some(11)`.
    let scrolled = |index: i32| {
        Some(RECT {
            left: 0,
            top: 26 + (index - 10) * 19,
            right: 1961,
            bottom: 45 + (index - 10) * 19,
        })
    };
    assert_eq!(
        row_held_by(POINT { x: 5, y: 54 }, 1, 10, 100, scrolled),
        Some(11),
        "an answer numbered from the top of a scrolled list is the row below it"
    );

    // Wide row: `LVM_HITTEST` reports `LVHT_NOWHERE` yet item 1; flags are ignored and the row's
    // box answers.
    assert_eq!(
        row_held_by(POINT { x: 1900, y: 54 }, 1, 0, 100, box_of_row),
        Some(1),
        "the flags say nothing; the row's own box is what answers"
    );
}

/// An index is a row only inside `0..count` (`row_is_in_the_list`): hit test `-1`, index at
/// `count`, and an empty list (`count == 0`) yield `None`; `hit_rows` drops out-of-range
/// candidates.
#[test]
fn an_index_outside_the_list_is_no_row() {
    assert!(!row_is_in_the_list(-1, 10), "no item is no index");
    assert!(!row_is_in_the_list(10, 10), "the row after the last one");
    assert!(row_is_in_the_list(0, 10) && row_is_in_the_list(9, 10));

    assert_eq!(
        hit_rows(-1, 0, 10),
        [None, None],
        "nothing the hit test named is inside the list"
    );
    assert_eq!(
        hit_rows(0, 0, 0),
        [None, None],
        "and nothing is, in a list with no rows"
    );
    assert_eq!(
        row_held_by(POINT { x: 5, y: 30 }, 0, 0, 0, |_| Some(RECT::default())),
        None,
        "a list with no rows holds no row, however the box reads"
    );
}
