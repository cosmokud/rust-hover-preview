use super::*;
use crate::readers::audio_track::{ask, probed, remember, Probed, ONE_AT_A_TIME};

/// Create `len` zero bytes at `<temp>/rust-hover-preview-audio-track-disk/<case>/<name>`,
/// wiping that case folder first so tests cannot share a file.
/// WHY zeros: tests assert on the path/len/mtime stamp, never file contents.
fn a_sound(case: &str, name: &str, len: usize) -> PathBuf {
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-audio-track-disk")
        .join(case);
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a test folder");

    let path = folder.join(name);
    std::fs::write(&path, vec![0u8; len]).expect("a file a test can write");

    path
}

fn a_track(duration: f64) -> Track {
    Track {
        player: Player::Ffmpeg,
        codec: Some("FLAC".to_string()),
        rate: Some(44_100),
        channels: Some(2),
        bitrate: Some(900_000),
        duration: Some(duration),
    }
}

/// Disk entry path for `path` (`entry_path(&head::key(path))`), removing any stale file first
/// so the test starts from a cache miss.
fn entry_of(path: &Path) -> PathBuf {
    let entry = entry_path(&head::key(path));
    let _ = std::fs::remove_file(&entry);

    entry
}

/// Simulate a new process: clear the in-memory `PROBED` memo (`super::super::PROBED`), leaving
/// the disk entries `remember` wrote.
fn a_restart() {
    super::super::PROBED
        .lock()
        .expect("the memo's own lock")
        .clear();
}

/// Move `path`'s mtime to now + `seconds_from_now` (forward, so it differs from the stamp
/// written before the edit).
/// UNIT: seconds.
fn set_modified_at(path: &Path, seconds_from_now: u64) {
    let moved = SystemTime::now() + std::time::Duration::from_secs(seconds_from_now);
    std::fs::File::options()
        .write(true)
        .open(path)
        .expect("the file just written")
        .set_modified(moved)
        .expect("a file whose time a test can move");
}

/// Disk memo survives a restart: after `remember` + cleared in-memory memo (`a_restart`),
/// `ask` returns the stored track via `disk::entry` without invoking its probe closure.
#[test]
fn a_file_a_run_before_read_is_answered_from_the_disk_and_no_probe_is_entered() {
    let _one = ONE_AT_A_TIME.lock();
    let path = a_sound("answered-from-the-disk", "song.flac", 8);
    let _entry = entry_of(&path);

    remember(&path, a_track(180.0));
    a_restart();

    assert_eq!(
        probed(&path),
        Probed::NotAsked,
        "a cleared memo is the memo a run after this one starts with"
    );

    assert_eq!(
        ask(&path, || panic!(
            "a file the disk answers for was probed again"
        )),
        Some(a_track(180.0)),
        "the disk's answer is the ask's"
    );
    assert_eq!(
        probed(&path),
        Probed::Track(a_track(180.0)),
        "and a hit is held for the rest of this run"
    );
}

/// Disk entry is bound to the file stamp (path + len + mtime): a longer file, and a same-length
/// file with a newer mtime, both miss and re-probe.
#[test]
fn a_file_saved_again_is_a_file_the_disk_does_not_answer_for() {
    let _one = ONE_AT_A_TIME.lock();
    let path = a_sound("saved-again", "song.flac", 8);
    let _entry = entry_of(&path);

    remember(&path, a_track(180.0));
    a_restart();

    // Same path, another length.
    std::fs::write(&path, vec![0u8; 16]).expect("a file a test can write");

    let mut reads = 0;
    assert_eq!(
        ask(&path, || {
            reads += 1;
            Some(a_track(200.0))
        }),
        Some(a_track(200.0))
    );
    assert_eq!(reads, 1, "a file of another length is probed again");

    // Same length, another time: what a file saved over itself is.
    a_restart();
    set_modified_at(&path, 60);

    assert_eq!(
        ask(&path, || {
            reads += 1;
            Some(a_track(240.0))
        }),
        Some(a_track(240.0))
    );
    assert_eq!(
        reads, 2,
        "and a file of the same length saved again is probed again too"
    );

    let _ = std::fs::remove_file(entry_path(&head::key(&path)));
}

/// A `None` read is not cached on disk: `ask` writes no entry, so a later run can probe again
/// (e.g. after a player is installed).
#[test]
fn a_read_that_found_nothing_leaves_nothing_on_the_disk() {
    let _one = ONE_AT_A_TIME.lock();
    let path = a_sound("nothing-on-the-disk", "song.flac", 8);
    let entry = entry_of(&path);

    assert_eq!(ask(&path, || None), None);

    assert!(
        !entry.exists(),
        "a read that found nothing is not a fact about the file, on the disk least of all"
    );
}

/// Bad disk entries — wrong version byte (`VERSION + 1`), truncated bytes, zero bytes — are
/// misses: the probe runs once and `disk::entry` deletes the bad entry file.
#[test]
fn an_entry_of_another_version_or_one_cut_short_is_a_miss_and_is_given_up() {
    let _one = ONE_AT_A_TIME.lock();
    let path = a_sound("another-version", "song.flac", 8);
    let _ = entry_of(&path);

    remember(&path, a_track(180.0));
    let entry = entry_path(&head::key(&path));
    let whole = std::fs::read(&entry).expect("the entry just written");

    let mut other = whole.clone();
    other[0] = VERSION + 1;

    for (case, bytes) in [
        ("an entry of another version", other),
        ("an entry cut short", whole[..whole.len() / 2].to_vec()),
        ("an entry of no bytes at all", Vec::new()),
    ] {
        std::fs::write(&entry, &bytes).expect("an entry a test can write");
        a_restart();

        let mut reads = 0;
        assert_eq!(
            ask(&path, || {
                reads += 1;
                None
            }),
            None,
            "{case} is not an answer"
        );
        assert_eq!(reads, 1, "{case} is a miss, so the file is probed once");
        assert!(
            !entry.exists(),
            "{case} is given up rather than left on the disk"
        );
    }
}

/// Entry bytes include the file's stamp (lowercased path, len, mtime); an entry copied under
/// another path's cache name is rejected by `decode` as a miss and deleted.
#[test]
fn an_entry_copied_under_another_files_name_is_a_miss() {
    let _one = ONE_AT_A_TIME.lock();
    let written_for = a_sound("copied-under-a-name", "a.flac", 8);
    let copied_to = written_for.with_file_name("b.flac");
    std::fs::write(&copied_to, vec![0u8; 8]).expect("a file a test can write");
    let _written = entry_of(&written_for);
    let entry = entry_of(&copied_to);

    remember(&written_for, a_track(180.0));
    std::fs::copy(entry_path(&head::key(&written_for)), &entry).expect("an entry a test can copy");
    a_restart();

    let mut reads = 0;
    assert_eq!(
        ask(&copied_to, || {
            reads += 1;
            None
        }),
        None,
        "another file's stamp is not this file's answer"
    );
    assert_eq!(reads, 1, "so the file of that name is probed once");
    assert!(!entry.exists(), "and the entry is given up");

    let _ = std::fs::remove_file(entry_path(&head::key(&written_for)));
}
