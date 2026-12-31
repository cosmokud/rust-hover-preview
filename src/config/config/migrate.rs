//! `config.ini` versioning and migration across builds: file shape (`config_version`), downgrade
//! guard (`min_reader`), and the steps [`apply_pending`] runs.
//!
//! `config_version`: shape of the file, not app version. This build writes [`CURRENT_VERSION`]; a
//! file with a lower value runs every `Step` in [`STEPS`] whose `from >= stated.version`. Missing
//! or unparseable reads as [`BASE_VERSION`]. A value above [`CURRENT_VERSION`] returns
//! [`Ahead::NewerThanThisBuild`] without touching `ini`; `AppConfig::load` and
//! `AppConfig::reload_from_disk` still read that file's settings, and on the `Ahead` path use
//! [`Stated::is_ahead_of_this_build`] to suppress repairs and writes.
//!
//! `min_reader`: oldest build permitted to write the file. [`Stated::is_ahead_of_this_build`] is
//! `min_reader > SELF_MIN_READER` (missing or unparseable reads as [`SELF_MIN_READER`], so legacy
//! files stay writable). `settings_io::file_is_ahead_of_us` re-reads the on-disk file and is the
//! guard `AppConfig::save` consults before writing; `AppConfig::load` / `reload_from_disk` also
//! check `is_ahead_of_this_build` on the `Ahead` path.
//!
//! WHY the `min_reader` guard: a build that cannot name a later build's key would read it, drop it,
//! and overwrite the file with its own default (for example a later multi-key `pin_key`). The guard
//! cannot be retrofitted to builds already shipped, so it protects files written by builds that
//! carry it.
//!
//! Neither number is a key schema: the keys written are the table
//! [`SETTING_GROUPS`](super::settings_io::SETTING_GROUPS), and each step defines its own key/value
//! changes.

use configparser::ini::Ini;

use super::defaults::CONFIG_SECTION;

/// Shape of every file written before `config_version` existed; also the fallback when
/// `config_version` is missing or unparseable ([`Stated::of`]).
/// WHY oldest: an unstamped file came from an older build, so absent must not be read as a shape
/// this build has no steps for. A newer build always writes its higher explicit stamp, which
/// [`apply_pending`] reports as [`Ahead::NewerThanThisBuild`].
pub(crate) const BASE_VERSION: u32 = 1;

/// Shape this build writes and stamps after migration.
/// INVARIANT: [`STEPS`] covers contiguous `from`/`to` pairs from [`MIN_SUPPORTED_VERSION`] up to
/// this value, with `STEPS.last().to == CURRENT_VERSION`; raising this without adding a matching
/// top step silently skips that migration for files at the previous version (no step matches
/// them) and `stamp_numbers` stamps them as current anyway.
pub(crate) const CURRENT_VERSION: u32 = 3;

/// Cut-off shape: a file with `config_version` below this value takes the whole-file branch in
/// [`apply_pending`] — `Applied::whole_file = true`, both numbers stamped, no `Step` run.
/// Equals [`BASE_VERSION`] (1), so only an explicit `config_version=0` takes it; a missing version
/// reads as 1 and runs [`STEPS`].
/// CONTRACT: `whole_file` only selects the `Applied::says_itself` message and marks the file
/// touched; `AppConfig::load` does not replace the file's settings with recommended ones, it still
/// applies the file through `apply_ini` (so the message says the file is stamped to the current
/// shape and its settings are read with the current parser).
/// WHY fixed cut-off: bumping it deliberately drops ancient shapes (cost noted in `CHANGELOG.md`)
/// and is the only way old steps stop being reached, since this branch returns before [`STEPS`].
pub(crate) const MIN_SUPPORTED_VERSION: u32 = BASE_VERSION;

/// Oldest reader build allowed to write the files this build writes; stamped into `min_reader`.
/// A file with `min_reader > SELF_MIN_READER` is ahead of this build
/// ([`Stated::is_ahead_of_this_build`]): readable, never written.
/// One file-wide number, not per-key: a build old enough to lose one setting is treated as old
/// enough to lose them all; no per-key tracking exists. Raise this when this build writes a key or
/// value that earlier builds would drop or corrupt.
pub(crate) const SELF_MIN_READER: u32 = 3;

/// The file's own stamps (`config_version`, `min_reader`), read from the settings section.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Stated {
    /// Shape the file states; [`apply_pending`] selects steps with `from >= version`.
    pub(crate) version: u32,
    /// Oldest build the file states may write it; compared to [`SELF_MIN_READER`].
    pub(crate) min_reader: u32,
}

impl Stated {
    /// Read both stamps from the settings section; missing or unparseable values fall back:
    /// `config_version` -> [`BASE_VERSION`], `min_reader` -> [`SELF_MIN_READER`] (so a malformed
    /// `min_reader` never locks the file read-only). Values are trimmed then parsed as `u32` by
    /// `read_number`.
    pub(crate) fn of(ini: &Ini) -> Self {
        Self {
            version: read_number(ini, CURRENT_VERSION_KEY).unwrap_or(BASE_VERSION),
            min_reader: read_number(ini, MIN_READER_KEY).unwrap_or(SELF_MIN_READER),
        }
    }

    /// Whether this build is older than the file permits: `min_reader > SELF_MIN_READER`.
    /// CONTRACT: such a file may be read (settings used as-is) but must never be written.
    /// XREF: `settings_io::file_is_ahead_of_us` re-reads the on-disk file and returns this for
    /// `AppConfig::save`; `AppConfig::load` / `reload_from_disk` also check it on the `Ahead` path
    /// to suppress repairs/writes.
    /// WHY: writing this build's view over a newer file silently drops keys this build cannot name.
    pub(crate) fn is_ahead_of_this_build(&self) -> bool {
        self.min_reader > SELF_MIN_READER
    }
}

/// What [`apply_pending`] changed in a file: key names and steps for reporting, plus the flags a
/// caller uses to decide whether to write it back.
#[derive(Clone, Default)]
pub(crate) struct Applied {
    /// Key names returned by the steps that ran, in step order; empty when only stamps or
    /// `whole_file` changed.
    pub keys: Vec<&'static str>,
    /// Set when `stated.version < MIN_SUPPORTED_VERSION`: no step ran, both numbers were stamped.
    /// CONTRACT: `AppConfig::load` does not reset settings to recommended defaults from this flag;
    /// it still applies the file via `apply_ini`, and `says_itself` reports exactly that (stamped
    /// to the current shape, read with the current parser).
    pub whole_file: bool,
    /// Whether `apply_pending` wrote at least one of `config_version` / `min_reader` into `ini`
    /// (step stamps, the cut branch, or the final `stamp_numbers`). False for a file already at
    /// both current values.
    pub stamped: bool,
    /// Steps that ran, in order; `says_itself` joins their `why` strings.
    ran: Vec<&'static Step>,
}

impl Applied {
    /// Whether the file changed enough that a caller should write it back: `whole_file`, any
    /// stamp written, or any key changed.
    pub(crate) fn touched_anything(&self) -> bool {
        self.whole_file || self.stamped || !self.keys.is_empty()
    }

    /// Caller-facing summary of what changed, or `None` if the file was already at this build's
    /// shape. `whole_file` returns a fixed message saying the file is stamped to the current
    /// shape and its settings are read with the current parser (not that the settings were
    /// replaced with recommended ones); otherwise the `why` strings of the steps that ran, joined
    /// with "; ". `AppConfig::load` prints it; it is not written to the file.
    /// GOTCHA: reports every step selected by `stated.version`, even when its `apply` returned no
    /// keys (a version-1 file with a non-shipped `pin_key` still mentions the `pin_key` step).
    /// WHY: a silent migration looks like the app forgot the user's choice.
    pub(crate) fn says_itself(&self) -> Option<String> {
        if self.whole_file {
            return Some(
                "config.ini is older than any shape this build reads: its settings are read with \
                 the current parser and the file is stamped to the current shape"
                    .to_string(),
            );
        }

        let why: Vec<&str> = self.ran.iter().map(|step| step.why).collect();

        (!why.is_empty()).then(|| why.join("; "))
    }
}

/// Migrate `ini` from `stated.version` to this build's shape and stamp this build's numbers.
///
/// CONTRACT: returns `Err(Ahead::NewerThanThisBuild)` without modifying `ini` when
/// `stated.version > CURRENT_VERSION`. When `stated.version < MIN_SUPPORTED_VERSION`, sets
/// `whole_file`, stamps both numbers (`stamp_numbers`) and returns without running `STEPS`.
/// Otherwise runs every `Step` with `from >= stated.version` in `STEPS` order (oldest first;
/// selected from `stated.version`, not from the running stamp), writes `step.to` into
/// `config_version` after each step, then calls `stamp_numbers` if either number is not at this
/// build's value.
/// INVARIANT: a file already at `CURRENT_VERSION` and `SELF_MIN_READER` runs no steps and writes
/// no stamp, so `Applied::touched_anything()` is false and a re-read does not rewrite the file
/// (watcher stability; see `AppConfig::load`, `src/main.rs::watch_the_configuration`).
pub(crate) fn apply_pending(ini: &mut Ini, stated: Stated) -> Result<Applied, Ahead> {
    if stated.version > CURRENT_VERSION {
        return Err(Ahead::NewerThanThisBuild {
            file: stated.version,
            build: CURRENT_VERSION,
        });
    }

    let mut applied = Applied::default();

    if stated.version < MIN_SUPPORTED_VERSION {
        // Below the cut: skip STEPS, mark whole_file, stamp both numbers. CONTRACT: the current
        // caller (`AppConfig::load`) does not replace settings with recommended defaults from
        // `whole_file`; it still reads the file via `apply_ini`, and the flag only drives
        // `Applied::says_itself` / `touched_anything`.
        applied.whole_file = true;
        stamp_numbers(ini);
        applied.stamped = true;
        return Ok(applied);
    }

    for step in STEPS.iter().filter(|step| step.from >= stated.version) {
        applied.keys.extend((step.apply)(ini));
        applied.ran.push(step);
        // Stamp the step's `to` into `config_version`: selection used `stated.version`, so this
        // only records progress in the file; the final `writes_numbers` check calls
        // `stamp_numbers` if the file does not then hold both current stamps.
        ini.set(
            CONFIG_SECTION,
            CURRENT_VERSION_KEY,
            Some(step.to.to_string()),
        );
        applied.stamped = true;
    }

    if !writes_numbers(ini) {
        stamp_numbers(ini);
        applied.stamped = true;
    }

    Ok(applied)
}

/// Whether `ini` already holds both stamps at this build's values (`CURRENT_VERSION`,
/// `SELF_MIN_READER`).
fn writes_numbers(ini: &Ini) -> bool {
    read_number(ini, CURRENT_VERSION_KEY) == Some(CURRENT_VERSION)
        && read_number(ini, MIN_READER_KEY) == Some(SELF_MIN_READER)
}

/// Returned by [`apply_pending`] when the file's `config_version` is newer than this build.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Ahead {
    /// `config_version` above [`CURRENT_VERSION`]: `file` is the stated version, `build` is
    /// `CURRENT_VERSION`. No steps exist for that shape; guessing would lose keys this build
    /// cannot name.
    NewerThanThisBuild { file: u32, build: u32 },
}

impl Ahead {
    /// Message printed to stderr by `AppConfig::load` and `AppConfig::reload_from_disk` on this
    /// error.
    pub(crate) fn says_itself(&self) -> String {
        match self {
            Self::NewerThanThisBuild { file, build } => format!(
                "config.ini is version {file} and this build reads {build}; its settings are used \
                 as they are and the file is not written"
            ),
        }
    }
}

/// One migration step between adjacent file shapes.
/// `from`/`to` are `config_version` values; `apply` mutates `ini` and returns the changed key
/// names. A function rather than a key list because a change may rename keys or rewrite values,
/// not only add a key.
#[derive(Debug)]
struct Step {
    /// `config_version` this step reads; selected when `from >= stated.version`.
    from: u32,
    /// `config_version` written into the file after this step.
    /// INVARIANT: equals the next step's `from`; the last step's `to` equals `CURRENT_VERSION`.
    to: u32,
    /// Applies the change and returns the key names it changed (reported in `Applied::keys`).
    apply: fn(&mut Ini) -> Vec<&'static str>,
    /// One-line human reason, joined by `Applied::says_itself`.
    why: &'static str,
}

/// Every migration step this build carries, oldest first; `from`/`to` are contiguous up to
/// `CURRENT_VERSION`.
///
/// `1 → 2` (`bring_up_the_pin_key`): a `pin_key` written by a build that shipped a single-key
/// default gains the middle button. `space` shipped as the default in v0.4.0-v0.4.5; `mouse3` was
/// set in an unreleased commit and never appeared in a tag; `mouse3,space` is the default from
/// v0.4.6 on. A file holding exactly `space` or `mouse3` (after trim) is a binding this app
/// shipped, not a user's choice, and becomes `mouse3,space`; any other value — `space,page_down`,
/// `space,mouse3`, `f7` — is left untouched.
///
/// WHY this chain exists: a user whose file says `space` because their build shipped `space` gains
/// the middle button plus `space` without editing the file or losing other settings to a reset.
static STEPS: &[Step] = &[
    Step {
        from: 1,
        to: 2,
        apply: bring_up_the_pin_key,
        why: "a pin_key shipped by an older build gains the middle button beside it",
    },
    Step {
        from: 2,
        to: 3,
        apply: leave_hand_offs_alone,
        why: "the elevated start's two switches are added at the safe answer",
    },
];

/// Shape `2 → 3`: adds the two elevated-start switches at their default (`false`), changing no
/// key.
///
/// The keys: `run_as_administrator` turns the `Run at Startup` entry into a Task Scheduler task
/// with highest privileges; registering it needs elevation (see `src/app/task.rs`,
/// `src/app/startup.rs`). `elevate_hand_offs` off (default) starts hand-offs from an elevated run
/// with the Shell's desktop token, while on passes this process's admin token to child programs
/// that nobody was prompted for (warning row; see `src/app/hand_off.rs`). Both defaults are
/// `false` (`DEFAULT_RUN_AS_ADMINISTRATOR`, `DEFAULT_ELEVATE_HAND_OFFS`); a file missing either key
/// already read it as false, and turning one on for an existing file would choose elevated
/// behavior the user never asked for.
///
/// The step exists to record shape `3` and supply the `why` message: `apply_pending` runs it,
/// stamps it and `Applied::ran` makes `says_itself` explain the change; without it a version-2
/// file would be silently stamped to 3 by `stamp_numbers` (no keys changed, hence the empty
/// return).
fn leave_hand_offs_alone(_ini: &mut Ini) -> Vec<&'static str> {
    Vec::new()
}

/// Shape `1 → 2`: rewrite a single-key `pin_key` this app shipped to `mouse3,space`; returns
/// `["pin_key"]` when changed, empty otherwise.
///
/// `SHIPPED_BEFORE` holds `mouse3` and `space` (both required to upgrade by
/// `src/config/config/tests/migration.rs::a_pin_key_this_app_shipped_gains_the_middle_button`);
/// only `space` ever shipped in a tagged release, `mouse3` was an unreleased default. Values are
/// compared exactly after trimming (`setting`), so user-documented spellings such as
/// `space,page_down` or `space,mouse3`, and other bindings (`f7`), are untouched.
fn bring_up_the_pin_key(ini: &mut Ini) -> Vec<&'static str> {
    const SHIPPED_BEFORE: &[&str] = &["mouse3", "space"];
    const OF_TODAY: &str = "mouse3,space";

    match setting(ini, "pin_key").as_deref() {
        Some(value) if SHIPPED_BEFORE.contains(&value) => {
            ini.set(CONFIG_SECTION, "pin_key", Some(OF_TODAY.to_string()));
            vec!["pin_key"]
        }
        _ => Vec::new(),
    }
}

/// Key in `settings` (`CONFIG_SECTION`) holding the file's shape (`config_version`).
/// Written by `AppConfig::to_ini` and `apply_pending`; listed in
/// `ini_mapping::KEYS_NOTHING_READS` because `apply_ini` never reads it (migrate does).
pub(crate) const CURRENT_VERSION_KEY: &str = "config_version";

/// Key in `settings` holding `min_reader`, the oldest build allowed to write the file.
/// Written by `AppConfig::to_ini` and `stamp_numbers`; read by `Stated::of`, not `apply_ini`.
pub(crate) const MIN_READER_KEY: &str = "min_reader";

/// `settings/<key>` trimmed and parsed as `u32`, or `None` when missing or unparseable.
fn read_number(ini: &Ini, key: &str) -> Option<u32> {
    ini.get(CONFIG_SECTION, key)
        .and_then(|value| value.trim().parse().ok())
}

/// Trimmed `settings/<key>` value, or `None` when missing.
fn setting(ini: &Ini, key: &str) -> Option<String> {
    ini.get(CONFIG_SECTION, key)
        .map(|value| value.trim().to_string())
}

/// Write `config_version = CURRENT_VERSION` and `min_reader = SELF_MIN_READER` into `ini`.
fn stamp_numbers(ini: &mut Ini) {
    ini.set(
        CONFIG_SECTION,
        CURRENT_VERSION_KEY,
        Some(CURRENT_VERSION.to_string()),
    );
    ini.set(
        CONFIG_SECTION,
        MIN_READER_KEY,
        Some(SELF_MIN_READER.to_string()),
    );
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Below the cut (`config_version < MIN_SUPPORTED_VERSION`), the file is stamped to the
    /// current shape and still read with the current parser; the message must say so rather than
    /// claim the recommended settings replaced the file.
    #[test]
    fn a_file_below_the_cut_says_it_is_stamped_and_read_as_it_stands() {
        let mut ini = Ini::new();
        ini.set(CONFIG_SECTION, "config_version", Some("0".to_string()));
        ini.set(CONFIG_SECTION, "pin_key", Some("f7".to_string()));

        let stated = Stated::of(&ini);
        let applied = apply_pending(&mut ini, stated).expect("a file below the cut is readable");

        assert!(applied.whole_file, "version 0 takes the whole-file branch");
        assert!(applied.stamped, "both numbers are stamped");
        assert_eq!(
            ini.get(CONFIG_SECTION, "pin_key"),
            Some("f7".to_string()),
            "settings are left as they stand for `apply_ini` to read"
        );
        assert_eq!(
            read_number(&ini, CURRENT_VERSION_KEY),
            Some(CURRENT_VERSION)
        );
        assert_eq!(read_number(&ini, MIN_READER_KEY), Some(SELF_MIN_READER));
        assert_eq!(
            applied.says_itself().as_deref(),
            Some(
                "config.ini is older than any shape this build reads: its settings are read with \
                 the current parser and the file is stamped to the current shape"
            )
        );
    }
}
