use std::env;
use std::process::{Command, Stdio};

fn main() {
    // Avoid Cargo scanning the entire repo tree (can fail on locked temp dirs).
    println!("cargo:rerun-if-changed=build.rs");
    println!("cargo:rerun-if-changed=Cargo.toml");
    println!("cargo:rerun-if-changed=Cargo.lock");
    println!("cargo:rerun-if-changed=src");
    println!("cargo:rerun-if-changed=assets/icon.ico");
    // The language files are part of the binary rather than files it reads at run time (see
    // `bake_languages` below), so a language edited without this line reaching the build script
    // is a build that keeps carrying the old words.
    println!("cargo:rerun-if-changed=lang");

    // No process-killing here: ending a running app belongs to the scripts that build
    // the final binary (`scripts/build-release.ps1`, `build-installers.ps1`). A build
    // script cannot tell `cargo test --release` from `cargo build --release` — both
    // arrive as `PROFILE=release` — so killing here would murder the app on tests too.

    // The commit this build is of, stamped into the executable so that a binary can be told from
    // the one another checkout linked over it at the shared target dir (see
    // `scripts/build-release.ps1`). The stamp is asked for here, where every recompile of this
    // crate passes through, and `cargo:rerun-if-changed=src` above is what brings a build script
    // back for one: the file it is written into is relinked with the crate, so the two can never
    // disagree.
    let commit = the_commit();
    println!("cargo:rustc-env=RHP_COMMIT={commit}");

    bake_languages();

    // The resources belong to the Windows executable this tree links, and Windows is the only
    // host it is built on, so the gate is on the host. Should that stop being true, it has to
    // be asked of the *target* instead (`CARGO_CFG_TARGET_OS`): this gate answers for whoever
    // runs this script, and a build driven from elsewhere would then link no icon, no version
    // block and no manifest — silently, because nothing else about the link fails.
    #[cfg(target_os = "windows")]
    {
        let mut res = winres::WindowsResource::new();
        res.set_icon("assets/icon.ico");
        res.set("ProductName", "Rust Hover Preview");
        res.set("FileDescription", "Rust Hover Preview");
        res.set("LegalCopyright", "Copyright 2026");
        // Read back as `(Get-Item <exe>).VersionInfo.Comments`, which is how the build tells a
        // binary of this checkout from one another checkout left at the same path.
        res.set("Comments", commit.as_str());
        // And the version lie with it. An executable with no manifest is given the compatibility
        // of the oldest Windows there is: `GetVersionExW` answers 6.2 on a machine far past it and
        // the pre-Win8 semantics come with it, and one of those is that a `WS_CHILD` window may
        // not be `WS_EX_LAYERED` — `CreateWindowExW` refuses the pair with error 87, which is what
        // buried a pinned mpv film's chrome (the film's host is that pair; see `pin_film_host`).
        // Declaring the Windows this app supports is the whole of what turns those semantics off,
        // and it is asked for as raw XML rather than through a convenience form, so that nothing
        // rides along with it — no common-controls dependency, no DPI declaration, no requested
        // execution level — because every one of those would change how this app is treated in a
        // way nothing here has measured.
        res.set_manifest(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0">
  <compatibility xmlns="urn:schemas-microsoft-com:compatibility.v1">
    <application>
      <supportedOS Id="{4a2f28c8-2506-4483-a6d7-18b95a9b46ea}"/>
      <supportedOS Id="{1f676c76-80e1-4239-95bb-83d0f6d0da78}"/>
      <supportedOS Id="{8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a}"/>
    </application>
  </compatibility>
</assembly>
"#,
        );

        // A failure here is not a warning to read later. The icon and the version block are what
        // the Shell draws this app by and what its own tray loads at run time (see
        // `shell::app_icon`), so a binary built without them is a binary that wears the system's
        // placeholder — and nothing else about it is wrong, so nothing else says a word.
        if let Err(e) = res.compile() {
            panic!("could not compile the Windows resources: {e}");
        }

        // And what the compiler produced has to be handed to the *binary's* link. Cargo passes a
        // build script's `rustc-link-lib` to the package's library target rather than to the
        // binary that links it, so a `src/lib.rs` appearing beside `main.rs` is enough to drop
        // both the icon and the version block out of the executable with every exit code still
        // zero (`tests/executable_icon` is what asks, and there is no other symptom until a
        // build is run). Named here as the binary's own link argument, the file arrives whatever
        // else the package grows, and winres's own `rustc-link-lib` line stays where it is: the
        // same file, named for the library target.
        let resource_file = std::path::Path::new(&env::var("OUT_DIR").expect("cargo sets OUT_DIR"))
            .join("resource.lib");
        // The file is an archive, and a linker pulls a member out of one only to satisfy a
        // symbol it is missing — a resource object defines no symbols at all, so the member can
        // go untaken and the icon, the version block and the manifest with it, at every exit
        // code still zero. Windows' own linker takes this one as it stands, and
        // `tests/executable_icon` is what proves it on every `cargo test`.
        println!(
            "cargo:rustc-link-arg-bin={}={}",
            env::var("CARGO_PKG_NAME").expect("cargo sets CARGO_PKG_NAME"),
            resource_file.display()
        );
    }
}

/// The language files this build carries, turned into the tables `crate::lang` reads.
///
/// Every `lang/<locale>.json` beside this script is baked into the binary: the folder's contents
/// are the whole of the list, the way a row of `SETTING_GROUPS` is the whole of where a setting
/// appears, so adding a language is dropping a file in rather than remembering a second place that
/// names it. A name beginning with `_` is not a language: the app's own files are never
/// translations of anything.
///
/// The English file is the template every other one is written against: its keys are the list
/// `KEYS` hands the compiler, which is what makes `tr!("…")` a compile error for a key no file
/// carries rather than a blank label at the first hover that reads it.
///
/// A file that will not parse, a value that is not a string, or a missing `_name` fails the build
/// here rather than at the first preview: a baked language is part of the binary, so a baked
/// language the binary cannot read is a build fault rather than a setting somebody got wrong.
/// A file in the user's folder is read by `lang` at run time and is never allowed to fail anything
/// — a broken one simply translates nothing (see `lang::from_folder`).
fn bake_languages() {
    use std::collections::BTreeMap;
    use std::fs;
    use std::path::PathBuf;

    let manifest =
        PathBuf::from(env::var("CARGO_MANIFEST_DIR").expect("cargo sets CARGO_MANIFEST_DIR"));
    let lang_dir = manifest.join("lang");
    let out_dir = PathBuf::from(env::var("OUT_DIR").expect("cargo sets OUT_DIR"));
    let baked_dir = out_dir.join("lang");
    let _ = fs::remove_dir_all(&baked_dir);
    fs::create_dir_all(&baked_dir).expect("a folder for the baked languages");

    let mut files: Vec<(String, PathBuf)> = Vec::new();
    let entries = fs::read_dir(&lang_dir).unwrap_or_else(|e| panic!("could not list `lang`: {e}"));
    for entry in entries {
        let entry = entry.expect("a readable entry in `lang`");
        let path = entry.path();
        let is_json = path
            .extension()
            .and_then(|extension| extension.to_str())
            .is_some_and(|extension| extension.eq_ignore_ascii_case("json"));
        let stem = path
            .file_stem()
            .and_then(|stem| stem.to_str())
            .unwrap_or_default()
            .to_string();
        if !is_json || stem.starts_with('_') {
            continue;
        }
        if !is_locale_code(&stem) {
            panic!(
                "`lang/{}` is not named for a locale: a language file is `<locale>.json` \
                 (for example `ja-JP.json`), and a file the app is not to list as a language \
                 begins with `_`",
                path.file_name()
                    .and_then(|name| name.to_str())
                    .unwrap_or_default()
            );
        }
        files.push((stem, path));
    }
    files.sort_by_key(|file| file.0.to_lowercase());

    let mut english: BTreeMap<String, String> = BTreeMap::new();
    let mut has_english = false;
    let mut baked: Vec<String> = Vec::new();
    let mut baked_names: Vec<(String, String)> = Vec::new();

    for (locale, path) in &files {
        let name = path
            .file_name()
            .and_then(|name| name.to_str())
            .unwrap_or_default()
            .to_string();
        let text = fs::read_to_string(path)
            .unwrap_or_else(|e| panic!("`lang/{name}` could not be read: {e}"));
        let parsed = parse_language(&text, &name);
        let display = parsed.get("_name").cloned().unwrap_or_default();
        if display.trim().is_empty() {
            panic!(
                "`lang/{name}` carries no `_name`: the name is what the language is listed \
                 under, in its own script, beside its code"
            );
        }
        if locale == "en-US" {
            has_english = true;
            english = parsed;
        }
        fs::write(baked_dir.join(format!("{locale}.json")), &text)
            .unwrap_or_else(|e| panic!("`lang/{name}` could not be copied into the build: {e}"));
        baked.push(locale.clone());
        baked_names.push((locale.clone(), display));
    }

    if !has_english {
        panic!("`lang/en-US.json` is missing: it is the template every other language and every `tr!` key is checked against");
    }

    let mut keys: Vec<&String> = english.keys().filter(|key| !key.starts_with('_')).collect();
    keys.sort();
    if keys.is_empty() {
        panic!("`lang/en-US.json` carries no string to translate");
    }

    let mut generated = String::new();
    generated.push_str(
        "// Generated by build.rs from `lang/*.json`. Do not edit: edit the file in `lang/`.\n",
    );
    generated.push_str("static BAKED: &[(&str, &str)] = &[\n");
    for locale in &baked {
        generated.push_str(&format!(
            "    ({locale:?}, include_str!(concat!(env!(\"OUT_DIR\"), \"/lang/{locale}.json\"))),\n"
        ));
    }
    generated.push_str("];\n");
    generated.push_str("static BAKED_NAMES: &[(&str, &str)] = &[\n");
    for (locale, name) in &baked_names {
        generated.push_str(&format!("    ({locale:?}, {name:?}),\n"));
    }
    generated.push_str("];\n");
    generated.push_str("const KEYS: &[&str] = &[\n");
    for key in &keys {
        generated.push_str(&format!("    {key:?},\n"));
    }
    generated.push_str("];\n");
    fs::write(out_dir.join("lang_baked.rs"), generated)
        .expect("the generated language table is written");
}

/// One baked language file, read as `key -> text`. Every value is a string: a language file holds
/// words and nothing else, and a number or a nested object is a file that would read as no
/// translation at all rather than as one word the app could use.
fn parse_language(text: &str, file: &str) -> std::collections::BTreeMap<String, String> {
    use std::collections::BTreeMap;

    let value: serde_json::Value =
        serde_json::from_str(text).unwrap_or_else(|e| panic!("`lang/{file}` is not JSON: {e}"));
    let object = value.as_object().unwrap_or_else(|| {
        panic!("`lang/{file}` holds a JSON object at the top level, not another kind of value")
    });

    let mut map = BTreeMap::new();
    for (key, value) in object {
        let string = value.as_str().unwrap_or_else(|| {
            panic!(
                "`lang/{file}`: `{key}` is not a string — every entry of a language file is text"
            )
        });
        map.insert(key.clone(), string.to_string());
    }
    map
}

/// Whether a file stem is a locale code rather than a name: two or three letters, then zero or
/// more alphanumeric subtags of two to eight characters, each joined by a hyphen — `ja-JP`,
/// `en-US`, `zh-Hans-CN`. It is the shape BCP 47's language tags take, which is the shape Windows
/// names a UI language in and the shape `language` in `config.ini` is written in.
fn is_locale_code(code: &str) -> bool {
    let mut parts = code.split('-');
    let Some(first) = parts.next() else {
        return false;
    };
    if !(2..=3).contains(&first.len()) || !first.bytes().all(|b| b.is_ascii_alphabetic()) {
        return false;
    }
    parts.all(|part| {
        (2..=8).contains(&part.len()) && part.bytes().all(|b| b.is_ascii_alphanumeric())
    })
}

/// The commit this build is of, or `"unknown"` where git cannot say: a source tarball has no git
/// and still has to build, and a stamp nobody can read has to compare unequal to every HEAD.
fn the_commit() -> String {
    let commit = Command::new("git")
        .args(["rev-parse", "--short", "HEAD"])
        .current_dir(env::var("CARGO_MANIFEST_DIR").expect("cargo sets CARGO_MANIFEST_DIR"))
        .stderr(Stdio::null())
        .output()
        .ok()
        .filter(|out| out.status.success())
        .map(|out| String::from_utf8_lossy(&out.stdout).trim().to_owned())
        .unwrap_or_default();

    if commit.is_empty() {
        "unknown".to_owned()
    } else {
        commit
    }
}
