use std::env;
use std::process::{Command, Stdio};

fn main() {
    // INVARIANT: this explicit rerun-if-changed list stops Cargo walking the whole package tree
    // (can fail on locked temp dirs); each listed path changing re-runs this build script.
    println!("cargo:rerun-if-changed=build.rs");
    println!("cargo:rerun-if-changed=Cargo.toml");
    println!("cargo:rerun-if-changed=Cargo.lock");
    println!("cargo:rerun-if-changed=src");
    println!("cargo:rerun-if-changed=assets/icon.ico");
    // Baked languages are compiled into the binary (`bake_languages` below); without this line a
    // changed `lang/*.json` would not re-run this script and the binary would keep the old words.
    println!("cargo:rerun-if-changed=lang");

    // WHY no taskkill here: a build script cannot distinguish `cargo test --release` from
    // `cargo build --release` (both set `PROFILE=release`), so killing the running app would kill
    // it under tests too. Killing belongs to the final-build scripts (`scripts/build-release.ps1`,
    // `build-installers.ps1`).

    // Commit stamp for the executable's version block (`Comments`), read back by
    // `scripts/build-release.ps1::Get-Stamp` to tell this checkout's binary from another checkout's
    // at the shared target dir. `cargo:rerun-if-changed=src` (and `build.rs`) above brings this
    // script back after source edits (`scripts/build-release.ps1` also touches `src/main.rs` and
    // `build.rs`), the rebuilt resource is relinked into the binary, and `cargo:rustc-env` makes
    // Cargo treat a changed commit value as a reason to recompile the crate. GOTCHA: no Rust code
    // currently reads `RHP_COMMIT`; the live stamp is the `Comments` version field below.
    let commit = the_commit();
    println!("cargo:rustc-env=RHP_COMMIT={commit}");

    bake_languages();

    // GOTCHA: `cfg(target_os)` here tests the HOST running this script while the resources belong
    // to the Windows TARGET. If cross-compiling ever matters, gate on `CARGO_CFG_TARGET_OS`
    // instead: a non-Windows host would otherwise silently link no icon, version block or manifest
    // (nothing else about the link fails).
    #[cfg(target_os = "windows")]
    {
        let mut res = winres::WindowsResource::new();
        res.set_icon("assets/icon.ico");
        res.set("ProductName", "Rust Hover Preview");
        res.set("FileDescription", "Rust Hover Preview");
        res.set("LegalCopyright", "Copyright 2026");
        // Read back as `(Get-Item <exe>).VersionInfo.Comments` by `scripts/build-release.ps1` to
        // spot a binary another checkout linked over at the shared target dir.
        res.set("Comments", commit.as_str());
        // GOTCHA: an executable with no manifest gets the oldest Windows' compatibility —
        // `GetVersionExW` reports 6.2 on a modern machine and pre-Win8 semantics apply, one of which
        // refuses a `WS_CHILD` window made `WS_EX_LAYERED` (`CreateWindowExW` fails with error 87).
        // The pin's chrome strips rely on layered children
        // (`src/ui/preview_window/pin_chrome_strips.rs::take_the_strips_up`). Declaring the
        // supported Windows turns those semantics off.
        // WHY raw XML: a convenience form would add common-controls, DPI or
        // requestedExecutionLevel declarations; each changes how the app is treated and none is
        // measured here. GUIDs: Windows 8, 8.1, 10/11.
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

        // WHY panic: the Shell draws this app by the icon/version block and the tray loads the
        // icon at runtime (`src/app/app_icon.rs::app_icon`); without them the app wears the system
        // placeholder, yet nothing else fails, so nothing else would report it.
        if let Err(e) = res.compile() {
            panic!("could not compile the Windows resources: {e}");
        }

        // WHY `rustc-link-arg-bin`: Cargo passes a build script's `rustc-link-lib` (winres emits
        // `static=resource`) to the package's library target rather than to the binary that links
        // it, so a `src/lib.rs` appearing beside `src/main.rs` can silently drop the icon, version
        // block and manifest from the exe while every exit code stays zero
        // (`tests/executable_icon.rs` is the check). Naming the archive as the binary's own link
        // argument keeps it attached whatever else the package grows; winres's own `rustc-link-lib`
        // line stays as the library-target copy of the same file.
        let resource_file = std::path::Path::new(&env::var("OUT_DIR").expect("cargo sets OUT_DIR"))
            .join("resource.lib");
        // GOTCHA: `resource.lib` is an archive, and a linker pulls a member out only to satisfy a
        // missing symbol; a resource object defines no symbols, so the member can go untaken (exit
        // code still zero). Windows' linker accepts this archive as a direct link argument;
        // `tests/executable_icon.rs` asserts the resources arrive on every `cargo test`.
        println!(
            "cargo:rustc-link-arg-bin={}={}",
            env::var("CARGO_PKG_NAME").expect("cargo sets CARGO_PKG_NAME"),
            resource_file.display()
        );
    }
}

/// Bake `lang/*.json` into the generated `OUT_DIR/lang_baked.rs` (`BAKED`, `BAKED_NAMES`, `KEYS`)
/// and copy each file to `OUT_DIR/lang/<locale>.json` for `src/lang/mod.rs` to `include_str!`.
///
/// CONTRACT: every `lang/*.json` whose stem does not start with `_` is baked; the folder's contents
/// are the sole language registry, so adding a language is dropping in a file (mirrors
/// `SETTING_GROUPS` in `src/config/config/settings_io.rs` being the sole config key list). A non-`_` `.json`
/// stem must pass `is_locale_code` or the build panics; non-JSON entries (for example
/// `lang/README.md`) are ignored. `lang/en-US.json` is required: its non-`_` keys become `KEYS`,
/// the compile-time whitelist behind `tr!`/`trf!` (via `crate::lang::checked`), and every baked
/// file's `_name` goes into `BAKED_NAMES` so the language menu lists names without parsing tables.
///
/// GOTCHA: a baked file that will not parse, has a non-object top level or non-string value, or
/// lacks a non-blank `_name` panics here — a baked language is part of the binary, so this is a
/// build fault. User folder files are read at runtime instead and never fail anything: a broken
/// one answers for nothing and the chain falls through (`src/lang/mod.rs::read_user_file`,
/// `parse_lenient`).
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

/// Parse one baked language file strictly as `key -> text` (`_`-prefixed keys included).
/// CONTRACT: top-level JSON object; every value must be a JSON string or the build panics.
/// Lenient runtime counterpart for user files: `src/lang/mod.rs::parse_lenient`.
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

/// Whether a file stem is a locale code: 2–3 ASCII letters, then zero or more hyphen-separated
/// 2–8 character ASCII alphanumeric subtags (`ja-JP`, `en-US`, `zh-Hans-CN`). Matches the shape
/// Windows uses for UI locale names and `config.ini` writes for `language`.
/// INVARIANT: must stay identical to `src/lang/mod.rs::is_locale_code` (folder file stems).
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

/// `git rev-parse --short HEAD` in `CARGO_MANIFEST_DIR`, or `"unknown"` when git fails or answers
/// empty (a source tarball without git still builds). `scripts/build-release.ps1::Get-Commit`
/// computes the same string for comparison.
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
