# Translating the UI

The app's text is stored in JSON files, not compiled into the program. You can edit a language in the repository, which is baked into the build, or in the language folder beside `config.ini`, which needs no rebuild.

## Where the files live

| Location | Purpose |
| --- | --- |
| `lang/<locale>.json` in this repository | Built-in language files. `en-US.json` is the master template and contains every key. |
| `%APPDATA%\rust-hover-preview\lang\<locale>.json` | Editable language files used at runtime. In a portable copy, the folder is `rust-hover-preview\lang` beside the executable. |

The runtime folder starts empty.

A language file is created the first time you switch to that language, set `language = <locale>` in `config.ini`, or press **Open Language Folder**. Only the selected language gets a file. For example, switching to Japanese creates `ja-JP.json`; switching to Chinese adds `zh-CN.json` and leaves `ja-JP.json` alone.

The first file contains only this build's built-in translation for that language and its `_name`. It never contains English fallback lines. A language with no built-in translation gets a file with only `_name` (the code, ready for you to replace with the language's own name).

Existing files are never overwritten, including files that cannot be read. **Add Missing Keys to File (N)** adds missing keys, using the built-in translation where available and English otherwise, without replacing anything you wrote. **Use Built-in Translation** renames your file to `<locale>.json.bak` so the built-in copy is used again; switch back or reopen the language to create a fresh file.

Files starting with `_` are internal and never listed as languages. A language file name uses a BCP 47-style locale code: two or three letters, then two- to eight-character alphanumeric subtags joined by hyphens, such as `ja-JP`, `en-US`, or `zh-Hans-CN`. A `language` code with no file and no built-in language, such as `eo-EO`, creates `<code>.json` with `_name` alone. It is listed and falls back to English until translated.

## Choosing a language

**System → Language** lists **System Default** and every built-in or folder language, in its own script with its code.

- `language = system` (default) follows Windows' UI language when an exact or same-primary-language file exists. For Chinese, Traditional system locales use the Traditional file and the rest use Simplified.
- A code with no language file reads as English, but the value stays in `config.ini` and its file is created in the folder.
- The language folder is read once at startup. Edit a file there, then restart the app to see the change.
- Picking a language in the tray applies immediately. A fresh install with `language = system` creates no folder file; the built-in translation handles it.

## How missing text is filled

The app looks up each key in this order and uses the first text it finds:

1. Your file in the language folder, key by key.
2. The built-in file for that language.
3. The built-in English file.
4. The key name itself, so a missing word is never blank.

This keeps older files working after updates. A key you did not translate uses the built-in translation for your language first, then English. The app never rewrites your file while reading it. Two tray rows write to it only when you click them:

- **Add Missing Keys to File (N)** appends missing keys without replacing existing values. Invalid JSON is refused with the reason.
- **Use Built-in Translation** renames your file to `<locale>.json.bak` so the built-in translation answers again. Rename it back to restore your file.

A file that is not valid JSON, or has a value that is not text, is ignored. Its keys fall back to the built-in language file, then English. Its entry in the Language menu says **file could not be read**. A blank string counts as missing.

## The file format

Use a flat JSON object of keys to text, encoded as UTF-8. A byte-order mark is accepted, and so is UTF-16 saved by Notepad.

```json
{
  "_name": "日本語",
  "tray.language": "言語",
  "tray.system": "システム (v{version})"
}
```

- `_name` is the language name in its own script, shown beside its code. Keys starting with `_` are metadata, not UI text.
- Keys are dotted paths grouped by area: `tray.` for the tray menu, `kind.` for preview type names, `dialog.`, `pin.` for caption controls, pin menus and cards, `card.`, `settings.` for the Custom Preview editor, and `tip.` for its tooltips. Never rename or reuse a key: the key is its identity across releases. Only change the value text. Keys removed from the app are dropped from English and ignored in your file.
- Placeholders such as `{version}`, `{label}`, `{count}`, `{name}`, `{key}`, `{code}`, `{percent}`, and `{reason}` are filled by the app. A translation must keep the same placeholders as the English line. Word order can change freely.
- Partial translations are fine. Missing keys fall back as described above. Release language files should be complete.
- Labels such as `{label} (Default)`, `Enable Preview ({key})`, `Toggle Key ({key})`, `Pin Mode Only ({keys})`, `System (v{version})`, `Update Available (v{version})`, metadata family names, and preview type names are built from templates.

## Adding a language to the repository

1. Copy `lang/en-US.json` to `lang/<locale>.json`.
2. Set `_name` to the language's own name, such as `Français`, `Deutsch`, or `한국어`.
3. Translate the values. Keep keys and placeholders unchanged. You may leave out untranslated keys.
4. Run `cargo test --test language_files` to check JSON syntax, `_name`, key names, and placeholders against English. Run `cargo build` to bake the file in. Invalid JSON or non-text values fail the build and name the file.
5. To test without building, put the file in the runtime language folder and pick it under **System → Language** after a restart, or set `language = <locale>` in `config.ini`.
6. Open a pull request with the file. For a new language, add it to the README language list if the README has one.

`en-US.json` is the only template; every other file is checked against it. Keys are append-only. If you add a key in code, add its English text to `en-US.json` in the same change.

## What is not translated

- Program, engine, and format names such as mpv, FFmpeg, LibreOffice, ONLYOFFICE, WordCraft, GridCraft, DeckCraft, ImageMagick, calibre, PeaZip, f3d, EXIF, IPTC, XMP, C2PA, and MakerNotes.
- Key names such as `Space`, `Mouse3`, and `Ctrl`, sample file paths in the Custom Preview editor, and metadata field names printed from file headers.
- The `winget` helper script's console text. It is a batch file in `%TEMP%`; translating characters such as `&`, `|`, or `>` could change what it does.
- Plural forms. Templates avoid `N items` wording so any count reads correctly. Phrase around plural rules if needed.
- Right-to-left layout. Arabic is shipped, but the app does not mirror its layout for right-to-left reading. Hebrew is not shipped. Full RTL mirroring needs changes to the drawing code first.

## Other details

- `language = system` maps Windows' UI language first by exact match, then by primary language (`de-AT` can use `de-DE`). Chinese is selected by script first: Traditional (`hant`, `tw`, `hk`, `mo`) locales use the Traditional file; the rest use Simplified.
- The language script selects a drawing font: Yu Gothic UI for Japanese, Microsoft YaHei UI for Chinese, Malgun Gothic for Korean, and Segoe UI for others where available; otherwise Segoe UI with Windows font linking. Menus always use Windows' menu font.
- A language picked in the tray applies immediately. Custom Preview editor tips update while a window is open; pinned caption tooltips and the find bar update on the next paint.
