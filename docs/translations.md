# Translating the UI

The app's words live in JSON files, not inside the program. A language can be added or changed by editing one of those files, either in the repository (baked into the build) or in the language folder beside `config.ini` (read at start, no rebuild).

## Where the files live

| Place | What it is |
| --- | --- |
| `lang/<locale>.json` in this repository | The languages baked into the binary. `en-US.json` is the template and the master: every key the code uses is there. |
| `%APPDATA%\rust-hover-preview\lang\<locale>.json` | The file the app seeds for each language you switch to, for you to edit, or a language no release ships. In a portable run the folder is `rust-hover-preview\lang` beside the executable. |

The folder is created empty on first start.

**The file for a language is written the first time you switch to it** — from the tray under **System → Language**, from a `language = <locale>` line in `config.ini` read at start, or by pressing **Open Language Folder**. The app leaves `<locale>.json` in the folder for that language and for no other: `ja-JP.json` when you go to Japanese, then `zh-CN.json` when you go to Chinese — the file seeded earlier stays where it is, and nothing is created for languages you have not used. The seeded file holds **only this build's own translation for that language** — the keys its built-in file carries, those words, and its `_name` — and never English lines: a key the file leaves out is answered by the built-in translation of that language, then by the built-in English file, so switching shows nothing different the moment the file appears. A language this build carries no translation for is seeded with `_name` alone (its code, to replace with the language's own name). To have the keys the file lacks spelled out in it, press **Add Missing Keys to File (N)** in the tray; it appends them (the built-in translation where this build has one, English otherwise) without replacing what you wrote. **A file already in the folder is never written over** — not by a switch back to that language, and not when it is one the app cannot read — so whatever you wrote is yours; **Use Built-in Translation** sets the app's copy aside (`<locale>.json.bak`) when you want the installed translation again, and the next switch to that language seeds a fresh file.

Files beginning with `_` are the app's own and are never listed as languages (an earlier build left a `_template.json` behind; it is ignored). A language file's name is its locale code in BCP 47's shape: two or three letters, then alphanumeric subtags of two to eight characters joined by hyphens (`ja-JP`, `en-US`, `zh-Hans-CN`). A `language` code with no file yet — one no release carries, such as `eo-EO` — seeds `<code>.json` with `_name` alone as a new language of the folder; it is listed and answers in English until translated.

## Choosing a language

**System → Language** lists Windows' own language (**System Default**) and every language the build carries or the folder holds, named in its own script from its `_name` with its code beside it. `language = system` (the default) follows Windows' UI language where a file is that language or the same primary language — Traditional Chinese system locales resolving to Traditional Chinese — and English otherwise. A code that names no file reads as English while `config.ini` keeps what was written — and seeds its `<locale>.json` in the folder (see above).

The folder is read once, at the start of the run: an edit to a file in it takes effect the next time the app starts. Picking a language in the tray applies at once, out of the languages the run already has, and seeds the chosen language's file if the folder has none for it yet.

A fresh installation's `language = system` seeds nothing: the default is not a language the user chose, and the built-in translation of the machine's language answers straight out of the binary.

## How a missing word is answered

Each key is looked up through these layers and the first that has text wins:

1. your file in the language folder, for the language in force — per key, so a word you wrote beats the built-in one and everything else comes from below;
2. the baked file of that language in this build;
3. the baked English file;
4. the key itself, which is never blank and names what was missed.

That is what makes an old file safe across releases: a file drafted from an older version lacks the keys a later release added, and those keys are answered by the release's own baked translation of that language — English only where the baked file does not have them either. The app never rewrites your file on a read. Two rows in the tray write to it, and only when you press them:

- **Add Missing Keys to File (N)** — shown when the language in force has a folder file that lacks keys. It appends what the file does not have — the built-in translation where this build has one, English otherwise — and never replaces a value the file holds. A file that is not JSON at all is refused with the reason rather than written over.
- **Use Built-in Translation** — renames your file to `<locale>.json.bak` beside itself, so the built-in translation answers again for every key. Rename it back to take your file back.

A file that will not parse, or holds a value that is not text, answers for nothing: its keys fall through to the baked file of the same language (English where that stops), and its row in the **Language** submenu says **file could not be read**. A blank string counts as missing.

## The file

A flat JSON object of keys to text, UTF-8 (a byte-order mark is tolerated, and so is the UTF-16 Notepad writes):

```json
{
  "_name": "日本語",
  "tray.language": "言語",
  "tray.system": "システム (v{version})"
}
```

- **`_name`** — what the language is called in its own script, listed beside its code. Keys beginning with `_` are metadata and are not looked up as words.
- **Keys** are dotted paths by surface: `tray.` (the tray menu), `kind.` (the preview-kind names), `dialog.`, `pin.` (caption buttons, the pin's own menus and its cards), `card.`, `settings.` (the Custom Preview editor), `tip.` (the editor's tooltips). **Never rename or reuse a key**: a key's spelling is its identity across releases, and a wording change is a change to the value only. Changing a key's name is how a translation is lost. A key whose string is gone from the app is dropped from the English file and is simply ignored in yours.
- **`{name}` placeholders** are filled by the app: `{version}`, `{label}`, `{count}`, `{name}`, `{key}`, `{code}`, `{percent}`, `{reason}` and so on. A translation must carry the same placeholders as the English line — the words around them can be in any order, which is the point of them. `tests/language_files.rs` holds every baked file to that, and to carrying only keys the English file has.
- **A partial translation is fine.** Leave a key out and this build's baked translation of that language answers, then English; nothing breaks and nothing has to be translated to ship a file. The **Add Missing Keys to File** row lists what a file lacks, and a complete file is what a release's baked translation should be.
- **`(Default)` marks** are built from a template (`{label} (Default)`), like every other composed label: `Enable Preview ({key})`, `Toggle Key ({key})`, `Pin Mode Only ({keys})`, `System (v{version})`, `Update Available (v{version})`, the metadata families and the preview-kind names.

## Adding a language to the repository

1. Copy `lang/en-US.json` to `lang/<locale>.json` and set `_name` to the language's own name (`Français`, `Deutsch`, `한국어`).
2. Translate the values. Keep the keys and the placeholders exactly as they are; leave out what you have not translated yet.
3. Build and test: `cargo test --test language_files` checks that the file parses, carries `_name`, only keys the English file has, and the same placeholders as English; `cargo build` bakes it in — a file that is not JSON, or holds a value that is not text, fails the build with the file named.
4. To try it without building: drop the file into the language folder and pick it under **System → Language** after a restart (or start with `language = <locale>` in `config.ini`).
5. Open a pull request with the file and, for a new language, a line in `README.md`'s language list if the README keeps one.

`en-US.json` is the template the build checks every other file against — there is no second template file to drift from it. Keys are append-only: the English file's key set is what `tr!` checks at compile time, and a key added to the code must be added to `en-US.json` carrying the English text in the same change.

## What is deliberately not translated

- **Program, engine and format names** (mpv, FFmpeg, LibreOffice, ONLYOFFICE, WordCraft, GridCraft, DeckCraft, ImageMagick, calibre, PeaZip, f3d, EXIF/IPTC/XMP/C2PA/MakerNotes) and key names (`Space`, `Mouse3`, `Ctrl`), file paths in the Custom Preview editor's sample rows, and the metadata field names a file's details card prints from its own header.
- **The `winget` helper script's console text**: it is a batch file written to `%TEMP%` and read in a console window, and a translated line holding `&`, `|` or `>` would change what the script does.
- **Plural inflection**: templates avoid `N items` plural forms (they are worded to read with any number), so a translation needing one has to phrase around it.
- **Right-to-left layout**: Arabic ships as a translation, but the GDI text path this app draws its chrome with does not mirror the layout for right-to-left reading (rows stay laid out left to right, with each label's own text shaped right to left where the font and GDI link it). Hebrew is not shipped. Full RTL mirroring needs work in the drawing first.

## Limits worth knowing

- `language = system` maps Windows' UI language (`GetUserDefaultUILanguage`) to a locale code, matching exactly first and by primary language after (`de-AT` on a machine asking for `de-DE`), with Chinese split by script first — Traditional (`hant`/`tw`/`hk`/`mo`) locales take the Traditional file, the rest Simplified.
- A language's script picks the drawing face: Yu Gothic UI for `ja`, Microsoft YaHei UI for `zh`, Malgun Gothic for `ko`, Segoe UI for everything else — where the machine has the face; otherwise Segoe UI with GDI's own font linking. Menus always use Windows' menu font.
- A tip in the Custom Preview editor is composed when it is shown and read again when the language changes under an open window; the pinned preview's caption tooltip and the find bar's follow the next paint. Nothing needs a restart for a language picked in the tray.
