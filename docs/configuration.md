# Configuration

The app stores its settings in:

```text
%APPDATA%\rust-hover-preview\config.ini
```

A portable copy is the release zip unpacked with a `.portable` marker beside the executable. It keeps its files in `rust-hover-preview\` beside the executable instead. That includes `config.ini`, `theme`, `engines`, `webview`, `libreoffice`, `lang`, and `.env.local`. The app writes nothing outside its own folder and `%TEMP%`, except the Windows startup entry.

A `.env.local` beside the executable is read too, before the one in `%APPDATA%`. Process environment variables take priority over both.

The file is watched. Most edits apply without a restart. If a value cannot be read, the app uses a safe value in memory but leaves your edit alone until the next start. Saves replace the file safely, so an interrupted save keeps the old file.

Most settings live in the `[settings]` section. File extension lists live in their own sections, such as `[image]`, `[video]`, `[audio]`, `[text]`, `[archive]`, and `[office]`. Custom preview presets use `[custom:<name>]`.

A short example:

```ini
[settings]
theme=light
language=system
preview_mode=both
video_volume=0
audio_volume=10
hover_delay_ms=0
```

## Look and text

- `theme`: `light`, `dark`, or `custom:<name>`. Custom themes live in the `theme` folder.
- `language`: `system` (default) or a locale code such as `ja-JP`. `system` follows Windows' UI language. An unknown code reads as English, but the value stays. Language files are read at start; a language picked in the tray applies at once.
- `markdown_mode`: show Markdown as `rendered` or `source`.
- `text_font_scale`: text size from `1` to `1000` percent. Default `125`. Archive lists follow it too. It is a share of screen height: `100` is based on a 1080-pixel-tall screen. The same percentage takes the same share of the screen on different resolutions and display scaling.
- `render_html`: `false` by default. When `true`, `.htm` and `.html` files run as web pages in the browser engine, using **Document Scaling**. The page can receive the pointer and keyboard. Without WebView2, HTML stays a text preview.
- `text_show_extensionless`: whether files with no extension (`README`, `notes`, a bare script) preview as text. Default `false`. The `[text] names` list (`LICENSE`, `Makefile`, `.gitignore`, and similar) is always read. Folders never preview as text.
- `text_dont_preview_secrets`: refuse secret and credential files instead of showing their text. Default `true`. This blocks `.env` variants, private keys and credential files such as `id_rsa`, `id_ed25519`, and `credentials`, key and certificate files, password databases, VPN files, and files under `~/.ssh`, `~/.aws`, `~/.gcp`, `~/.kube`, `~/.docker`, or coding-agent credential folders. Public keys (`*.pub`) and templates such as `.env.example`, `.sample`, `.template`, `.tpl`, and `.defaults` are still previewed.

## Where previews appear

- **Desktop icons**: no extra setting. With previews enabled, desktop icons preview and pin like files in a folder, but only while **View → Show desktop icons** is on.
- `browse_dialog_preview_enabled`: preview in standard Windows Open and Save dialogs. Default `true`.
- `everything_previews`: preview in voidtools Everything's result window, by mouse or keyboard. Default `true`. Rows that show no folder path cannot be resolved.
- `q_dir_previews`: preview in Q-Dir's panes. Default `true`. Each pane uses its own list and address bar, and the keyboard follows the focused pane.
- `rustyfiles_previews`: preview in rustyfiles, by mouse or keyboard. Default `true`. A split view resolves the active pane.
- `arke_previews`: preview in Arke. Default `true`. It uses UI Automation, with Arke's integration API as a fallback when breadcrumbs cannot be resolved. A search pane answers for the selected item under the pointer.
- `gpui_app_previews`: preview in other GPUI apps, such as the Zed editor, through UI Automation. Default `false`, because the window class is shared by all GPUI windows. Windows that expose no file path do nothing.

Each of the five integration switches above is also in **Preview Settings → General**.

## Preview types and extension lists

Each preview type has an on/off switch:

`image_preview_enabled`, `video_preview_enabled`, `audio_preview_enabled`, `text_preview_enabled`, `archive_preview_enabled`, `design_preview_enabled`, `document_preview_enabled`, `ebook_preview_enabled`, `font_preview_enabled`, `vector_preview_enabled`.

Turning a type off does not change its extension list.

File extension lists use `extensions=` in sections named for the preview kind: `[image]`, `[video]`, `[ffmpeg]`, `[audio]`, `[text]` (plus `names=` for extensionless text files), `[archive]`, `[office]`, `[font]`, `[design]`, `[vector]`, `[ebook]`, `[libre]`, `[magick]`, `[peazip]`, and `[calibre]`.

- Write extensions without dots.
- A dotted entry such as `tar.gz` matches the end of the file name.
- If two kinds claim the same extension, the earlier kind wins. The order is image, video, FFmpeg, audio, text, archive, Office, font, design, vector, e-book, Libre, Magick, PeaZip, Calibre.
- A text name is still refused while `text_dont_preview_secrets` is on.
- A deleted `extensions=` line or section returns with the built-in list. An empty `extensions=` line stays empty.
- Audio uses Windows' media engine first and an installed FFmpeg second. There is no engine setting for audio.

### Excluded extensions

`excluded_extensions` is a comma-separated list of extensions that must never preview. Default empty. It has no tray row; edit it by hand.

It overrides every type's extension list, every custom preview preset, and file content. An excluded file is rejected before it is opened or probed. Entries are case-insensitive, may have a leading dot, and may contain a dot to match the end of a file name (`tar.gz`). Invalid entries and duplicates are removed. The alias `exclude_extensions` is accepted and rewritten as `excluded_extensions`. **Reset to Recommended Settings** keeps this list.

## Custom previews

`custom_preview_enabled`: default `true`. When off, all presets stay saved but none are used. A preset never claims an extension listed in `excluded_extensions`.

`custom_preset_order`: the order of presets from top to bottom. When two presets claim the same extension, the higher one wins. Presets missing from this list come after the listed ones.

Each preset is a `[custom:<name>]` section:

```ini
[custom:Paint]
name=Paint
enabled=true
exe=C:\Windows\System32\mspaint.exe
arguments=
path_method=plain
extensions=jpg, png
window_mode=normal
capture_technique=in_process_hook
child_scope=disabled
broker_fallback=false
sibling_windows=cloak_and_hide
picture_window=newest_comparable
promotion_technique=direct_promotion
placement=tray
scaling=tray
volume_enabled=false
volume=100
```

- `name`: the preset name shown in the editor and menu.
- `enabled`: whether this preset is used.
- `exe`: the program to run. Quoted paths and paths copied with **Copy as path** are accepted.
- `arguments`: the command line placed before the file. Spaces split arguments. Double quotes group text; `\\` before a quote escapes it. Single quotes also group text. Three placeholders are replaced with the file:
  - `{file}` uses the `path_method` format.
  - `{path}` uses the plain Windows path.
  - `{url}` uses a `file://` URL.
  Each placeholder may appear anywhere, including inside a value like `--input={file}`, and more than once. If none appears, the file path is appended at the end. A field pasted as one wrapped run of flags is unwrapped when the first word in the quotes is a flag, but a quoted path is left as one argument.
- `path_method`: how the file path is passed:
  - `plain` (default): `E:\Videos\a b.mkv`.
  - `file_url`: `file:///E:/Videos/a%20b.mkv`; shares use `file://server/share/a.mkv`.
  - `forward_slashes`: `E:/Videos/a b.mkv`, with nothing escaped.
  - `short_path`: the volume's 8.3 name, or the plain path when 8.3 names are unavailable.
  - `file_url_literal`: a `file://` URL with `%20` left as a space.
- `extensions`: the file extensions this preset claims, without dots.
- `window_mode`: `normal` keeps the program's own frame; `borderless` strips the frame and keeps only the client area.
- `capture_technique`: how the program's window is hidden while previewing:
  - `in_process_hook` (default) needs `custom_preview_hook.dll` beside the executable, or in `%LOCALAPPDATA%\rust-hover-preview` for a single executable. Without the DLL it falls back to `invisible_layered`.
  - `invisible_layered`, `behind_host`, `off_screen`, `direct_window`, or `offscreen_staged`.
- `child_scope`: how far to follow the program's child windows and processes:
  - `disabled` (default): only the launched process.
  - `children`: one level.
  - `children_and_grandchildren`: as deep as the process tree goes.
- `broker_fallback`: `false` (default) or `true`. When `true`, a process launched by an activator or installer stub can be adopted by matching the preset's program name or install folder.
- `sibling_windows`: what happens to the program's other windows:
  - `disabled`: do nothing.
  - `cloak`: cloak candidate windows while choosing the picture.
  - `cloak_and_hide` (default): hide the others once one is chosen; a modal dialog is closed.
- `picture_window`: which window is treated as the preview picture:
  - `newest_comparable` (default): the last comparable window the program creates, within 60 percent of the largest window's size. A hidden window waits for 350 ms of quiet before it is taken. This avoids helper windows that appear before the real picture.
  - `largest`: always the largest candidate window.
- `promotion_technique`: what the pin key does:
  - `direct_promotion` (default): keep the live preview window and raise it.
  - `open_as_new_process`: launch a new process for the file.
- `placement`: how the program's window is kept in the preview box:
  - `tray`: place it once and trust it.
  - `tray_forced`: move it back when it drifts, and shift the box away from the pointer.
  - `tray_hook`: block resize, move, maximize, and minimize from inside the program and re-snap the window. Needs the hook DLL; without it, acts as `tray_forced`.
  A preset with no `placement` key uses `tray_hook` when the DLL is present and `tray` otherwise. A written value is never changed automatically.
- `scaling`: `tray` (default) follows the file kind's scaling setting. Other values are `fit`, `screen 100`, `screen 75`, `screen 50`, or a percentage such as `200`.
- `volume_enabled` and `volume`: whether the app sets the program's Windows mixer volume, and the level. Off by default, so the program keeps its own volume.

## Video and audio

- `video_loop` / `audio_loop`: whether a hovered video or sound repeats at the end. Both default `true`.
- `video_volume` / `audio_volume`: starting volume in percent. Video defaults to `0`; audio defaults to `10`.
- `remember_video_volume` / `remember_audio_volume`: remember the level you set. Both default `true`.
- `normalize_video_volume` / `normalize_volume`: normalize loudness to `-14 LUFS`. Both default `false`. Needs FFmpeg.
- `pin_mode_video_end_of_file` / `pin_mode_audio_end_of_file`: what a pinned video or sound does at the end: `loop` (default), `pause`, or `continue` to the next file in the walk.
- `pin_mode_video_shuffle` / `pin_mode_audio_shuffle` / `pin_mode_image_shuffle`: whether a forward step in a pinned walk picks a random file of the same kind. Default `false`. A step back returns to the previous file.
- `pin_mode_audio_camera_follows`: whether a pinned sound's playlist scrolls to the new file after a step or next-file action. Default `true`.
- `pin_mode_audio_playlist_always_open`: whether a pinned sound opens with its playlist band open. Default `false`. It opens at the height you last used.
- `pin_mode_audio_seek`: where a pinned sound starts: `start` (default), `remember`, `middle`, or `random`.
- `audio_seek`: where a hovered sound starts: `remember` (default), `start`, `middle`, or `random`. Remembered positions are stored under `%TEMP%\rust-hover-preview\audio` and survive restarts. Nothing is remembered in the other modes. Videos always start from the beginning.
- `beat_hz`: the bass band for the beat mark beside a sound's name: `off`, or a top frequency from `20` to `16000` Hz. Default `250`. Config only.
- `audio_mark_offset_y`: move the beat mark up or down in pixels, from `-100` to `100`. Default `0`. The aliases `audio_mark_vertical_offset`, `audio_mark_y_offset`, and `audio_mark_vertical_alignment` are accepted.
- For video engines, the `[video]` list asks the Windows media engine, while `[ffmpeg]` belongs to FFmpeg alone. See **Engine settings** below.

## Memory and disk cache

These are memory or disk limits. `0` disables keeping data between hovers, but the current preview still works unless stated otherwise.

- `image_cache_mb`: memory for decoded image frames, shared with pinned windows. Default `128`, max `16384`.
- `document_cache_mb`: disk cache for rendered document pages. Default `256`, max `131072`. Stored under `%TEMP%\rust-hover-preview\document`; the least recently read page is removed first.
- `image_disk_cache_mb`: disk cache for images developed by ImageMagick. Default `512`, max `131072`. Stored under `%TEMP%\rust-hover-preview\image`; survives restarts. The least recently read image is removed first.
- `general_disk_cache_mb`: disk cache for extracted subtitle tracks and cached sound information. Default `128`, max `131072`. Stored under `%TEMP%\rust-hover-preview\general`. At `0`, no subtitles are extracted and each sound is read again.
- `decode_budget_gb`: maximum memory one hover may use. Default `1`, range `0.25` to `64`. A file over the limit shows no preview.
- `respect_away_timer`: default `true`. When the away timer fires, memory caches are released too. Previews still on screen keep their data until closed. When off, the away timer only releases engines.

## Performance

- `tick_ms`: how often the app checks Explorer while a folder window is focused. Default `15`. Other tray options are `31`, `47`, `63`, and `78` ms. Lower reacts faster; higher uses less CPU.
- `video_hw_accel`: hardware decoding for mpv. Default `true`. It applies only to mpv. FFmpeg playback and the bubble's frame reader decode in software. Without mpv, the value is read as off.

## HDR and metadata

- `hdr_tone_map`: tone mapping for HDR and EXR images: `reinhard` (default), `aces`, `srgb`, or `off`. PNG and JPEG are not affected.
- `hdr_exposure`: exposure in stops, from `-10` to `10`. Default `0`.

Metadata switches control what is read, shown on a pin's **Details...** card, and applied to a picture:

- `metadata_exif`: default `true`.
- `metadata_iptc`, `metadata_xmp`, `metadata_c2pa`, `metadata_icc`, `metadata_maker_notes`: default `false`.

Only two metadata actions change pixels: EXIF orientation (or XMP orientation when EXIF is off) rotates the picture, and an embedded ICC profile is converted to sRGB. Exposure compensation and XMP develop settings are never applied. Switching EXIF, XMP, or ICC clears the relevant cached image. C2PA information is shown but never reported as verified.

## Loading, engines, and pinned documents

### Spinner and document engines

- `spinner_delay_ms`: delay before showing the loading spinner. Default `250`; `0` shows it at once. One delay covers all preview types and pinned file swaps. A pinned window shows its spinner over the current file. A hover that fails after waiting shows a cross for three seconds.
- `office_engine`: which engine renders Office files:
  - `microsoft_office` (default): uses the installed Office app and falls back to LibreOffice when needed.
  - `libreoffice`: always uses LibreOffice.
  - `onlyoffice`: uses ONLYOFFICE Document Builder.
  - `artcraft`: uses WordCraft for text documents, GridCraft for workbooks, and DeckCraft for presentations.
  - `gridcraft` / `deckcraft`: use that one ArtCraft program only. An old `wordcraft` value is read as `artcraft`.
  A missing engine choice is reset to the first installed engine at startup and on every config read. The order is Microsoft Office, LibreOffice, then the converters. Hovers ask LibreOffice and ArtCraft for the first page only, except that LibreOffice converts a file outside the Office families condensing covers whole for the hover when a pin of it would start in Full Mode; a pinned Full Mode otherwise converts the whole file separately. ONLYOFFICE always converts the whole file. Microsoft Office exports the first page for a hover and the whole document for a pinned Full Mode (Excel only where a printer is installed).
- `office_fallback`: what to try when the chosen engine cannot read a document: `best` (default), `microsoft_office`, `libreoffice`, `onlyoffice`, or `artcraft`. `best` tries Microsoft Office, LibreOffice, ONLYOFFICE, WordCraft, GridCraft, and DeckCraft in that order and takes the first installed engine that can read the file. A named engine is used alone. Missing named engines reset to `best`. This is a format-level fallback, not a retry after a failed render.

### Video engine

- `video_engine`: `best` (default), `mpv`, `ffmpeg`, `native`, or `hybrid`.
  - `best`: uses mpv when installed. Otherwise, with FFmpeg installed, uses `hybrid`: Windows media engine for videos at or under 3.2 megapixels, FFmpeg for larger or unmeasured videos. Without either, uses `native`.
  - `mpv`: mpv only.
  - `native`: Windows media engine only.
  - `ffmpeg`: FFmpeg's `ffplay` only.
  - `hybrid`: the 3.2-megapixel rule stated plainly.
  A missing engine choice resets to `best` at startup and config read. The value is read when a preview starts, so a playing video keeps its player until the next hover or pinned file.
- `video_engine_fallback`: default `true`. A chosen engine that cannot play a file may try the others: mpv can try both, and native and FFmpeg can try each other. `false` makes the chosen engine stand alone. It applies only when `video_engine` names an engine; `best` uses its own order.
- `mpv_path`: path to `mpv.exe`. Empty (default) uses the first copy found beside the app, on `PATH`, in `MPV Player` under Program Files, or in SVP's `mpv64`. Choosing a path in the tray also selects `mpv`.
- `ffmpeg_path`: path to the FFmpeg installation: its folder, or any of its `ffmpeg.exe`, `ffplay.exe`, or `ffprobe.exe` programs. Empty (default) uses the first copy found beside the app, on `PATH`, or in `winget`'s `Gyan.FFmpeg` package folders. In the tray, choosing a program requires `ffmpeg.exe`, `ffplay.exe`, and `ffprobe.exe` all in its folder and stores that folder's `ffplay.exe`; a configured folder missing one program falls back to a detected install for it. Choosing one also selects `ffmpeg`.

### Engine paths and idle times

- `libreoffice_path`, `onlyoffice_path`, `wordcraft_path`, `gridcraft_path`, `deckcraft_path`: custom paths for their main program. Empty uses the first detected installation: Program Files or a portable copy beside `config.ini` for LibreOffice; `%LOCALAPPDATA%\Programs`, Program Files, a portable folder, then `PATH` for the converters. A path that no longer exists falls back to what is installed. Selecting an ArtCraft member path only changes that member; choose **ArtCraft → Enabled** to make the trio active.
- `video_engine_idle`, `office_engine_idle`, `webview_idle`, `webview_pdf_idle`: how long an engine stays open after its last file:
  - `away` (default): keep it while you work with the app, then release it after `afk_timer_seconds` of no activity or the same time idle.
  - A number of seconds: keep it that long after its last use.
  - `indefinitely`: keep it until the app exits.
  - `0`: close it at once.
  `office_engine_idle` covers both Microsoft Office and LibreOffice. `webview_pdf_idle` covers only the browser environment used by pinned Full Mode PDFs. `libreoffice_idle` is still read into `office_engine_idle` when the newer key is missing.
- `afk_timer_seconds`: time without a hover, preview, or pin before `away` engines are released. Default `60`, max one day. `0` releases them immediately. It also limits how long an engine may sit idle.
- `engine_give_up_seconds`: how long a converter may work on one file before it is stopped. Default `60`, range `1` to `3600`. Applies to LibreOffice, the Office command-line engines, Microsoft Office automation, ImageMagick, PeaZip, and Calibre. A stopped file is remembered as failed for two minutes by LibreOffice, the Office command-line engines, Calibre, and Microsoft Office's whole-document exports; ImageMagick and PeaZip keep their refusal in memory for the rest of the run, cleared on sleep resume. Config only.

### Pinned documents

- `pdf_full_mode`: default `true`. Open pinned PDFs and fully converted documents in WebView2's PDF viewer, with scrolling, search, selection, and zoom. Documents converted whole by LibreOffice, ONLYOFFICE, ArtCraft, Calibre, or Microsoft Office open from their cached PDF; Word and PowerPoint export the whole document, and Excel prints every sheet where a printer is installed, so without one an Excel pin keeps the hover's first page. When `false`, pins show the same single page as hover previews. Changing this setting affects new pins only; an open pin can switch modes from its own menu.
- `pdf_autofocus`: default `true`. Give the PDF viewer keyboard focus when a pin appears or resumes, so arrows, `Ctrl+F`, and page scrolling control the document. When `false`, the keyboard stays in the pin and arrow keys walk the folder listing. Greyed out when Full Mode is off.
- `solo_pin_mode`: default `false`. In a solo pin mode (hover previews cannot be raised, only a manual pin), a fresh document pin opens as a single fast page unless this is `true`. When `true`, `pdf_full_mode` decides as usual. A solo pin mode is **Pin Mode Only** with its pin gate on, or **Both Mode** with the hover gate off and the pin gate on. Hover Preview + Promotion is not a solo mode. Changing this affects new pins only; an open pin can still switch to Full Mode from its menu.

## Updates and startup

- `check_for_updates`: default `true`. Check GitHub at startup, when the tray menu opens, and once per `update_check_hours`.
- `update_check_hours`: how often to check, from `1` to `168` hours. Default `6`; `24` means once a day. Changes apply on the next check.
- `silent_auto_update`: default `false`. When `true`, downloads and installs updates without asking, but only while the app is idle: nothing pinned, no preview or spinner on screen, and no menu or dialog open.
- `run_at_startup`: default `true`. Keeps the Windows startup entry. At startup and when the tray menu opens, the app restores a missing entry or one that points to another copy. Set `false` to leave it alone.

## Keys and preview modes

Key names are case-insensitive. Commas separate alternatives, and `+` joins keys that must be held together. The last key press triggers the action. Examples: `space,page_down`, `ctrl+space`, `ctrl+alt+space`, `space,mouse3`. Valid mouse buttons are `mouse3`, `mouse4`, and `mouse5`. Names such as `page_down`, `page_up`, and `caps_lock` work with or without underscores.

- `preview_mode`: what the app may show:
  - `both` (default): hover previews and pins.
  - `hover_promotion`: hover previews, plus the pin key can promote a visible hover. It cannot pin a file when nothing is on screen.
  - `hover_only`: no pinning.
  - `pin_only`: no hover previews from the pointer; the pin key opens the file under the pointer as a pin, loading its preview when needed.
  Changing this turns both default gates back on.
- `preview_enabled`: the hover gate. Default `true`.
- `pin_enabled`: the pin gate. Default `true`. With the hover gate off, the pin key still pins the file under the pointer. Turning off the pin gate closes any standing pin and prevents new ones.
- `toggle_key`: shortcut that flips the gate selected by `toggle_key_target`. Default `f7`. It works in every app and is not swallowed, so the program in front still receives it. Holding it counts once. The tray row shows the current key.
- `toggle_key_target`: what the toggle key flips: `hover_only` (default), `both`, or `pin_only`. In modes other than `both`, it flips the only available gate.
- `trigger_key`: key that temporarily controls previews: `alt` (default), `ctrl`, `shift`, or `win`.
- `trigger_key_mode`: what the trigger key does: `disable` (default) or `enable`.
- `trigger_key_enabled`: default `true`. Whether the trigger key is watched.
- `trigger_key_affect_pin_mode`: default `false`. When `true`, holding the trigger key in `disable` mode also closes pinned previews. It has no effect in `enable` mode.
- `pin_key`: shortcut that pins the preview. Default `mouse3,space`. The same syntax as `toggle_key` applies. The tray shows it on the Pin Mode Only row.

## Timing

- `hover_delay_ms`: how long the pointer must rest before a preview opens. Default `0`; the tray offers `0` to `1000` ms.
- `same_file_rehover_delay_ms`: wait before the same file can preview again. Default `200` ms.
- `settling_delay_ms`: how still the pointer must be before previewing the file under it. Default `0` allows previewing while the pointer is moving.
- `prioritize_keyboard`: default `true`. While you use the keyboard in Explorer, a stationary pointer does not open its own preview. Moving the pointer, turning the wheel, or changing folders gives control back to the pointer. Keyboard previews ignore `settling_delay_ms`.

## Pinned window behavior

- `pin_always_on_top`: default `true`. Keep pins above other windows. The caption's pin mark changes it.
- `pin_always_on_top_affect_detached_window`: default `false`. When `true`, the always-on-top switch applies to detached windows too. When `false`, each detached window keeps its own state.
- `pin_double_click_center` / `pin_double_click_reset_size`: both default `true`. Double-clicking a pin resets it to its kind's scaling size and centers it on its screen. Turn either off to keep that part unchanged.
- `pin_update_enabled`: default `true`. A pin that is open updates to the next file you click or select in the folder, without moving the window. Keyboard following pauses while the pin has focus.
- `pin_update_on_hover`: default `false`. Also update an open pin from pointer hover. Greyed out when `pin_update_enabled` is off.
- `pin_update_move_to_top`: default `true`. When a pin updates, bring it to the front of its window band without taking focus from the folder. Greyed out when `pin_update_enabled` is off.
- `pin_nav_image`, `pin_nav_video`, `pin_nav_audio`, `pin_nav_others`: what **Previous** and **Next** step through, based on the first pinned file's kind. Image, video, and audio default to `category`; others default to `all`.
  - `all`: every previewable file, so a video can step to a nearby sound.
  - `category`: the same broad category, or the same kind for others. Camera RAW counts as an image; a book counts as a document.
  The walk stays in the folder where the pin started, in Explorer's current order, wraps at both ends, skips files that cannot be shown, and tries each file at most once. The old `pin_nav_file_types` seeds all four values if no newer key exists.
- `pin_ctrl_right_click_menu`: default `false`. When `false`, right-click opens the pin menu. When `true`, a plain right-click navigates: left ninth goes to the previous file, right ninth to the next, and the middle toggles maximize. `Ctrl`+right-click opens the menu. Captions, sound cards, text and archive pages, and Full Mode PDF pages still open the menu on right-click. Seek bars keep their own click, and 3D models keep their viewer's menu.
- `pin_open_key`: key that opens the pinned file in its default app and closes the pin. Default `enter`. Detached windows stay open. While a playlist row is selected, `Enter` plays that row instead. Rebinding works when the pin window has focus; over a player's window only `enter` works.
- `pin_out_of_focus`: what a normal pin does when it loses focus: `nothing` (default) or `close`. `close` closes on focus loss or on the first click outside the pin, including clicks in Explorer after pinning from a hover. It never closes on the pin key press that created the pin, or for folded bubbles, taskbar-minimized pins, or detached windows.
- `pin_out_of_focus_affect_always_on_top`: default `false`. When `true`, out-of-focus closing also closes always-on-top pins. Greyed out unless `pin_out_of_focus` is `close`.
- `pin_shortcuts_mode`: where the pin key can reach a pin that does not have focus:
  - `in_focus_only` (default): only when the pin has focus, its bubble has focus, or it is following the selected item in a supported file list.
  - `explorer_only`: while Explorer or another supported file list is in front.
  - `global`: from any app.
  Detached windows are never reached. Raising a pin from a hovered file in a foreground list works in both `in_focus_only` and `explorer_only`.
- `pin_shortcuts_global_mode` / `pin_shortcuts_explorer_only`: older switches kept in sync with `pin_shortcuts_mode`. A file with `pin_shortcuts_global_mode=true` still reads as Global Mode. `pin_shortcuts_explorer_only` changes nothing by itself.
- `pin_shortcuts_global_mode_affect_always_on_top`: default `true`. Whether the shortcut mode also reaches an always-on-top pin that does not have focus.
- `pin_shortcuts_prioritize`: default `false`. When `true`, the pin key wins over Space shortcuts in the preview, such as video or audio play/pause and PDF page scrolling. Search fields keep typing spaces either way.
- `pin_zoom_bounce_ms`, `pin_zoom_bounce_gate`, `pin_zoom_bounce_speed_ms`, `pin_zoom_bounce_power`: animation when zooming a pinned picture back out. Defaults: `100` ms bounce time, `true` for bounce enabled, `0` snap speed, and `0.04` bounce distance. Values over the allowed limit are reduced.
- `pin_minimize_to`: where **Minimize** sends a pin: `bubble` (default) or `taskbar`. `bubble` leaves a round bubble on the desktop. `taskbar` hides the pin behind the app's taskbar button; click it to restore, or right-click to close. Read when you press Minimize.
- `pin_scaling_mode`: how a pin's window size changes when it switches files:
  - `until_resized` (default): keep a size you dragged, across file changes.
  - `use_scaling_settings`: resize the window for each new file using its kind's scaling setting.
- `pin_pause_video` / `pin_pause_audio`: default `true`. When a pin is minimized to a bubble or the taskbar, hold video or audio where it is and resume from the same second when restored. Video and audio are separate switches.
- `follow_cursor`: `true` follows the cursor; `false` (default) uses Best Position.
- `avoid_mode`: what the preview avoids: `filename` (default), `filename_column`, `details`, or `off`.

## Information display

- `pin_info_mode`: how much a pinned caption shows: `filename_only`, `standard` (default), or `verbose`. Standard adds category, size, video length, and dimensions. Verbose adds aspect ratio, video codec, frame rate, average bit rate, image bit depth, pixel format, EXIF line, and modified date. Right-clicking the caption can copy path, filename, or details.
- `hover_info_mode`: how much hover chrome shows: `standard` (default), `verbose`, or `extremely_detailed` (**More Verbose** in the tray). More Verbose adds created and accessed dates and metadata rows.
- `hover_chrome_bar`: what a hover preview shows around the file:
  - `none` (default): no chrome.
  - `chrome_bar_transparent`: translucent pin-style bar over the preview, without command buttons.
  - `chrome_bar`: opaque title bar above the preview, without command buttons; it reduces the preview's available space.
  - `info_panel`: a themed panel beside or around the preview with the file name and facts. The preview scales to leave room for it. Old `preview_footer_*` values are read as `info_panel`.
- `hover_info_panel_position`: `best` (default), `top`, `bottom`, `left`, or `right`. `best` picks the side that leaves the most room for the preview. Choosing a side turns the info panel on.
- `hover_info_panel_horizontal`: layout when the panel is above or below the preview: `single_line` (default), `one_column`, `two_columns`, `three_columns`, `four_columns`, or `five_columns`.
- `hover_info_panel_vertical`: layout when the panel is side-on: `one_column` (default), `two_columns`, `three_columns`, `four_columns`, or `five_columns`. `single_line` settles to `one_column`. Choosing a layout turns the info panel on.
- `hover_info_panel_persist_in_pin_mode`: default `false`. When `true`, the hover info panel stays beside the pinned preview, updates with the file, and follows position and column settings. Its text can be selected and copied with `Ctrl+C`; right-clicking opens the pin menu with **Copy Details** at the top. Dragging the panel moves the pin with it. Turning this on turns the hover info panel on.
- `hover_chrome_transparency`: transparency of `chrome_bar_transparent`, from `0` solid to `100` fully see-through. Default `25`. `chrome_bar` ignores it.

## Scaling, fonts, and backgrounds

### Scaling

- `preview_scale`: image scale. Default `100`. It accepts `fit`, a share of the screen size (`screen 75`, `screen 50`, `screen 25`, `screen 10`), or a share of the image's own size (`25` to `400`).
- `video_scale`: same options for video. Default `100`. Every screen share fills the display's fitted room, so a video smaller than the screen is enlarged to that share.
- `animated_scale`: same options for animated GIF, WebP, PNG, and animated JPEG XL. Default `100`. Still GIF and PNG use `preview_scale`.
- `audio_scale`: sound card size as a share of the display: `25`, `20`, `15`, `10` (default), `7`, or `5`. The whole card scales, including text and seek bar. Values of `100` or more read as `100`; `0` reads as `10`; invalid values are ignored.
- `vector_scale`: `fit` (default) or a percentage of the screen. Values of `100` or more read as `fit`. Covers all vector drawings. Old `svg_scale` is ignored.
- `text_scale`: maximum share of the screen for a text, code, or Markdown preview. Default `fit`; values of `100` or more read as `fit`. A short file still gets a small box. Text size is controlled by `text_font_scale`.
- `ebook_scale`: scale of PDF pages, comic pages, and converted e-books. Default `fit`; `100` or more reads as `fit`.
- `document_scale`: scale of document pages. Default `fit`. A workbook's fallback bitmap keeps its own size and is never enlarged.
- `font_scale`: font specimen scale. Default `50`; `fit` uses the full screen; `100` or more reads as `fit`.
- `design_scale`: design document scale. Default `fit`.
- `model_scale`: 3D model scale. Default `fit`; percentage values over `fit` read as `fit`, because a 3D scene has no natural size.
- `bypass_placement`: default `false`. When `true`, hover previews are sized against the whole work area and ignore position and avoid rules. The preview still stays clear of the pointer. Pins are not affected.

### Fonts

- `ttc_face`: which face to show from a `.ttc` collection. `1` is the first face; maximum `10`. Default `1`. The preview heading shows the face number.

### Backgrounds

- `image_background`: `checkerboard` (default), `black`, `white`, or `transparent`. Also used for PDF pages, text frames, and document pages. Old `transparent_background` is ignored.
- `vector_background`: `checkerboard` (default), `white`, `black`, or `transparent`. Used for SVG and vector metafiles. Old `svg_background` is ignored.
- `design_background`: `checkerboard` (default), `white`, `black`, or `transparent`.
- `font_background`: `white` (default), `black`, `checkerboard`, or `transparent`.
- `html_background`: `white` (default), `black`, or `checkerboard`. Other values read as `white`. Transparency is not offered for HTML.
- `dds_background`: `white` (default) or `black`. Other values read as `white`.
- `zoom_background`: background revealed when a zoomed pinned picture is moved off its window: `black` (default), `white`, or `checkerboard`. Pictures with transparent pixels keep `image_background` instead so transparency still works.

## Old or removed names

- `magick_preview_enabled` and `peazip_preview_enabled` are not read. Use `image_preview_enabled` and `archive_preview_enabled`.
- `libre_preview_enabled` and `libre_scale` were replaced by `document_preview_enabled` and `document_scale`.
- `office_cache_mb` and `libre_cache_mb` were replaced by `document_cache_mb`. If both old keys exist, the larger value is read once, then both are removed.
- `text_preview_full_mode` was removed. Pinned text always opens in full mode.
- `pin_nav_file_types` was replaced by `pin_nav_image`, `pin_nav_video`, `pin_nav_audio`, and `pin_nav_others`. An old key seeds all four.
- `video_jump_enabled` and `audio_jump_enabled` were replaced by `video_loop` and `audio_loop`.
- `pin_mode_video_jump_enabled`, `pin_mode_audio_jump_enabled`, `pin_mode_video_jump`, `pin_mode_audio_jump`, and `pin_mode_audio_loop` were replaced by the `pin_mode_*_end_of_file` and `pin_mode_*_shuffle` settings. Old values are converted once: `…_jump_enabled=false` becomes `pause`; `…_jump=shuffle` becomes `continue` with shuffle on; an old `…_loop` becomes `continue`. The old keys are removed on the next save.
- `libreoffice_idle` is no longer written. It is read once into `office_engine_idle` when the new key is missing, then removed on the next save.
- `office_engine_persistent`, `libreoffice_persistent`, and `webview_persistent` are no longer written. They are read once: `false` means `away`, `true` means that engine's normal idle setting, or `indefinitely` where no other value exists. They are removed on the next save.
- There are no `magick_idle`, `peazip_idle`, or `calibre_idle` settings. ImageMagick, PeaZip, and Calibre run only when needed and exit afterward.
