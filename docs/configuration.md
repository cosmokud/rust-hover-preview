# Configuration


Settings are stored at:

```text
%APPDATA%\rust-hover-preview\config.ini
```

A portable copy — the release's zip, unzipped with its `.portable` marker beside the executable — keeps every folder of its own in that same place instead, under `rust-hover-preview\` beside the executable: `config.ini`, `theme`, `engines`, `webview`, `libreoffice`, `lang` and `.env.local`. Nothing but `%TEMP%` is written on the machine it runs from, and `Start with Windows` still writes its one entry in the registry.

A `.env.local` beside the executable is read as well — before the one in the folder above — so a diagnostic flag can be set for one copy of the app without touching the machine. Neither file overrides a variable the process was started with.

The file is watched, and changes apply without a restart. A read takes what the file says and puts right in the app what it cannot read — the file itself is left alone until the next start, so a hand edit is never written over while it is being made. A save writes the whole file beside it, flushed to the disk, and moves it into place, so a save cut short leaves the file that was there; a file holding no setting of its own is not read as a configuration, and is left exactly where it is.

Example, trimmed:

```ini
[settings]
; General
check_for_updates=true
language=system
pin_always_on_top=true
pin_always_on_top_affect_detached_window=false
pin_double_click_center=true
pin_double_click_reset_size=true
pin_enabled=true
pin_ctrl_right_click_menu=false
pin_open_key=enter
pin_out_of_focus=nothing
pin_out_of_focus_affect_always_on_top=false
pin_key=mouse3,space
pin_nav_audio=category
pin_nav_image=category
pin_nav_others=all
pin_nav_video=category
pin_scaling_mode=until_resized
pin_shortcuts_mode=in_focus_only
pin_shortcuts_explorer_only=false
pin_shortcuts_global_mode=false
pin_shortcuts_global_mode_affect_always_on_top=true
pin_shortcuts_prioritize=false
pin_update_enabled=true
pin_update_on_hover=false
pin_update_move_to_top=true
preview_enabled=true
preview_mode=both
run_at_startup=true
silent_auto_update=false
theme=light
toggle_key=f7
toggle_key_target=hover_only
update_check_hours=6

; Minimize
pin_minimize_to=bubble
pin_pause_audio=true
pin_pause_video=true

; Preview Types
archive_preview_enabled=true
audio_preview_enabled=true
design_preview_enabled=true
document_preview_enabled=true
ebook_preview_enabled=true
font_preview_enabled=true
image_preview_enabled=true
text_preview_enabled=true
vector_preview_enabled=true
video_preview_enabled=true

; Text Preview
markdown_mode=rendered
render_html=false
text_dont_preview_secrets=true
text_font_scale=125
text_show_extensionless=false

; PDF Preview
pdf_autofocus=true
pdf_full_mode=true
solo_pin_mode=false

; Metadata
metadata_c2pa=false
metadata_exif=true
metadata_icc=false
metadata_iptc=false
metadata_maker_notes=false
metadata_xmp=false

; Timing
hover_delay_ms=0
prioritize_keyboard=true
same_file_rehover_delay_ms=200
settling_delay_ms=0
trigger_key=alt
trigger_key_affect_pin_mode=false
trigger_key_enabled=true
trigger_key_mode=disable

; Placement
avoid_mode=filename
follow_cursor=false

; Scaling
animated_scale=100
audio_scale=10
bypass_placement=false
design_scale=fit
document_scale=fit
ebook_scale=fit
font_scale=50
model_scale=fit
preview_scale=100
text_scale=fit
vector_scale=fit
video_scale=100

; Information
hover_chrome_bar=none
hover_chrome_transparency=25
hover_info_mode=standard
hover_info_panel_horizontal=single_line
hover_info_panel_persist_in_pin_mode=false
hover_info_panel_position=best
hover_info_panel_vertical=one_column
pin_info_mode=standard

; Background
dds_background=white
design_background=checkerboard
font_background=white
html_background=white
image_background=checkerboard
vector_background=checkerboard

; Volume
audio_loop=true
audio_seek=remember
audio_volume=10
normalize_video_volume=false
normalize_volume=false
pin_mode_audio_camera_follows=true
pin_mode_audio_playlist_always_open=false
pin_mode_audio_end_of_file=loop
pin_mode_audio_seek=start
pin_mode_audio_shuffle=false
pin_mode_image_shuffle=false
pin_mode_video_end_of_file=loop
pin_mode_video_shuffle=false
remember_audio_volume=true
remember_video_volume=true
video_loop=true
video_volume=0

; Performance
decode_budget_gb=1
document_cache_mb=256
general_disk_cache_mb=128
image_cache_mb=128
image_disk_cache_mb=512
tick_ms=15
video_hw_accel=true

; Engine
afk_timer_seconds=60
deckcraft_path=
engine_give_up_seconds=60
ffmpeg_path=
gridcraft_path=
libreoffice_path=
office_engine=microsoft_office
office_engine_idle=away
office_fallback=best
onlyoffice_path=
video_engine=best
video_engine_idle=away
video_engine_fallback=true
webview_idle=away
webview_pdf_idle=away
wordcraft_path=

; Advanced
hdr_exposure=0
hdr_tone_map=reinhard
spinner_delay_ms=250

; Exclusions
excluded_extensions=
```

## Here's what this .INI does:

### Look and text

- `theme`: `light`, `dark`, or `custom:<name>`.
- `language`: `system` (default) or a locale code (e.g. `ja-JP`). `system` follows Windows' UI language (Traditional Chinese locales resolve to Traditional Chinese); an unknown code reads as English while the value is kept. The `lang` folder beside this file is read at start; a language picked in the tray applies at once.
- `markdown_mode`: show Markdown as `rendered` or `source`.
- `text_font_scale`: 1–1000%, default `125`; archive lists follow it too. The percentage is a share of the display's full pixel height, anchored at `1080` (a 1080p display at `100%`), not of the display's DPI — the same percentage takes the same share of the screen on monitors of different resolutions and scaling, with more pixels on the taller display.
- `render_html`: `false` by default.
  - On, `.htm` and `.html` files are run as the pages they hold by the browser engine, at the share of the screen **Document Scaling** names.
  - That is the one kind of preview a pointer and a keyboard reach: the page's own box holds the pointer, and a click into it gives the keys.
  - Without that engine, they are text like before.
- `text_show_extensionless`: whether a file with no extension at all (`README`, `notes`, a bare script) is previewed as text. Default `false`. The `[text] names` list — `LICENSE`, `Makefile`, `.gitignore` and the rest — is read either way, and a folder is never previewed as text whatever its name looks like.
- `text_dont_preview_secrets`: whether secret and credential files are refused rather than shown as the text they are. Default `true`. Refused: `.env` and its variants, `id_rsa`/`id_ed25519`/`credentials` and their suffixed copies, key, certificate and keystore extensions (`.pem`, `.key`, `.p12`, `.pfx`, `.kdbx`, `.ovpn`, `.rdp`, `.pcap` and the rest), and anything under `~/.ssh`, `~/.aws`, `~/.gcp`, `~/.kube`, `~/.docker` or a coding agent's credential path. Still previewed: public keys (`*.pub`) and the `.env.example`/`.sample`/`.template`/`.tpl`/`.defaults` templates.

### Where previews happen

- Desktop icons need no switch of their own: with the app's preview gates on (`preview_enabled`, **Preview Mode**, **Trigger Key**), a desktop icon previews and pins like a file in a folder. Only while `View → Show desktop icons` is on; with the icons hidden there is no list to read a row from and the desktop is no listing at all.

- `browse_dialog_preview_enabled`: whether a preview is made in a standard Windows Open/Save browse dialog — the Common Item Dialog another program draws for itself. Default `true`; off, a dialog is no listing and behaves as it did before one was. Written by **Preview Settings → General → Enable in Browse Dialogs**.
- `everything_previews`: whether a preview is made in voidtools Everything's result window, hovered or walked with the keyboard. Default `true`; a search spans folders, so a row whose columns show no folder path answers nothing. Written by **Preview Settings → General → Enable in Everything**.
- `q_dir_previews`: whether a preview is made in Q-Dir's four panes, each read from its own list and the folder its address box shows, with the keyboard's pane taken from the focus Q-Dir gives it. Default `true`. Written by **Preview Settings → General → Enable in Q-Dir**.
- `rustyfiles_previews`: whether a preview is made in rustyfiles, hovered or walked with the keyboard through UI Automation. Default `true`; rows join the active pane's address bar, so a split window answers only for the active pane, and a row whose keyboard selection is exposed only by its file-list pane is read from that pane's Selection pattern. Written by **Preview Settings → General → Enable in rustyfiles**.
- `arke_previews`: whether a preview is made in Arke through UI Automation, with Arke's own integration API (`arke.exe --api -`, off the hover thread, cached with a respite after silence) as the fallback where its breadcrumbs cannot be joined. Default `true`; a search pane answers for its selected item under the pointer. Written by **Preview Settings → General → Enable in Arke**.
- `gpui_app_previews`: whether the same generic UI Automation reader is pointed at any other GPUI window — the Zed editor and other programs drawn with GPUI. Default `false`, because the window class is every GPUI window's; a window that names no file path answers nothing. Written by **Preview Settings → General → Enable in GPUI App**.

### What can preview

- `*_preview_enabled`: turn each preview type on or off. File lists stay normal.
- `extensions` under each kind's section: which files that kind previews.
  - Kinds: `image`, `video`, `ffmpeg`, `audio`, `text` (which also carries a `names` key for files with no extension), `archive`, `office`, `font`, `design`, `vector`, `ebook`, `libre`, `magick`, `peazip`, `calibre`.
  - No dots.
  - An entry with a dot, like `tar.gz`, matches the end of the file name.
  - A name two sections hold belongs to the earlier kind, so the kind decides which switch applies to it.
  - A name the text lists hold is still refused while `text_dont_preview_secrets` is on, the lists being a question about names and that setting a question about what the name holds.
- Which engine plays a sound is the machine's answer rather than a setting: the media engine Windows has is asked first and an installed FFmpeg second.
- `excluded_extensions`: extensions that are **never previewed**, comma-separated and without leading dots, written by hand under its own `; Exclusions` heading in `config.ini` (default empty, no tray row). It outranks everything else: every kind's `extensions` list, every custom preview preset, and the file's own content — a `.zip` named here is not previewed however the `[archive]` list or a preset spells it, and an excluded file is answered as foreign before it is opened or probed. Entries are read like the archive list (`archive_formats::claims_in`): an entry with a dot matches the end of the whole file name (`tar.gz`), case is folded, a leading dot is accepted, entries that are not extensions are dropped and duplicates are removed. The hand-typed alias `exclude_extensions` is accepted on read and rewritten as `excluded_extensions`; an older `config.ini` without the key is rewritten with it empty. **Reset Settings** keeps the list as written, and its dialog does not offer it.

### Custom previews

- `custom_preview_enabled`: `true` (default) lets the presets below claim files. Off, every preset is left written and nothing is previewed by one.
- A preset claims nothing whose extension is named by `excluded_extensions` above: the exclusion list is the user's global veto over presets and lists alike.
- `custom_preset_order`: the order the presets are listed in, top first — and therefore the precedence between two presets that claim one extension. Written by the editor; a preset missing from it is listed after the ones it names.
- Each preset is a section of its own, `[custom:<name>]`:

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

  - `exe` — the program. A quoted path is accepted, as is the one a **Copy as path** puts on the clipboard.
  - `arguments` — the command line the program is started with, before the file, on a hover and on a promotion. Spaces split it, double quotes group (and `\\` before a quote is an escape, as `CommandLineToArgvW` reads it), a single-quoted run groups without escapes, and three words stand where the file goes: `{file}` in the preset's own `path_method` spelling, `{path}` for the plain Windows path and `{url}` for a `file://` URL — so one command line may carry both spellings at once. Each may be written once, twice, or inside a value such as `--input={file}`; where none of the three appears the path is appended at the end, in the `path_method` spelling. `;`, `#`, `[` and `]` are stored escaped, so they survive the file, and a field pasted as one wrapped run of flags (`"--fullscreen --silent"`) is unwrapped rather than handed over as a single argument — only where the first word inside the quotes is a flag, so a quoted *path* with ` - ` in its name stays one argument.
  - `path_method` — how the file is spelled where `arguments` stands it, and where it is appended with no placeholder written: `plain` (default; `E:\Videos\a b.mkv`, what every preset did before this key existed), `file_url` (`file:///E:/Videos/a%20b.mkv`, and `file://server/share/a.mkv` for a share — what VLC, mpv's URL handling and most programs that take a stream address want), `forward_slashes` (`E:/Videos/a b.mkv`, nothing escaped, for a program that treats a backslash as an escape character), `short_path` (the volume's own 8.3 name, `E:\VIDEO~1\A~1.MKV`, and the plain path where the volume keeps no 8.3 names), or `file_url_literal` (the URL with `%20` left as a space, for the rare program that hands it on to the filesystem unescaped).
  - `extensions` — the names it claims, without dots.
  - `window_mode` — `normal` (the program's own frame) or `borderless`.
  - `capture_technique` — how the program's window is kept out of sight while it is previewed: `in_process_hook` (default; needs `custom_preview_hook.dll` beside the executable — or, for a lone executable, in `%LOCALAPPDATA%\rust-hover-preview` — and falls back to `invisible_layered` without it), `invisible_layered`, `behind_host`, `off_screen`, `direct_window`, `offscreen_staged`.
  - `child_scope` — how far past the launched program a window may be looked for, and so how far this app may hide, and on teardown end, a process you never named: `disabled` (default; the launched pid alone, no tree walk, no Job Object members, no hook written into a child), `children` (one level down), or `children_and_grandchildren` (as deep as the parent links go).
  - `broker_fallback` — `false` (default) or `true`: whether a pid begun by an activator or an installer stub may be adopted, found by the preset's image name or its install folder after the launched tree has shown nothing.
  - `sibling_windows` — what happens to the program's *other* windows: `disabled`, `cloak` (each candidate is `DWMWA_CLOAK`ed while the picture is chosen), or `cloak_and_hide` (default; and once one is chosen the rest are hidden — a modal `#32770` dialog is closed instead).
  - `picture_window` — which of the program's windows *is* the picture: `newest_comparable` (default; of the windows in the same size class — within 60 % of the largest — the one the program made last, once it has stopped making windows) or `largest` (the largest window a document could be drawn in, and nothing else considered — what every preset did before this key existed). The default is for a program whose own helper window comes up first and larger: MPV Player's `mpv.exe` is built with Windows media-controls support, and its `mpv smtc` window is created about 200 ms before the film and is handed this app's own preview box, so `largest` adopts the helper and the preview is a white still frame. **A hidden winner always waits** for the program to stop creating candidate windows (350 ms of quiet) before it is taken, because a program that puts up a helper first has exactly one candidate for a moment — and that moment is the case this value exists for. A window the program *shows* is taken at once. The cost is that a preset whose program draws into a window it keeps hidden appears about two thirds of a second after the launch rather than immediately.
  - `promotion_technique` — what the pin key does: `direct_promotion` (default; the live preview window is let go and raised) or `open_as_new_process`.
  - `placement` — how the program's window is held at the hover's box, where the program has an opinion of its own: `tray` (the window is placed once and trusted), `tray_forced` (it is moved back when it drifts, with the box shifted clear of the pointer where the two would overlap), or `tray_hook` (the hook refuses a size, a move, a maximize or a minimize from inside the program, and re-snaps it; needs the DLL, and reads as `tray_forced` without one). A section that names no `placement` at all — a preset made by `Add`, or one written before the key existed — takes `tray_hook` on a machine that has `custom_preview_hook.dll` beside the executable and `tray` on one that does not; a key that is there is never rewritten.
  - `scaling` — `tray` (default; follow the file's own kind's scaling row) or any share the tray offers: `fit`, `screen 100`, `screen 75`, `screen 50`, or a percentage such as `200`.
  - `volume_enabled` / `volume` — whether this app sets the program's Windows mixer level, and the level itself. Off by default, so the mixer keeps the program.

### Video and audio

- `video_loop` / `audio_loop`: whether a hovered film or sound goes round at the end of its file. Both default `true`; off, it stops at the end.
- `pin_mode_video_end_of_file` / `pin_mode_audio_end_of_file`: what a *pinned* film or sound does at the end of its file — `loop` (default), `pause` (the file left where it ended, the card holding it with a play button), or `continue` (the walk's next file).
- `pin_mode_video_shuffle` / `pin_mode_audio_shuffle`: whether a forward step of a *pinned* walk takes a random file of the anchor's kind rather than the one beside it. Both default `false`; a step back is the file the walk came from.
- `pin_mode_image_shuffle`: the same question asked of a *pinned* picture's walk, which has no end of file to jump from — its shuffle is the caption's buttons and the keyboard's alone. Default `false`.
- `pin_mode_audio_camera_follows`: whether a pinned sound's playlist band puts its camera on the file its walk stepped onto — a **Next**, a **Previous**, or the file an end of file goes on to — centring that row in the band. Default `true`; off, the band keeps the scroll the hand left it at. A file the band is already showing is not scrolled for either way.
- `pin_mode_audio_playlist_always_open`: whether a sound taken up pinned comes up with its playlist band already open. Default `false`; on, the band opens at the height the hand last left it, the same height it opens at for a press of the card's **Playlist** row.
- `pin_mode_audio_seek`: where in a file a *pinned* sound starts playing — `start` (default), `remember`, `middle`, or `random`.
- `beat_hz`: the band a sound's card's mark beats with — `off`, or a top of band in hertz between `20` (the fixed floor) and `16000`. Default `250`. A setting of `config.ini` alone; the tray has no row for it.
- `audio_mark_offset_y`: a vertical shift in pixels for the mark beside the name — `0` default, `-100` to `100`. A file naming it `audio_mark_vertical_offset`, `audio_mark_y_offset` or `audio_mark_vertical_alignment` is read the same way.
- `audio_seek`: where in a file a hovered sound starts playing.
  - `remember` (default) picks it up where the last hover left it, `start` always begins at the beginning, `middle` drops it half way in, and `random` anywhere at all.
  - The remembered positions are kept in a small file under `%TEMP%\rust-hover-preview\audio`, so they survive a restart; nothing is remembered while another mode is chosen.
  - A video is always played from its beginning.
- A video's engine is the `video_engine` setting; the two lists decide which engine is *asked* about a name — the media engine takes only `[video]` names, and an `[ffmpeg]` name is FFmpeg's alone.

### Memory and cache

- `image_cache_mb`: memory for decoded image frames — one pool shared with pinned windows, so a hover sweep does not evict the frame a pin is drawn from. Default `128`, max `16384`; `0` holds nothing.
- `document_cache_mb`: disk cache for rendered document pages. Default `256`, max `131072`; `0` keeps nothing between hovers but still draws the current one. Pages live under `%TEMP%\rust-hover-preview\document`; the least recently read page is removed first.
- `image_disk_cache_mb`: disk cache for the pictures ImageMagick developed. Default `512`, max `131072`; `0` keeps nothing between hovers but still develops the current one. Pictures live under `%TEMP%\rust-hover-preview\image`; the least recently read one is removed first, and they survive a restart.
- `general_disk_cache_mb`: disk cache for the subtitle tracks a film's embedded ones are copied into, and for the track facts a sound was read for — a card and every row of a pinned sound's playlist band are filled from them without opening the file again. Default `128`, max `131072`; `0` extracts nothing, and a film whose subtitles are embedded is drawn without them. Files live under `%TEMP%\rust-hover-preview\general`, least recently used first.
- `decode_budget_gb`: most memory one hover may use. Default `1`, range `0.25`–`64`. A file over the limit shows no preview.

### Performance

- `video_hw_accel`: whether a film mpv plays is decoded on the graphics card — the tray's **Performance → Hardware Acceleration (MPV Only)**.
  - Default `true`.
  - It is mpv's switch alone: what it reaches is mpv's own `--hwdec=auto`, and FFmpeg's player is given no decode device at all. A machine with no `mpv.exe` reads it as off, whatever the file says.

### HDR

- `hdr_tone_map`: how HDR/EXR light becomes screen values: `reinhard` default, `aces`, `srgb`, or `off`. PNG/JPEG are not affected.
- `hdr_exposure`: stops shifted before that curve. Default `0`, range `-10` to `10`.

### Metadata

- `metadata_exif` / `metadata_iptc` / `metadata_xmp` / `metadata_c2pa` / `metadata_icc` / `metadata_maker_notes`: which of a picture's six metadata families are read, listed on a pin's **Details...** card and applied to the picture — the tray's **Preview Settings → Image → Apply Metadata** switches. EXIF is on by default, because orientation lives there; the other five are off.
  - Only two things a family can do change the pixels, and only those two are applied: orientation (from EXIF, or from XMP where EXIF is off) turns the stored samples the way the camera meant them, and an embedded ICC profile is converted to sRGB. Exposure compensation and XMP develop settings are never applied — they are already baked into a rendered picture, or are a raw developer's recipe for one.
  - The image cache is keyed on the families that can change a pixel (EXIF, XMP, ICC), so switching one re-decodes the picture rather than handing back the frame the old setting made.
  - C2PA is noticed and measured on the card, never called verified: the card says `Verified: no`, because checking a manifest's signature and asset hash is a job of its own.

### Waiting and engines

- `spinner_delay_ms`: wait before showing the loading spinner. Default `250`; `0` shows it immediately.
  - One delay covers all preview types, and a pinned window being shown another file with it.
  - A pin that has to wait shows a spinner of its own in the middle of itself, drawn over the file it is still showing rather than in place of it, and the window is never hidden while it waits.
  - A hover whose wait ends with nothing to show ends as the cross a pinned window shows for the same failure, in the box the wait had, and comes down three seconds later.
- `office_engine`: `microsoft_office` default, falls back to LibreOffice when needed; `libreoffice`, which always uses LibreOffice; `onlyoffice`, which uses ONLYOFFICE Document Builder; or `artcraft`, the trio as one choice — a word-processing document is asked of WordCraft, a workbook of GridCraft and a presentation of DeckCraft. `gridcraft` and `deckcraft` name one member alone, and an old `wordcraft` value is read as `artcraft`. A choice naming an engine that is not on the machine is put back to the first engine that is — Microsoft Office, then LibreOffice, then the converters — at every start and every read of this file, and the file is written back with the put-right value at a start; the per-document walk still skips a missing engine behind it. Read where a preview begins, the way `video_engine` is.
  - The tray's **Engine → Office Engine** lists Microsoft Office, the LibreOffice and ONLYOFFICE popups (two path rows each, shortened from the front: the program detected on the machine (`Not detected` where there is none), and `(…)` or the program picked in the file dialog; choosing either also selects that engine) and **ArtCraft**, whose **Enabled** row carries the bullet while the trio is in force and whose WordCraft, DeckCraft and GridCraft submenus only pick which `.exe` that member runs. The single bullet for the engine in force sits on Microsoft Office here, on the active path row inside the selected popup engine's submenu, or on ArtCraft's **Enabled**; a popup parent row and the other popup submenus carry none. An engine that is not on the machine is greyed there — Microsoft Office where no Office application is registered, a detected row where nothing was detected, ArtCraft's **Enabled** where none of its three programs is here, a named fallback where its engine is missing — and the `(…)` row is never greyed, so a program can always be pointed at one.
  - A hover asks LibreOffice and the ArtCraft trio for the first page only; the whole document is converted apart (under a `-full` cache name) where a pin asks for it. ONLYOFFICE converts whole for both, and Microsoft Office already exports one page.
- `office_fallback`: what is asked when the chosen engine cannot read a document at all: `best` (default), `microsoft_office`, `libreoffice`, `onlyoffice` or `artcraft`. `Best` tries Microsoft Office, LibreOffice, ONLYOFFICE, WordCraft, GridCraft and DeckCraft in that order and takes the first one installed that reads the file; a named one is that engine alone — `artcraft` being the trio as one choice, asked of WordCraft for a word-processing document, GridCraft for a workbook and DeckCraft for a presentation. An old `wordcraft` value is read as `artcraft`, as `office_engine` reads it. A named one whose engine is not on the machine is put back to `best` at every start and read, like `office_engine`. The tray's **Engine → Office Engine → Fallback** writes it, with a named engine greyed out where it is not installed. It is a format-level fallback, not a retry after a failed render.
- `video_engine`: which engine plays a video: `best` (default), `mpv`, `ffmpeg`, `native`, or `hybrid`.
  - **Best** is the machine's own answer — mpv where it is installed, and otherwise `hybrid` where FFmpeg is installed (the media engine draws a film at or under 3.2 megapixels, FFmpeg's player takes a larger one or one it could not measure) and `native` where neither is.
  - `mpv` names mpv alone, `native` names the media engine alone, `ffmpeg` names `ffplay` alone, and `hybrid` states that size rule plainly.
  - A choice this machine cannot supply is put back to `best` at every start and read of this file, asked of the machine again rather than of the answer kept between hovers — an mpv uninstalled while the app was running is not answered for from that cache.
  - Read where a preview begins, so a film already playing keeps the player it was begun under; a change reaches the next hover, or a pin's next file.
- `mpv_path`: which `mpv.exe` plays, written by **Engine → Video Engine → MPV**, whose rows list every detected `mpv.exe` and then `(…)` for a picked one. Empty, the default, means the first one found — beside the app, then the `PATH`, then `MPV Player` under Program Files, then SVP's `mpv64`. A picked copy outside those folders is used while it is still there: mpv is one program, so the path is the whole of it. Choosing a path row also sets `video_engine` to `mpv`.
- `ffmpeg_path`: the `ffplay.exe` of the folder FFmpeg is taken from, written by **Engine → Video Engine → FFmpeg**, whose rows list every detected installation — beside the app, on the `PATH`, then the `bin` folders of `winget`'s `Gyan.FFmpeg` packages — and then `(…)` for a picked folder. The picker takes any of `ffmpeg.exe`, `ffplay.exe` or `ffprobe.exe` in the folder and keeps that folder's `ffplay.exe`, refusing a folder that does not hold all three; each launch then takes each of the three programs from that folder where it is there, and from the first detected installation where one has gone. Empty, the default, means the first installation found. Choosing a path row also sets `video_engine` to `ffmpeg`.
- `libreoffice_path` / `onlyoffice_path` / `wordcraft_path` / `gridcraft_path` / `deckcraft_path`: the `soffice.exe`, `docbuilder.exe`, `wordcraft-cli.exe`, `gridcraft-cli.exe` or `deckcraft-cli.exe` the tray's **(…)** row picked. Empty, the default, means the first installation found: for LibreOffice, either `Program Files` copy or the portable `libreoffice\program\soffice.exe` beside a portable `config.ini`; for the converters, `%LOCALAPPDATA%\Programs\ONLYOFFICE\DocumentBuilder` or `%LOCALAPPDATA%\Programs\ArtCraft\WordCraft` (likewise `GridCraft` and `DeckCraft`), then the `Program Files` copies, then a folder beside a portable `config.ini`, then the `PATH`. A path that has gone is not fatal: what is installed is used instead. Choosing a path row under **ArtCraft** only changes which program that member runs; the trio itself is chosen by its **Enabled** row, and choosing another Office engine is what turns it off.
- `video_engine_fallback`: `true` (default) lets a chosen engine that cannot play a given file fall through to the engines it may — a chosen `mpv` to both of the others, `native` and `ffmpeg` to each other — and `false` makes the engine you chose stand alone. Read only where `video_engine` names an engine; **Best** is its own walk either way.
- `video_engine_idle` / `office_engine_idle` / `webview_idle` / `webview_pdf_idle`: how long each engine is kept after its last file — `away` (default) keeps it while you are working with the app and lets it go after `afk_timer_seconds`, or once the engine itself has stood idle that long, a number of seconds is that long after the last page (or film, for mpv), `indefinitely` until the app exits, and `0` lets it go at once. The tray's **MPV TTL**, **Office Engine TTL**, **WebView2 TTL** and **WebView2 PDF TTL** write them. `office_engine_idle` is the one setting for both Office applications — Microsoft Office and LibreOffice alike: each is kept between hovers, so it bounds both. A file written before the two Office TTLs became one may name `libreoffice_idle` instead: it is read into `office_engine_idle` where that key is absent, is not read where both are named, and is not written again. `webview_pdf_idle` bounds only the browser environment a pinned PDF is drawn by, after its last Full Mode viewer closes — no pin's window or controller outlives the pin.
- `afk_timer_seconds`: seconds with no hover, preview or pin before an engine set to `away` is released. Default `60`, max one day. `0` releases it the moment the clock starts. It also bounds an engine's own idle time, and with `respect_away_timer` on it is the clock the memory caches are given back on.
- `engine_give_up_seconds`: how long a converter engine may run on one file before its give-up bound ends it — the one bound shared by LibreOffice, the Office command-line engines (ONLYOFFICE, WordCraft, GridCraft and DeckCraft), Microsoft Office's automation worker, ImageMagick, PeaZip and Calibre. Default `60`, range `1`–`3600`. An engine still running at the bound is killed and the file is remembered as one it will not draw for two minutes, rather than leaving the hover spinning. A `config.ini` setting only; the tray has no row for it.

### Pinned documents

- `pdf_full_mode`: `true` (default) hands a pinned PDF to WebView2's own viewer, so the document is worked in — it scrolls, searches, selects and zooms as it does in a browser, and the pin's chrome is the frame around it. `false` makes a pinned PDF exactly what a hover of the same file is: the single page this app reads and draws itself, in the pin's band, with no browser and no second window in the pin's path. In a solo pin mode a fresh pin starts as the single page instead unless `solo_pin_mode` is on (see below).
  - **The row is where a pin's mode starts and is never applied to a pin already open**: changing it — off or on — leaves every standing pin (a pinned window or a detached window) in the mode it was taken up in, with its viewer standing, and the pin's own menu stays the road that turns that pin over. The new value is read at the next pin's take-up and at a pin's end, so a pin opened after the change starts from it.
  - On, a pinned page is never rasterised and a walk between two documents navigates the one browser rather than taking it down and beginning another, so what stands in the band between the two files is the page before it. The one exception is a document whose whole conversion is still owed: the hover's first page stands in the band until the document lands.
  - A document or book an engine converted whole — LibreOffice, ONLYOFFICE, the ArtCraft trio (kept apart under the `-full` cache name, the only artifact the viewer resolves for them, never a hover's one page opened as the document) and Calibre — joins this road and opens in the viewer from its cached PDF, while the pin keeps naming the source file. Microsoft Office never resolves to a viewer file, so its pins stay single-page.
  - The tray's **Document → Pin Mode → Full Mode** writes it. A standing document pin's own right-click menus (caption and frame alike) carry a swap for that pin alone at their top — **Preview Mode** while the pin holds its document whole, **Full Mode** while it stands as the page — which writes nothing: the setting is left standing, and only the pin in hand comes back in the other mode — a pin switched whole commissions the whole conversion it is owed however `pdf_full_mode` stands, and one switched back to the page is owed none, because the setting is the mode a pin starts in and the pin's own mode is what its roads ask after that. A detached window's own menus and caption carry the same swap, run by that window's own process while it stays alive across the repin, so no other pin or detached window is asked to change.
- `pdf_autofocus`: `true` (default) puts the caret in a pinned document's viewer as it is revealed and as it is resumed, so a notch over the page scrolls it and `Ctrl`, `Ctrl+F` and the arrows are the document's own — bringing the pin in front of Explorer first where a late reveal (a whole conversion still owed when the file was pinned) would otherwise land behind it. `false` keeps the keyboard in the pin: its key table answers the arrows so a folder walks with them, and a notch over the page is handed to the browser by this app rather than delivered to a window Windows has not put in front.
  - Read at each reveal and resume, so a row moved under a pin that is up is answered by the next one.
  - The tray's **Document → Pin Mode → Get Focused** writes it, and the row is greyed out while `pdf_full_mode` is off — there is no viewer to put a caret in.
- `solo_pin_mode`: `false` (default) keeps a fresh document pin opened in a **solo pin mode** as the single fast page this app reads and draws itself; `true` is the previous behaviour, where `pdf_full_mode` decides it. A solo pin mode is any gate combination where hover previews cannot be raised and only a hand-invoked pin is available: **Pin Mode Only** with its pin gate standing, or **Both Mode** with **Enable Preview** (the hover gate) off and the pin gate standing, whatever `toggle_key_target` names. **Hover Preview + Promotion** with hovers off is not one — it has no cold pin, so nothing at all can be raised there. Read only where a fresh pin starts (the next take-up and a pin's end), never under a pin that is already standing, and a standing document pin's own right-click menu still swaps that pin into **Full Mode** with this row off.
  - The tray's **Document → Pin Mode → Full Mode in Solo Pin Mode** writes it, and the row is greyed out while `pdf_full_mode` is off.

### Updates

- `check_for_updates`: `true` (default) checks GitHub for newer releases at startup, on every opening of the tray menu, and once per `update_check_hours` hours.
- `update_check_hours`: how often update checks may ask GitHub, in hours (`1` to `168`, default `6`, so `24` is a day). Re-arms the timer from `config.ini` each time it fires, so a hand edit is honoured on the spot.
- `silent_auto_update`: `false` (default). When `true`, automatically downloads and silently installs updates found by checks, but only while the app is idle (nothing pinned, no preview or spinner on screen, and no menu or dialog open).

### Trigger and position

- `trigger_key` / `trigger_key_mode` / `trigger_key_enabled`: the key (`alt`, `ctrl`, `shift`, `win`), what it does (`disable` or `enable`), and whether it is watched. Default `true`.
- `toggle_key`: the key that turns the gates on or off, counted wherever it is pressed. Default `f7`; it takes the same spellings and alternatives as `pin_key` (`ctrl+f7`, `f7,f8`, …).
  - The key is counted in Explorer and in every other program alike — it is not swallowed, so it still reaches the program in front as usual, and ours is answered beside it. Holding it down is one toggle, not one per keyboard repeat. The tray's **Enable Preview** row names the configured key and throws the same switch.
- `preview_mode`: what this run shows at all, the gate in front of both toggle gates: `both` (default), `hover_promotion`, `hover_only`, or `pin_only`. Changing it turns both toggle gates back on. `hover_promotion` is `hover_only` plus one thing: the pin key may still promote a hover that is already on screen — settled, or owed the moment a still-loading hover settles — but there is no cold pin in it: pressed with nothing on screen the key pins nothing.
- `toggle_key_target`: what the toggle key turns on and off under the mode: `hover_only` (default), `both`, or `pin_only`. The flip is kept in the file until the key is pressed again; in any mode but `both` the key turns the one gate standing there (the hover gate under `hover_promotion` too, which leaves a pin already standing or detached untouched but makes a new promotion uninvokable while hovers are off). `both` is one switch over the pair — on unless both gates are already on — so the gates cannot end up anti-phased, one on only when the other is off. Choosing `hover_only` under `both` mode restores the pin gate if it was off, since that target cannot turn it and no row shows it.
- `trigger_key_affect_pin_mode`: whether the trigger key reaches a pinned preview. Default `false` — the key is not read while a preview is pinned, up or collapsed into its bubble, since a pin is a window you put there rather than a hover for the key to hold back. `true` lets holding the key bring the pin down with the previews it stops. It speaks for `disable`; the `enable` mode is left as it is.
- `pin_key` / `pin_enabled`: the key that pins the preview on screen (`mouse3,space` by default — the same spellings the trigger key takes: `alt`, `f8`, `a`, `space`, …), and whether it is watched. See **Pin Mode** above for what a pin does.
  - `pin_enabled` is the toggle key's pin gate — there is no separate tray row for it: the **Enable Preview** row and the toggle key throw the switch the mode and `toggle_key_target` name. Whether a pin may stand is the mode (`preview_mode`) and this gate together, and it is independent of the hover gate: with hovers off the key names the file under the pointer and pins it, and a pin that is already standing is left alone by the hover gate. A cold press — one with nothing on screen — takes the same road in every mode that allows one (whatever `toggle_key_target` names), `both` with the hover gate off included: the hover that file would have had is raised, and the pin is promoted from it the moment it settles, with the cold road kept only as the fallback for a file no hover settles on. Under `hover_promotion` the standing pin is left alone the same way, but a new one can only be promoted while a hover is raised — with the hover gate off there is nothing to promote, so the key pins nothing anywhere. Only the pin gate closing (a mode away from pins, or the toggle key turning it off under `both` or `pin_only`), the pin's own close button, `Escape`, the pin key pressed again (as far as **Pin Mode → Shortcuts** reaches), or its media going away end one.
  - A binding may name alternatives and chords: `,` separates alternatives (either one matches) and `+` joins keys that must all be held. The last key of a chord is the one whose press counts.
    - `pin_key=space,page_down` — either key pins.
    - `pin_key=ctrl+space` — Space pins while Ctrl is held; `ctrl+alt+space` needs both.
    - `pin_key=space,mouse3` — a mouse button can pin too (`mouse3`, `mouse4`, `mouse5`; `mouse1` and `mouse2` are not allowed).
  - The same syntax applies to `trigger_key`, where an alternative counts as held only while all of its keys are.
  - Names are case-insensitive, spaces around `,` and `+` are ignored, and underscore spellings such as `page_down`, `page_up` and `caps_lock` work.
- `pin_always_on_top`: whether a pin stays above every other window. `true` (default) keeps it topmost; `false` makes it an ordinary window that other programs can cover. Every pin wears this app's own taskbar button while it is up either way. The caption's own mark toggles the same setting, a film mpv plays is put in the same band, and the wheel over such a pin is the pin's only while the pin is the window you are in. The tray's **Pin Mode → Always on Top** submenu writes it.
  - `pin_always_on_top_affect_detached_window`: whether that switch also reaches a detached window. Default `false`: a window of its own keeps the answer it was detached with, and its caption mark moves only itself. On, the setting reaches every window of the app. Written by **Pin Mode → Always on Top → Shared Across Windows**.
- `pin_info_mode`: how much a pinned window's caption says after the file's name. `filename_only` is the name alone, `standard` (default) adds the file's category, size, a film's length and its pixel shape after a `·`, and `verbose` adds the aspect ratio, a film's codec, pace and average bit rate, a picture's bit depth, pixel format and EXIF line, and the modified date last. Right-clicking the name or the facts copies the path, the name or the details; written by **Information → Verbosity → Pin Mode**.
- `hover_info_mode`: how much a hover preview's chrome bar or `Info Panel` says after the file's name. `standard` (default) is the same standard set of facts, `verbose` the verbose set, and `extremely_detailed` (**More Verbose** in the tray) adds the file's created and accessed dates and the metadata rows of every enabled `Metadata` family. Written by **Information → Verbosity → Hover Preview**.
- `hover_chrome_bar`: what chrome a hover preview wears. `none` (default) leaves hover previews as they were; `chrome_bar_transparent` draws the translucent pin-style chrome bar without command buttons over the top of the preview without shrinking it; `chrome_bar` draws the opaque normal title bar above the preview, without command buttons, taking its rows from the preview so it never overlaps the file's pixels; `info_panel` draws a themed `Info Panel` beside or around the preview carrying the file's name and verbosity-dependent facts with captions (`Kind: Image`, `Size: 6.0 MB`, `Resolution: 1920 × 1080`), captions in the theme's caption ink — label blue on One Dark Pro, cyan-blue on Atom One Light — and values in its value ink — the numbers' ink on One Dark Pro, the red-orange on Atom One Light — each held to a readable contrast against the panel on either theme, with its room reserved in the preview's box so the preview is scaled alongside it rather than covered. The earlier `preview_footer_*` values still read as the info panel on both sides. Written by **Information → Info Panel** (and **Chrome Bar** / **None**).
  - `hover_info_panel_position`: where the info panel goes relative to the preview. `best` (default) picks the side that leaves the preview the most pixels: a portrait preview gets the panel on the left or right, a landscape one above or below, and with room on both sides the panel prefers the right and bottom sides; `top`, `bottom`, `left` and `right` name the side outright. Choosing a position in the tray also turns the hover `Info Panel` on. Written by **Information → Info Panel → Position**.
  - `hover_info_panel_horizontal`: how the info panel arranges its facts when it sits above or below the preview: `single_line` (default), `one_column`, `two_columns`, `three_columns`, `four_columns` or `five_columns`. Choosing an arrangement in the tray also turns the hover `Info Panel` on. Written by **Information → Info Panel → Columns → Horizontal**.
  - `hover_info_panel_vertical`: how the info panel arranges its facts when it sits to the left or right of the preview: `one_column` (default), `two_columns`, `three_columns`, `four_columns` or `five_columns` (`single_line` is the horizontal side's own mode there; a value naming it settles to `one_column`). Choosing an arrangement in the tray also turns the hover `Info Panel` on. Written by **Information → Info Panel → Columns → Vertical**. On a fixed `left` or `right` position, when the border beside the preview has no room for the configured column count, the panel narrows one column at a time down to one column; if even one column does not fit, the preview is shrunk to leave the panel its room instead of being pushed over the pointer.
  - `hover_info_panel_persist_in_pin_mode`: whether the hover `Info Panel` persists in Pin Mode. `false` (default) takes the panel down with the rest of the hover chrome when a preview is pinned; `true` keeps the panel beside the pinned preview, updating its file name and facts when Pin Mode shows another file (a **Pin Mode → Update Preview** pick, **Follow Selection** or a walk) and following the tray's **Position** and **Columns** settings as they are changed. In Pin Mode the panel's text is selectable: dragging across the text highlights it and **Ctrl+C** copies the selection, right-clicking the panel opens the pin's menu with **Copy Details** above the pin's rows to copy every fact it shows about the file, and dragging anywhere else on the panel moves the pinned preview and the panel together. Turning it on in the tray also turns the hover `Info Panel` on. Written by **Information → Info Panel → Persist in Pin Mode**.
- `hover_chrome_transparency`: hand-edited `config.ini` setting for the translucent `chrome_bar_transparent` bar, `0` (solid) to `100` (fully see-through); default `25`. Clamped to `0`–`100` on read. The opaque `chrome_bar` ignores it.
- `pin_double_click_center` / `pin_double_click_reset_size`: what a double-click on a pinned window does. Both default `true`: the window is put back to the size its kind's scaling setting asks for, and in the middle of the screen it stands on. Off, either half is left out — with the size reset off, a hand's own size stands and the double-click is the move alone.
- `pin_update_enabled`: whether a pin that is up is shown the file picked next, by click or by keyboard, without moving the window. Default `true`.
  - Off, the pin keeps the file it was taken up on until it is closed — a pin is also a window to read in, and one that swapped its file out from under the hand on every keystroke would be unreadable.
  - The keyboard half follows Explorer, so it is inert while a pinned window holds the keyboard — click back into the listing and it resumes.
- `pin_update_on_hover`: whether that following includes the pointer's own hover, or only what a click or a key asks for. Default `false`; greyed in the tray while `pin_update_enabled` is off.
- `pin_update_move_to_top`: whether a file an update shows also puts the pin at the top of its own band, without taking the keyboard from the listing. Default `true`; greyed in the tray while `pin_update_enabled` is off.
- `pin_nav_image` / `pin_nav_video` / `pin_nav_audio` / `pin_nav_others`: what the caption's **Previous** and **Next** buttons step through, by the walk's anchor — the first file pinned. Image, Video and Audio default to `category`, Others to `all`.
  - `all` is every file this build can preview, so a video steps to the sound beside it.
  - `category` narrows the walk to the anchor's category — image, video, audio, or the anchor's own kind for Others, where a camera raw is a picture and a book is a document.
  - The walk is the folder the pin was taken up in and no subfolder of it, is in the order the Explorer listing is showing, wraps at both ends, and is held per folder, read on the first press rather than when the pin is taken up.
  - A file it reaches that the window cannot show is stepped over, and the walk is bounded by the folder: each other file is offered at most once, so a folder of nothing this build can read ends the walk instead of going round for ever.
  - A file holding only the old `pin_nav_file_types` seeds all four with it; a file written before any of them existed walks as the fresh defaults do.
- `pin_ctrl_right_click_menu`: whether a plain right-click on a pinned window navigates instead of opening its menu — the left ninth of the frame to the previous file, the right ninth to the next, the middle toggling between maximized and the box before it — with the menu asked for by `Ctrl`+right-click. Default `false`, which is the menu on a plain right-click, as it always was. The caption, a sound's whole card, a pinned page of text or archive listing, and the band of a pin handed whole to the PDF viewer always ask for the menu, a seek bar keeps its own press, and a model's picture stays the model viewer's.
- `pin_open_key`: the key that opens the file a focused pin is showing in its default app and closes the pin — except a detached window, which stays up. Default `enter`, by the same spellings `pin_key` and `toggle_key` accept (`ctrl+enter`, `f5`, alternatives with commas). While a sound's playlist band has a row picked, `Enter` still plays that row; the open key takes it only where no row is picked. A rebound key is answered where the pin's own window holds the keyboard; over a player's window only the plain `enter` spelling opens.
- `pin_out_of_focus`: what a normal pin does when it loses the focus it held. `nothing` (default) leaves it standing where it was put; `close` takes it down on the tick the foreground moves off it, or on the first mouse press outside every window of it even if it was never clicked into. A pin taken up with the hand still in the Explorer listing never held the foreground, so under `close` a click on another item or toolbar there, another program or the desktop closes it too, while a key-driven pick in the listing still reaches **Update Preview**. A pin taken up by the pin key is not closed by the press that made it, and a pin collapsed into its bubble or the taskbar, and a detached window, are never closed by it. The tray's **Pin Mode → Out of Focus** writes it.
- `pin_out_of_focus_affect_always_on_top`: whether `close` also closes a pin whose **Always on Top** row is on. Default `false`; it says nothing under `nothing`, so the tray greys it unless `close` is chosen.
- `pin_shortcuts_mode`: where the pin key may answer a pin that does not hold the keyboard: `in_focus_only` (default) only while the pin itself holds the keyboard, a focused bubble, or the pin follows an item focused in the file view of a supported listing in front (`pin_update_enabled`, the **Follow Selection** row) — on mouse clicks and keyboard picks alike, never a press or focus in the listing's toolbar, navigation pane, address or search bar, title bar or an empty folder, `explorer_only` only while Windows Explorer or another supported file listing is in the foreground, or `global` from wherever you are working. Raising a pin from a hovered file in a foreground listing still works in **Explorer Only** and **In-Focus Only** alike, and every mode applies in **Pin Mode Only** and **Both Mode** alike; a detached window is never answered. The tray's **Pin Mode → Shortcuts** radio trio writes it.
  - `pin_shortcuts_global_mode` / `pin_shortcuts_explorer_only`: the trio's older switches, kept in step with `pin_shortcuts_mode`. A file whose `pin_shortcuts_global_mode` is `true` still reads as **Global Mode** however the mode stands, since the menu and the press read one answer; `pin_shortcuts_explorer_only` is the other answer's mirror and changes nothing on its own.
- `pin_shortcuts_global_mode_affect_always_on_top`: whether the mode in force also answers an **Always on Top** pin that does not hold the keyboard. Default `true`; a detached window is never reached whatever it says.
- `pin_shortcuts_prioritize`: whether the pin key wins over a Space shortcut the file on screen has — a video's or a sound's play/pause, a Chromium document page's own Space scroll. Default `false`, so the file's own shortcut stays in charge; the find bar's and the playlist band's search fields keep typing a space either way.
- `pin_zoom_bounce_ms` / `pin_zoom_bounce_gate` / `pin_zoom_bounce_speed_ms` / `pin_zoom_bounce_power`: the landing a wheel zoom out ends with — how long the image takes to swing back to its place (`100` default), whether the swing past its place is on (`true` default), how fast it snaps back (`0` default), and how far past it drifts as a share of the offset it is coming home from (`0.04` default). A hand-edited value past the ceiling is reduced to it.
- `pin_minimize_to`: where a pin put away by the window's own **Minimize** button goes. `bubble` (default) leaves the round bubble on the desktop and keeps this app out of the taskbar; `taskbar` takes the window off the screen and shows this app's own taskbar button — named for the pinned file and wearing this app's icon, its hover holding the pin with **Previous**, **Play/Pause** and **Next** for a film or a sound — which brings the pin back where it stood when clicked and closes it on a right-click. Read when the button is pressed, so a change reaches the next minimize; a file written before this setting existed is read as `bubble`.
- `pin_scaling_mode`: what a pin's window does with its size when it swaps files — a click, a keyboard pick or a **Previous**/**Next** step. `until_resized` (default) keeps the bound a hand gave the window, so a window pulled to a size stays that size however many files it walks; `use_scaling_settings` drops it, so every swap is laid out afresh at the size the file's kind's scaling setting names. A file written before this setting existed is read as `until_resized`.
- `pin_pause_video` / `pin_pause_audio`: whether a pin put away into its bubble or the taskbar holds what it was playing where it stands, and starts it again at the second it stopped at when the window comes back up. Both default `true`. They are two switches because a video and a sound are two different things to want quiet.
- `follow_cursor`: `true` = Follow Cursor; `false` = Best Position.
- `avoid_mode`: `filename` default, `filename_column`, `details`, or `off` — what the preview avoids.

### Scaling

- `preview_scale`: `fit`, a share of the display's fitted size (`screen 75`, `screen 50`, `screen 25` or `screen 10` — the display fitted to the media, reduced to that share of it), or a share of the picture's own size (`25`–`400`). Default `100`.
- `video_scale`: same for video. Default `100`.
- `audio_scale`: the share of the display a sound's card is laid out over — `25`, `20`, `15`, `10`, `7` or `5`. Default `10`. The whole card scales with the share (font, height, width), so it's the `10%` card uniformly smaller or larger, and `Text Size` no longer resizes it. A hand-edited value is sanitized rather than fatal: `100` or more reads as `100`, `0` reads as `10`, an unrecognized value is ignored.
- `bypass_placement`: `true` sizes every hover preview against the whole work area and drops **Position** and **Avoid** from placement, so a share is of the screen rather than of the quadrant the preview would have landed in; the preview still keeps clear of the pointer, in the largest half of the display that allows. Default `false`.
- `animated_scale`: same for animated GIF, WebP, or PNG — and for an animated JPEG XL, which is played as a picture rather than as a video. Default `100`. Still GIF/PNG follow `preview_scale`.
- `vector_scale`: percentage or `fit`, based on the screen. Default `fit`; `100` or more reads as `fit`. Covers all Vector drawings. Old `svg_scale` is ignored and removed.
- `text_scale`: how much of the screen a text preview box may take when it opens, for plain text, code, and Markdown. Default `fit`; `100` or more reads as `fit`. `Text Size` still scales the text inside that box.
- `ebook_scale`: PDF page scale against the screen. Default `fit`; `100` or more reads as `fit`.
- `document_scale`: document page scale against the screen. Default `fit`. A workbook's fallback bitmap keeps its own size and is never enlarged.
- `font_scale`: font preview scale against the screen. Default `50`; `fit` means all of it; `100` or more reads as `fit`.
- `design_scale`: design document scale against the screen. Default `fit`.
- `model_scale`: 3D model scale against the screen — how much of the display the picture f3d draws of a scene is given. Percentage of `fit`, default `fit`; `100` or more reads as `fit`, since a scene has no size of its own to take a share of.

### Fonts

- `ttc_face`: which face of a `.ttc` is drawn. `1` is first, max `10`. The heading shows which face came out.

### Backgrounds

- `image_background`: `checkerboard` default, `black`, `white`, or `transparent`. Also used for PDF pages, painted text frames, and document pages. Old `transparent_background` is ignored and removed.
- `font_background`: `white` default, `black`, `checkerboard`, or `transparent`.
- `dds_background`: `white` default or `black`, and only those two. Any other value reads as `white`.
- `vector_background`: `checkerboard` default, `white`, `black`, or `transparent`. Used for SVG pages and metafiles. Old `svg_background` is ignored and removed.
- `html_background`: `white` default, `black`, or `checkerboard`, and only those three — a page is drawn on a page, so transparency is not one of the backdrops it is offered. Used for a page of HTML previewed by `render_html`, run or not; any other value reads as `white`.
- `design_background`: `checkerboard` default, `white`, `black`, or `transparent`.
- `zoom_background`: `black` default, `white`, or `checkerboard`, and only those three — the band a hand carries a zoomed picture off its window is the window's to fill rather than a hole to look through, since a layered window is hit-tested by the shape of its pixels. Asked of a zoomed picture with no transparency in it: a picture with a transparent pixel keeps its own kind's backdrop (`image_background` — **Background → Image**), see-through included. Any other value reads as `black`.

### Old or removed names

- `magick_preview_enabled` and `peazip_preview_enabled`: not read. ImageMagick pictures use `image_preview_enabled`; PeaZip archives use `archive_preview_enabled`.
- `libre_preview_enabled` and `libre_scale`: gone. Use `document_preview_enabled` and `document_scale`.
- `office_cache_mb` and `libre_cache_mb`: gone. Use `document_cache_mb`. If both old ones exist, the larger is read once, then both are removed.
- `text_preview_full_mode`: gone. A pinned text preview comes up in full mode instead, so it scrolls and its text can be selected and copied.
- `pin_nav_file_types`: gone. Use `pin_nav_image`, `pin_nav_video`, `pin_nav_audio` and `pin_nav_others`; a file holding only the old key seeds all four with it.
- `video_jump_enabled` / `audio_jump_enabled`: gone. Use `video_loop` / `audio_loop`.
- `pin_mode_video_jump_enabled`, `pin_mode_audio_jump_enabled`, `pin_mode_video_jump`, `pin_mode_audio_jump` and `pin_mode_audio_loop`: gone, replaced by `pin_mode_video_end_of_file`/`pin_mode_audio_end_of_file` beside `pin_mode_video_shuffle`/`pin_mode_audio_shuffle`. A file holding one is read once into the settings that replaced it — `…_jump_enabled = false` as `pause`, `…_jump = shuffle` as `continue` with shuffle on, an old `…_loop` as `continue` — and the retired keys are dropped on the next save.
- `libreoffice_idle`: no longer written. Read once into `office_engine_idle` where that key is absent, not read where both are named, and dropped on the next save.
- `office_engine_persistent`, `libreoffice_persistent` and `webview_persistent`: no longer written and read only once — `false` reads as `away`, `true` as that engine's `*_idle`, or `indefinitely` where it names nothing — and a save drops them.
- No `magick_idle`, `peazip_idle`, or `calibre_idle`. ImageMagick, PeaZip, and Calibre are converters, not engines kept open. A second hover usually costs only a cache hit.

### Extension list behavior

- A deleted `extensions=` line or whole section comes back with built-in entries.
- An `extensions=` line left empty stays empty.

