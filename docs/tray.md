# System Tray Menu

`(Default)` marks the value a fresh install uses. The check or radio mark shows the current value.

## Enable Preview

Turns the toggle key's switch on or off. The switch controls the gate selected by **Preview Mode** and **Toggle Key**: the hover gate in hover modes, the pin gate in Pin Mode Only, or the chosen target in Both Mode. The row shows the shortcut that does the same from anywhere, such as `Enable Preview (F7)`.

## Pin Mode

Everything about pinned previews is here. The pin key is shown on **Preview Mode → Pin Mode Only**, and is `Mouse3, Space` by default.

### Pin key and pinned window

- Press the pin key on a preview to turn it into its own window. The window has a caption, can be moved and resized, stays on top unless Always on Top is off, and stays open when the pointer leaves.
- The caption has **Previous**, **Next**, **Open With**, and **Open With...**, then the **Always on Top** pin mark and **Detach Window**, with the window controls **Minimize**, **Maximize**, and **Close** at the right. Document pins also have **Full Mode** between **Next** and **Open With**.
  - **Previous** and **Next** step through files in the folder where the pin started, in Explorer's order. Files that cannot open are skipped. With **Shuffle** on, a forward step picks a random file of the same kind; a step back returns to the previous file.
  - **Open With** opens the file in its registered Windows app. **Open With...** lets you pick another app.
  - **Full Mode** switches this pin between the single-page preview and the full PDF viewer. It does not change the tray setting. The button label and highlight show which mode is active and which mode a click will switch to.
- Right-click opens the pin's menu: close, **Next File**, **Previous File**, **Pause on Minimize** for media, **To Bubble**, **To Taskbar**, and **Close**. Document pins have a **Preview Mode** or **Full Mode** row at the top to switch only that pin. The menu also has **Details...** at the bottom: a card with general file facts and sections for enabled metadata. Text pages add **Select All**, **Copy**, **Find**, and **Find Next**. Sound cards have their own menu.
- Resize the window by dragging its edges. Pictures, videos, and rendered pages keep their shape. Documents and listings fit the new box. A sound card keeps the **Audio** size, and a video in FFmpeg's player does not resize.
- For pictures, the caption and controls are drawn over the picture and fade in when the pointer enters over the active strip. Browser-drawn pages and specimens behave like pictures. HTML with **Render HTML** runs in front, so its caption keeps its bands.
- Scroll over a pinned picture to zoom it. The window grows around the picture, then the picture zooms around the cursor. Scrolling out reverses the zoom with a small bounce, and an off-center picture returns with a swing.
- A pinned video has a transport bar: play/pause, seek bar, two clocks, and volume. The volume changes in `5%` steps and glides to the new level. For FFmpeg playback, seeking restarts the player at the new position, and volume uses its Windows mixer.
- A pinned sound card has **Previous**, **Play/Pause**, **Next**, and **Volume**, plus **Playlist**. Its top corner shows the four window buttons — **Always on Top**, **Detach Window**, **Minimize**, and **Close** — while the pointer is near them.
  - `Space` pauses and resumes from the same position. Click the progress bar to seek.
  - The beat mark beside the name follows the bass band set by `beat_hz`, and `audio_mark_offset_y` moves it.
  - The **Playlist** band lists the folder's sounds in walk order with names and track details. `Up`/`Down` move the highlight; `Return` plays the highlighted row. Mouse wheel moves three rows, and the band can be resized. State and height are kept for the run.
  - Right-clicking the sound card opens a menu with playback controls, **Shuffle**, **End of File**, **Hover Seek**, and **Pin Mode Seek**. Below a rule are **Open in Default App**, **Open With...**, and **Open Path**. The first two close the pin. **Open Path** opens the folder with the file selected and leaves the card playing. If you right-click a playlist row, these file actions apply to that row.
- A pinned text preview opens in full mode. Click inside it to give it the caret, then use arrows, `Page Up`/`Page Down`, `Home`/`End`, and `Ctrl`+arrows. `Shift` extends the selection. `Ctrl+A` selects all, `Ctrl+C` copies, and `F3` finds the next match. `Ctrl`+wheel changes text size. Click the caption to return the arrow keys to the folder; the caret and selection stay where they were.
- A pinned video's own volume belongs to that pin. It only changes **Volume → Video** when **Remember Level** is on. A detached window always has its own volume and never changes tray settings.
- **Maximize** fits the window to the screen.
- **Detach Window** moves the pin into its own process. The file stays on screen, and clicks, hovers, or keys in the folder do not reach it. All pin features still work, except engine idle timers. You can open as many detached windows as you like under the app's one taskbar button. Closing the app closes all of them; closing one leaves the rest open. Its own Detach row is disabled.
- Double-click resets the window to its kind's scaling size and centers it on its screen. Both halves can be turned off in `config.ini`.
- **Minimize** sends the pin to the desktop bubble or the taskbar button, as set under **Minimize**. A film bubble keeps showing the film, or its paused frame. Right-click the bubble for playback controls, **Pause on Minimize**, and close options. Clicking the bubble restores the pin.
- Click a pin to give it the keyboard. Arrow keys then step files, and `Escape` closes it. The pin key closes it too, or restores a collapsed bubble. **Pin Mode → Shortcuts** controls where this works when the pin does not have focus.

### Always on Top

- **Enable** — On by default. Keeps pins above other windows. Off makes them normal windows that can be covered. The caption's pin mark changes the same setting. Every pin also gets the app's taskbar button while open.
- **Shared Across Windows** — Off by default. When on, Always on Top applies to detached windows too. When off, each detached window keeps its own setting.

### Shortcuts

Where the pin key can act on a pin that does not have focus:

- **Global Mode** — From any app.
- **Explorer Only** — While Explorer or another supported file list is in front.
- **In-Focus Only** (default) — Only when the pin has focus, its bubble has focus, or it follows the selected item in a supported file list.
- **Prioritize Shortcuts** — Off by default. Makes the pin key win over Space shortcuts in the preview, such as play/pause or PDF scrolling. Search fields keep typing spaces.
- **Affect Always On Top** — On by default. Whether the shortcut mode also reaches always-on-top pins that do not have focus.

Detached windows are never reached by these shortcut modes.

### Out of Focus

What a normal pin does when it loses focus:

- **Nothing** (default) — Stay where it is.
- **Close** — Close when focus moves away or when you click outside the pin. This includes clicking in Explorer after pinning from a hover. It never closes on the pin key press that created it, nor for a bubble, taskbar-minimized pin, or detached window.
- **Affect Always On Top** — Off by default and disabled unless **Close** is selected. When on, out-of-focus closing also applies to always-on-top pins.

### Update Preview

- **Follow Selection** — On by default. Clicking or selecting another file in the folder updates the open pin in place instead of opening a second preview. Files that cannot be shown leave the current file in place. Keyboard following pauses while the pin has focus. A sound card updates to the new file.
- **Move to Top** — On by default. Brings the pin to the front of its window band without taking focus from the folder. Disabled when Follow Selection is off.
- **On Hover** — Off by default. Also updates the pin from pointer hover. Disabled when Follow Selection is off.

### Minimize

- **To Bubble** (default) — Collapses the window into a draggable round bubble on the desktop, with no taskbar button normally. A bubble hidden by Show Desktop is shown in the taskbar until restored.
- **To Taskbar** — Hides the window and shows the app's own taskbar button, named for the pinned file. Its hover preview shows the pin, with **Previous**, **Play/Pause**, and **Next** for video and audio. Click restores the pin; right-click closes it. Every pin also shows this taskbar button while open.
- While a pin is minimized either way, new hover previews are held back until it is restored.
- **Pause on Minimize** is under **Preview Settings → Video** and **Preview Settings → Audio**, because it applies separately to video and audio.

### Scaling

- **Until Resized** (default) — Keep the window size you gave it when it switches files.
- **Use Scaling Settings** — Fit the window again for each new file using that kind's scaling setting.

### Navigation

Sets what **Previous** and **Next** step through. There are four anchors: **Image**, **Video**, **Audio**, and **Others**. Each can use **All Files** or **Same Category**.

- The walk is based on the first file pinned. Image, Video, and Audio default to **Same Category**. Others defaults to **All Files**.
- **All Files** includes every previewable file in the folder where the pin started, in Explorer order. A video can step to a sound.
- **Same Category** limits the walk to the anchor's category, or the same kind for Others. Camera RAW counts as an image; a book counts as a document.
- The walk does not enter subfolders, wraps at both ends, skips files that cannot open, and does not repeat files endlessly. A file picked elsewhere starts a new walk.
- **Previous** and **Next** work even when **Update Preview** is off.
- Arrow keys step the same way after you click the pin. On a pinned text page, a click inside gives arrows to the caret; click the caption to return them to the folder. `Space` pauses or resumes a sound, and `Escape` closes the pin.

### QoL

- **Plain Right Click Navigates** — Off by default. When on, a plain right-click navigates the pin: left ninth goes to the previous file, right ninth to the next, and the middle toggles maximize. Use `Ctrl`+right-click for the menu. Captions, sound cards, text and archive pages, and Full Mode PDF pages still use right-click for the menu. Seek bars and 3D model viewers keep their own controls.

## Preview Mode

Controls what the app may show. Changing the mode turns both default gates back on.

- **Both Mode** (default) — Hover previews and pins.
- **Hover Preview + Promotion** — Hover previews. The pin key promotes a hover that is on screen, or one that finishes loading. With nothing on screen, the pin key does nothing.
- **Hover Preview Only** — No pinning.
- **Pin Mode Only** — No pointer hover previews. The pin key pins the file under the pointer, loading its preview when needed. The row shows the current pin key, such as `(Space, Mouse3)`.
- **Trigger Key (Alt)**:
  - **Enable Trigger Key** — Whether the trigger key is watched.
  - **Affect Pin Mode** — Off by default. When on, holding the trigger key also closes pinned previews in disable mode.
  - **Hold to Disable Preview** / **Hold to Enable Preview** — What holding the trigger key does.
- **Toggle Key (F7)** — What the toggle key flips. Disabled outside Both Mode, where there is only one gate.
  - **Toggle Both Modes** — Flip both gates together.
  - **Toggle Hover Preview Only** (default) — Flip only the hover gate.
  - **Toggle Pin Mode Only** — Flip only the pin gate.

## Preview Types

Turn each preview type on or off: **Image**, **Video**, **Audio**, **Text**, **Ebook**, **Archive**, **Document**, **Vector**, **Font**, **Design**, and **3D**.

- Turning a type off does not erase its extension list. Turning it back on restores those files.
- One switch covers both built-in previews and engine-drawn previews:
  - Camera RAW uses **Images**.
  - Office and LibreOffice documents use **Document**.
  - PeaZip archives use **Archive**.
  - Calibre books, PDF pages, and comic pages use **Ebook**.
  - 3D models use **3D**.

## Preview Settings

Settings for each preview type. The volume level is shared under **Volume** instead.

### General

Enables previews in other file lists:

- **Enable in Browse Dialogs** — On by default. Previews in Windows Open/Save dialogs. Written `browse_dialog_preview_enabled`.
- **Enable in Everything** — On by default. Previews in voidtools Everything results. Rows with no folder path cannot be resolved. Written `everything_previews`.
- **Enable in Q-Dir** — On by default. Previews in all four Q-Dir panes. Written `q_dir_previews`.
- **Enable in rustyfiles** — On by default. Previews in rustyfiles, including split windows. Written `rustyfiles_previews`.
- **Enable in Arke** — On by default. Previews in Arke, including search panes. Written `arke_previews`.
- **Enable in GPUI App** — Off by default. Previews in other GPUI apps, such as Zed, when they expose a file path. Written `gpui_app_previews`.

### Video

- **Subtitles** — Whether to read and extract embedded subtitle tracks. The **General** disk cache controls their storage; `0` disables subtitle extraction. When mpv is the active player, the row reads **Subtitles (MPV)**; mpv loads embedded tracks and nearby `.srt` files itself, so no extraction is needed and the pinned `T` key does not apply there.
- **Loop** — On by default. Hovered videos repeat.
- **Pin Mode**:
  - **Pause on Minimize** — On by default. Pause when minimized and resume from the same second when restored.
  - **Shuffle** — Off by default. Forward steps in a pinned walk pick a random file of the same kind. Back returns to the previous file.
  - **End of File** — What a pinned video does at the end: **Loop** (default), **Pause** at the last frame, or **Jump** to the next file in the walk. **Shuffle** decides whether the next file is adjacent or random.

### Audio

- **Loop** — On by default. Hovered sounds repeat.
- **Seek** — Where a hovered sound starts: **Remember** (default), **From the Start**, **From the Middle**, or **Random**. Remembered positions are kept under `%TEMP%\rust-hover-preview\audio` across restarts. Nothing is remembered in other modes. Videos always start from the beginning.
- **Pin Mode**:
  - **Pause on Minimize** — On by default.
  - **Shuffle** / **End of File** — Same behavior as video, applied to sound walks.
  - **Seek** — Where a pinned sound starts: **From the Start** (default), **Remember**, **From the Middle**, or **Random**.
  - **Playlist**:
    - **Always Open Playlist** — Off by default. Open the playlist band when a sound is pinned. It opens at your last height and closes when you put it away until a new sound is pinned.
    - **Camera Follows on Seek** — On by default. Steps and next-file actions scroll the playlist to the new row. Off keeps the current scroll.

### Text

- **Font Size** — Text size from `70%` to `400%`, anchored at `100%` on a 1080-pixel-tall screen. The same percentage takes the same share of the screen on higher resolutions. Archive lists follow this size.
- **Markdown** — **Rendered** or **Source**.
- **Render HTML** — Off by default. When on, `.htm` and `.html` files run as pages in the browser engine. Forms, popups, navigation, and fetching linked content are blocked. Only HTML pages can be clicked and typed into; SVG and fonts are still drawn as images. Without the browser engine, HTML falls back to text.
- **Preview All Extensionless** — Off by default. Preview files with no extension as text. The built-in names list (`LICENSE`, `Makefile`, `.gitignore`, and similar) always applies. Folders are never previewed as text.
- **Don't Preview Secret Files** — On by default. Refuses secret and credential files instead of previewing them as text. Blocks `.env` variants, private keys and credential files, key and certificate stores, VPN and password database files, and credential folders such as `~/.ssh` and `~/.aws`. Public keys (`*.pub`) and template files such as `.env.example` are still previewed.

### Image

- **Apply Metadata** — Six switches: **EXIF** (on by default), **IPTC**, **XMP**, **C2PA**, **ICC Color Profile**, and **MakerNotes** (off by default). Enabled families are read, shown on a pin's **Details...** card, and applied to the picture. Only EXIF or XMP orientation and ICC-to-sRGB conversion change pixels. Changing EXIF, XMP, or ICC clears the relevant cached image. C2PA is shown but not called verified.
- **Pin Mode**:
  - **Shuffle** — Off by default. A forward step picks a random picture of the same kind.
  - **Zoom Background** — **Black** (default), **White**, or **Checkerboard**. Fills the window when a zoomed picture is dragged away from the center. Pictures with transparent pixels keep **Background → Image** instead.

### Document

- **Pin Mode**:
  - **Full Mode** — On by default. Pinned PDFs and fully converted documents open in WebView2's PDF viewer, with scrolling, search, selection, and zoom. Documents converted whole by LibreOffice, ONLYOFFICE, ArtCraft, Calibre, or Microsoft Office open from their cached PDF; Word and PowerPoint export the whole document, and Excel prints every sheet where a printer is installed, so without one an Excel pin keeps the hover's first page. Off shows the same single page as hover previews. This setting only affects new pins; an open pin can switch modes from its own menu.
  - **Get Focused** — On by default, disabled when Full Mode is off. Gives the PDF viewer keyboard focus when a pin appears or resumes. Off keeps arrow keys walking the folder while the wheel still scrolls the page.
  - **Full Mode in Solo Pin Mode** — Off by default, disabled when Full Mode is off. In a solo pin mode (hover previews cannot open, only manual pinning), new document pins open as a single page unless this is on. A solo pin mode is Pin Mode Only with the pin gate on, or Both Mode with the hover gate off and the pin gate on.

## Timing

- **Prioritize Keyboard** — On by default. While you use the keyboard in Explorer, a stationary pointer does not open its own preview. Moving the pointer, scrolling the wheel, or changing folders gives control back to the pointer. Off makes pointer hover always win.
- **Hover Delay** — How long the pointer rests before previewing. `0 ms` (default) to `1000 ms`.
- **Rehover Delay** — Wait before the same file can preview again. Default `200 ms`.
- **Settling Delay** — How still the pointer must be before previewing. Default `0 ms` previews new files while the pointer is moving. Keyboard previews ignore this.

## Placement

- **Position** — **Best Position** (default) or **Follow Cursor**.
- **Avoid** — **Nothing**, **Filename** (default), **Filename Column**, or **Details**. Keeps the preview off the relevant part of the item. Keyboard previews have no pointer, so **Nothing** acts like **Filename**.

## Scaling

- **Bypass Placement** — Off by default. Sizes hover previews against the whole screen and ignores Position and Avoid. The preview still stays clear of the pointer, in the largest open half of the screen. Keyboard previews are centered in the work area at their full share. Pins are not affected.
- **Image** — **Fit to Screen**, screen shares (`75%`, `50%`, `25%`, `10%`), or own-size shares (`400%` to `25%`). Default `100%`.
- **Video** — Same shares. Screen shares use the display's fitted room, so a video smaller than the screen can fill it. Default `100%`.
- **Animated** — Same shares for animated GIF, WebP, PNG, and animated JPEG XL. Still GIF and PNG use Image. Default `100%`.
- **Audio** — `25%`, `20%`, `15%`, `10%` (default), `7%`, or `5%` of the display. The whole card scales, including text and seek bar. Text Font Size does not resize it.
- **Vector** — **Fit to Screen** (default), or `75%`, `50%`, `25%`, `10%` of the display.
- **Text** — Maximum box size for text, code, and Markdown: **Fit to Screen** (default) or screen shares. Short files still use a smaller box. The font size is separate.
- **Ebook** — **Fit to Screen** (default) or screen shares for PDF pages, comic pages, and converted e-books.
- **Document** — Screen shares for rendered document pages. A workbook fallback bitmap is never enlarged.
- **Font** — Screen shares for font specimens. Default `50%`.
- **Design** — Screen shares for design documents. Default **Fit to Screen**.
- **3D** — Screen shares for f3d models. Default **Fit to Screen**. A 3D scene has no natural size, so this applies to the next hover or pin.

## Information

- **Verbosity** — Facts shown beside a file's name:
  - **Hover Preview** — **Standard** (default): category, size, video length, and pixel dimensions. **Verbose** adds aspect ratio, video codec, frame rate, average bit rate, image bit depth and pixel format, EXIF line, and modified date. **More Verbose** adds created and accessed dates and metadata rows.
  - **Pin Mode** — **Filename Only**, **Standard** (default), or **Verbose**. Hovering the caption facts shows the full text in a tooltip. Right-clicking the caption facts offers **Copy Path**, **Copy Filename**, and **Copy Details**.
- **Chrome Bar** — Normal opaque title bar above a hover preview, without buttons. It reduces the space for the preview.
- **Chrome Bar (Transparent)** — Translucent pin-style bar over the preview, without buttons. It does not reduce the preview. Set transparency under `hover_chrome_transparency` in `config.ini`, from `0` to `100`, default `25`.
- **Info Panel** — A themed panel beside or around the hover preview showing the file name and hover facts with labels. Space is reserved for it, so the preview scales alongside it. Options:
  - **Persist in Pin Mode** — Off by default. Keep the panel with the pin when pinned, updating it for new files. Its text can be selected and copied with `Ctrl+C`. Right-click it for the pin menu with **Copy Details** at the top. Dragging the panel moves the pin and panel together. Turning this on turns the hover Info Panel on.
  - **Position** — **Best** (default), **Top**, **Bottom**, **Left**, or **Right**. Best keeps the most room for the preview. Turn the panel on automatically when you pick a side.
  - **Columns** — **Horizontal** applies above or below the preview: **Single Line** (default), or One to Five Columns. **Vertical** applies to a side panel: One Column (default) to Five Columns. A side panel narrows columns when space is tight, then shrinks the preview instead of covering the pointer.
- **None** (default) — No hover chrome.

## Background

- **Image** — **Checkerboard** (default), **Transparent**, **Black**, or **White**.
- **Vector** — Same options for SVG and vector files. Default **Checkerboard**.
- **HTML** — **White** (default), **Black**, or **Checkerboard**. Transparency is not offered.
- **Font** — **White** (default), **Transparent**, **Black**, or **Checkerboard**.
- **DDS** — **White** (default) or **Black**. Transparency is not offered.
- **Design** — Same as image backgrounds. Default **Checkerboard**.

## Volume

One menu with a **Video** half and an **Audio** half. Each has **Normalize (Expensive)** and **Remember Level**, then volume levels.

- **Normalize (Expensive)** — Measures loudness and brings it to `-14 LUFS`. Disabled without FFmpeg.
- **Remember Level** — On by default. Remembers the level you set.
- **Video** — `100%` down to `0%`, loudest first. Default `0%`, so hovered videos start silent.
- **Audio** — The same levels. Default `10%`. A sound at `0%` still shows its card.

## Performance

- **Disk Cache** — Temporary file limits, from `0 MB` up to `128 GB`:
  - **Document** — Rendered document pages. Default `256 MB`.
  - **Image** — Pictures developed by ImageMagick. Default `512 MB`.
  - **General** — Extracted subtitle tracks and cached sound information. Default `128 MB`. At `0`, subtitles are not extracted and sounds are read again each time.
- **Memory** — RAM limits:
  - **Respect Away Timer** — On by default. When the Engine Away Timer fires, memory caches are released as well. Visible pins keep their data until closed.
  - **Decode Budget** — `512 MB` to `16 GB`, default `1 GB`. Files above the limit show no preview.
  - **Image** — Decoded image frames in memory, `0 MB` to `16 GB`, default `128 MB`.
  - **Animated Image** — Held frames for pinned animations, `64 MB` to `8 GB`.
  - **Others** — Shared cache for parsed text pages, archive listings, and large ImageMagick results. `0 MB` to `16 GB`, default `128 MB`. Oldest items are removed first.
- **Explorer Poll** — How often to check Explorer while a folder has focus: `15 ms` (default), `31`, `47`, `63`, or `78 ms`. Lower reacts faster; higher uses less CPU.
- **Hardware Acceleration (MPV Only)** — On by default. Lets mpv decode video on the graphics card. It does not affect FFmpeg or the bubble frame reader. Without mpv, it is disabled and read as off.

## Engine

- **Away Timer** — How long the app can go without a hover, preview, or pin before releasing `Until Away` engines: `15 seconds`, `30 seconds`, `1 minute` (default), `5 minutes`, `10 minutes`, `30 minutes`, or `1 hour`. The clock starts from your last activity, not from the last reachable Explorer window. It is also the maximum idle time for one engine.
- **Video Engine** — Which engine plays videos:
  - **Best** (default) — mpv if installed. Otherwise, with FFmpeg installed, the Windows media engine for videos up to 3.2 megapixels and FFmpeg for larger or unmeasured videos. Without either, the media engine alone.
  - **MPV** — mpv only. Its submenu lists detected `mpv.exe` copies, **Not detected** if none, and `(…)` to pick one. Choosing a path also selects MPV.
  - **FFmpeg** — FFmpeg only. Its submenu lists detected `ffplay.exe` copies, **Not detected** if none, and `(…)` to pick one of `ffmpeg.exe`, `ffplay.exe`, or `ffprobe.exe`. The folder must contain all three, and the folder's `ffplay.exe` is stored. Choosing a path also selects FFmpeg.
  - **Native** — Windows media engine only.
  - **Native (FFmpeg above 3.2MP)** — The size rule above, chosen plainly. Disabled without FFmpeg.
  - **Fallback** — On by default. A chosen engine that cannot play a file may try the allowed others: MPV can try both, and Native and FFmpeg can try each other. Off makes the chosen engine stand alone.
- **Office Engine** — Which engine renders Office files:
  - **Microsoft Office** (default) — Uses the installed Office app and falls back to LibreOffice. Disabled if no Office app is registered.
  - **LibreOffice** — Draws all Office documents. The submenu lists detected `soffice.exe` copies and `(…)` to pick one. Choosing a path selects LibreOffice.
  - **ONLYOFFICE** — Uses ONLYOFFICE Document Builder for all Office documents. Same path submenu behavior.
  - **ArtCraft** — Uses WordCraft for text documents, GridCraft for workbooks, and DeckCraft for presentations. **Enabled** makes ArtCraft active. Its member submenus only choose each program's `.exe`; picking one does not activate ArtCraft. Choosing another Office engine turns ArtCraft off.
  - **Fallback** — **Best** (default) tries Microsoft Office, LibreOffice, ONLYOFFICE, WordCraft, GridCraft, and DeckCraft in order and uses the first installed engine that reads the file. A named engine is used alone. Installed status is checked; missing engines are disabled. An old WordCraft-only value is read as ArtCraft.
- Engine idle times (TTL) all use the same choices: `Indefinitely`, `1 hour`, `30 minutes`, `10 minutes`, `5 minutes`, `1 minute`, `30 seconds`, `Never (0 seconds)`, and **Until Away** (default).
  - **Office Engine TTL** — Keeps Microsoft Office and LibreOffice warm between previews. A warm LibreOffice renders faster, at the cost of a few hundred MB of memory. `Never (0 seconds)` starts a fresh engine for every document.
  - **WebView2 TTL** — Keeps the browser used for SVG and fonts warm. Disabled without WebView2.
  - **WebView2 PDF TTL** — Keeps only the browser environment used by pinned Full Mode PDFs warm after the last viewer closes. Viewer windows still close with their pins. Disabled without WebView2.
  - **MPV TTL** — Keeps mpv warm between videos. A pin that takes over the player keeps it while open. Disabled without mpv.
  - **F3D TTL** — Keeps a hover's f3d viewer warm after the hover ends, so the same model opens again without a new launch. Disabled without f3d.
  - ImageMagick, PeaZip, and Calibre have no TTL. They run and exit on demand.

## Components

Shows what this machine has under **Videos**, **Audio**, **Images**, and **Engines**. Missing items show a cross; choosing one can open its download page where the README provides one.

- **Install** appears only when `winget` is available. It lists missing engines the app can install: mpv, FFmpeg, LibreOffice, WordCraft, GridCraft, DeckCraft, ImageMagick, PeaZip, Calibre, and f3d.
- Choosing an install asks once, then opens a console showing the `winget` command. Installation runs without administrator rights; installs happen one at a time. If the first attempt fails, the window refreshes winget's sources and tries once more. A failure stays visible with the exit code. System-wide packages may raise their own UAC prompt.
- Office has no Install row. Microsoft's Office installer needs a tenant licence, so the row opens Microsoft's page instead.

## Custom Preview

Use your own programs as previewers, one preset per program. A file claimed by an enabled preset is handed to that program instead of the built-in previewer. The program opens in the preview box, and the pin key launches the program properly instead of pinning a picture. Presets take precedence over built-in lists; when two claim the same extension, the higher one wins.

- **Enable** — Master switch. Off keeps all presets saved but hands files back to built-in previewers.
- **Edit** — Opens the Custom Preview Editor. Each preset has a name, extensions, program, `Arguments`, `Path Method`, `Capture Method`, `Promotion`, `Placement`, `Window`, `Scaling`, and volume.
  - Drag presets to change order.
  - `Arguments` is the command line before the file. Spaces split arguments; single and double quotes group text. `{file}` uses the chosen Path Method, `{path}` uses the plain Windows path, and `{url}` uses a `file://` URL. They can appear anywhere and more than once. If none appears, the file is appended. A pasted run of flags wrapped in quotes is unwrapped when the first word is a flag; quoted paths are kept as one argument.
  - `Path Method` options: **Plain Path** (default), **File URL** (`file:///...`), **Forward Slashes**, **Short Path (8.3)**, and **File URL (Literal)**. If a program says it cannot open a stream, try a URL method.
  - `Capture Method` options: **In-Process Hook** (default when available), **Invisible Layered**, **Behind Host**, **Off-Screen (DWM)**, **Off-Screen Staged**, and **Direct Window**. Without the hook DLL, In-Process Hook falls back to Invisible Layered and shows `(.dll is missing)`.
  - `Promotion` options: **Direct Promotion** (default; raise the live preview window without relaunching), or **Open as New Process**.
  - `Placement` options: **Tray -> Placement** (place once), **Tray -> Placement + Forced** (move back on drift), or **Tray -> Placement + Hook** (block the program's own moves and sizes; needs the DLL). New presets use `+ Hook` when the DLL is present. Existing presets keep their choice.
  - `Window` options: **Normal** keeps the program's frame inside the preview; **Borderless** draws only the client area. The preview allows space for the frame in Normal mode.
  - `Scaling`: **Follow Tray**, **Fit to Screen**, **Screen 100%**, **Screen 75%**, **Screen 50%**, or a percentage.
  - Volume: off keeps the program's mixer level; on lets the app set it.
  - A preview ends when the pointer leaves it, and the file does not reopen until the pointer moves, so a program cannot loop open-close-open under the pointer.
  - Delete asks first and names the preset, its extensions, and its program. Deleted presets are removed from `config.ini` and cannot be restored from the editor.
  - There is no Save button. Leaving a field saves it, and open pins and previews pick up changes at once.
  - In `config.ini`, presets are `[custom:<name>]` sections and order is `custom_preset_order`.

## System (vX.Y.Z)

- **Check for Updates** — On by default. Checks GitHub at startup, when the tray menu opens, and on a timer every `update_check_hours` hours (default `6`; `24` is once a day). When an update exists, **Update Available** appears above this submenu on the next menu open. Turning updates on checks immediately.
- **Silent Auto-Update** — Off by default, disabled when Check for Updates is off. Downloads and installs updates without asking, then restarts the app. It only installs while the app is idle: no pins, detached windows, previews, spinners, rendering pages, menus, or dialogs. Otherwise it waits until the screen is clear. Failed silent installs leave **Update Available** in place. A portable copy has no installer, so its update row opens the release page instead.
- **Run at Startup** — Adds or removes the Windows startup entry. The checkmark reflects Windows: the entry must exist and be enabled. If Windows has disabled it, the row reads **Run at Startup (turned off in Windows)**; clicking restores it. If `run_at_startup=true`, the app recreates missing entries and points them to the running copy. On elevated runs it uses a Task Scheduler task instead of the `Run` key.
- **Run as Administrator** — Off by default. Turns on elevated startup via a Task Scheduler task with highest privileges, and marks the executable to ask for administrator rights on manual launch. With **Run at Startup** on, turning it on asks for one UAC confirmation and restarts the app elevated; with **Run at Startup** off, it writes only the executable's mark — no prompt and no restart, and the next launch asks for administrator rights. Turning it off removes the task and mark and restarts the app unelevated. If automatic restart fails, exit and open the app again. **Reset to Recommended Settings** does not change this row.
- **Elevate Hand-Offs (Warning)** — Off by default, disabled unless the app is elevated or elevated startup is on. When off, programs opened through the app run as your normal desktop account: default app, Open With, Open Path, Edit Config.ini, web pages, `winget`, and installers. When on, they inherit administrator rights. Turning it on asks for confirmation first; turning it off does not. Preview engines always run elevated with the app at either setting.
- **Language** — Lists Windows' language (**System Default**) and every built-in or folder language, in its own script and code. A folder file with missing keys shows their count, and may offer **Add Missing Keys to File (N)** and **Use Built-in Translation**. Switching seeds a language file only for the selected language; existing files are never overwritten. **Open Language Folder** opens the folder. Edits to language files apply on restart; a tray selection applies at once. See [translations.md](translations.md).
- **Theme** — **Atom One Light**, **One Dark Pro**, or any `.tmTheme` in `%APPDATA%\rust-hover-preview\theme`.
- **Edit Config.ini** — Opens the configuration file in its default editor.

## Exit

Closes the app.
