# Privacy Policy for Rust Hover Preview

**In short:** this app collects nothing and sends nothing about you. It has no accounts, no telemetry, no crash reporting, and no ads. The only network request it makes is a check for a newer release of itself. That check runs at startup and when you open the tray menu, at most once every six hours, and never while **Check for Updates** is off. Everything else it reads stays on your PC. Everything it keeps is listed below.

## What the app reads, and why

To show a preview, the app must read the file you hover or focus in Explorer. It reads that file locally, only for the hovered item, and only for preview types you leave enabled:

- **Images:** decoded on your PC.
- **Videos:** measured and played on your PC. If you have mpv, video plays through mpv. If you have FFmpeg, the app measures video with `ffprobe` and plays it with `ffplay`; it passes the file path to those local programs as a command-line argument. If you have neither, it uses the media engine built into Windows, which decodes the video inside this app's own process. Nothing is started and no path leaves the app.
- **PDFs:** the first page is rendered by the PDF engine built into Windows.
- **Text and code:** the start of the file is read (capped at 2 MB or 2,000 lines), decoded, and highlighted on your PC.
- **Archives:** only the archive's own table of contents is read (capped at 20,000 entries, 64 MB of `.tar.gz` stream, and 300 characters per name). Nothing is unpacked. Password-locked tables show as locked and are never cracked.
- **Office documents:** the first page is rendered by your installed Microsoft Office, driven locally through COM automation. Documents open read-only, are never added to recent files, have macros force-disabled, and have pop-up dialogs suppressed. Office's own settings are restored afterward. A document that refuses to open (password, repair dialog, Protected View) is left alone and not retried for 2 minutes.

Files stored only online (for example, OneDrive, SharePoint, Dropbox, Google Drive, or MEGA placeholders) are **skipped on purpose**. The app checks Windows cloud file attributes (`FILE_ATTRIBUTE_OFFLINE`, `FILE_ATTRIBUTE_RECALL_ON_OPEN`, and `FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS`), not file content. A hover never opens a placeholder, starts a download, or uses metered data. Files whose content is already on your PC, including cloud-folder files you downloaded or keep offline, preview normally. Detection uses attributes only. A provider that exposes online-only files without these attributes is not identified as a placeholder.

Password-protected PDFs are skipped. Encrypted archives show as encrypted. Nothing bypasses a password, and no password is ever stored.

## What the app does not do

- **No network connections except the update check below.** Nothing the app writes opens a socket, and nothing is sent anywhere. The check asks this project's GitHub releases for two files and carries nothing about you, your machine, or anything you previewed beyond what any HTTPS request carries. There is no telemetry, no analytics, and no crash reports. A `.html` file previewed with **Render HTML** is handed whole to the WebView2 runtime, which is a full browser. Its sandbox denies every navigation, and the browser starts with `--host-resolver-rules="MAP * ~NOTFOUND"`, so names cannot resolve and nothing a page references is fetched. A page cannot open a socket, and it has no `fetch`, no `XMLHttpRequest`, and no `<img src>` that reaches anything. `--allow-file-access-from-files` is deliberately **not** passed, so a page reaches its own file and nothing beside it. Treat a rendered page as untrusted code running with no network.
- **No keylogging.** The app polls the pressed-or-not state of a few keys to drive previews: your trigger key, navigation keys, the letters and digits you type to jump to a name in Explorer, mouse buttons, and Ctrl+C while text is selected. It also uses a **system-wide low-level keyboard hook** (`WH_KEYBOARD_LL`) to watch the key you chose for pinning (`Space` by default) and to read the click, press, and release that pin a preview. Keystrokes are never recorded, stored, or sent. The hook compares a key's *number* against the keys the app answers and counts presses. It keeps no text, no string, and no history. Turning **Enable Pin** off unbinds the pin key, and the hook then compares against nothing for it. A pinned window you click takes normal Windows keyboard focus. The few keys it answers (arrows, `Escape`, `Space`) arrive at it as keystrokes sent to that window; they are not polled system-wide, and nothing is recorded. A page shown with **Render HTML** takes the pointer and keyboard where you clicked it, so a running page receives keystrokes. That is the page's own business, and nothing is recorded.
- **No screen scraping of other apps.** The preview is the app's own window, painted by itself.
- **No code injection into Explorer.** The app asks Explorer which item is under the cursor through public accessibility and Shell APIs.
- **No admin rights, service, or driver.** It runs as your user with a per-user install.

## Updates

The one question this app asks the network is whether a newer release has been published. It asks at startup and when you open its tray menu, while **Check for Updates** is on (it is on unless you turn it off). Nothing is checked while you work. However often you open the menu, a check runs at most once every six hours. The six hours are counted in memory, so nothing about them is written to disk.

The check asks for two files in this project's own GitHub releases: `version.txt` at the newest release's stable address, and, only where that names a newer version and after you click the row it puts in the tray menu and answer **Auto** to the dialog, that release's installer. Both are fetched over HTTPS, verified by the certificate checks Windows already performs, and sent through the proxy Windows is configured with, if any. The request identifies itself as this app and its version, and says nothing else.

Nothing is downloaded until you click the row above **Run at Startup** and answer the dialog that follows, or, with **Silent Auto-Update** on, once as the app starts. The check itself is a request for one small file. The dialog has three answers:

- **Auto** downloads the installer and runs it. It replaces the app silently, then starts it again.
- **Manual** opens the release page in your browser. Nothing is downloaded or run by the app.
- **Cancel** does nothing.

A download that does not arrive, or that is not a whole program, is deleted and reported. Nothing is installed from this dialog without **Auto**.

A run makes one check at startup. Further checks happen when the menu opens, at most once every six hours, so a session you leave alone asks nothing beyond that first check. Turning **Check for Updates** off stops all of it.

**Silent Auto-Update** is off by default and greyed while checks are off. It makes the first check fetch the installer of what it finds and run it. With it on, that download is the second and last request the app makes on its own. Nothing is fetched from a check that the menu opened. A failed download there says nothing and leaves the **Update Available** row in place for a manual click.

## What is stored on your PC

| Location | What it holds | How to clear it |
|---|---|---|
| `%APPDATA%\rust-hover-preview\config.ini` | Your preferences only (toggles, delays, scales, theme name, extension lists). No file contents, no history. | Edit or delete it; a fresh one is recreated. |
| `%APPDATA%\rust-hover-preview\theme\` | `.tmTheme` files you drop in yourself. | Delete the files. |
| `HKCU\Software\Microsoft\Windows\CurrentVersion\Run` value `RustHoverPreview` | Your exe path in quotes, only when **Run at Startup** is on. Checked against the path you are running from at every start, and rewritten where it names another copy or where the setting asks for it and the entry is missing. | Turn **Run at Startup** off. |
| `HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run` value `RustHoverPreview` | Windows' own on/off flag for that entry — the byte Task Manager's switch and **Settings → Apps → Startup** write. Written only when **Run at Startup** is turned on here, so a switch you turned off in Windows is put back by the click that asks for it. | Turn **Run at Startup** off. |
| `%TEMP%\rust-hover-preview\` | Transient renders — one scratch file an Office export is written to before it is read back, one copy of a long-path or downloaded document, the folder a conversion is staged in — and the installer of an update you clicked, while it installs. Each is deleted the moment it is read, and leftovers are deleted on the next launch. | Delete the folder; exit the app first. |
| `%TEMP%\rust-hover-preview\document\` | The page an engine has drawn for each document you hovered that an engine had to draw: the PDF Office exported, a slide's image, a picture of a workbook, or the PDF a conversion produced. Each is named for the document, the version of it and the engine — so it holds a page of that document's own **content**, and is worth treating the way you would the file. Kept so the document is not drawn again, given up oldest-read first past the **Cache → Document** size, and never removed at startup. | Set **Cache → Document** to `0 MB`, which keeps nothing between hovers; or delete the folder. Windows may clear the temp folder itself at any time. |
| `%TEMP%\rust-hover-preview\image\` | The picture an installed image converter (ImageMagick) developed for each raw or picture you hovered that it had to develop, at the preview size it was developed for. Each is named for the file, the version of it and the engine — so it holds a picture of that file's own **content**, and is worth treating the way you would the file. Kept so the file is not developed again, given up oldest-read first past the **Disk Cache → Image** size, and never removed at startup. | Set **Disk Cache → Image** to `0 MB`, which keeps nothing between hovers; or delete the folder. Windows may clear the temp folder itself at any time. |
| `%TEMP%\rust-hover-preview\audio\` | Where each sound was last left, for **Audio Preview → Seek → Remember**: one line a sound holding a hash of its path, the seconds it had played, and when it was left — positions only, no names and no audio. Survives a restart, which is the point of it; nothing is written in any other seek mode. | Pick another Seek mode to stop adding positions, or delete the folder. Windows may clear the temp folder itself at any time. |
| `%TEMP%\rust-hover-preview\general\` | Copies of a film's text subtitle tracks and the fonts they name, made so the player draws them without streaming the whole container — subtitle text of films you hovered, worth treating the way you would the film. Given up least-recently-used first past the **Cache → General (Disk)** size. | Set **Cache → General (Disk)** to `0 MB`, which extracts nothing (embedded-subtitle films play without them); or delete the folder. Windows may clear the temp folder itself at any time. |
| `%LOCALAPPDATA%\rust-hover-preview\` | Aside from the pages above, everything the engines need to run: the browser profile a run draws font and SVG previews in — which includes the small HTML page the preview is drawn in, and, for a face lifted out of a font collection, the one face written out for the browser to read — the records of the engine processes a run started, and the LibreOffice profile and one-paragraph stub document the app's own engine runs under. The profile of a run that is over is deleted by the next launch. | Delete the folder; exit the app first. |
| RAM only (never written to disk) | Decoded image frames (default 64 MB), archive listings, failure latches, the size a drawn page is placed by, the parsed text of a document and its styled lines. All keyed by path plus file version, evicted when full, gone on exit. | Set **Memory → Image** to `0 MB` to keep nothing between hovers; quit to drop everything. |

Error messages (hook install failure, mutex failure) go to stderr only and are not saved to any file. Test-only diagnostics print to the console and do not run during normal use.

## OS access, in plain terms

- **Explorer state:** the cursor position, the window under the cursor, and the focused item, read through UI Automation and Shell COM to resolve the hovered file. Folder paths are held in memory only as short-lived lookup caches.
- **Mouse wheel:** a system-wide low-level wheel hook counts wheel ticks so a scroll under a parked cursor refreshes the preview. It records counts, not positions or applications. Wheel motion over a scrollable text preview goes to the preview instead of Explorer.
- **Keyboard and the pin key:** pinning is driven by a key you choose (`Space` by default). A system-wide low-level keyboard hook compares a key's number with your choice and counts a press. Turning **Enable Pin** off unbinds the key, and the hook then compares against nothing.
- **Clipboard, two cases:** (1) copying from a text preview writes to the clipboard only when you choose Copy, Select All, or Ctrl+C with a selection. (2) On a machine with no printer, an Excel sheet preview copies a corner of the sheet with `CopyPicture`, reads that bitmap, then clears the clipboard so Excel can quit cleanly. Hovering a spreadsheet can therefore replace what you had copied. That is an expected side effect and stays local.
- **External processes:** only `mpv` and `ffplay` / `ffprobe` / `ffmpeg` (your installs, and only when installed), your Office apps (`WINWORD`, `EXCEL`, `POWERPNT`), and the WebView2 browser Windows ships with (`msedgewebview2.exe`) for SVG previews and, with **Render HTML**, for running a `.html` page. Office starts hidden unless you already had that app open. Your open instance is never hidden, quit, or killed, and neither is a browser another application owns. Every process this app starts goes into a Windows job object and is recorded in a small file under `%LOCALAPPDATA%\rust-hover-preview\engines`. A crash, a kill from Task Manager, or a logoff therefore cannot leave a process running: the job ends the process with the app, and the next launch ends anything the job could not. A recorded process is acted on only when its ID still carries both the executable name and the start time recorded with it, so a recycled ID cannot hit something else.
- **Downloaded files:** files carrying a `Zone.Identifier` stream are opened in Office as a temporary copy without the mark, so Office's Protected View path works and your original file is never modified.

## Third parties on your machine

Your file content goes to these local programs only, never over a network: your Microsoft Office (Office previews), mpv and your FFmpeg binaries (video previews, if you have them), the Windows media engine and Windows PDF engine (video and PDF previews), and the WebView2 runtime (SVG previews and a `.html` page with **Render HTML**, given with all network access denied: navigation is sandboxed off, no host name resolves, and files beside the page are not reachable). Their own vendor privacy statements apply. This app adds no reporting on top.

GitHub is the only service this app talks to, and only for the update check: it is asked whether a newer release exists, and for the installer when you ask to install one. A **Manual** answer opens the release page in your own browser rather than fetching it here. Whatever the browser does with it is the browser's business. No file you previewed, and nothing about it, is part of that request.

## If you report a bug

Issue reports, screenshots, and sample files you post on GitHub are public and voluntary. File paths and document contents can appear in them, so remove private data first. For security vulnerabilities, see [SECURITY.md](SECURITY.md); do not file them as public issues.

## Contact

Questions about this policy: open an issue at https://github.com/cosmokud/rust-hover-preview/issues.
