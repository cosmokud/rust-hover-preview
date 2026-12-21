# Changelog

## [0.6.14] - 2026-12-21

### Added

- **`Pin Mode → Info` — how much a pinned window's caption says after the file's name.** **Filename Only** keeps the caption as it was; **Standard** (the default) follows the name after a `·` separator with the file's `Preview Types` category and what it is, how large it is, a film's length, and its own pixel shape where the layout already measured one — `photo.jpg · Image · 12.4 MB · 4032 × 3024`, `clip.mp4 · Video · 1.4 GB · 24:46 · 1920 × 1080`; **Verbose** adds the aspect ratio, a film's codec, pace and average bit rate (from the probe the preview already runs, FFprobe or the media stack's own header), a picture's bit depth and pixel format and its EXIF line (camera, lens, focal length, aperture, shutter, ISO — read from the compact facts the metadata reader already parses for the file), and the modified date, always last. Only facts that apply to the file are said, and the facts are gathered once when the file is taken up or swapped in and formatted on the paint of the caption — no extra read of the file belongs to the standard set, the verbose extras are read off the paint when the mode first asks for them. The name keeps its room first and the facts are drawn in the strip's numbers' ink after the separator, cut with an ellipsis where they do not fit whole; a name too long for the strip leaves the facts off and hovering the name shows the caption's whole line — the name and the facts — as a tooltip, a caption narrowed past even its name still shows that line from the empty room at its top left, and hovering the facts shows their whole wording in a tooltip of its own that may grow past the pin window the way the right-click menu does. Right-clicking the name or the facts puts **Copy Path**, **Copy Filename** and **Copy Details** above the window's menu rows, with a rule between those commands and the rest; **Filename Only** has no separator and lists **Copy Details** faded. Written `pin_info_mode` (`filename_only`/`standard`/`verbose`, default `standard`) in `config.ini`. The labels are translated in every bundled language.
- **A Microsoft Office document a pin holds in Full Mode is exported whole and opened in Chromium's viewer, the road LibreOffice's and the ArtCraft trio's documents already take.** The tier's hover export is untouched: a Full Mode pin commissions a second, whole-document export from the same COM worker (`office_render::request_whole`), keeps it under the `-full` cache name (`document_cache::whole_engine`) and `pdf_viewer::viewer_pdf_for` opens it in the pin's WebView2 viewer. The whole request is a queue of its own rather than the hover's newest-wins slot, so a hover arriving while a pin waits can never replace its conversion; the worker serves a hover page first, opens the original source and never the condensed first-pages copy a hover is drawn from, stores the PDF only while it is still the current generation, and marks the whole refused when the export fails, the worker is abandoned or `Document` is switched off, so a pin's wait always ends on the first page it already has rather than spinning. Word writes every page in one `ExportAsFixedFormat` with the all-document range, PowerPoint saves a PDF copy of every slide (`SaveCopyAs` at `ppSaveAsPDF`, because its own `ExportAsFixedFormat` rejects late-bound arguments, with `SaveAs` as the fallback), and Excel lays every printable sheet out through its print pipeline (`render_excel_whole`) — so a machine with no printer refuses a workbook's whole export and the workbook's pin keeps its first-page picture. Whatever engine drew the page, another engine's kept document is never opened as Microsoft Office's.
- **A detached window answers `Always on Top` for itself, and the row that says whether the setting reaches it is `Shared Across Windows`.** `Pin Mode → Always on Top` is a submenu now: **Enable** is the switch it always was, and under a rule sits **Shared Across Windows** (`pin_always_on_top_affect_detached_window`, off by default). Off, a window of its own keeps the answer it was detached with, and its caption button or the tray row moves that window alone; on, the setting reaches every window of the run, and switching the row itself brings the setting to a window that differed. A detached window reads the row on its own configuration reload, so nothing on screen is rebuilt. The row was called **Affect Detached Window** when it was added and was renamed **Shared Across Windows** before the release; the labels are translated in every bundled language.

### Changed

- **`Pin Mode → Shortcuts` now starts at Explorer Only rather than In-Focus Only.** A fresh `config.ini` writes `pin_shortcuts_mode=explorer_only` and `pin_shortcuts_explorer_only=true`, and the menu marks Explorer Only as the default; an existing file keeps the mode it names.
- **`Engine → Away Timer` now counts from your last hover, preview or pin rather than from the last time an Explorer window was reachable, and `Until Away` caps an engine's own idle time as well.** The clock is one number in the run's own facts (`seam::LAST_ACTIVITY_TICK_MS`), stamped whenever a preview is shown, changed or taken down and read by every process, and it is `GetTickCount64`'s milliseconds since the machine started rather than the wall clock, so an NTP correction or a hand-set clock can neither make the run jump away nor sit present for hours. Under `Away`, an engine is let go when the run has gone the timer without activity **or** when the engine itself has gone the timer without drawing a page (`afk::engine_is_idle`) — a per-engine cap, so hovering unrelated files does not keep one warm forever. A local hover or pin that is still showing one of its documents spares that engine until it goes, and an unused sibling family is still let go. Office cleanup is scoped to Office's own processes (`end_owned_office`): a worker given up on, a tier switched off or a shutdown while it is stuck ends the Word, Excel and PowerPoint instances this app started, never a LibreOffice engine, browser, converter or player the rest of the app is holding. LibreOffice is no longer started ahead of a document: the engine begins with the conversion that needs it, so a hover answered from the page cache, or one asking about a kind the engine does not draw, costs no start. What the away timer gives back grew with it: beside the decoded frames, animation runs and the three `Others` caches, the flush now returns the safe metadata memos (probed film geometry, measured boxes, heads and content types, audio-only marks, playability answers, the audio seek memory, the document folder index and ImageMagick's developed sizes), the preview thread's idle GDI surfaces and unbudgeted caches, and trims the process's working set afterwards. The refusal, failure and codec-probe tables stay: giving one up costs an engine launch or a probe, not a read.
- **The app gives back what it is not using, and its threads wait on events rather than on clocks.** An idle preview thread now wakes about twice in three seconds instead of twice a second (`IDLE_WAIT_MS` 1500), the Explorer hook backs off to a 120 ms cadence while nothing is hovered or pinned and is woken by the first mouse, key or wheel edge, the wheel hook scans the boxes a notch can be claimed in only while a viewer has one published (one bit per block in the run's facts rather than a walk of blocks × regions on every notch), and display changes are delivered to the hook by `WM_DISPLAYCHANGE`/`WM_SETTINGCHANGE` rather than polled, with the keyboard and pinned-focus reads cached until the hook sees a new key edge or 200 ms passes (`KEYBOARD_POLL_RESYNC_MS`). Configuration watchers wait on a named event and a directory notification instead of a 50 ms sleep, the tray's one-second install timer is armed only while an install is owed, the pin watchdog and the `WS_EX_NOACTIVATE` monitor block on wakes rather than polling, and a viewer's exit waits on an event rather than a 25 ms loop. The preview thread gives back its layered-window and GDI surfaces, its caption strip, its tooltip, menu and playlist DIBs and its unbudgeted caches after five seconds with nothing of the app's on screen (`release_idle_surfaces`, `IDLE_SURFACES_AFTER`), shrinks the hidden preview window to 1×1 so the composition surface the display kept for its last size goes too, and destroys the hidden custom-preview host, pin menu, bubble and taskbar stand-in at idle or at a pin's end rather than keeping windows the next hover makes again. Kept engines are bounded rather than held for the run: the mpv resident is begun lazily where a film needs it rather than eagerly after a pin, its demuxer caches and decode threads are capped, a kept 3D model's viewer follows the same `Until Away` cap as the rest, the film host's kept model counts its TTL from when it went off screen rather than from when it was kept, the WebView2 environments wait to their own TTL deadline (the pinned PDF viewer's browser given a 32 MiB disk cache and a lowered memory target while hidden, both browsers ended with the environment that started them), and a pin's PDF viewer joins its thread and ends its browsers at exit. The animated player's run and the frame index beside it share the one `Animated Image` budget instead of each holding it (`pin_index::held_bytes`, `index_room`), a taskbar mirror keeps at most a 1080p copy of the pin's picture, the language tables are parsed only when a lookup needs them, and RGBA frames are turned BGRA in place rather than through a second full-size buffer. A few regressions the change itself was fixed for are in the entries below.
- **Every pin wears a taskbar button now, whatever `Always on Top` says, and a bubble the Shell has minimized stands in the taskbar too.** The film host keeps `WS_EX_APPWINDOW` under Always on Top and hands the pair's button to the pin's own window only while the host is down; a standing pin always owes a button (`pin_taskbar::a_button_is_owed`), the bubble has `WS_MINIMIZEBOX` so Show Desktop can minimize it, and an iconic bubble shows its stand-in in the taskbar until it is restored. The preview window gets a taskbar tab while the Shell has it minimized and restores its tool-window bits when it comes up (`pin_real_window::sync_hidden_window_taskbar_when_minimized`), and an iconic bubble is ignored when its frame is being streamed. The setting moved the band, not the button: what Always on Top decides is whether the pin stands over other windows, not whether the user can find it in the taskbar.
- **`Copy Path` writes the path the way Explorer's own `Copy as path` does.** The caption menu's command copies the plain path (the `\\?\` prefix off, a UNC path keeping its server) in double quotes, so a pasted name holding spaces stays one name; `Copy Filename` and `Copy Details` are unchanged.
- **The preview shortcut's polling thread is gone.** The toggle key is counted by the keyboard hook and, for a button it is bound to, by the mouse hook (`key_input::note_toggle_mouse_button`) through the same latch; a bit a missed release left standing is let go by the hook tick's resync once the hook has been quiet about the key and the keyboard says it is up (`resync_toggle_main_down`), rather than by a thread sampling the keyboard every 25 ms.

### Fixed

- **A press outside the pin menu is the menu's before it can begin an edge resize.** `pin_resize_edge` answered a point beyond the window as if it were in the outer band by arithmetic alone, so a press aimed at the menu panel, or at another window, began a resize of the pin underneath instead of reaching what it was aimed at; a point outside the window is now on none of its edges.
- **The pin menu stays up through a held modifier's key repeats.** `Ctrl`+right-click is the chord the menu is asked with where `Plain Right Click Navigates` is on, and a held modifier repeats its key-down while it is held: those repeats were read as the hand putting the panel away almost as soon as it appeared. A modifier is the chord's own key rather than a key that came to answer the menu, so it now leaves the panel standing.
- **A press that names no file during a pin's arrival puts the pin behind the listing at once.** The arrival hold keeps the band across the press that raised the pin, not across the user's next click: a press on the folder tree, the gap between rows or the toolbar now ends the hold (`a_no_pick_press_ends_the_front_owed`) and lowers the pin behind the window it was made in, rather than leaving the pin over the listing for the whole of its load.
- **A click that names no file lowers an ordinary pin even when `Move To Top` is off.** That row is about the raise an update owes the pin, not about whether the pin follows the listing's picks: `PIN_FOLLOWS_THE_LISTING` is now published from whether the pin is up and `Update Preview` is on (and it is not a detached window), so a press in a followed listing is still a pick and not the press that puts the pin behind it, while a press that named no file or landed outside that listing lowers a pin with the row off exactly as it does with it on.
- **A detached window goes behind a press in File Explorer.** A window of its own is not a pin following the listing, so a press in Explorer is the lowering road's and not a pick's: `PIN_FOLLOWS_THE_LISTING` is published down on every tick a detached window draws, and the detach itself clears it before the flip, so no tick between the detach and a press reads the old fact.
- **The pin follows Explorer's own selection events, so a held key's landed row is read rather than the row it started from.** The keyboard hook counts a navigation key when it is pressed, before Explorer has moved anything, so a repeated arrow key could have its ticket spent by a tick that read the selection between the press and Explorer applying it. An out-of-context `SetWinEventHook` on `EVENT_OBJECT_FOCUS`/`EVENT_OBJECT_SELECTIONREMOVE`, on a thread of its own, now publishes a run-wide selection-event ticket after the shell has applied the change and wakes the hook; a selection read is owed on a click, a keyboard walk or one of these events and never on a wheel notch, which moves the list under a parked hand without picking anything. A witness the tick cannot read yet (the pointer not over Explorer, a place the shell cannot describe) stays due for the next tick instead of being spent, the first tick of a watch is a baseline for all of them, and the key that walked the listing survives a swap so a held key's focus pick is not lost the tick the pin is shown another file.
- **A pin press is answered from the moment it was made, not from wherever the pointer or the list has moved by the time it is read.** The hook writes the press-time keyboard-versus-mouse choice, the foreground answer, the point and the wheel count before it numbers the press (`seam::note_a_pin_press_at`), so a fast scroll or hand move between the press and the answering tick can neither flip the choice nor swap the row it named; the item memo is dropped on a press unless a wheel moved the list after it, and a click is a mouse-hook event carrying its own point (`seam::note_a_click`) rather than a polled button bit, so a click from before the pin opened is no pick of this pin and a click followed by a fast scroll still resolves the row that was clicked. A multi-selection resolves the item that holds the keyboard focus, falling back to the first visible selected one, and a pin installing wakes the held-back hook so its first pinned tick is not delayed by the sleep.
- **A cold pin reads the focused row when the keyboard drove the screen.** The run keeps keyboard and mouse action tickets in its facts (`INPUT_ACTION_TICKET`, `LAST_KEYBOARD_ACTION`, `LAST_MOUSE_ACTION`), and a press over a listing in front resolves the focused item when the keyboard moved last, the pointer otherwise: `Prioritize Keyboard` keeps the keyboard's answer even where it names no file, and without it the pointer is the fallback. A press also drops the item memo, since the memo is keyed by the view's screen box and a vertical scroll leaves the same box over a different file; `Update Preview → On Hover` follows the pointer only while hover previews are enabled, so a scroll under a parked pointer in `Pin Mode Only` is not a hover; and a pin's watch begins from nothing rather than inheriting the previous pin's arrived state and listing baseline.
- **The held-back hook answers a counted pin press on every branch, and sleeps on the Explorer state's ladder.** A press is now numbered and answered on the run's facts before the probe-backoff and held-back branches, so it is answered whichever branch the tick takes; the pointer file is resolved only on a press over a supported listing, so a press over another program or the desktop costs no UI Automation walk. The held-back branch no longer resolves the pointer every tick: it re-reads Explorer's state on the same ladder it sleeps on (which also keeps the away clock advancing while `Pin Mode Only` or `Enable Preview` off sits there), drains a stale pin resume instead of applying it to whatever is under the hand later, and waits at a floor of the long sleep. A press drained before the hook has answered it is put back by the preview loop (`requeue_presses`) and taken again on the tick the answer wakes, so a cold press is never spent on an empty name.
- **A dead or detached viewer's block no longer shadows the live pin's box, buttons, bubble or menu.** Only the block whose pin is up answers pin geometry (`preview_window_rect`) and caption buttons (`pin_button_covers`), and its bubble and menu handles are asked first, with the other blocks asked only where no pin of the tray's is up at all for geometry and buttons and as the fallback for a handle the live pin does not have. A pin's published facts are withdrawn when it ends and the tick no longer republishes a stale box for a hidden window, a viewer releases its block on graceful exit (`seam::release_this_block`), and only the serving viewer publishes run-level mouse events, so a detached window's hook no longer doubles the wheel ticks, the mouse tickets or the toggle. The bubble window is retired for reuse at a pin's end and destroyed when the preview loop exits.
- **Engines are let go on their real clocks.** A `Until Away` engine in a viewer reads the away answer the run published rather than a local clock it never holds; the film host's kept model is not let go on a clock that ran while it was on screen (its TTL counts from when it went off screen); the mpv resident is written down as the player it is, so a run that never ended it is answered for by the next one; the LibreOffice engine that runs as the child of the launcher is tracked and ended with the launcher on a give-up; and the browsers a kept WebView2 environment started are ended with it.
- **A Preview Mode PDF pin keeps its page's aspect ratio when it is resized.** A PDF was framed as a poured page in both modes because Full Mode's band is Chromium's viewer, but Preview Mode's band is the single raster page this app draws itself: pixels of the page's own shape. `pin_frame` now follows the pin's mode as well as the kind (`document_is_full`) — `Free` in Full Mode, `Shaped` in Preview Mode, so a dragged edge or a maximize scales both sides instead of stretching the page. `pin_overlay_chrome` follows the same answer, so a Preview Mode PDF's caption is drawn over the page and comes and goes with the pointer like any picture's, and a cold pin's box reads the mode its take-up will begin in (`the_take_ups_document_mode`) rather than the mode of a standing pin.
- **The idle-usage change's own regressions.** The preview loop no longer wakes every half second to clear a hold that is already clear, and it honours the five-second idle-surface deadline in its wait rather than when the idle wait happens to end; the pin watchdog and the no-activate monitor are woken at shutdown instead of waiting out their polls; a configuration reload refreshes the key bindings, so a rebound key applies without a restart; a pin's watch is reset when a new pin begins; wheel notches consumed behind a pin are kept level with the run's count, so the first hover after the pin closes is not replayed a stale scroll; and the activity clock is monotonic, so a clock step cannot expire the away timer early or keep it alive for hours.

## [0.6.13] - 2026-12-20

### Added

- **A hover of an Office document is drawn from a condensed first-pages copy, so a large Word, Excel, PowerPoint or legacy Word file costs its first pages rather than the whole package.** `office_condense` writes a small synthetic document into the engine's own stage folder and the configured engine renders that instead, while every cache key, refusal, log and in-flight record keeps the original source and the synthetic file is deleted after the attempt. OOXML packages are pruned by member and relationship closure: Word keeps three page boundaries cut between whole top-level blocks (`w:lastRenderedPageBreak`, explicit page breaks, `pageBreakBefore` and section breaks, or a 60,000-character/5,000-block fallback budget for documents that record none) with its styles, theme, numbering and only the media those pages reach; PowerPoint keeps the first slide with its layout, master, theme and media; Excel keeps the first sheet trimmed to 200 rows × 80 columns with the shared strings, styles, theme and drawings it references, dropping the other sheets and the defined names that named them. Legacy Word 97-2003 `.doc` is read partially through a small OLE compound-file reader (`WordDocument`, `1Table` and `Data` ranges only), writing the FIB/CLX piece table, styles, paragraph and character formatting, section page setup, the first-section header/footer (with `PAGE` fields) and inline pictures into a minimal `.docx`; floating shapes and legacy `.xls`/`.ppt`/`.xlsb` still hand the engine the original. Condensing is for a hover's ranged first page only: a pin or Full Mode request for the whole document, and ONLYOFFICE whose one conversion is both, keep the original. Any malformed, encrypted, unsupported or over-budget input answers nothing and leaves the original path unchanged, and a synthetic render that produces no page falls back once to the original before anything is refused. An Office family this path handles keeps its hover on the ranged first page even where a pin starts in Full Mode, so the one-conversion hover below never bypasses it: the pin commissions its whole conversion on take-up.
- **`Engine → WebView2 PDF TTL` keeps the browser environment behind a pinned PDF warm after its last viewer closes, so the next Full Mode pin skips the browser start.** A pin's viewer window and controller still close with the pin, but the environment is now kept for `webview_pdf_idle` (the same nine answers as the other TTLs, **Until Away** by default, greyed out where WebView2 is missing): **Until Away** follows the Away Timer, a time counts from the last viewer closing, **Indefinitely** keeps it for the run, and **Never (0 seconds)** lets it go at once. The hover browser's own **WebView2 TTL** (`webview_idle`) is untouched.

### Changed

- **`Text → Font Size` is now a share of the display's screen height rather than of its DPI, so the same percentage takes the same fraction of the screen on monitors of different resolutions.** `125%` on a 1440p monitor and `125%` on a 4K one now draw the same proportion of the screen — the 4K preview gets proportionally more pixels for its glyphs instead of appearing smaller — and Windows display scaling no longer changes the result. `100%` is anchored at a 1080-pixel-tall display, so a 1080p screen at 100% keeps its old size. Text previews and archive listings both follow it; the audio card keeps its own DPI-scaled sizing.
- **Where a pin of the document starts in Full Mode, a LibreOffice or ArtCraft hover now asks its one conversion for the whole PDF and keeps it under the `-full` name.** The hover draws its first page from that PDF and a Full Mode pin opens the same artifact without commissioning a second conversion; where the whole conversion is turned down the hover falls back to the ranged first page, and a pin of it keeps that page standing. A whole artifact is a page too, so the hover is answered by it where the engine's ranged name holds nothing, and the document is refused only once both conversions are. An Office family the condense path handles is the exception: its hover stays on the condensed ranged first page, and the pin commissions its whole conversion on take-up.
- **Every converter now shares one give-up bound, and `engine_give_up_seconds` sets it.** LibreOffice, the Office command-line engines (ONLYOFFICE, WordCraft, GridCraft and DeckCraft), Microsoft Office's automation worker, ImageMagick, PeaZip and Calibre each carried their own constant (60 seconds for most, 30 for ImageMagick and PeaZip's listing, 120 for Microsoft Office's worker); they now read one bound, 60 seconds by default, from `config.ini`, clamped to 1–3600. An engine still running at the bound is killed and the file is remembered as one it will not draw for two minutes rather than leaving the hover spinning. There is no tray row: the setting is hand-edited.
- **A pinned window can now be carried past the top of its display, as it already could past the other three edges.** The placement clamp used to pull a window that crossed the top border back under it wholly; it now keeps only a caption's worth of the window's bottom on the display (64 logical pixels), so a window dragged upward stays where the hand put it and can be dragged back. A resize begun from a box already past the border grows its top edge upward without the work area capping it, and a zoom keeps such a window where it is; a pin taken up from a hover at the top, or a content swap not yet carried past, is still kept wholly under the top border.

## [0.6.12] - 2026-12-19

### Added

- **The pinned caption now carries a Full Mode toggle for documents and draws its hand-off icon as Lucide's external link.** A document pin (PDF, Office and engine-drawn documents and converted books) shows a **Full Mode** button immediately left of **Open With**, marked with Lucide's `file-text`; it is highlighted in the same numbers' ink and persistent wash as **Always On Top** while the document is held whole in Chromium's viewer, and faded in the normal single-page mode. Pressing it makes the same pin-again ask the document menu's mode row makes, without touching the setting. **Open With** now draws Lucide's `external-link` path instead of the hand-walked box-and-arrow mark; both Lucide icons are parsed from their SVG path data and stroked at the caption's own whole-pixel weight, fitted in Lucide's own proportions so their topmost and bottommost rows are exactly the maximize/close box's own rows at every display scale — the external link's square ink meets the glyph square on all four sides, and the document keeps its taller-than-wide page shape, centered between the columns it does not reach, and the Full Mode button names the mode a press switches to while hovered (`Preview Mode` / `Full Mode`).
- **`Document → Pin Mode → Full Mode in Solo Pin Mode` — fast single-page pins where only a hand-invoked pin can be raised, off by default.** The document's **Pin Mode** submenu now lists **Full Mode**, a rule, then **Get Focused** and **Full Mode in Solo Pin Mode**. A solo pin mode is any gate combination where hover previews cannot be raised and only the pin key can still open a pin — **Pin Mode Only** with its pin gate standing, or **Both Mode** with **Enable Preview (F7)** off and the pin gate standing (**Hover Preview + Promotion** with hovers off is not one, since it has no cold pin to take up). Off, the new default, pressing the pin key there opens a document as the single fast page this app draws itself instead of `Full Mode`'s Chromium viewer; on, the previous behaviour, `Full Mode` decides as in every other run. Read only where a fresh pin starts: a standing pin and a detached window keep the mode they were taken up in, and a standing document pin's right-click menu still switches that pin into **Full Mode** however this row stands. Written `solo_pin_mode` in `config.ini` (greyed out while `pdf_full_mode` is off).
- **`Pin Mode → Out of Focus` — what a normal pin does when it loses focus.** **Nothing** (default) leaves the pin standing where it was put, as it always has; beneath it is **Close**, which takes the pin down when it loses focus — or when a mouse press lands outside every window of the pin, even if the pin was never clicked into — and after a rule the **Affect Always On Top** row the two answers share (off by default, greyed unless **Close** is chosen) says whether that reaches a pin whose **Always on Top** row is on. Detached windows are never closed by it, and neither are pins collapsed into a bubble or the taskbar; a key-driven pick in the Explorer listing still reaches **Update Preview** under **Close**, while clicking another item or toolbar in Explorer closes the pin. Written `pin_out_of_focus` (`nothing`/`close`) and `pin_out_of_focus_affect_always_on_top` (`false` by default) in `config.ini`.
- **`Pin Mode → Shortcuts` — switches and reach for the pin mode shortcut.** The bullet trio of the pin key's reach comes first, with **Global Mode**, **Explorer Only** and **In-Focus Only** (default): **Global Mode** lets the pin key (`space` or `mouse3`) answer a pin that does not hold the keyboard from wherever the user is working, **Explorer Only** gives the same answer only while Windows Explorer or another supported file listing — Everything, Q-Dir, a browse dialog where those are enabled — is in the foreground, and **In-Focus Only** answers a pin that itself holds the keyboard (clicked or dragged into focus), a focused bubble, or a pin following an item focused in the file view of a supported listing in front (**Update Preview → Follow Selection**) — on mouse clicks and keyboard picks alike, so pressing the pin key after selecting another item closes the pin, while pressing or focusing the listing's toolbar, navigation pane, address or search bar, title bar or an empty folder does not; in **Pin Mode Only** and **Both Mode** alike, raising a pin from a hovered file in a foreground listing still works under **In-Focus Only** and **Explorer Only** alike. A rule separates them from **Prioritize Shortcuts** (off by default), which makes the pin key win over a Space shortcut the file on screen has, and from their shared **Affect Always On Top** row (on by default), which applies to all three modes and says whether an always-on-top pin is reached; a detached window is never affected by any mode. Pressing the pin key again while a pin is up closes it — the same close `Esc` and the close button ask for — and brings a collapsed bubble back; a video's or a sound's Space stays its play/pause and a Chromium document page keeps its own Space scroll unless **Prioritize Shortcuts** is on, while the find bar's and the playlist band's search fields keep typing a space either way. The submenu names the pin key the way **Pin Mode Only** does, reading **Shortcuts (Space, Mouse3)** by default. Written `pin_shortcuts_mode` (`global`/`explorer_only`/`in_focus_only`, default `in_focus_only`), `pin_shortcuts_global_mode` (default `false`), `pin_shortcuts_explorer_only` (default `false`), `pin_shortcuts_global_mode_affect_always_on_top` (default `true`) and `pin_shortcuts_prioritize` (default `false`) in `config.ini`.

### Fixed

- **A pinned document's caption tooltip is readable over Chromium's full-mode viewer.** The tooltip was painted into the pin's own surface below the caption, which the viewer window covered in Full Mode; it is now carried in its own layered, click-through popup owned by the pin for a document-viewer band. The panel stands above the caption button — above the pin window, clear of the viewer — while the monitor work area has room there, and goes horizontally beside the button, inside the work area and clear of the mouse cursor, when the pin is moved to the top edge of its display. It uses the pin's own band and leaves the pin/viewer z-order untouched.
- **`Pin Mode → Out of Focus → Close` now closes a pin without clicking it first.** A pin taken up with the hand still in the listing never held the foreground, so a click on another item or toolbar in Explorer, another program or the desktop used to leave it standing — or update its preview — until the pin itself had been clicked once. The low-level mouse hook's press count now closes the pin on the next tick for any press outside its windows, collapsed and detached pins aside; a pin taken up by the pin key is still not closed right after it appears.
- **A document's own window is left to the document in the two-process run too.** `pdf_viewer::a_documents_window` read a process-local flag, so the tray's keyboard hook never stood down for a pinned document's `RhpPdfViewer` window and counted its keys as the pin's; the viewer now publishes `A_DOCUMENT_VIEWER_IS_UP` into the run's facts and the predicate reads it beside the local one, so a key typed into a pinned document — its search box included — is the document's.
- **Changing `Document → Pin Mode → Full Mode` no longer breaks a pin or a detached window that is already open.** The row used to be answered under a standing pin: turning it off closed its Chromium viewer, reset the pin's document mode to the single page and gave back a mode noted for a repin in flight, which tore the preview out of the window it was standing in. The row now only decides what the next pin is taken up as — every standing pin, and a detached window's, keeps the mode it started in and its viewer, and the new value reaches the next pin taken up after one ends. A pin's own right-click menu remains the way to switch that pin alone.

## [0.6.11] - 2026-12-16

### Fixed

- **A film whose audio codec Windows lacks now previews natively as the picture alone, silently, when no fallback player is installed.** Windows 11 24H2 and later ship no AC-3/E-AC-3 decoder, and a film carrying one fails the media engine before its first frame even though its picture is decodable; where FFmpeg's player or mpv was installed the film was handed over, but with neither installed it ended on the failure mark. A pre-first-frame engine failure now retries the engine as the picture alone where no fallback player is available: the session is rebuilt with the engine told to continue past the codec it lacks (`MF_MEDIA_ENGINE_CONTINUE_ON_CODEC_ERROR`), its audio streams deselected (`SetStreamSelection`/`ApplyStreamSelections`), and muted (`video_player::retry_video_only`), so the video still plays. Where a fallback player is installed the film is still handed to it and keeps its sound.
- **A video the media engine reports an error for is handed to FFmpeg's player on the tick the error arrives, not after the three-second first-frame floor.** A film whose AC-3 or E-AC-3 track this machine's media engine cannot open made the engine raise its error within a few hundred milliseconds, but the hover path read only `failing_path` — which waits out `FIRST_FRAME_GIVE_UP` — so a hover showed nothing for three seconds before the spinner and the video appeared through FFmpeg's player. The tick now also reads the engine's own error (`failing_before_a_frame`) first, so the replay and the fallback launch happen immediately.
- **The hook's stray-player sweep no longer kills a player a preview is using.** The sweep runs while the hook's own hover session knows nothing, which in solo pin mode is every synthetic hover a press raised; a film handed over to FFmpeg's player there was killed before it could draw, leaving the press never promoted. The viewer now refuses the sweep while a preview is showing, a load or a player start is in flight, a pin is up, or a take-up is in flight.
- **A video pinned from solo pin mode no longer opens at the spinner's corner over the pointer.** The media engine's video is loaded before its first frame is decoded, and the hover replay after a probe left the spinner window visible at the pointer's corner while the window waited for that frame; the pin key took that visible box as the preview's, so the pin was built at a 36-pixel box over the cursor instead of at the box the video was laid out in. A first frame still coming now reads as a wait (`a_first_frame_is_still_coming`, `pin_what_is_on_screen`), so the pin arrives once the video is on screen at its own box.
- **Pressing the pin key again while a cold pin is still settling keeps that pin's placement rather than taking the cold road's centred box.** A second Space or middle-click on the file a cold press already owes a promotion superseded the synthetic hover it raised and answered through `PinCold`, which builds the window centred in the work area — over the pointer for a video fitted to the room — instead of promoting the hover where the tray's placement put it. The press now keeps the owed promotion while the hover is still settling that file, and a hover on screen for another file is replaced by the press's own synthetic hover rather than answered by the cold road.

## [0.6.10] - 2026-12-16

### Added

- **The UI can be translated through external language files.** Sixteen languages ship baked in (English is the template; Japanese completed alongside Simplified and Traditional Chinese, Korean, Spanish, French, German, Brazilian Portuguese, Russian, Italian, Indonesian, Turkish, Polish, Vietnamese and Arabic), and a same-named file in the `lang` folder beside `config.ini` overrides them key by key — a missing word falls through to the baked file for that language, then English, then the key itself. `language = system` (the default) follows Windows' UI language — exact, then primary language, with Traditional Chinese locales (`zh-TW`, `zh-HK`, `zh-MO`, `zh-Hant`) resolving to Traditional Chinese — while `language = <code>` picks a language and a code naming no file reads as English while the file keeps it. **System → Language** lists each language in its own script beside its code, with **Open Language Folder**, **Add Missing Keys to File (N)** and **Use Built-in Translation**. Switching to a language seeds only that language's file in the folder, once: it holds only this build's own translation for it (a language no build carries gets `_name` alone), never overwriting an existing file, and a `language = <locale>` in `config.ini` seeds the same way while `system` seeds nothing. The folder is read once at start, while a tray pick applies at once, including to a detached window and an open Custom Preview editor; a language's script picks its face (Yu Gothic UI, Microsoft YaHei UI, Malgun Gothic, else Segoe UI). Right-to-left layout is not mirrored (Arabic ships translated); plural inflection and the winget console script's own text stay untranslated; see `docs/translations.md`.

### Changed

- **The tray's `Pin Mode` row stands above `Preview Mode`, and the pin key is named on `Pin Mode Only`.** The root menu now leads **Enable Preview**, **Pin Mode**, **Preview Mode**, **Preview Types** — **Preview Mode** directly below **Pin Mode** and directly above **Preview Types**. The **Pin Mode** row itself no longer names the pin key and is plain **Pin Mode**; the annotation moves to **Preview Mode → Pin Mode Only**, which reads **Pin Mode Only (Space, Mouse3)** by default and plain **Pin Mode Only** where `pin_key` holds no alternative. Order and label only — every shortcut, checkmark and command is unchanged.

## [0.6.9] - 2026-12-16

### Added

- **A standing document pin's right-click menu swaps its own mode where it stands.** The caption (Chrome) and frame (Body) menus of a PDF, Office, LibreOffice-drawn or Calibre-book pin open on **Preview Mode** while the pin holds its document whole in Chromium's viewer and on **Full Mode** while it stands as the single page — named for the mode a press switches to, over a rule above the walk. The setting is left standing either way: `Document → Pin Mode → Full Mode` is only where the pin's mode starts, and the swap is this pin's alone. Pressing it ends the pin and takes the file up again through a hover of it — loaded exactly as a hover loads it, then promoted back into a pin starting in the other mode — and leaving the whole mode closes the pin's window itself rather than hiding it like every pin's, so the pin that follows stands in a fresh window with nothing of the full pin's window repainted into it. A pin switched whole commissions the whole conversion it is owed — the `-full` conversion of a LibreOffice or ArtCraft document — however the setting stands, and one switched back to the page waits on none, so the swap holds for every document kind the row stands on; a Microsoft Office pin still resolves to no viewer file in either mode, as it does with the setting on. The media's page carries this one setting row where it otherwise holds none, because a document is read on both pages; a bubble's menu and a pin of another kind are unchanged.
- **`Hover Preview + Promotion`, a fourth `Preview Mode`.** It sits between **Both Mode** and **Hover Preview Only** and is the latter in every way but one: the pin key (Space, middle-click) still promotes a hover that is already alive — settled, or still loading, in which case the pin arrives the moment it settles, custom previews included — while a press with nothing on screen pins nothing, there being no cold pin in this mode. The **Toggle Key (F7)** row is greyed here as in the solo modes: the key turns the hover gate, so a pin already standing or detached stays up through it, but with hovers off there is no hover anywhere for the pin key to promote. Written `preview_mode=hover_promotion`.
- **`Preview Mode` at the top of the tray, and the toggle key as a gate after it.** The root menu now leads **Enable Preview**, **Preview Mode**, **Pin Mode**. The new submenu's three bullet rows — **Both Mode** (default), **Hover Preview Only**, **Pin Mode Only** — are the gate in front: solo pin mode raises no hover whatever the hover gate holds, solo hover takes no pin up. Below a separator sit **Trigger Key (Alt)** (moved out of **Timing**, unchanged) and **Toggle Key (F7)**, whose **Toggle Both Modes** / **Toggle Hover Preview Only** (default) / **Toggle Pin Mode Only** rows name what one press of the key turns on and off under the mode — a second gate after the first, kept in the file until pressed again, so in `Both` mode F7 can turn the hover off while the pin key still works. In a solo mode the toggle row is greyed and the key turns the one gate standing there. **Pin Mode → Enable** is gone (its switch is now the toggle key's pin gate, with no tray row), and **Restore Pin Mode** is renamed **Restore Pin Mode Window** and moved under the separator above **System (v0.6.9)**. The **Pin Mode** row itself now names the pin key as **Enable Preview** and **Toggle Key** name theirs — **Pin Mode (Space, Mouse3)** by default, plain **Pin Mode** where `pin_key` holds no alternative.

### Fixed

- **A cold pin press rides one road in every mode and target.** In **Both Mode** with the hover gate off, Space or the middle button used to take a direct cold road — measuring and loading at the pin's own size behind an opaque stand-in — while **Pin Mode Only** raised the hover and promoted it the moment it settled. Both now raise the hover that file would have had and promote it into the pin when it settles, with the cold road kept only as the fallback for a file no hover settles on, a press over an unsettled hover, and a custom preset's file whose program resolves (a preset whose exe is missing now falls back to the built-in preview on every road rather than claiming the file and opening nothing). While a cold press is still owed its pin, the hook's held-back one-shot `Hide` (the F7-off dismissal posted after the press tick) is dropped before it runs rather than tearing that hover down into the 750 ms fallback — and a counted press the viewer has not drained yet drops it the same way, in the gap before the owed promotion is published — and its reset spends the one-shot so nothing is replayed at the pin; every other `Hide` — display change, Explorer close, hover end — and a `Hide` on a tick with no synthetic hover raised is still honoured rather than swallowed.
- **A stranded pin gate is restored on load and reload too.** Under **Both Mode** with **Toggle Hover Preview Only**, a `pin_enabled=false` written to `config.ini` has no tray row of its own and no toggle-key press that can turn it back on, so Space and the middle button did nothing while the tray said previews were on. The gate is now restored when the configuration is loaded or reloaded — the file corrected at the start, and the watcher's read repaired in memory without writing — as it already was when that target is chosen in the tray.
- **A cold pin's arrival holds the band and owes the front on every road that raises it.** A cold pin raised from a deferred box or engine answer used to skip the arrival's band hold and front debt, so it could be placed under the listing the press was made in; the cold take-ups and the wait's answers now note the arrival the same way a hover take-up does.
- **The arrival's band hold is armed before the stand-in window is shown, and a pick cannot shorten it.** Showing the cold pin's stand-in first placed its first frame in the ordinary band under the listing; the hold is now taken before the show — on the cold take-up, on the hover take-up's arriving road, and again when an engine pin's page reveal makes the real window, with its arrival debt begun again there — and the show keeps a band a press holds rather than giving it back. The arrival debt is marked as an arrival: a pick's press inside it no longer cuts the arrival's long hold to a pick's grace, a press that names no file no longer lowers a pin that is still arriving, and a late file's extension can no longer move either clock backwards.
- **The mouse pin key is no longer read as a listing click.** Middle-clicking a file row to pin it counted as the click that picked the row on the hook's first pinned tick, so the pin was lowered behind Explorer for the whole of its load; the mouse buttons the pin key is bound to are now left out of the listing's pick click, read off the pin chord table without the configuration lock.
- **The tray's `Enable Preview` row is the toggle key's switch again.** It flipped the hover gate alone while the key threw whatever **Toggle Key** named, so under **Toggle Both Modes** or **Toggle Pin Mode Only** the row and F7 turned different gates, and in **Pin Mode Only** the row flipped an inert hover gate and could not turn pin mode off at all. The row now throws the same switch as the key and its checkmark follows the gate(s) that switch turns in the standing mode and target.
- **A pin gate turned off under another target can no longer leave pin mode silently dead.** Turning both gates off under **Toggle Both Modes**, then choosing **Toggle Hover Preview Only** and pressing F7, left the pin gate off with no row to show it and no key press able to turn it back on: Space and the middle button did nothing while the tray said previews were on. Choosing the hover-only target under **Both Mode** now restores the pin gate and rebinds the pin key, leaving the hover gate as it stood.
- **A cold press in Pin Mode Only no longer loses its synthetic hover to another message on the same tick.** A `Hide`, `ConfigChanged` or `Refresh` arriving on the press's tick took the tick's one hover slot and the synthetic `Show` was dropped, so the press waited out its 750 ms grace — or the minute hard deadline when a measure or page wait still said waiting — for a hover that never arrived. The synthetic hover is now kept unless the tick already has a hover of its own. Beside it, the viewer reads a config-generation change before it drains the toggle and pin presses that change decides, and a hook thread still retrying its install answers a stop request instead of leaving shutdown to wait on a thread parked in its message loop.
- **The pin key can no longer be swallowed for good after a document pin's mode is swapped from its menu.** Swapping Full/Preview on a standing document pin ends it and takes the file up again through a hover, and that take-up — like a cold press with nothing on screen — is *owed* its promotion the moment the hover settles. The ask gating it was only ever let go where the hover settled or no wait still showed running, so one wedged wait (a load nothing landed, a measure nothing ended, a page forever on the way) left the ask standing, and every later Space press was drained and dropped at its gate until the app was restarted — in Pin Mode Only, where there is no hover to fall back on, that was the pin key dead for the run. A fresh press now supersedes an owed promotion and is answered afresh, and past a hard deadline of a minute — far past the 750 ms grace, and past the longest wait a hover is given — the cold fallback is taken whatever still says waiting. The same bound covers the repin a mode swap owes. Beside it: a pin-key release the hook is never given (the caret taken by a full viewer between press and release) no longer leaves the key marked down as a repeat for ever — the Explorer tick resyncs it against the keyboard poll, as the trigger key's latch already resynced — and ending a pin now always clears the tray's published pin-up copy and puts the pin's document mode back to the setting's, detached window or not.
- **A document pin switched whole from its own menu no longer comes back as the page when the conversion it was owed lands.** Switching a ranged document (a LibreOffice or ArtCraft `docx`/`doc`/`pptx`/`xlsx`) to **Full Mode** with the setting off commissioned the whole conversion behind the pin's first page, and the swap that installed the converted document took the pin up again — reading the setting there a second time, with the switch's ask already spent on the first take-up, turned the pin back to the page under the browser's transparent media, so the frame stood as a checkerboard until the row was pressed again. A take-up over a pin that is already standing now keeps that pin's own mode, the other way round too (a pin switched back to the page at the setting on stays the page the same way); a pin taken up with none standing still starts in the setting's mode.
- **Turning Document → Pin Mode → Full Mode off puts a standing pin back to the page.** The viewer closes and the pin stands as the single page where it stood, however its own menu had turned it whole, and a document mode noted for a take-up still in flight is given back. Turning the row back on only sets the mode later pins start in — a pin standing as the page stays the page until its own menu switches it whole.
- **A cold pin now arrives by the hover road, at hover speed, and never flashes an empty frame.** Pressing the pin key with nothing on screen — every pin in **Pin Mode Only** — used to measure and load the file itself at the pin's size: a synchronous measure on the loop thread, then a decode at full pin size behind a transparent stand-in, so the checkerboard showed through the whole window for as long as the load took and the frame arrived seconds behind a hover's. The press now raises the hover that file would have had and promotes it the moment it settles, inheriting its frame, its caches and its async measure and load; the cold road remains only as the fallback for a file no hover would settle on, and its stand-in is opaque, so no backdrop ever flashes through a waiting pin window. Kinds an engine draws are unchanged — their window was already held until the page was on the screen, and a film's or document's window still arrives with its answer.
- **Solo modes no longer disturb the machinery behind them.** The mode was first wired as an effective gate through the preview internals, and a hovered film in **Hover Preview Only** stopped being kept in its host — its player window was left standing black and always on top beside the next hover's preview. The mode now gates invocation only (the pin key's binding, what a press may raise, the hook raising hovers); behind those doors pin and hover machinery reads the toggle gates as written, exactly as it did when the two switches were the whole story, so a solo mode behaves like the old pair of switches did.
- **The toggle key (F7) is global now.** It was counted only while Explorer was the foreground window, so a press read as doing nothing with a pin focused, on the desktop, or in any other program — including a pinned document's own window. It is counted wherever it is pressed; it is still never swallowed, so the program in front gets its own key beside the count, and a held key is still one toggle. Beside it, the key is poll-backed through the same edge latch, so a press the hook is never shown still toggles once, and a press whose tray send fails is put back rather than spent.
- **The toggle key can no longer leave pin mode disabled for good.** With the gates flipped one at a time, turning the pin gate off under a pin-only target and then naming both left the two gates anti-phased: every press of the key turned one back on only by turning the other off, with no press that ever had both on again. **Toggle Both Modes** now turns both gates on unless both are already on, and changing **Preview Mode** turns both toggle gates back on, so a gate turned off under the old mode never silently keeps its half of the new one off.
- **Pin Mode works with `Enable Preview` off.** A pin taken up by Space or the middle button in a run with previews switched off stood on screen but followed nothing behind it: `Pin Mode → Update Preview` never showed it the next file picked in the listing — by click, by keyboard, by the listing's selection, or into its bubble — and an outside press never put its menu away. The Explorer hook's no-previews tick ended before the pin's own tick, which is the only place those answers are made, so the pin was kept alive by the tick that refused to follow it. That tick now falls through to the pin's own where a pin may stand and one is up, so a spacebar-only run follows picks exactly as a hover run does; `Pin Mode → Enable` off and the trigger key's `Affect Pin Mode` row still end a pin as before, and turning previews back on changes nothing about a standing pin.
- **`Pin Mode → Scaling → Until Resized` counts a zoom that sizes the window as a resize.** Zooming a pinned picture in or out while the window still grows with the picture (before the `Fit to Screen` cap) changed the window's size but left the bound the next files are fitted into at the size the pin was taken up at, so the next file shown by `Update Preview` or a walk came back at the scaling settings' size and the zoomed window was lost. The wheel's travel now writes that bound as a dragged edge does; past the cap, where the picture grows inside a window that has stopped, nothing is written, since no window size was asked for there.
- **`Pin Mode → Update Preview` reads Follow Selection, a rule, Move to Top, On Hover.** The separator stood between the two rows the switch governs, splitting them; it now stands above both, under the switch itself, so the submenu reads as the switch and then everything it does — both rows still greyed while **Follow Selection** is off.

## [0.6.8] - 2026-12-10

### Added

- **A pinned archive is worked in as a page of text.** Pinning any archive — one this app lists itself or one PeaZip lists — now steps the listing up from the hover's painted tree card to the text page a pinned text file gets: every row rather than a hundred, with the scrollbar, drag/word/line selection, the caret and its keys, `Ctrl`+`C`/`Ctrl`+`A`, the page's own menu rows, and the find bar (`Ctrl`+`F`, `F3`) searching the whole listing. Its rows keep the hover card's icon glyphs — set in the icon face on the page as on the card, and carried into a copy — and a blank line stands under the header where the card draws its rule. The listing's lines are registered as the archive path's document (see `register_listing_text`), so the copy and the search read the words on the page through the same machinery a text file's pin uses, and a plain right-click there asks for the page's menu rather than navigating, as it does in text. A hover is unchanged: still the capped tree card.
- **The ArtCraft trio is one Office engine choice — `Engine → Office Engine → ArtCraft`.** Its `Enabled` row is the bullet that chooses the trio (lost only by choosing another engine); the WordCraft, DeckCraft and GridCraft submenus under it only pick which `.exe` each member runs, detected or pointed at, and picking a path there never enables the trio. The choice expands per family — a word-processing document is asked of WordCraft, a workbook of GridCraft, a presentation of DeckCraft — and a page is keyed by the member that drew it, never by `ArtCraft` itself. An old `wordcraft` choice in `config.ini` is read as `artcraft`; `gridcraft` and `deckcraft` still name one member alone. GridCraft and DeckCraft join WordCraft in `Components → Install` (`ArtCraft.GridCraft`, `ArtCraft.DeckCraft` by winget), and a member for a file type it does not read is skipped for the next engine in the chain, as WordCraft always was.
- **A pinned document or book an engine converted whole opens in the PDF viewer, under the existing `PDF → Pin Mode → Full Mode` row.** LibreOffice, ONLYOFFICE, the ArtCraft trio and Calibre already cache a whole-document PDF for the hover; a pin of such a file now opens that cached PDF in Chromium — pages, scroll, zoom, search — instead of the engine's one-page raster, while the pin keeps naming the source file. Microsoft Office is unchanged: its tier exports one page and never resolves to a viewer file, so its pins stay single-page.
- **A hover of a document converts one page; the whole document is converted apart, for a pin.** Hovering a large workbook or deck used to pay for a whole-document conversion to show one page. LibreOffice is now asked for page 1 only, DeckCraft exports slide 1, GridCraft the first sheet (activated in the same run, so the sheet a workbook was saved showing is not the one hovered) and WordCraft page 1; ONLYOFFICE has no page selection and keeps its one whole conversion, and Microsoft Office already exported one page. The whole document is kept under a `-full` cache name apart from the hover's page, and the pin's viewer resolves that artifact only — never the hover's page as the document. Where a pin is still owed the whole document its load waits on that conversion behind whatever already stands (the hover's page on a settled take-up, the stand-in arc on a cold pin, the outgoing file on a walk) and swaps to Chromium's document in one step when it lands; a whole conversion turned down ends the wait on the hover's page rather than the failure mark, and a cold pin now rises on its first page instead of waiting invisibly for the whole conversion.
- **`Pin Mode -> QoL -> Plain Right Click Navigates` — a plain right-click navigates a pin, off by default.** With the switch on, the pin's menu is asked for with `Ctrl`+right-click and a plain right-click takes the three zones of the frame: the left ninth walks to the previous file, the right ninth to the next, and the middle toggles between maximized and the box before it. The caption (and a sound card's title and command rows) always ask for the menu, a seek bar keeps its own press, and a 3D model's picture stays the model viewer's. Written `pin_ctrl_right_click_menu` in `config.ini`.
- **`pin_open_key` — `Enter` in a focused pin opens its file in the default app.** The pin comes down with the hand-over, as the caption's own open button takes it — except a detached window, which stays up. It is a `config.ini` key setting like `pin_key` (`enter` by default; `ctrl+enter`, `f5` and comma alternatives are read the same way), and while a sound's playlist band has a row picked, `Enter` still plays that row.

### Fixed

- **A workbook or a deck under the ArtCraft choice is drawn by its member instead of ending on the failure mark.** The question that names which engines draw an Office document named only LibreOffice, ONLYOFFICE and WordCraft, so under the ArtCraft choice a workbook or a presentation answered no engine at all: the GridCraft and DeckCraft converters were never asked, and only word-processing documents worked, because WordCraft was named.
- **The pin's loading arc turns again.** The loop published the wait's elapsed age where the paint reads the millisecond the arc began, and the age and the clock cancel — so the arc held the angle it had when the wait began, a spinner stuck for the whole of a long wait, most visible behind a pin's whole-document conversion. The start instant is published now, at all three waits.
- **A pick that waits for its box shows the arc.** Clicking another file in Explorer while a pin is up used to say nothing until a box existed for the new file — the old file simply stood there. The wait for the box now arms the same arc, and carries its start into the load that follows, so the arc turns from click to file on screen without coming down, or waiting out the spinner delay again, between phases.
- **A wait behind a pinned document is visible in the caption.** A viewer standing in a pinned document's band covers the band's middle, which is where the pin arc is painted, so a wait behind a document — a whole conversion, a pick whose page is still being drawn — turned unseen underneath Chromium's window. The caption now carries the same arc at its own left, beside the file's name, drawn from the same published wait; the band arc is no longer painted where a document holds the band, since it could only turn covered.
- **Swapping a pin off a document no longer leaves Chromium's PDF viewer standing over the new file.** Letting go of the viewer asked by the document's own name, but the ask was keyed on the resolved file — the cached PDF an engine converted — so letting go found no ask and the viewer stayed up over whatever replaced the document. Letting go now resolves the file the way opening it does, and the placement road that nets a stray viewer by its pin does the same.
- **`cargo test --release` no longer ends a running copy of the app.** Ending the running app so the link can replace its exe lived in `build.rs`, which cannot tell a test build from a final one — both arrive as `PROFILE=release` — so building the tests in release killed the app somebody was running. The stop now lives in the final-build scripts (`scripts/build-release.ps1` and `build-installers.ps1`), the only paths that link the final exe.
- **`Preview Settings → PDF` is now `Document`, and `Autofocus on PDF` is `Get Focused`.** The submenu governs every pin handed to the PDF viewer — an office document or a book an engine converted whole opens in the same viewer from its cached PDF — so it is named for the document rather than for the PDF file that is only one of its holdings, and the focus row says what it does. The `config.ini` keys (`pdf_full_mode`, `pdf_autofocus`) are unchanged.
- **`Get Focused` reaches a presentation revealed behind Explorer.** A PowerPoint pinned in Full Mode spawned behind the listing and never took the keyboard, where Word and Excel pins were fine: a deck's whole conversion is still owed at the take-up, so its reveal lands long after the press that pinned it, and `MoveFocus` asked of an inactive host takes nothing — the pin stayed behind Explorer and the caret never arrived. The reveal now puts its pin over the listing first (the topmost band taken and given back in the ordinary band, and the foreground asked for) before asking for the caret; a cached whole document reveals under its pinning press as it always did.
- **`Plain Right Click Navigates` leaves a full-viewer document alone.** With the switch on, a plain right-click on this window's frame around a pin handed whole to Chromium's PDF viewer walked or maximized, taking the document out from under a reader who asked for its menu. The band of such a pin now always asks for the menu; a one-page raster still navigates in its zones — Full Mode off, a Microsoft Office page, and a whole conversion still owed all resolve to no viewer file, so they stay exactly what they were.
- **`Engine → Office Engine → Fallback` names the ArtCraft trio, not WordCraft alone.** The fallback list was left behind when the engine choice became the trio: its one named ArtCraft-era row was WordCraft, so a workbook or a presentation falling back to it found no engine that reads its family — GridCraft and DeckCraft were never asked behind a named fallback, however installed. The named row is now **ArtCraft**, expanded per family like the choice itself (WordCraft / GridCraft / DeckCraft, keyed by the member), greyed where none of the three programs is here and put back to `Best` where the trio is gone. An old `office_fallback=wordcraft` in `config.ini` is read as `artcraft`. `Best` is unchanged: it already walked all three members.
- **`Plain Right Click Navigates` leaves a sound's card and a pinned page of text alone.** With the switch on, a plain right-click landing between a sound card's title and command rows — or on its playlist band — walked or maximized instead of naming the row under the hand for the menu, and one anywhere in a pinned page of text navigated instead of asking for the page's own menu (Select All / Copy / Find). Every row of the card now asks for the card's menu, as the caption always did, and a text page keeps its menu wherever the press lands, as an editor's does for its caret and selection. Only the Body page navigates now — a picture, a film above its transport bar, a document's raster; the transport bar, the model viewer's band and `Ctrl`+right-click are unchanged.

## [0.6.7] - 2026-12-10

### Added

- **`Preview Settings -> Image -> Apply Metadata` - six switches for what a picture says about itself, EXIF on by default.** The families are EXIF, IPTC, XMP, C2PA, ICC Color Profile and MakerNotes, and a family is read, listed and applied only while its row is checked. EXIF ships on because orientation lives there; the other five ship off. The pixels a family can change are orientation (from EXIF, or from XMP where EXIF is off) and colour (the embedded ICC profile is converted to sRGB by the colour engine Windows already has). Exposure compensation and XMP develop settings are deliberately not applied: they are already baked into a rendered picture, or are a raw developer's recipe for one, and applying them twice is a wrong picture rather than a more faithful one. The image cache is keyed on the families that can change a pixel, so switching one re-decodes rather than handing back the frame the old setting made.
- **A details card, from a pin's right-click menu - `Details...`.** It shows the file's general facts (name, folder, size, modified time, type, resolution) and then one section per enabled metadata family that the file actually carries: EXIF's camera and capture fields, IPTC's editorial fields, XMP's workflow properties, a C2PA manifest's presence and assertions, the ICC profile's own description, and a summary of the maker's proprietary block. C2PA is noticed and measured, never called verified: checking a manifest's signature and asset hash is a job of its own, and the card says `Verified: no` rather than implying otherwise. The text is selectable and scrollable, and the window closes on Escape, Enter or its button.
- **`ari` and `arq` join the picture list, and `arq` and `mdc` the codec's names.** A Sony `.ARQ` is a TIFF the Raw Image Extension develops; it was simply never named, so no reader was ever asked about it. An ARRI `.ari` is named so that a machine with a codec for it can answer - this one has none, and the file is left with no preview rather than a wrong one.
- **ONLYOFFICE and WordCraft can draw Office documents.** `Engine → Office Engine` lists both beside Microsoft Office and LibreOffice. Each row opens a submenu of two paths, shortened from the front like the MPV row: the program detected on the machine (`Not detected` where there is none), and `(…)` or the program picked in a file dialog. The one bullet for the engine in force sits on Microsoft Office or LibreOffice, or on the active path row inside the selected converter's submenu — a converter's parent row and the other converter's submenu carry none — and choosing either path row also selects that engine. The chosen path is kept as `onlyoffice_path` or `wordcraft_path` in `config.ini`. Below the engines, a `Fallback` submenu chooses what is asked when the chosen one cannot read a document: `Best` walks Microsoft Office, LibreOffice, ONLYOFFICE and WordCraft, or a named engine alone. An Office document's kept page is named for the engine that drew it, and a page that no longer reads is given up and drawn again by that engine rather than answered from another engine's cache. ONLYOFFICE's free Document Builder watermarks what it writes; WordCraft is open source and knows OMML equations, and being a word processor it is asked only about word-processing documents — a workbook or a presentation goes to the next engine in the chain.
- **LibreOffice can be pointed at its own `soffice.exe`.** Its `Engine → Office Engine` row opens the same two path items the converters have — the detected program (either `Program Files`, or the portable copy beside a portable `config.ini`) and `(…)` or the picked path, shortened from the front — and the one bullet for the engine in force sits on Microsoft Office, or on the active path row inside whichever popup engine's submenu is selected. The picked path is kept as `libreoffice_path` in `config.ini` and wins over detection while the file is there, so an installation outside the folders detection searches — another drive, a folder of its own, a portable copy that is not beside `config.ini` — is the engine asked, in the fallback chain as much as when LibreOffice is the chosen engine; choosing the detected row clears it. Microsoft Office is unchanged: it is reached through its own registration, so there is no program to point at.
- **WordCraft can be installed from the tray.** `Components → Install` offers it beside LibreOffice and the other engines, through winget (`ArtCraft.WordCraft`): one row per missing engine, in a console window of its own, with the source-update retry the other installs have. ONLYOFFICE is not offered that way — winget's `ONLYOFFICE.DesktopEditors` is the GUI suite, not the Document Builder this app runs, and there is no winget package for the SDK zip.
- **One `Office Engine TTL` for both Office applications.** `Engine → Microsoft Office TTL` and `Engine → LibreOffice TTL` are one row now — `Engine → Office Engine TTL` — and picking a time writes the one `office_engine_idle` setting that Microsoft Office and LibreOffice are both kept by at the same time, so the two applications can no longer be given different keeping times from the tray. A `config.ini` written while there were two TTLs is read into the one setting — `libreoffice_idle` where `office_engine_idle` is absent, `office_engine_idle` where both are named — and the old key is not written again.
- **MPV and FFmpeg can be pointed at an installation from the tray, under `Engine → Video Engine`.** The `MPV` and `FFmpeg` rows there open submenus like the Office engines': every detected installation shortened from the front (`Not detected` where there is none), then `(…)` or the program picked in a file dialog, and choosing a path row also makes that engine the one films are asked of — the bullet sits on `Best`, `Native` or `Hybrid` at this level, or on the active path row inside the selected player's submenu. The `Components → Videos → MPV` picker is gone; that row is a plain status row again, and a picked `mpv.exe` outside detection now counts as installed while it is still there. mpv is one program, so its picked path is used whole. FFmpeg is three programs in one folder: the picker takes any of `ffmpeg.exe`, `ffplay.exe` or `ffprobe.exe` in the folder, refuses a folder that does not hold all three (saying so, changing nothing), and keeps the folder's `ffplay.exe` as the new `ffmpeg_path`, taken from beside it for the probe, the player and the meter alike. Detection walks beside the app, the `PATH`, and the `bin` folders of `winget`'s `Gyan.FFmpeg` packages, with no folder listed twice.

### Fixed

- **Uninstalling the chosen Office engine no longer stops every preview.** With WordCraft set as the Office Engine and then uninstalled, hovering any document froze all previews until the app was restarted — and the first document after the restart froze it again, because the setting still named WordCraft. Asking whether LibreOffice was installed took the configuration's lock while the engine walk already held it, which deadlocked the preview thread on the first step past the missing engine; every engine's availability is now asked of the configuration already in hand. The choice itself is also put right: a start or a read of `config.ini` that finds the chosen engine (or a named fallback) naming a program the machine no longer has puts it back to the first engine that is here, as the video choice already went back to `Best`, with the machine asked again rather than answered from the cache kept between hovers. And `Engine → Office Engine` greys what is not there — Microsoft Office where no Office application is registered, a detected program where none was detected, a named fallback whose engine is missing — while the `(…)` row stays pickable, so a program can still be pointed at an engine detection cannot see.
- **A picture stored sideways is placed at the shape it is drawn at, so a hover no longer lands on the pointer and flickers.** The box the layout places a hover by was measured without the EXIF orientation that the loader applies, so a portrait box was placed for a landscape picture: the window that came back was wider than the box it had been put beside, covered the pointer, closed the hover, and the hover came back. The orientation is now applied where the box is measured, for every picture, which is the same turn the frame gets. And a file measured before its engine answered is measured again when the answer arrives instead of keeping the wait's box for the run, so a raw the converter develops is placed at the picture it developed rather than at the spinner that stood in for it.
- **A camera raw whose Windows codec answers a thumbnail is developed whole by the converter when one is installed.** A Mamiya `.MEF` was answered at 144x192 from a 36 MB file and a Phase One `.IIQ` at 304x220 from 11 MB, though ImageMagick develops 4016x5344 and 3658x2740 of them. A raw frame is at least a byte a pixel, so a codec frame sixteen times smaller than the file cannot be the reading; for one of those the converter is asked, and the picture it develops is what is drawn. The codec's frame is still what is shown where the converter is missing, refused or switched off.
- **A raw that carries its own picture is shown even where no engine will ever draw it.** A Sigma `.X3F` was measured from its embedded preview, so the loop never found the converter due, while the loader deferred to that converter and never extracted the preview - the hover showed nothing at all. The loader now waits for the converter only where it is really due, and the embedded 1408x1056 picture is drawn. And `is_engine_picture` now asks the engine's own name list after the codec's names, so a signature-less name like Minolta's `.MDC` reaches the converter at all: no codec claims it, and it was a file no engine was ever asked about.
- **A camera raw is measured at the frame it develops to rather than at the thumbnail its first directory names.** A raw's TIFF header often opens with the small RGB strip the camera keeps for a file manager - an Epson `.ERF` names a 160x120 strip in its first directory and the 3040x2024 reading in the second, and a Hasselblad `.3FR`, a Kodak `.DCR` and a `.KDC` are the same shape - so at the default 100% scale the hover was placed and drawn the size of a thumbnail while the Windows codec was developing the whole frame. A raw is now measured by the codec's frame, and by the largest picture embedded in the file where no codec is installed; a measure probe thread also makes its own COM apartment now, because the codec cannot be asked from a thread that never asked for one, which is the thread the layout measures on.
- **A Canon `.CR3` is previewed as the picture it is instead of being handed to the video player.** A `.CR3` is an ISO base media file, the same `ftyp` box an MP4 opens with, and the content probe answered "video" for it by that box alone - so the raw was routed to the video path and never reached a picture reader, though the Raw Image Extension decodes it. The `crx ` brand a Canon raw is written with is now recognized ahead of the video signature, and the file goes to the picture path its own name gives it.
- **A camera raw that develops to an all-black frame is no longer shown as a black picture.** No sensor reading is all zero, so a black frame from a codec is a decode that failed quietly. It is now refused, which lets the installed image converter behind it have its turn - a Leaf `.mos`, black through the Windows codec, develops perfectly through ImageMagick.
- **A raw nothing can develop falls back to the picture the camera embedded in it.** After the codec and the converter have both failed - or when no converter is installed - the preview the camera wrote for its own screen is extracted and drawn: from a TIFF directory's preview strips or tiles, or from the largest JPEG stream in a maker's own container (Sigma `.X3F`, Minolta `.MDC`, Canon `.CR3`). It is the same picture Explorer's thumbnail shows, and it is the last answer rather than the first, because a developed raw is the file at its best.
- **A film scanner's raw shows the scanner's own rendering rather than a demosaiced linear image.** A scanner has no Bayer mosaic - it sees red, green and blue at every position - so there is nothing to demosaic, and what a developer does instead is guess at the tone curve of a linear picture. Where the largest image in a file is plain RGB with three samples, the camera's embedded preview is preferred to a development. A Nikon COOLSCAN NEF, which looked corrupted while its Explorer thumbnail was fine, is drawn from that preview now.
- **A picture stored sideways is drawn the right way up.** The EXIF orientation (1-8: the four mirrors and turns) is applied to every picture on both roads - the codec's and this app's own decoder's - before it is fitted to its box, so the layout is given the shape that is drawn rather than the shape that is stored. An Olympus `.ORF` that arrived rotated is the sample, and a JPEG from a phone is the everyday case. It is also the one place the box is chosen from the metadata: the picture is decoded at the stored shape that fits the drawn box.

## [0.6.6] - 2026-12-08

### Fixed

- **A picture taken up into a pin plays on instead of stopping a frame short of its end.** The decode a take-up resumes begins at the place the pin is at, so the run a pin inherits — the hover's frames and the frames the resume answers — is the whole of the file one pass before the decoder says so: the pass that sharpens the file's head runs last, and the picture was read as short of the file until it finished, which froze playback and the seekbar on the file's last frame. A pass now says how long the file is the moment it reads it to its end, and a run that holds every place of the file plays round on that count rather than waiting to be told the file is whole. A relayout whose decode stopped short of the place the picture has played to — and a whole-file decode of a file that is now shorter than the place the pin stands on — no longer holds the new window's frames back for a place that will never arrive.
- **A large animation taken up into a pin begins playing at once instead of a beat slow.** Three costs stood between a decode and the frames it answered. An animated WebP's every frame was copied into RGBA and swapped back again around the resize that shrank it — two full-frame buffers and two channel swaps a frame, for a picture whose four bytes move together — so a shrink now reads libwebp's own buffer straight into the frame, and the enlarge a box change asks for is done on those same bytes, bit for bit what the swaps answered. **And the pass that answers the rest of the file no longer decodes the file's head a second time**: the decoder that read the frames before the place a decode begins at is carried into the pass that follows and carries on from the frame it stopped at — a GIF's, an APNG's and a webp's alike — where the file used to be opened again and every frame before that place decoded again before the pass that sharpens the file's head could begin. **And a frame that lands in an empty queue wakes the loop that draws it**, rather than waiting out the display's own timer tick with the frame already in hand; the same wake is sent when a pass says how long the file is and when a run becomes the file entire. The background walk a pin's track is answered from — the frames a drag is shown a place of — now runs below the picture's priority and decodes on one thread, so it cannot take the cores the picture it is walking past is playing on.

## [0.6.5] - 2026-12-07

### Fixed

- **A GIF plays without the trail of every frame before it.** A frame whose own disposal method asks the canvas for its background back, or for the picture it was drawn over, is now disposed of once it has been shown — in the play itself and in the frames a hand on a pin's track is shown. The canvas used to keep every frame painted on it for ever, so a shape that moved left a smear of every place it had been, and a frame meant to stand alone stood in front of the one before it.
- **A pinned APNG's track is answered as quickly as a GIF's.** An animated PNG's run is now walked once in the background and held, frame by frame, at the size the pin draws at, as a GIF's and an animated WebP's already were: a drag that names a place in a long animation is shown that frame at once rather than by decoding the file up to it.
- **An animated JPEG XL is read once instead of once per frame.** A sequence's codestream used to be opened, read and parsed again for every frame of it; one decode of the file now renders all of its keyframes in order, which for a sequence of a hundred frames is the file read once rather than a hundred times. The timing, the size a frame is held at, and the refusals a file too large or too long earns are unchanged.
- **A picture that plays keeps playing when it is taken up into a pin.** Middle-clicking a hovered GIF, APNG, animated WebP, HEIF or JXL put the new window up as the hover was being taken down, and the take-down ended the picture the pin had just been handed — so the pin opened on a stopped frame. The pin owns the take-up now, and a run it inherits from the hover that stopped short of the file, gave frames back, or is smaller than the band is decoded again as the pin's own, for the box the pin is drawn in.
- **A picture whose decode stops short, fails or panics no longer leaves the pin turning.** The end of a decode and the file being in hand whole used to be one fact, so a stream that ended early read as a complete run and the playhead wrapped round to the file's first frame for ever. They are two facts now, a decoder that leaves by any road says so as it leaves, and a run that gave frames back is never taken as the file entire.
- **Frames are given back when a pin is taken down or another file takes its place.** A picture handed to a pin, and the media a window was showing when the next file replaced it, kept their run and their decode thread alive: a walk through a folder of long animations grew the app's memory hover by hover.
- **A drag on a pin's track that loses its pointer no longer freezes the picture.** A scrub whose capture was taken away — by the window coming forward, by another program, by the pointer leaving the screen — was left standing on the frame it had named while the play behind it went on. The picture goes back to playing from the place the hand left it.
- **A picture that plays no longer loops the opening frames of its own file.** Three faults in the stream a pin plays from. A run a pin took up from its hover — whose opening frames the hover's smaller room had given back — had the frames the stream answered last pushed behind the tail it inherited, so the run began somewhere in its middle and the playhead, reaching the end, wrapped round to the frames it had just played; a run that has given nothing back is now kept in the file's own order however late a frame arrives, and the wrap goes to the start of the run rather than to the frame carrying the file's first place, which is the same frame for a run that begins at the file and the whole of the run round for one that does not. A pass that failed or was cancelled was marking its run as the file entire, which left the picture playing the fragment it had and the pin believing nothing was owed; only a pass that decoded the file with nothing given back says the file is in hand. And a decode resumed at a place, on a run that had given frames back, stopped where it began — the pass that followed starts at the file's first frame, so the opening frames were delivered a second time before the tail was reached: it carries straight through instead, and a resumed decode whose place is past the end of a file replaced under a pin falls back to the file's first frame rather than answering nothing at all.

### Changed

- **`Capture Method`'s last two values swap, and `Sibling Windows` is read above `Broker Fallback`** — `Off-Screen Staged` now stands directly under `Off-Screen (DWM)` with `Direct Window` last, because the staged reveal is the off-screen road's own second half and is read beside the road it continues. The three process-scope rows under it now read `Child Processes`, `Sibling Windows`, `Broker Fallback` ahead of `Picture Window`: `Sibling Windows` is about the windows the program is already showing, and `Broker Fallback` about a pid that is not the launched one, so the question about the picture's siblings comes before the question about who was started. Order only — every value, every tip, every `config.ini` key (`capture_technique`, `sibling_windows`, `broker_fallback`) and every command id is unchanged, the tab order follows the rows, and nothing is migrated.
- **`Engine → Away Timer` is the first row of the submenu** — above `Video Engine` and `Office Engine` rather than between them and the TTLs, so the submenu reads as the clock the four `… TTL` rows are answered against, a rule, then the engines it names, a rule, then how long each of them is kept. Every one of those TTL submenus ends at an `Until Away` item that this timer is the answer for, so the row that bounds them all is now read before the rows it bounds. Order only — every command id, every label and every `config.ini` key is unchanged.
- **The tray's rows are the industry standard's title case, and `System → Run as Administrator` says so** — every word capitalized but an article, a short preposition or a coordinating conjunction, which is the rule Windows' own menus are written to and the one the rows around it already followed. The three that did not: `Run as administrator`, the only row in the tray whose second word was lowercase, and, in `Pin Mode`, `Always On Top` and `Move To Top`, whose short prepositions were capitalized — they are `Always on Top` and `Move to Top`, and the caption's `Always on Top` tooltip with them. The portable run's update row is title case in its second half too (`Update Available (v…) — Download the Portable Zip`), and the two reset rows carry the single-character ellipsis the rest of the app's menus use.
- **A rule parts `Silent Auto-Update` from the three rows about the machine** — what the app does about updates, then where it stands: what a logon starts, how it starts, and what an elevated run hands over. Two different questions rather than one list of six.
- **Turning `Elevate Hand-Offs (Warning)` on asks first** — the warning is in the label, and this is the warning said out loud: which hand-offs are affected (`Open in Default App`, `Open With...`, `Open Path`, `Edit Config.ini`, the release and engine pages, `winget` and an update's installer), that a browser, an editor or a player opened from here then runs as administrator and that `winget` installs for the administrator's account rather than your own, that the preview engines are unaffected, and that nothing is restarted — the next program opened takes the new setting. The second button is the default one, so Enter or a stray space leaves the setting off, and turning it *off* asks nothing, because nothing is handed over by the safe answer.

## [0.6.4] - 2026-11-27

### Added

- **The black bars down the sides of a custom preview are gone: the box is a client, and a window is asked for its frame as well.** A program draws its document in its *client*; the caption, the resize border and Windows 11's invisible shadow margins are the frame around it. A hover composited from the whole window therefore gave the document only the box *minus* that frame, and measured on `C:\Program Files\MPV Player\mpv.exe` a 1200x675 box came out as a 1184x636 client — a shape of 1.861 against a 16:9 film's 1.778 — so the player filled the height and drew **27 px of black either side**. That is why every `Capture Method` looked the same: the technique decides how the window is hidden and composed, never what shape the client is. The same player given a client of exactly 1200x675 draws no bars at all (measured: `osd-dimensions` `ml=mr=mt=mb=0`), so the hover is now **the box grown by the program's own chrome**, and the window is asked for its client plus that chrome: the picture — the client — lands exactly on the box, and the caption keeps the strip the hover grew by, which is the arrangement the player has when it is opened by hand. The chrome is read off the window on every poll (`chrome_of`), so a program that restyles itself is followed, and a `Borderless` preset — whose frame is stripped — is answered with no chrome and is exactly as it was. The ask counts the frame too (`the_ask_for`, which now keeps the *client* at the box's shape), so a program that will not take the box is still composed into it, and the measured MPV Player geometry is asserted in `the_host_is_the_box_grown_by_the_chrome_and_the_client_lands_on_the_box`.
- **A new preset's `Placement` is `Tray -> Placement + Hook` wherever `custom_preview_hook.dll` is present**, and the plain `Tray -> Placement` where it is not — the row's `(Default)` mark follows the same rule, so the list still says which value a preset that has never been edited reads. The hook is the placement that holds a program's window where the hover put it whatever the program itself tries, and the DLL ships beside the executable, so there is no reason for a fresh preset to take the weaker of the two. **Nothing already written is migrated**: a preset whose section says `placement=tray` was chosen that way and keeps it, and only a section with no `placement` key at all — `Add`, and a file written before the row existed — takes the machine's default (`CustomPlacement::default_on_this_machine`). The DLL search itself moved to `paths::hook_dll`, because the configuration asks the same question the preview does and one search keeps the two answers the same (`find_hook_dll` is now a call into it).
- **The preset editor is `Custom Preview Editor`**, in its window caption and in the title its drawn titlebar carries (one `WINDOW_TITLE` const, so the two cannot drift). The tray's `Custom Preview` submenu and the file's own heading keep the shorter name, which is what the submenu and the configuration section are called.
- **`Picture Window` is drawn like every other list in the editor.** It was the one combo left out of the owner-draw install loop, so it kept the stock Win32 paint — a white box with a themed arrow dropped into a dark card — while the eight rows around it were themed. Nothing else about the row changed.
- **`System → Run as administrator` — Windows now starts this app elevated at a logon, with no prompt, and the row under `Run at Startup` is what asks for it.** A `Run` registry value is never elevated (Windows starts one with the logged-on token and raises no UAC prompt for it), so turning this on moves the startup from `HKCU\…\Run` to a **scheduled task**, `\RustHoverPreview`: a logon trigger for the account at the desktop, *Run with highest privileges*, `IgnoreNew`, no execution time limit and no battery conditions — Microsoft's own mechanism for an elevated logon start. The checkmark is drawn from the machine (the task there, enabled, at the highest run level, and naming this copy), so a task somebody disabled in Task Scheduler or in **Settings → Apps → Startup** reads as off and the startup row says `(task turned off in Windows)`; the reconciler at every start and every menu opening writes whichever mechanism the file asks for and removes the other, because both at once would start the app twice at a logon. Registering the task is the tray's one UAC prompt: an unelevated copy hands the write to an elevated copy of itself (`--apply-elevated-start on|off`, a launch that writes one thing and exits), then starts that task and leaves, so the tray icon that comes back is the elevated one — the same record the next logon will start. The startup entry was already written into the desktop account's hive when an elevated run was answered by another administrator's credentials; the task is registered for that account for the same reason. `Run this program as an administrator` on the file's compatibility tab is read as the same request rather than as a warning: with that mark the startup entry becomes the task and the row says `(elevated, via Task Scheduler)`.
- **`System → Elevate Hand-Offs (Warning)` — off by default, and the programs an elevated copy hands a file to are started as the desktop user.** A child inherits its parent's token, so an elevated copy starting a browser, an editor or `winget` was starting a program with administrator rights nobody was prompted for — and `winget` was installing into whichever administrator the token belonged to. Off, `Open in Default App`, `Open With...`, `Open Path`, `Edit Config.ini`, the release and engine pages, `winget` and an update's installer are started with the Shell's own token (`app::hand_off`): the token of the process at the desk, duplicated, which is what `explorer.exe` starts its own children with. A path or an address is handed to `explorer.exe` itself, whose `ShellExecute` turns it into the program the user's settings say. The monitor hint is what that gives up, and it is the right way round. On, they inherit the elevated token, which is what the warning is for. **The preview engines are not hand-offs** — mpv, FFplay, LibreOffice, ImageMagick, calibre, PeaZip and f3d keep the elevated token at either setting, because a composited window, a job object, a pipe and an injected hook DLL all need both processes at one integrity level. An elevated pin also opts `WM_DROPFILES` back in with `ChangeWindowMessageFilterEx`, so dragging a file onto it works instead of showing the no-entry cursor.
- **Two settings, `run_as_administrator` and `elevate_hand_offs`, both off in a file written before them** (`config_version` 3, a step that moves nothing and says so). `Reset to Recommended Settings` leaves `run_as_administrator` exactly as it is — removing the task is a machine write that needs the elevated token, and a reset raises no prompt — so it is not offered as a difference either.
- **`Path Method` — one row saying how the hovered file is written on the program's command line, and three placeholders that read it.** A path and a URL are different words to a program: `mpv` takes either, `ffplay` takes a path, and VLC handed a backslashed path answers `VLC is unable to open the MRL 'file://?/E%3A/Videos/…'` — a URL it reconstructed out of a path that was never one. The row sits **between `Arguments` and `Capture Method`** and offers five spellings of the same file: `Plain Path` (`E:\Videos\a b.mkv`, the default and what every preset did before), `File URL` (`file:///E:/Videos/a%20b.mkv`, and `file://server/share/a.mkv` for a share), `Forward Slashes` (`E:/Videos/a b.mkv`, nothing escaped, for a program that treats a backslash as an escape character), `Short Path (8.3)` (`E:\VIDEO~1\A~1.MKV`, and the plain path on a volume that keeps no short names), and `File URL (Literal)` (the URL with `%20` left as a space). **The placeholders are `{file}`, `{path}` and `{url}`**: `{file}` is the row's spelling, and `{path}`/`{url}` are fixed whatever the row says, so one command line may carry both at once (`--input={url} --sub={path}`). Each may be named more than once and may sit inside a value; with none of the three the file is appended last, in the row's spelling. They are spelled in braces because a placeholder here is this app's rather than the program's: `%s` is a printf field to one program and a substitution of its own to another (VLC's own `%` expansion is why `%S` cannot be used), `%1` is a file association's own parameter, and `$F`/`%f` belong to editors and scripts. The substitution is one pass over the token, so a file whose own name holds `{url}` is a file and not a second substitution of somebody's name.
- **`Path Method`, value by value, explains itself like every other list** — hovering it says what the row is for, and hovering a value in its dropped list says what that value is, including the one sentence worth having: a previewer that answers that it cannot open the stream is usually a previewer handed a path where it wanted a URL. The `Arguments` tip now names all three placeholders and what each one is.
- **Every list in the `Custom Preview` editor now names its own default**, not only the four that did. `Window` -> `Normal (Default)`, `Child Processes` -> `Disabled (Default)`, `Promotion` -> `Direct Promotion (Default)`, `Placement` -> `Tray -> Placement (Default)` (or `+ Hook (Default)` on a machine with the hook DLL, see above) and `Scaling` -> `Follow Tray -> Scaling (Default)` join `Capture Method`, `Sibling Windows`, `Picture Window` and `Path Method`, so a row with several values says which one a preset that has never been edited reads — the same `(Default)` mark the tray's own value menus carry, and derived from the setting's default rather than typed into the words.
- **`Picture Window` — a preset row saying which of the program's windows *is* the picture, and the answer to MPV Player's white, frozen preview.** `C:\Program Files\MPV Player\mpv.exe` is mpv 0.41.0-244 built with `win32-smtc`, and that feature's first act is a top-level helper window — class `mpv-smtc`, titled `mpv smtc`, `WS_CAPTION`, unowned, no `WS_EX_TOOLWINDOW` — created about 200 ms **before** the film's own window. Because this app's launch hands the program `STARTF_USESIZE` with the preview's box, USER32 gives that first top-level window the box: 1976x1112 against the film's 1936x1119. Same tier, both unseen, and 1.4 % more area, so the census adopted the helper and composed it into the hover through `DwmRegisterThumbnail` — a white rectangle over the listing that never changes, while mpv played the film perfectly into a window nobody was looking at. SVP's `mpv64\mpv.exe` is the same version **without** `win32-smtc`, which is why one build previewed and the other did not, and why every other row of the preset (`Capture Method`, `Child Processes`, `Broker Fallback`, `Sibling Windows`, `Path Method`, `Arguments`) changed nothing: none of them decides *which* window is the picture. The new row sits beside `Sibling Windows`, and **`newest_comparable` is the default**: of the windows in the best tier and visibility whose area is within 60 % of the largest, the one the program made **last**, once it has stopped making windows (350 ms of quiet), and at once where that window is one the program *shows* — and **a hidden winner always waits** for that quiet, since the case this value exists for has exactly one candidate for its first 200 ms (MPV Player's helper stands alone from 25 ms to 250 ms), while a window the program *shows* is taken at once. `largest` — the ranking every preset has always had — stays as the other value. Measured against every program this machine has a preset for, under the app's own launch, with the wait in place: MPV Player adopts the film at ~590 ms instead of the helper at 27 ms; VLC adopts its `VLC video main` window at ~610 ms rather than the `QTrayIconMessageWindow` the shorter rule took at 150 ms; SVP's `mpv.exe`, Windows 11's Paint, PhotoCraft and Dragon adopt the same window they always did, between 50 ms and 550 ms. What the wait therefore costs is latency on a preset whose program keeps its window hidden — about two thirds of a second — and what it buys is not showing the wrong one. Measured end to end on this machine with the app's own launch shape: `largest` adopts `mpv-smtc` at 62 ms and the desk over the host reads 93 % pure white with 0.0 % of pixels changing; `newest_comparable` adopts the film at 571 ms and reads 0 % white with 17.3 % changing. It also names the choice it made in `RHP_CUSTOM_PREVIEW_TRACE`, so a preset that still picks wrong says so in one line.
- **Three settings per preset say how far a `Custom Preview` may reach**, all of them off or unchanged by default: `Child Processes`, `Broker Fallback` and `Sibling Windows`.
- **`Child Processes`** — `Disabled` (default), `Children`, or `Children + Grandchildren`. A program that hands its file to a process of its own is a program whose window is not the one the launched id owns, and finding it means walking the tree — the same walk that lets a preview *hide*, and on teardown *end*, a process the user never named. `Disabled` therefore looks only at the pid this app began: no tree walk, no Job Object members, and no `custom_preview_hook.dll` written into a child, since the pre-attach is a pid this app never started. `Children` is one level; `Children + Grandchildren` is today's behaviour.
- **`Broker Fallback`** — whether an activator- or stub-started pid may be adopted. A packaged app (Windows 11's Paint) is begun by an activator that hands the file to a pid this app never started, and a Squirrel/Velopack or NSIS stub exits as soon as it has begun the real program, so discovery has a second road: a **new** process whose image name is the preset's, or which sits inside the preset's own install folder, tried after the launched tree has shown nothing. It is now a toggle rather than something every preset takes, because the pid it adopts is one the user never named.
- **`Sibling Windows`** — `Disabled`, `Cloak only`, `Cloak + Hide (Default)`, which is what every preview did before. During discovery each candidate is `DWMWA_CLOAK`ed so nothing of the program is composited while its window is picked; after adoption the program's other visible windows are `SW_HIDE`d (a modal `#32770` dialog is closed with `WM_CLOSE` instead of hidden). `Cloak only` keeps the first and drops the second, which is the half that used to run a program's splash over the listing for a tick. `Direct Window` keeps its carve-out at every setting — a window meant to stand on screen is the one a stray cloak kills — and this row is deliberately not a step of `Child Processes`: those windows belong to the process being shown, so nothing about them is a process-tree question.
- **`Performance` -> `Memory` -> `Respect Away Timer`** — checked by default, and the first row of the submenu because it is a rule about the three budgets under it rather than a size of one. **`Engine` -> `Away Timer`** has always been a clock about processes: an engine set to `Until away` is let go once no Explorer window has been reachable for that long. This is the same clock reaching the app's own memory — at that moment the decoded frames, the run a pinned picture was walked into, the frame a drag left behind, the timings of a picture that plays, and the three caches under the new `Others` row are all given back, because every one of them is memory held for a hover nobody is there to make. It fires **once per away period** — nothing accumulates while nobody is at the keyboard, so the first flush is the whole of what is owed, and the latch re-arms when Explorer is reachable again — and **nothing on screen is ever taken by it**: a window of this app's that is up (pinned, minimized into the taskbar, put away as a bubble, or detached into a process of its own) is a window its process keeps drawing, so that process flushes nothing and makes the flush it owes on the first tick after the screen is empty, provided the user is still away. Off, the timer bounds the engines alone, which is what the app did before the row existed.
- **`Performance` -> `Memory` -> `Others`** — the caches under `Memory` that are not stacks of decoded frames, held to one figure: the parsed page of text, the archive's listing, and the picture ImageMagick develops for a preview too large for the frame cache. `16 GB` down to `0 MB`, **`128 MB`** by default, and the three are now measured in the bytes they actually hold — a document's text and its line index, the names an archive was walked for, the PNG the engine wrote — and given back least-recently-used first until the total fits, rather than each being bounded by a count of its own (twenty-four documents, sixteen listings, one picture). A budget of `0` holds none of them between hovers, exactly as `Image` reads. Lowering the row trims the three at the moment it is set rather than at whatever parse happens to pass through them next.
- **Every control in the `Custom Preview` editor explains itself, and so does every value in every list** — hovering a row, a field, a button, a toggle, a stepper, the titlebar's three buttons, the status line, the preset list, or the label beside a row puts a tip up after half a second, and hovering a value in a dropped list explains *that value*: `Capture Method` -> `Invisible Layered` says what the transparent-window road is, `Child Processes` -> `Children + Grandchildren` says how far the walk goes, `Sibling Windows` -> `Cloak only` says which half of the suppression it keeps. Each one says the thing its label cannot — a tip that repeated the label would be worth nothing. The tip is a card of this app's own rather than a `tooltips_class32`: a layered, click-through, non-activating popup owned by the editor, drawn from the same `Palette`, with a rounded corner and a shadow in the alpha byte and the run hinted rather than outlined. It is composed once per sentence and moved rather than repainted, it stands above its control and flips below only where the work area has no room, and it is destroyed when the pointer leaves. **Its schedule is one reading of the desktop taken by a clock the window arms for its whole life**, not a message from a control: a label is a `STATIC` without `SS_NOTIFY`, the titlebar's three buttons are drawn rather than laid out, and a combo's dropped list is a window of its own that routes nothing back — so half of what the editor shows never says anything about the pointer, and a schedule that waited to be told about it never ran for those rows at all.

### Fixed

- **The hover's picture is the whole of its box again: no bar either side, and none above or below either.** The frame was read but two of the three places that needed it were given the wrong rect. A window has three sizes — its *client* (the document), its *visible frame* (the client plus the caption and border, which is what a DWM thumbnail composes, `2422x1424` on a 16:9 film) and its *window rect* (that plus Win11's invisible 7 px shadow border, `2436x1431`) — and a placement that mixes them is a preview with a bar in it. First, the host was placed at the **box** (`2406x1353`) rather than at the rect it had grown to, so the `2422x1424` picture was fitted into a `2406x1353` client and **52 px of the host's own background showed either side**. Second, the ask was fed the *window* rect where it wanted the client, so it added the frame again on every poll — `2406x1353` → `2420x1360` → `2434x1399` in three ticks — which left the player a client of `2420x1392`, a shape of 1.739 against the film's 1.778, and **the film letterboxed top and bottom inside its own window**. Both are fixed at the root: the host is the rect it grew to, and the ask is that same rect — a *fixed point*, since the client inside it is the box exactly — read once per poll and handed to every placement, so a program that is still restyling cannot have the ask land beside the host. The picture is now the whole of the host's client, drawn 1:1, and neither the player nor the host draws a bar. **Measured on the running app** after the fix, three hovers of 16:9 films: a `2168x1220` box asks for `2170x1252` (the box plus a `2x32` frame) in **one** tick where it used to climb for five, the host stands at `(-1, -31, 2170, 1252)` and the picture is `2170x1252` — the same rect, so the destination is the whole of the host's client — and the two other hovers read `1724x1001` and `2389x1375` host against the same picture sizes. Asserted in `the_ask_is_the_host_rect_so_the_client_lands_on_the_box_and_the_picture_on_the_host` and `the_ask_is_a_fixed_point_once_the_window_has_taken_it`.
- **A hand-off, and the restart the `Run as administrator` row makes, are started as the desktop user again.** The road both of them took was `Shell.Application`'s `ShellExecute` through `IShellDispatch2`, and on this platform that object has **no local server**: it is registered with an in-process `shell32.dll` only, so `CoCreateInstance` with `CLSCTX_LOCAL_SERVER` answers `REGDB_E_CLASSNOTREG` (`0x80040154`) and every call through it failed before the machine saw it. The row's restart answered "the app could not restart itself" for that reason, and every hand-off made while elevated did nothing at all. What is used now is the mechanism the trick is named after: the Shell's own token, duplicated from `explorer.exe` and handed to `CreateProcessWithTokenW` for a program, and `explorer.exe` itself for a path or an address, whose `ShellExecute` opens it with that same token. Where the token cannot be had, the Shell is still the one that performs it — a second Explorer forwards the path to the running one — so a restart comes back unelevated either way.
- **`System → Run as administrator` turned off takes the mark off the file and comes back unelevated.** Two faults behind one tray that vanished. The mark was cleared only on the way *on*: the guard read `!on || clear_compat_elevation()`, which short-circuits exactly when the row is being turned off, so `RUNASADMIN` stayed on the exe — a launch by hand kept raising UAC, `enable_startup` read that mark as "the user still wants an elevated start" and registered the **task** again instead of writing the ordinary entry, and the row's off state could not be reached at all. And the copy the off direction then asked for was the task's: `MultipleInstancesPolicy IgnoreNew` starts nothing while an instance is running, and the tray asking to be replaced by the task's copy *is* that instance whenever the elevated tray came back from the task itself — so the Shell reported success, the tray left, and no copy came back. The off direction now clears the mark first and writes the ordinary entry with the task taken away through `startup::settle_as_unelevated`, which asks for the row's answer rather than deriving it from the mark again; the mark is read through the same hive its write goes to and a key it cannot open is reported rather than read as "no mark at all". And a hand-over is now proven by the app's own single-instance name rather than by the answer to the start: `single_instance::wait_for_a_successor` opens (never claims) `Local\rust-hover-preview-single-instance` and waits for the name to be taken and held, and a successor that never stands leaves the tray where it is with a box saying the change is saved and the app could not restart itself — Exit, then the app again, is the same thing.
- **`System → Run as administrator` writes the task now, and a write that cannot be made no longer freezes the tray for half a minute.** Two faults behind one dialog. The elevated copy that makes the write is the one process of this app that uses COM before the tray's `CoInitializeEx`, so `CoCreateInstance` answered `CO_E_NOTINITIALIZED` (`0x800401F0`) and the write was refused before the machine saw it — reported as a security policy or an antivirus tool refusing the task, with `config.ini` left saying the row was on. `app::task` now puts the process in an apartment of its own (`CoIncrementMTAUsage`) rather than trusting its caller, which is the fault the reconciler at a start would have hit too. And the wait for that copy was a poll of the machine's state with a 30-second deadline, run on the tray's own thread: a refused write froze the tray — no right-click, no menu — for the whole of it before the dialog appeared. The Shell is asked with `ShellExecuteExW` / `SEE_MASK_NOCLOSEPROCESS` and the wait is on the helper's own process, so it ends the moment the write is behind it; the poll survives only for a Shell that begins the copy without leaving a handle, with a 10-second ceiling. A hand-over whose successor could not be started also takes the single-instance name back, instead of standing as a second copy of the app beside a name nobody holds.
- **A quoted path is one argument again, and no preset is handed the Shell's verbatim `\\?\` prefix** — two faults behind one white box and a wall of VLC errors. The Arguments field's "pasted run of flags" unwrap (`parse_arguments`) fired on *any* `-`-led word inside a quoted span, and a media file named `2026 - 02 - Batch/Sample Show/Sample Show … - 82 (1080p).mkv` has one: `"file:///E:/…/82.mkv"` was read as six arguments, and VLC asked for six media files (`…/2026`, a `-` it read as stdin, `02`, …), each resolved against its own working folder, and played none of them. The unwrap is taken now only where **the first word inside the span opens as a flag** (`looks_like_a_run_of_flags`) — `-`/`/`-led, no `=`, and no separator after the lead, so `E:/…` is not a flag. Second, every `Path Method` spelling reads the plain path (`CustomPathMethod::spell`), because a hovered file arrives from the Shell as `\\?\E:\…` and that is the form VLC turned into `VLC is unable to open the MRL 'file://?/E%3A/…'` — a URL it reconstructed out of a prefix that was never part of one.
- **A program's tooltip is not its picture: a window that has never been shown is judged by its shape as well as its size, and VLC's white box is what that is about.** VLC puts up a top-level `Static` titled `VLC ghk 3.0.24` at 136x39 before its media window exists — 5304 px², which cleared the 64x64 floor every candidate is held to, so it ranked as a main window, was cloaked and composed into the hover, and the preview was a white rectangle over the listing that never changed while the real 2279x1281 window arrived 150 ms later. A hidden candidate is a guess, because nothing of it has been composited and its rectangle is all there is to judge it by, and an area alone cannot tell a document from a program's own furniture: a window no look has ever found visible must also look like a picture — no side thinner than 64 pixels — while a window the program has shown is judged by its area exactly as before, so a small program's window is still a small picture rather than no picture at all. mpv's first hidden window is 136x100 and is untouched, and the hook's own latched handle takes the same rule.
- **A page the face has no glyph for is measured where it is drawn, in every preview that draws one** — the last release taught the text preview that Consolas carries no CJK at all and that a Chinese glyph is drawn out of the font the system links in, at a width of its own. Two previews that draw the same way were still counting characters: an archive entry's name was measured narrower than it is drawn, so its ink ran under the size column beside it and the end of it was clipped away, and a sound card's name was measured shorter than it is drawn, so it was judged to fit and drawn once with its tail eaten instead of scrolling. Both are measured now — the name, the header line about the archive, the facts line, its parting marks and the clock — and the archive's cut-to-the-room and the card's marquee travel come from the same measurement, so a name of Chinese is cut and scrolled where its own glyphs run out.
- **A Unicode page with no ASCII in it is read as Unicode** — the decode recognized a UTF-16 file without a byte order mark by the NUL bytes beside its ASCII characters, which is the half of every pair that a character above U+00FF does not have. A Chinese, Japanese or Korean page written by a tool that drops the mark — every character above U+00FF, so not one NUL in the file — went past that check to the legacy code page and came out as a line of accented Latin letters. It is recognized now by what it decodes to: a page whose every character is one East Asian text is written in, read little-endian, which is the order Windows and every tool that writes `Unicode` writes. The NUL check itself now accepts a NUL on either side of the pairs as the byte order rather than requiring NULs in most of them, so a page that is a word of Chinese and a space is no longer refused.

### Changed

- **The boxes the startup and administrator rows can show are written in plain words** — what happened, what it means for the app and what a person can do about it, with the registry value, the compatibility layer and the task's run level named only where naming them helps, and no dashes standing in for a comma.
- **`System → Run as administrator` is the same setting for every launch, not only for a logon.** Windows starts this app two ways — a logon, which the scheduled task carries, and a launch of the executable itself, which no task is involved in — and the row now writes both halves of what it says: the task *and* the file's own *Run this program as an administrator* mark (`HKCU\…\AppCompatFlags\Layers`, one value per path, `~ RUNASADMIN` added to the layers the file already carries). A double-click, a shortcut, a file association or a `Start → Run` line therefore raises the UAC prompt too, which is what a row that says "run as administrator" was taken to mean. The mark is written **after** the task and never before — Windows starts no `Run` value whose file carries it, so a mark over the entry the task was meant to replace would be a machine where a logon starts nothing — and turning the row off still takes it off first, before the ordinary entry goes back. `Run at Startup` turned off no longer clears it: a startup turned off is not an elevation turned off, and with **Run at Startup** off the row writes the mark alone, with no task and no prompt. A mark that could not be written or taken off is reported on its own rather than as a startup failure, in the direction it failed: the two leave two different machines, and the one left by a mark that would not go is a `Run` value Windows starts nothing from.
- **A preset written before these keys existed reads as `Disabled` / `off` / `Cloak + Hide`** — the walk is gated, the broker road is off, and window suppression is unchanged. A new preset from the editor's `+` starts the same way.
- **The editor has three rows under `Capture Method`, and a fourth beside them** — `Child Processes`, `Broker Fallback` and `Sibling Windows`, in that order and in the tab order between `Capture Method` and `Picture Window`; `Picture Window` then stands before `Promotion`, and the window's default and minimum height grow to hold them all. `Picture Window` is not a step of the three above it — those say how far past the program and how far around the picture this app may reach, and this one says which window is the picture.
- **`Path Method` sits between `Arguments` and `Capture Method`** — in the tab order, on the label column, and in the window's minimum height: a spelling is a thing `Arguments` reads rather than a step of anything.
- **The editor's tips are the app's own window, not the platform's** — a `tooltips_class32` is the system's font, colours and schedule, and it is the one thing `shell::window_classes` already has to read *through* to find the row beneath it. `ui::tip` is one popup per sentence, and the words are a table (`ui::tip::editor`) held to the control tree by a test rather than to a count in a comment.

## [0.6.3] - 2026-11-25

### Added

- **`Open Path` on a pinned sound's card, right under `Open With...`** — Explorer comes up on the folder the file lives in **with the file picked out and scrolled to**. It is the one row of that group that hands nothing over: the card stays up and the sound goes on playing while the folder opens beside it, so a playlist is not interrupted by looking at where a track is. The selection is the Shell's own (`SHOpenFolderAndSelectItems`), so a folder already open is taken to rather than opened twice and the file is marked in the window the user already knows; it is made on a thread of its own with a single-threaded apartment, so the card is not held up waiting for Explorer. That call takes no monitor hint, so unlike the two hand-offs above it lands where Explorer puts it rather than on the pin's own display.
- **A right-click on a row of the playlist band semi-highlights that row, and the card's three file rows are about it** — `Open in Default App`, `Open With...` and the new `Open Path` hand over the row the press landed on rather than the sound that happens to be playing, and the row is washed half as far as a pick's wash so the file a hand has asked about is the file it can see marked. A right-click that lands off the rows — on the card, on the band's pad, on a row the query has hidden — names nothing and the file that answers is the one the pin is showing, which is what those rows have always meant. The mark goes away with the menu that named it, by every road the menu has out of.
- **`Run at Startup` is answered by the machine, and written by the setting** — the row's checkmark is drawn from the entry **and** from the flag Windows keeps beside it under `Explorer\StartupApproved\Run`, so an entry turned off in Task Manager or in **Settings → Apps → Startup** reads **Run at Startup (turned off in Windows)** rather than a yes on a machine where nothing starts — and an executable marked *Run this program as an administrator* reads **Run at Startup (needs Run as administrator turned off)**, since a `Run` value is never elevated. Clicking the row writes the command and puts that flag back on in one go. `run_at_startup=true` is now an instruction as well as a record, asked at every start **and every opening of the tray menu** (three registry reads when nothing is wrong): an entry a cleaner removed, one Windows has been told not to run, one missing, and one naming a copy that has since moved are each written again, and the file is brought back into step with what the machine holds in the same pass — where before only a first run ever wrote the entry and a missing one was never brought back.
- **A startup entry written from an elevated run lands in the account at the desktop** — where the elevation prompt was answered by a *different* administrator's credentials, `HKEY_CURRENT_USER` is that administrator's hive and an entry written there is one no logon of the user at the keyboard reads. The SID of the desktop's own account is read from the Shell's token and the entry is written under `HKEY_USERS\<that SID>\…` instead (`app::elevation`), with a fallback to `HKEY_CURRENT_USER` where the account's hive is not loaded.
- **A document, ebook, page or font is drawn on an elevated run** — WebView2 refuses to start its browser process from an elevated token, which left every preview that engine draws with nothing in it on a machine where this app was started as an administrator. `--no-sandbox` is passed where the token is elevated, and only there.

### Changed

- **The startup value is written quoted, and into a `Run` key that is created if it is gone** — a folder with a space in it is one path to `CreateProcess` rather than a path and half an argument, and a `Run` key another tool deleted is written rather than silently failing to be opened.
- **A startup write that the machine refuses says so** — `enable_startup`/`disable_startup` answer an `Outcome` rather than nothing, `config.ini` keeps what the registry really holds rather than what was asked for, and a refused write is reported in a box naming the key instead of leaving a checkmark that flips back by itself.

### Fixed

- **A text preview mixing Chinese and Latin is drawn the way it is laid out** — the preview measures a line as `characters × advance`, which holds for Consolas and every glyph Consolas carries, and Consolas carries no CJK at all: a Chinese glyph is drawn out of the font the system links in, at a width of its own. A file like `漢字Kanji` or `漢字Sample file` was therefore laid out shorter than it was painted, and every run after the first Chinese one landed inside the ink of the one it followed and had its own tail clipped at the box it was given — read on screen as Latin text drawn over Chinese, or as text simply eaten. A run holding a character outside ASCII is now measured once through GDI and carries the width of each of its characters, and that one answer places the run, breaks the wrap, cuts a selection's wash and a find's band, lands a press and draws a caret; a run that is ASCII is not measured at all and keeps the arithmetic it had, so a page of source or prose costs what it always cost.

## [0.6.2] - 2026-11-25

### Added

- **Each preset has an `Arguments` field** — the command line the program is started with on a hover and on a promotion, parsed as `CommandLineToArgvW` does (double quotes, backslashes before a quote, single-quoted groups), with `{file}` standing where the file goes — named once, twice, or in `--input={file}` — and the file appended at the end where no `{file}` is written. A hand-written `;`, `#`, `[` or `]` survives an INI round trip, and a field pasted as one wrapped run of flags (`"--fullscreen --silent"`) is unwrapped rather than handed over as one argument.
- **`Placement` per preset** — `Tray -> Placement` (default, what every preview had before), `Tray -> Placement + Forced`, or `Tray -> Placement + Hook`: a program that puts its own window up at its own size is held at the hover's box, and the hook — with the cursor-shift standoff, the settling pass and a `CMD_ENFORCE_NOW` re-snap — is what holds one that keeps moving. A machine missing the DLL reads `(.dll is missing)` on that row and cannot take it.
- **A launcher's real window is found, and not only the launched program's** — a preset naming a stub (Squirrel/Velopack's `app.exe`, an NSIS launcher, a 32-bit launcher that hands the file to a 64-bit program) still gets its window: discovery walks the preview's Job Object and adopts a **newly created** process whose image sits inside the program's own install folder, and candidates are ranked in tiers rather than by size alone — a titled unowned main window first, then a titled one under a hidden helper owner, then an untitled visible one, then a tool window.
- **`custom_preview_hook.dll` attaches to job children before they resume** — 64-bit children of the preview's job are hooked while still suspended (`NtGetNextThread` enumeration, a 1 ms poll for the first 150 ms), so a window a launcher's grandchild creates is cloaked before anything of it reaches the compositor, and a hook of a launcher that will not take one falls back to the census instead of ending the hover.
- **`RHP_CUSTOM_PREVIEW_TRACE`** writes the hover's road to `%TEMP%\rhp-custom-preview-trace.log` — the candidates the desktop answered, the window that was adopted and why, the technique's placement, hook hits and every drift — and `.env.local` is now read from beside the executable as well as from `%LOCALAPPDATA%`, so a diagnostic flag can be set without touching the machine.

### Changed

- **Deleting a preset is confirmed in a card of this app's own, not in a Windows dialog** — the `Custom Preview` editor asks it on itself: a dimmed scrim over its whole window and a rounded, shadowed card on it, drawn from the same `Palette` the editor is drawn from, so it is One Dark Pro with one theme and Atom One Light with the other. Nothing of the platform is in it — no beep, no fade, no system font, no `Yes`/`No`; the text is drawn normal-weight in grayscale anti-aliasing so it is the same weight as the sentence beside it, and every border is a fill inside a fill, so a button's rounded corner is a curve rather than a stair — and the safe answer is still the default: `Enter`, `Space` and `Escape` cancel, `Tab` or an arrow moves the ring onto `Delete`, and the card losing the foreground cancels too.
- **A preview is ended when the pointer leaves it, and never begun again at that spot** — the custom hover reports whether the pointer is on the host, on the source, or on any visible window the spawned program owns, so a `Direct Window` preview or a window still appearing is a hit as well; leaving the item, leaving Explorer, minimizing it or losing the focus takes the preview down and latches the file at that point until the hand moves, which is what stops a spawn-close-respawn loop. A forced placement that is still settling is not dismissed by the moving box, and a missing `.exe` a preset names leaves the hover to the built-in previewers rather than to a program that is not there.
- **A preview's program never touches a console** — launched with `CREATE_NO_WINDOW` and `NUL` on all three standard handles, so a console-subsystem previewer (`mpv.exe`) neither flashes a window nor writes over an open terminal, on the hover or on an `Open as New Process` promotion.
- **The editor's rows read `Capture Method` and `Promotion`**, and `Placement` sits between them and `Window`; the window is a little taller to hold the row.

### Fixed

- **The hook does not take the foreground or a size from the program** — a cloaked window answers `WM_MOUSEACTIVATE` with `MA_NOACTIVATE`, and a `HCBT_MINMAX`/`WM_SYSCOMMAND` that would maximize, minimize or resize it is refused while the rect is locked.
- **A preview is not dismissed by its own settling window** — the cursor-exit and window-hit guards stand off while a forced placement is snapping, and the standoff is a lock-free flag rather than a window read.
- **A program's close does not raise the terminal behind it** — the foreground is restored to the window that held it before, only where that is still what the user was on.

## [0.6.1] - 2026-11-24

### Added

- **The portable build is a zip, and it holds everything a launch needs** — `rust-hover-preview.exe`, the `custom_preview_hook.dll` that `In-Process Hook` loads and an empty `.portable` marker, since a lone executable could hook nothing and a copy without the marker is not portable at all.
- **A `.portable` file beside the exe moves every folder of the app's beside it** — `config.ini`, `theme`, `engines`, `webview`, `libreoffice` and `.env.local` all answer through one root (`paths::data_root()`), kept in `rust-hover-preview\` next to the executable, so an unzipped copy leaves nothing on the machine but its caches in `%TEMP%` and the one startup entry.

### Changed

- **The hook DLL is found beside the exe, then in `%LOCALAPPDATA%\rust-hover-preview`** — a lone executable can be given one, and the installer now carries it as a resource rather than a `binaries` entry (which would have named it `.exe`).

### Fixed

- **`Capture Technique` says when the hook cannot run, and does not take that pick** — a machine without the DLL reads `In-Process Hook (.dll is missing)` where it would read `(Default)`, so a preset is never written to a technique that would silently fall back to `Invisible Layered`.
- **A portable run is never updated by an installer** — an update in one would put the app under `%LOCALAPPDATA%` and leave the folder it was started from holding the older version, so there the `Update Available` row asks for the portable zip, both answers open the release page, and nothing is installed silently.

## [0.6.0] - 2026-11-24

### Added

- **Custom previews — a program of your own draws the preview** — `Tray → Custom Preview → Edit` opens an editor for presets, each one a program and the extensions it claims, written as `[custom:<name>]` sections of `config.ini` (`exe`, `extensions`, `enabled`, `window_mode`, `scaling`, `capture_technique`, `promotion_technique`, `volume`, `volume_enabled`) and bounded at a hundred. A claimed file is not decoded, read or drawn by this app at all: the program is started with the file, its window kept off the desktop, and its window composed into a hover host of this app's through `DwmRegisterThumbnail` — live, at whatever rate the program presents, and never a `PrintWindow` capture that a GPU-drawn program answers with black. A preset outranks every list this app ships, so a name it claims never reaches a reader or an engine, and the pin key opens that program properly rather than pinning a picture of it.
- **`Tray → Custom Preview → Enable`** — the master switch (`custom_preview_enabled`, on where the app starts) that hands every claimed name back to the built-in previewers without touching the presets.
- **`Tray → Custom Preview → Edit` presets can be dragged into an order, and the top one wins an extension two of them name** — a `.jpg` claimed by both `Paint` and `Photoshop` is previewed by whichever sits higher in the list, so the order is the precedence between presets rather than only the shape of the list. The order is written to `config.ini` as `custom_preset_order` (`[settings]`), the names top first; a preset written by hand with no place in that list is listed after the ones that have one. The order the `[custom:<name>]` sections appear in is unchanged — they are written alphabetically — which is why the list is a key of its own.
- **Each preset picks how its window is captured** — `In-Process Hook` (the default, and the new `crates/custom-preview-hook` DLL it needs: `WH_CBT`+`WH_CALLWNDPROC` attached to the program's own thread before it resumes, `DWMWA_CLOAK` plus a synchronous rect lock, so nothing of it is ever drawn on the desktop), `Invisible Layered` (1/255 alpha + thumbnail), `Behind Host` (on-monitor, under an opaque host), `Off-Screen (DWM)`, `Direct Window` (the program placed straight at the preview rect, click-through), and `Off-Screen Staged` (staged at `-10000,-10000`, then revealed in place with a `DwmFlush` barrier). A missing DLL or a hook that will not attach falls back to `Invisible Layered` rather than showing nothing, and a window that is late to appear is still adopted.
- **And how it is promoted** — `Direct Promotion` (default: the live preview window is detached in place, its job handle released, and it is lifted above Explorer and Aero-flushed once, with no second launch and no flash) or `Open as New Process` (the preview ends and a fresh, untouched process is started on the file). A promote keeps the fit-to-screen size the hover had, insets and all.
- **Per-preset `Window` and `Scaling`** — `Normal` or `Borderless` for the frame the picture is taken of, and the same shares the tray offers (`Fit to Screen`, `Screen 100%`/`75%`/`50%`, or a percentage) or `Follow Tray`, which takes the row the file's kind's own scaling names. A share is of the room the placement leaves, so `100%` fills the screen rather than the size the program last left its window at; a picture gives its own shape to the box and a file that declares none takes the program's window's, read once before the window is parked.
- **A preset can set its program's volume** — `volume_enabled` applies the preset's level to the program's WASAPI sessions from a worker thread, so a session the mixer has at zero or muted is turned up where the player itself cannot be told; off, Windows' Volume Mixer keeps the program.
- **Deleting a preset asks first** — the box names the preset that would go, its extensions and its program, and belongs to the `Custom Preview` window rather than to nothing; a preset's section is written out of `config.ini` by the autosave that follows, so nothing puts it back.
- **The app's own icon, redrawn** — a 512-pixel vector render (`assets/icon.png`) and the seven-size `assets/icon.ico` built from it, worn by the executable, the tray, the Installer and the install entry.

### Changed

- **`Custom Preview` saves itself, and the rest of the app follows at once** — the `Save` button is gone: a field is written when it is left, never per keystroke. The triggers are the ones that mean the user is done with what they were editing: the focus leaving a name, extensions, program, percentage or volume box, a pick confirmed in `Window` or `Scaling`, the volume thumb released, the `Enabled` switch flipped, a program chosen in the browse dialog, a dragged row dropped, and the window itself going inactive or closing. A write that changed nothing writes nothing, and a preset the file may not hold — no name, or two of one name — is refused with the reason on the status line rather than written. Each write bumps the cross-process configuration generation and sends `PreviewMessage::ConfigChanged`, so the tray's rows, the hook's bindings and every viewer read the presets immediately rather than at their next one-second look; the file watcher no longer sees the editor's own write as an outside edit.

### Fixed

- **A pinned window's taskbar hover is the pin, not a picture of the desktop** — the still a put-away pin handed the Shell was taken with `GetDC(NULL)` and `BitBlt`, so anything standing over the pin's windows leaked into its own thumbnail and Aero Peek. It is now read from this app's own in-memory surface, or from the window the picture is really in by `PrintWindow(PW_RENDERFULLCONTENT)`, and `WM_DWMSENDICONICLIVEPREVIEWBITMAP` is answered in the same aspect-preserving picture across the stand-in, the film host and the pin's own window — including after a swap of files while the pin is away.
- **Taking a hover up as a pin no longer stutters the film or drops the hover a frame early** — the live hover host is promoted before the pin is painted, so no frame is captured off the player and painted back as a cover; `SW_HIDE`/`SW_SHOWNOACTIVATE` are replaced by `ITaskbarList` `AddTab`/`DeleteTab` so a live video window is never unmapped while its band is synced, an unchanged host rect is not placed again, and the synchronous `DwmFlush` is out of the show path. The hover's own hide is deferred by a frame and the pin and host are committed in one `DeferWindowPos` transaction, so the two no longer cross each other on screen.
- **A custom preview's hover no longer flashes the program it starts** — the launch asks for a hidden window and restores a program that opens maximized, its every window is hidden again on each poll until one verifiably stands parked past every display, and the program outlives the hover by two seconds so a flicker of the pointer is not a fresh launch: the same program is shown again instead of a second one flashing on the desktop.
- **A preset's `On`/`Off` pill is drawn on a row and nowhere else** — an empty list that has just been clicked asks for its focus rectangle with `itemID == u32::MAX`, so the pill sat on the empty field.

## [0.5.11] - 2026-11-23

### Added

- **`Pin Mode → Scaling`** — a row for what a pin's window does with its size when it swaps files (until it is resized by hand, the default, or the Scaling settings afresh), written `pin_scaling_mode` in `config.ini`.
- **`Scaling → Bypass Placement`** — a row for hover sizing and placement as one answer (off where the app starts, written `bypass_placement` in `config.ini`): a preview is sized against the whole work area rather than against the room the `Position` quadrant or the `Avoid` region left it, and lands in the largest half of the display that is clear of the pointer, so `By Screen 75%` is 75% of the screen rather than 75% of a quarter of it. A keyboard hover is centred in the work area at its full share, and the spinner before a preview is still placed at the pointer corner.

### Fixed

- **A pinned window swapping files no longer shrinks itself twice** — under a `By Screen` share the bound the window already had was fed back in as the room and the share applied again, so each swap stepped the pin a share smaller; a swap constrained by a bound now fits to it once.
- **A multi-key trigger chord is held only with its companions held** — `ctrl+alt` latched on the `Alt` edge alone, so the trigger answered a hand that was never on the chord; a latched slot is now read as held only where its companions are down as well.
- **`Space` in a focused media pin is no longer also a pin press** — the key hook counted the press before asking whether the caret's pin answers `Space` itself, so play/pause also took a pin up or brought it down; a pin command the focused pin owns is passed on without a press counted, and the count that does land now wakes the preview loop rather than waiting out its own tick.
- **A path holding `[`, `]` or a leading `@` is handed to ImageMagick on stdin** — those characters are ImageMagick's own subimage, glob and list syntax, so the file was parsed as a filename pattern rather than opened and no picture came back. It is passed as `<ext>:-` down a pipe instead, so the path itself is never spelled into the command line.

## [0.5.10] - 2026-11-22

### Fixed

- **A hover is no longer blanked by an answer that arrives for the file already on screen** — a second `Show` for the file the hand is on (a replay, a box measured late) was built as a new preview: the video's frame or the spinner a player was being waited behind came down before the rebuilt one went up, which read as a blink of the desktop on a native video and could drop the wait on the player routes. A `Show` for the file already showing, or already waiting, is now carried on as the wait it is — only the place it is laid out at and the frame that lands are its own.
- **`Scaling → Video → By Screen` is a share of the display again** — every video share but the plain fit was read as a share of the film's own pixels, so a 640x360 film at `By Screen 50%` on a 4K display was previewed at 320x180 rather than at half of the fitted room, and `By Screen 50%` and `By Own Size 50%` were the same size. A video's share is now read by one function (`effective_preview_scale`) on every road — a hover, a fresh take-up of a pin, a size a pinned window is put back to and a pin's own swap — so `By Screen` shares are the room the player's window is given, reduced, and only `By Own Size` percentages are of the film itself.
- **A `Scaling` row picked in the tray reaches the very next hover** — a hover is drawn by the viewer process, whose own copy of `config.ini` is reloaded by a one-second watch, so the first preview after a share was picked was laid out at the share it replaced and only the second at the new one. The scaling rows now say so on the seam (`PreviewMessage::ConfigChanged`) and the viewer reloads the file before the hover is laid out. Nothing already on screen is rebuilt.
- **A `.ico` or `.cur` preview is no longer blurred** — the codec numbers an icon's entries as frames of their own, smallest first, and the reader took frame `0`: the 16-pixel entry of a seven-size icon, upscaled forty-fold to fill the preview. The largest entry is now the one measured and decoded (`its_largest_frame`), so the preview is the 256-pixel picture the file carries rather than the blurred copy of its smallest one.

## [0.5.9] - 2026-11-17

### Added

- **`Preview Settings → Audio → Pin Mode → Playlist → Always Open Playlist`** — a row for whether a sound taken up pinned comes up with its playlist band under it, off where the app starts and written `pin_mode_audio_playlist_always_open` in `config.ini`. A band is only ever a sound's card's, so this is the one road that opens one with no press behind it.
- **`Preview Settings → Audio → Pin Mode → Playlist → Camera Follows on Seek`** — a row for what a step of a pinned sound's walk costs the playlist band under it, on where the app starts and written `pin_mode_audio_camera_follows` in `config.ini`. On, the band's camera goes to the row the step landed on; off, the band keeps the scroll the hand left it at and the file is only read off the card.

### Fixed

- **A pinned film's chrome frame stays in sync with its film host across display movements and snapping** — moving the film host across displays or snapping it via `Win`+`Shift`+`←`/`→` or Aero Snap dispatches `WM_WINDOWPOSCHANGED` and `WM_DPICHANGED` to the host, which now synchronizes the pin chrome window's position, DPI, and layered preview rendering, while moving the pin chrome window synchronizes the film host window in return.
- **A pinned MPV film is no longer shown zoomed in after `Win`+`Shift`+`←`/`→` carries it to a display of another scale** — Windows hands a carried window the rescaled rectangle it suggests before the player's video output has followed it, so the first `osd-dimensions` a pin reads after the carry is still the size of the display it left (measured on mpv 0.41.0: 1-6 ms stale over six of ten carries). That answer was kept against the doubled client the window already had, and nothing asked again, so the crop was fitted into half the film's width and height — the picture zoomed into its middle. A source whose player's answer is not the client its window is at is now asked again every 8 ms, off the pass that already watches the player, until the answer is that client. Native frames and FFmpeg's player were never affected: neither answers over a pipe, so both are cropped by the client the window is at.
- **A maximized pin carried to another display keeps its maximize and moves its restore box** — `Win`+`Shift`+`←`/`→` while a pin is maximized refits the window to the target display's work area and DPI, and translates and DPI-scales the unmaximized restore geometry (`translate_restore_rect`) so un-maximizing later restores it at the same relative offset on the new monitor rather than dropping the maximize or refusing the move.

### Changed

- **A pinned sound's playlist band follows the file its walk stepped onto** — a **Next**, a **Previous**, or the file an end of file goes on to names no row of the band, so the row the walk landed on is scrolled to the middle of the list, and to the nearer end where the middle of it is not there to be had. A row the band is already showing is not scrolled for: a step into a list the hand can already read is left where it stands. Only the camera moves — the rows, the pick and the shuffled walk are untouched.
- **A shuffled sound pin's playlist is drawn A-Z** — with `Pin Mode → Shuffle` on, the band under a pinned sound showed the shuffled order it was stepping through, which made the list read as a jumble rather than as the folder the hand was looking at. The band is a list the hand reads and the shuffle is how the pin *steps*, so the rows are now drawn in natural name order while the walk keeps its hidden shuffled order underneath: **Next**, **Previous** and the file an end of file goes on to still follow the shuffle, and a row picked in the band still plays the file it names.

## [0.5.8] - 2026-11-15

### Fixed

- **`Pin Mode → Always On Top` off is respected again while the user works in a listing** — a pin with `Update Preview` and `Move To Top` on kept the topmost band for as long as the listing it follows was in front, which made the setting mean nothing for that listing: a click in Explorer, in Everything or in a dialog that named no file could not put the pin behind it, because the lowering road asked `pin_holds_the_front` and the band answered yes. The band belongs to the press that took it and is given back on that press's own clock — the activation and the tooltip a pick has to be kept out of, and no longer — so a press that names no file puts the pin behind the listing again.

## [0.5.7] - 2026-11-15

### Added

- **A pin can be taken up with previews turned off** — `Enable Preview` off used to mean no hover, and a pin key pressed in that run therefore nothing at all. `Pin Mode → Enable` is a setting of its own, so the pin key now names the file under the pointer and the pin comes up cold on it: the box is measured from the file rather than from a hover that never existed, and the file is loaded into the window on the tick after. A press on a folder, a gap between rows, or a file nothing previews still does nothing. Written `pin_enabled`, `preview_enabled` in `config.ini`.
- **Home and End jump to the ends of a pin's playlist** — with no text page holding caret focus, `Home` and `End` jump directly to the first or last item in the pinned window's playlist or band instead of stepping one by one.

### Fixed

- **A remapped or swallowed `Alt` no longer makes the trigger key dead** — the tick read the key's held state through `GetAsyncKeyState` alone, so a program between the keyboard and the desktop (AutoHotkey, PowerToys' Keyboard Manager, a vendor driver) that re-sends or eats it left both `trigger_key_mode` directions answering nothing. The low-level keyboard hook now latches the trigger chords' edges as it already sees them — one atomic bit per slot, nothing counted and nothing swallowed — and what the tick asks is that latch OR'd with the poll; a latch the hook has not been given an edge of for 200 ms is cleared where the poll says the key is not down, so a release the hook was never shown cannot hold every preview back for the rest of the run.
- **A malformed key setting says so instead of falling back in silence** — `pin_key`, `toggle_key` and `trigger_key` each fall back to their built-in default when the spelling is not a key name this build reads, and nothing was said about it, so a typo read as a key that does nothing. One `config.ini` line now names the setting, the spelling and the default it fell back to; the file is not repaired, and the setting still falls back as it did.
- **`Enable Preview` no longer takes a standing pin down** — the two rows are different settings, and the row about hovers was ending a window the user had put there: only `Pin Mode → Enable` off, the pin's own close button, or its media going away ends it now. The trigger key still takes a pin down where `Affect Pin Mode` asks for it.
- **A cold pin of an HTML page or a font no longer flashes the default application icon** — the window was put up before the browser had drawn anything, and the band it framed was the Shell's picture of an engine window that had presented nothing, which the Shell draws as that window's icon: the giant blue-and-white `.exe` pictogram, standing there for as long as the page took. Nothing of the pin goes up until the page is on the screen now (`the_pins_page_is_on_the_screen`, which `show_pinned_window` and a fresh page registration both wait on), and the loop's own page road raises the window and draws the band in the same pass the engine names its file. A pin already on the screen keeps it, so a walk between two pages is unchanged.
- **A mouse pick on a row's text no longer flashes the listing over the pin** — in voidtools Everything, clicking the *text* of a result row while a pin was up put the pin behind Everything for a moment and then brought it back. The window under the press was read through the `tooltips_class32` popup Everything draws over the row, so the press read as a press in that program's window rather than in the listing: the pin was lowered for it, and the pick the same press made raised it again a tick later. A press on the row's empty space had no tooltip over it and was never read that way, which is why only the text part showed it. The point's own reading now takes a tooltip off the answer and descends into the window below it, for the press road and for the pointer the hook reads, so a hovered row under a tooltip is read again as well.

## [0.5.6] - 2026-11-13

### Added

- **`Preview Settings → PDF → Pin Mode → Full Mode` — interactive PDF reader in pinned windows** — pinned PDF previews open in WebView2's full Chromium PDF viewer by default (`pdf_full_mode = true` in `config.ini`), enabling continuous scrolling, text selection, page search (`Ctrl+F`), and zoom, inside the pin's native chrome frame. Turning it off falls back to the single-page raster preview.
- **`Preview Settings → PDF → Pin Mode → Autofocus on PDF` decides whose the keyboard is** — on where the app starts (`pdf_autofocus = true` in `config.ini`): the viewer in a pinned PDF claims keyboard focus upon reveal/resume so arrows, page keys, and search go straight to the document. Off, the pin keeps keyboard focus so arrow keys continue walking the Explorer folder list.
- **`update_check_hours` — one period for both update switches** — how often the update checks may ask GitHub, in hours (`config.ini`, 6 by default, so `24` is a day), and the tray's own timer that makes the checks happen with it: a run now checks every period whether or not the menu is ever opened, re-arming the timer from the file each time it fires, so a hand edit is honoured on the spot.
- **A silent install lands when the app is idle, not only at startup** — an install a check found over a pin, a preview or an open menu is owed rather than dropped, and the tray's short tick takes it the moment the screen is empty.

### Changed

- **`System → Silent Auto-Update` installs from any check while the app is idle** — instead of only from the check a run makes as it starts.
- **`Performance → Memory` lists `Decode Budget` first, a rule under it, then `Image` and `Animated Image`** — the ceiling one file may be answered for sits above the two budgets about what is *kept*: whether a preview happens at all is the question a hand reaches for first.
- **`Animated WEBP` is now `Animated Image`** — the room a pinned picture's held run of frames is given is a GIF's as much as a WebP's (see `pin_index`, which walks both), so the row no longer names one of the two formats it bounds. The setting behind it keeps its name, `animated_webp_budget_mb`.

### Fixed

- **Instant cold-pin responsiveness on videos and documents** — `animation_frames::begins_a_walked_container` probes 12 bytes for container signatures (`GIF8`, `RIFF`..`WEBP`, or PNG) before attempting whole-file animation timeline reads, and `is_an_indexed_picture` gates the frame run walk during pin installation. This prevents reading multi-gigabyte video or document files whole under the decode budget and removes multi-second UI freezes when pinning cold files.
- **Pinned video swap transition stability** — video swap holds track the active player instance on the band (`on_the_band`) rather than relying on global `VIDEO_PID` (which could be overwritten by rapid subsequent picks), preventing held transitions from timing out and waiting the full `VIDEO_START_WAIT_SECS`.
- **Loading arc spinner suppressed over active film bands** — stepping onto a slow file while keeping the current film playing suppresses the circular arc spinner over the active video frame, preventing the appearance of a stuck spinner on playing video.
- **Pin window edge hit testing and drag gesture retention** — pointer edge hit testing reads the live client rectangle rather than stale cached bounds (preventing spurious resizes after window maximizes or display changes). In-flight mouse drag captures anchor to the initial press and maintain tracking across child HWND pointer takeovers.
- **`Performance → Disk Cache` is back in the tray** — the reorganisation that split the old `Cache` block into `Disk Cache` and `Memory` built the three disk-cache size menus but never attached them to `Performance`, so `Document`, `Image` and `General` (the page, the developed picture and the general temp-file budgets) had no row to reach them: they could only be set by hand-editing `config.ini`. The submenu sits above `Memory` again, as `Performance → Disk Cache → Document | Image | General`, `128 GB` down to `0 MB`, with `0` keeping nothing between hovers.
- **`Pin Mode → Update Preview → On Hover` off is honoured in Everything and Q-Dir** — with the hover off the pin follows a listing's *selection*, but those two listings answer the file under the hand instead: their rows are read out of another process's `SysListView32`, where the row is asked for by point rather than by the list's own selected row, so a pointer merely crossing the results swapped the pin as surely as `On Hover` on did. Both now answer the listing's focused row (its first selected row where nothing holds the focus), so a hover moves the pin there only where the setting asks for one, and a click or a key still does.
- **A pinned document put away into the taskbar comes back at its own band, not at the file's before it** — a pin the Shell minimized is a pin the app cannot move: both `MoveWindow` and `SetWindowPos` are refused while `IsIconic` stands, and the show that brings the window back lands it at the box it went down in. A file picked in the listing while the pin was away is a take-up at *that* file's box, so the WebView2 viewer — a window of its own, and one whose placement is a call rather than a restore — moved to the new band while the pin's chrome came back at the old one, and the document stood a few hundred pixels out of the window it belongs to. The window is now placed where the pin says once the show has brought it back, and the maximized form a restore comes into is left to the form.
- **A walk between two documents is the same browser navigated, not a viewer taken down and another made.** The window, its box, its environment and the page it is showing are kept, and Chromium holds the old page up until the new one commits — so a step of a walk is one document replacing another rather than a band emptied and filled again (`a_walk_between_documents_keeps_the_viewer`, `Host::navigates_to`, `take_down_pinned_media`).
- **A pinned page is never rasterised.** Reading page one with `Windows.Data.Pdf` is the hover's road — a card is one page — and for a pin it was a whole file decoded for a picture nothing paints: the band's paint asks the row and the file's kind (`the_document_holds_the_band`), and a pinned page's media is its kind alone (`a_documents_media`), so a walk reads each file once, by the browser that draws it. The bubble a collapsed pin leaves still shows a page, read off the file on a thread of its own (`grab_the_pages_first`). The raster is still read where the row is off, which is the one road that draws it.
- **A walk to the next document no longer shows a page of it first.** A document asked for takes a browser start and a navigation, and the pin filled that wait with a raster of page one — so stepping through a folder read as two loads, a page image and then the document it asked for. A band a document belongs in is now the frame it will stand in from the moment the pin is taken up, and the document arrives into it (`the_document_holds_the_band`); a viewer that never arrives leaves that frame standing, in the caption's colour.
- **A pinned document's viewer no longer lags its pin when the window is centred, maximized or reset** — every box change reached the document's placement road twice (the pin's own commit, then the band's), so it was two thread hops and two `SetWindowPos` calls for one rectangle, and the second of them was a frame waited on with nothing to wait for. A box the viewer already stands at is now owed nothing (`a_viewer_stands_at`), and a box already in flight is not skipped either, so a hand that carries a pin out and back inside one pass still lands the document where the hand came home to.
- **A pinned document's band is painted the frame it stands in was put at** — a maximize, a centring or a reset moved the viewer after the pin was painted, which left the caption's colour and the page-one raster standing for the box the pin had already left. The band's colour is asked of the viewer rather than of the file's kind, so the pass a viewer is revealed in (or suspended, resumed or let go of in) now owes the pin one paint, woken through the loop's own event rather than left for the next tick.

## [0.5.5] - 2026-11-11

### Added

- **Pinned animation seekbar and pace control** — pinned GIF, APNG, and WebP previews feature an interactive transport bar with frame scrubbing, play/pause toggle, frame and time readouts, speed control up to `animated_fps_max`, and a dedicated frame memory budget (`animated_webp_budget_mb`).
- **Startup local environment loading** — loads `%LOCALAPPDATA%\rust-hover-preview\.env.local` automatically on startup via `app::local_env::load()` to populate environment variables without altering the machine-wide environment.
- **`RHP_DISABLE_FFMPEG` / `DISABLE_FFMPEG` flag** — diagnostic environment variable (`1`, `true`, `yes`, `on`) to completely disable FFmpeg (`ffmpeg`, `ffplay`, `ffprobe`) detection and test fallback to native or alternative engines.
- **In-process video header probing** — video container dimensions and duration are probed directly through Windows Media Foundation (`video_player::header`) for native and mpv engines, eliminating `ffprobe` process spawns and making mpv playback and transport scrubbing fully standalone.

### Fixed

- **An mpv film keeps its seekbar with FFmpeg switched off** — the length a pinned film's transport bar is drawn against was read by `ffprobe` alone, so a machine that turned FFmpeg off (`RHP_DISABLE_FFMPEG=1`) gave every mpv film a bar with no total: no thumb, no drag, and an end of file nothing could reach. A film's shape and length now come from Windows' own read of the container whenever the route is not FFmpeg's player, so mpv draws a seekbar on a machine with no FFmpeg at all; a container the media stack will not open is asked of the player itself (`duration` over mpv's pipe), and that answer is filled in on a tick, once per player, so no paint waits on a pipe.
- **An mpv pin's bubble needs no FFmpeg either** — the still a collapsed pin shows of its film and the frames it reads out of the film as it plays were both produced by an `ffmpeg` process, so an mpv pin without FFmpeg fell back to the bubble's blank face. A film mpv is drawing is now pictured by mpv itself (`screenshot-to-file` down the pipe it already listens on for the still, and a second `mpv` reading the film's frames for the moving picture), so only a film FFmpeg's `ffplay` draws asks for `ffmpeg.exe` — the one player that can hand no picture over.
- **A Q-Dir pane is the one the keyboard is in, and not the first list the frame holds** — a frame holds four panes, and a pane keeps the row it was last left selected after a click moved to another one, so walking a pane with the arrow keys could preview the file of a pane beside it: the row drawn in the shell's grey inactive colour rather than the blue of the listing the keyboard is actually in. The pane is now read from Q-Dir's own thread focus (`GetGUIThreadInfo`, which names the pane's `SysListView32` while the keyboard is in it), so only the pane the keyboard is walking answers — the pane the keys go to — and no other pane of the frame previews anything.
- **Trailing dot filenames recognized as extensionless** — filenames ending with a trailing dot (`file.`) are recognized as extensionless, enabling them to be previewed as text when `text_show_extensionless` is active.
- **Native pixel decode rule on relayout/maximize prevents animation distortion** — resizing or maximizing a playing animation maintains frame aspect ratio and decoded frame runs at native resolution, preventing distortion and unnecessary stream reloads.

## [0.5.4] - 2026-11-11

### Added
- **Previews in voidtools Everything's results** — hovering a result row, or walking the list with the keyboard, shows that file's preview the way a folder view does, and `Space` or the middle button pins it. The list is read out of Everything itself (never through UI Automation, which hangs it), so it works beside a folder view with no Explorer window open, and a row whose columns show no folder path answers nothing. Switched by `Preview Settings → General → Enable in Everything`, on where the app starts; written `everything_previews` in `config.ini`.
- **Previews in Q-Dir's panes** — hovering a row, or walking a pane with the keyboard, shows that file's preview the way a folder view does, and `Space` or the middle button pins it. A Q-Dir frame holds four panes, and the rows are read out of the pane the pointer is in (never through UI Automation), joined onto the folder that pane's address bar shows — so it works with no Explorer window open. Switched by `Preview Settings → General → Enable in Q-Dir`, on where the app starts; written `q_dir_previews` in `config.ini`.
- **Previews in a program's own Open or Save dialog can be switched off** — `Preview Settings → General → Enable in Browse Dialogs`, on where the app starts, above the kinds because it is a question of *where* a preview happens rather than of what the file is. Off, a browse dialog is no listing at all and previews behave exactly as they did before one ever was: no hover in it, no pin taken up from its rows, no pick behind it. Written `browse_dialog_preview_enabled` in `config.ini`.
- **A sound card's playlist band has a search field** — a pill at the band's bottom edge, opened by clicking the magnifier or pressing `Ctrl`+`F` over the band, filters the rows to those whose name contains the query as typed; the rows outside the match are hidden, the scroll stays where the pick was found, and the caret blinks in the field until a press takes it elsewhere. An `×` at the field's right clears the query and restores all rows. The pill slides in and out of view with the pointer rather than staying up, and closes itself when the last character is removed. The band's close button is drawn smaller than the magnifier it sits beside.
- **The band's playlist is spawned when the band opens, and the band steps the one it already has** — opening the band a second time, or on a new pin of the same session, no longer draws a second list beside the first; the band's camera is parked on the file the pin is showing when the band comes up, and a double press on a row that is already the playing one also counts toward the band's focus.
- **The config file is read through its own shape, and a newer build never writes one an older build left** — settings added in a later version carry their defaults silently into a config written by an earlier one, and a build that finds a config written by a newer build reads every key it recognises and ignores the rest, so a rollback leaves no field the older binary cannot parse. A hand-edited value outside the known range is clamped or defaulted on read rather than saved back, so the file the user wrote is kept exactly as it was written.

### Fixed

- **A film whose pixels are not square is shown portrait rather than squashed** — a file that stores 1080 x 1080 pixels it is displayed as 9:16 was laid out as a square box and the picture inside it was drawn squashed, because only the frame size was measured and the pixel shape the file states was thrown away. The preview now takes the shape the film is displayed at in the hover, the pin and the bubble, and the picture is resampled to square pixels at that shape, so a portrait film is shown portrait.
- **A pinned picture with transparency under its chrome can be pressed again** — a `.png` or an `.apng` with alpha in the rows the caption and the transport bar are drawn in left those pixels empty, and a layered window is hit-tested by the shape of its pixels, so the strips were drawn over a hole the press fell through: the title bar and the seek bar came out under a hand that could not click a single button on them. Every road a pinned band is composed by now writes the pin's least claim — one part in 255, which is a change no eye can see — on the pixels the picture left with no coverage and no other, so a pixel the picture painted stays the picture's and a hole in it is the pin's. The hover's own window is untouched: the pixels its picture leaves empty are still what a click reaches the listing through.
- **A pinned animation plays at full speed and in place after the window is maximised** — the composition pass for a box-changed animation was laid out at the window's new pixels rather than its own, so a maximised pin played its animation at whatever fraction the new size was of the old one, and in the wrong corner. The pass is now measured at the animation's own size and placed at the box the window was at before the change.
- **A pinned film is placed at the box the player drew it in, cropped to what the player painted, and keeps its alpha** — the film window is born at the placement the pin asked for, the frame is cropped to the region the player actually rendered rather than the whole client area, and the alpha the player set on the layered window is restored after each composition so the film's transparency is not reset to opaque between frames.
- **A film preview no longer covers the display while it loads** — the film window is born off every display and moved onto its box only after the player has drawn its first frame and named the window class the player uses; a regression introduced in the previous build that placed the film on-screen before the player was ready is reverted.
- **A pin lowers behind an open or save dialog that opens over it** — a Windows Common Item Dialog (the standard file picker) is read as a listing, so the pin steps aside for it the way it steps aside for any listing, and comes back when the dialog closes.
- **A playlist row's name parks at rest rather than snapping home** — the marquee that travels a row's name while the pointer rests on it used to jump the name back to the start the moment the pointer left; the name now stops where it reached and the next hover continues from there.

## [0.5.3] - 2026-11-10

### Added
- **Files dropped on a pin are shown by it** — the pin's window and its bubble both take files, and the file the hand dragged first is the file shown, walked from *its* folder rather than the one the pin was taken up in. It is not a pick behind the window, so `Pin Mode → Update Preview` never gates it, and a drop of a folder or of a kind nothing previews does nothing and says nothing. A file dropped on a bubble is the pin asked to come back up on it.
- **The tray's `Restore Pin Mode` row brings a pin back over everything** — one row between `Enable Preview` and `Pin Mode`, there only while a pin is alive, so a detached window counts. It takes the pin out of its bubble or off the taskbar, up from wherever the Shell left it, and in front with the keyboard; it writes no setting.

### Fixed

- **A bubble follows the walk** — `Next File`/`Previous File` pressed on a bubble swapped the file in the pin but nothing told the circle to paint again, so it kept showing the file the walk came from until something else redrew it (a right click, which opens the menu and grows the window). The repaint now also compares the file the pin names against the one the bubble was drawn with, so every road that steps a collapsed pin — a menu row, a caption arrow, a taskbar button, a film's end of file — lands on the bubble.
- **A shuffled playlist is built around the file the pin is showing, and is one playlist whichever button is pressed first** — the pinned file is the slot the walk stands on, and it is on the playlist once, so a **Next** steps from where the user is looking and a **Previous** comes back exactly to it. A playlist carried onto a file it did not hold — a session spawned on another file of the folder — took that file's slot for nothing: the walk could not find itself on the order, and **Previous** answered with the order's last file instead of the one the walk came from. And a **Previous** pressed first — or any number of **Previous** presses — wraps to the back of the order, which the next **Next** read as a permutation already spent and redrew: it is the order walked round now, back onto the file the pin was taken up on, so a walk that goes back as far as it went forward comes back to that file exactly. What counts as spent is the distance the walk has gone *forward*, not where it happens to stand. A linear walk is untouched: it is the folder's own order.

## [0.5.2] - 2026-11-10

### Added

- **`Win` chords arrange a pinned window while it is the window you are in** - `Win`+`Down` runs the pin's own minimize, into the place `Pin Mode → Minimize to` names, and `Win`+`Shift`+`Left`/`Right` carries the window to the display on that side at the same size and the same place on it, refused rather than squeezed where that display has no room. `Win`+`Left`/`Right`/`Up` and `Win`+`Shift`+`Up`/`Down` are swallowed: left to the Shell they would snap, maximize or stretch a box the pin owns. The chords are read by the low-level hook while the pin holds the focus, and the pin's own window answers them the same where the hook stands down.

### Fixed

- **A pick with the mouse no longer flashes the listing over the pin** — a press in the listing behind a pin puts the pin behind that listing, which is what `Always On Top` off asks of a press anywhere else, and a *pick* is the same press: the pin went behind the listing the user had just clicked in, then came back to the front once the picked file resolved and was installed, and what the user saw between the two was the Explorer window. A press in a listing behind a pin that follows that listing is now left to the road that answers it — the file is offered to the pin and the raise that comes of it is the press's answer — while a press that names no file still puts the pin behind, exactly as before. A pick with the keyboard never had the fault because a key moves the focus and presses nothing.

## [0.5.1] - 2026-11-09

### Added

- **`System → Silent Auto-Update` installs a new release as the app starts, and asks nothing** — the switch sits under `Check for Updates`, off where the app starts, and is greyed while the checks are off. On, the one check a run makes as it starts installs what it finds: the same fetch, the same silent installer and the same `/S /R` hand-over the **Auto** answer of the dialog runs, and the app ends itself so the installer can replace it and start it again. Nothing is installed from a check the tray menu opened, so a preview or a pin on screen is never closed mid-session, and turning the switch on while a release is already on offer installs that one at once, on a thread of its own so the menu does not stall for the download. A silent install that fails — offline, a release carrying no installer, a program the machine will not start — says nothing at all and leaves `Update Available (vX.Y.Z)` in the menu for a hand click. It is `silent_auto_update` in `config.ini`.

### Fixed

- **A pin follows the listing's picks again** — showing a file in a pin asked whether *this process* had one, and the Explorer hook that offers the pick runs in the tray while the pin lives in a viewer, so every pick was dropped before it reached the ring. Both doors that show a pin a file — the listing's pick and the sound card's playlist row — now ask whether the run has a pin up.

## [0.5.0] - 2026-11-09

### Added

- **A pinned sound's card grows a playlist band under itself** — the card's right-click menu gained a **Playlist** check row at its top, and what it opens is the rows of the pin's own walk in the window the card is already in: the file's name without its extension, what the file says about itself (`FLAC · 44.1 kHz · stereo · 320 kbps · 4.2 MB`, read once per row rather than per paint, and read on a thread of its own so a folder's worth of songs opens at once and fills in as each file is read) and how long it plays. A press on a row picks it and a double press shows that file in the card, a name the row has no room for marquees across it while the hand is on it, and a notch of the wheel steps three rows — with a scrollbar in the band's right margin whenever the rows do not all fit. The band's bottom edge is a drag handle that sets its height, the card above it never moves for it, and both its state and its height are remembered for the rest of the run, so the next pin comes up as the last one was left.
- **The band answers the arrows and `Return`, and both its edges and its scrollbar are a hand's** — `↑`/`↓` step the highlight down the rows, starting on the row the pin is showing and holding at either end rather than wrapping, and `Return` shows the row that highlight is on — nothing at all where no row has been picked, and the folder's own walk while the band is down; a band left up walks the folder's sounds whatever `Audio` is set to. Its **top** edge sets the height as the bottom one does, the window's top carried up by the rows the band gained, and every drag is measured on the screen rather than against the window's own rows, which chased itself a pixel at a time. A press on the scrollbar jumps to the row it means where it landed off the thumb and carries the thumb from the part of it the hand took hold of, and the band a hand grabs runs from the last column the length is drawn in to the window's own edge rather than the four pixels of painted bar. A row's name keeps travelling while the pointer is on it whether or not the hand moves inside the window.
- **`Scaling → 3D` gives a model a share of the display of its own** — the tray's `Scaling` submenu gained a `3D` row beside `Design`, listing the same display shares the documents above it list (`Fit to Screen`, `75%`, `50%`, `25%`, `10%`) and starting at `Fit to Screen` like them, written as `model_scale` in `config.ini`. Until now a model was placed by the `Image` share, which asked a photograph's question of a scene: a model has no size of its own — the picture an installed f3d draws of one is drawn at whatever box it is asked for — so what the share is of is the room the display has, the question a page, a drawing and a design document answer. A share of the room is quality the picture gets for free rather than an enlargement, and a hover and a pin both lay a model out at it: the share applies to the next hover and the next take-up, not to a preview already up. A hand-edited value is read the way the documents' are, and a file that names no `model_scale` starts at the whole of the room — the size a model was drawn at before the setting existed.
- **`Ctrl`+`F` over a pinned page seeds the find box with what is selected in the page** — the chord is the one an editor answers the same way: a word double pressed in the page, or a run dragged over, is what the reader is asking to find, so the query comes up holding it rather than the query the bar was last left with, its caret after it and its places already searched and highlighted. The seed is taken as written — two spaces selected are two spaces searched for — and cut at the first line break, because the query is one line. A page with nothing selected is unchanged: the chord brings back the query the bar was left holding, all of it selected.
- **A second `Ctrl`+`F` over a bar that is already up takes the word picked out of the page since** — the reader who double presses another word in the page, or drags over a run of it, and reaches for the chord again is asking for that one, so the query it seeded is replaced and the document searched again rather than the box merely being refocused. A query the reader is still in is untouched: the chord pressed with the field focused selects the whole of it for what is typed next, so the word a page was left selected at is not brought back over what has since been typed.
- **The two switches of a page's find bar say what they are while the pointer rests on them** — `Aa` and `W` are glyphs rather than words, so `Match Case` and `Match Whole Word` are drawn as a small card below the card, centred under the switch the hand is on, in the same panel and shadow a caption button's own name is floated in.
- **`Detach Window` hands a pinned window to a process of its own, so a preview can be pinned and then left completely alone** — the row stands above **To Bubble** in the pin's right-click menus, and the same ask is a caption button between **Always On Top** and **Minimize** (and a fourth window button in a sound's card, between the band and the minimize). What comes up is the same file, at the same place, at the same size, as a window a click, a hover, a key in Explorer or `Tray → Pin Mode → Update Preview` can never change, because it is a second run of this app in which no Explorer watch is running at all: everything a pin is — the caption and its buttons, the transport bar, **Previous**/**Next**, the bubble, the taskbar button, `Escape`, the menu — works there too, and only the file it was handed is on screen. What is handed over is the file, the media box and whether the window is maximized; the pin it came from comes down when the new window is *drawn* rather than when the hand-off is made, so the file is never in neither window, and a child that dies before its window appears leaves the pin standing.
- **Any number of detached windows, one tray icon and one taskbar button** — every detached window is a process of the same executable, which is the identity the taskbar groups buttons by, so they share this app's single button and its hover lists a thumbnail of each window beside the pin's own. They live under the tray icon: closing the app closes all of them (the job every engine of this app's is in also holds every hand-off, and each window waits on the process that began it as well), while closing one leaves the rest alone. Their engines are their own processes, so `Engine → TTL`/`Idle` never reaches them, and a window's own player, browser and render tier end with it.
- **A detached window reads the configuration file the way a pin reads the tray** — what is written down reaches it live, including the two rows the tray *says* rather than only writes (`Text → Font Size` and `Pin Mode → Always On Top`), which a window of another process would otherwise never hear. What a window only reads when it opens a file — the engine a film is played by, the scale its box was measured at — arrives at its next start, which is the behaviour a pin has always had, and a detached window is a separate window rather than a second kind of pin.

### Changed

- **A page's find bar is one row, the widget an editor's find box is** — the query, `Aa`, `W`, the count, the two steps and the close now sit side by side on a single row rather than the query taking a row of its own above the controls: the card is shorter, so it covers less of the page it is searching, and the query is what the rest of the row is left as (a page narrower than the card gives up the field's room rather than a control's).
- **`Ctrl`+`F` selects the text it seeds the box with** — a page's selection is put in the query whole and all of it selected, with the caret at its end, so the next character typed is the new search rather than an append to the word that was picked out: the same box VS Code puts a seeded selection in.
- **`↑` and `↓` step the find box through the queries this run has searched** — the last fifty, most recent first, with a query that is already in it moved to the front rather than repeated, written down when a query is committed (by a step through the matches, by `Esc` emptying it or by the bar being closed). `↑` from a query being typed keeps it as the draft that `↓` comes back to, and either end of the list stops rather than wrapping. The matches are stepped by `Enter`/`Shift`+`Enter` and `F3`/`Shift`+`F3` now — `↑`/`↓` are the field's own keys, an editor's, and `PgUp`/`PgDn` are nothing under a bar at all.
- **Previews are drawn in a viewer process of the run's own** — the tray app boots, owns the tray and the listing's hooks, and begins a viewer (`--viewer`) that owns the window: the hover, the pin, the media, the film host, the player, the document engine and the browser are its, and every crossing between the two is one ring of messages plus a block of published facts the viewer claims for its pid (and where no viewer answers, the tray draws the previews itself as it always did). What that fixes is everything a copy of a fact on the wrong side of the boundary used to answer: a wheel notch over a pin is counted where the tray reads it, the pin key's mouse half is bound in the process that owns the mouse hook, `Trim Caches`, `Stop Engines` and `Hide HTML Page` reach the process that holds the caches and the engines, and a pin asked to come down is read from the block that holds the pin rather than from a flag of whichever window drew last. It is also what a detached window is made of — see **Detach Window** above.
- **A preview nobody asked for is not what a detached window shows while it opens** — the file is opened by the same road a hover is (a film's player begun, a document's page asked for and waited on, a model's viewer started), with the preview itself kept past the corner of every display until the take-up replaces it. A file that never settles ends the process that was waiting for it rather than leaving one with no window in it, and the pin that made the hand-off stays.
- **The caption carries one button more, and a caption that runs out of room still gives up its walk first** — the detach stands at the seam between the pin's own buttons and the window's own three: `Previous`, `Next`, **Open With**, **Open With…**, **Always On Top**, **Detach**, **Minimize**, **Maximize**, **Close**. Close is still the last button on the right and the last to go, and the window's three keep the places they have always had.
- **A detached window's own `Detach Window` says so in the ink a state is read in, and answers nothing** — a window of its own has nothing left to hand on, so the caption’s button and both menu rows stay where they were; the button wears the numbers’ ink, the one the pin beside it wears when the window is kept on top, stands in the wash that side of the caption stands in, and lights a step toward white under the hand. It is not hovered and answers nothing, both menu rows are the theme’s text given up toward the page, and a faded row keeps its panel up where an answering one puts it away. The sound card’s fourth button says the same in its own place.

### Fixed

- **A page's find bar keeps clear of the page's scrollbar** — the card was laid out against the frame's right edge, so a document long enough to scroll had its bar painted over by it at the top and its own column taken away while the card was up. On a page that scrolls, the card's margin is now measured from the scrollbar's left edge rather than from the frame's — the page's own right margin plus a bar's width plus a gap the card stands off the bar by, all in the display's pixels — so the card is clear of the bar at every width and every scale a pin is resized to, and a page short enough not to scroll places it exactly where it was.
- **A page's find count is drawn whole, however many places the query was found** — `1210/19000` was cut after its first digits, because the count was given a fixed column measured for a count of four figures; the column is the room its own text needs now, taken out of the query's field rather than out of the count, so a page of nineteen thousand matches reads as `1210/19000` with every digit on it.
- **A `Ctrl`+`F` over a pinned page is answered on the press rather than depending on which reader of the keyboard saw it first** — the chord was read from the key's "pressed since the last read" bit, and that bit is spent by whoever reads the key first: the Explorer hook's own type-ahead pass reads every letter's, so a chord whose `Ctrl` was let go before the pin's next tick could be spent there and lost. The key being *down* where the last pass found it up is asked as well, the key is read only under `Ctrl` so no reader can spend a press it has no chord for, and a batch that searched always paints the find bar — a bar opened over a query its page does not hold used to find nothing, draw nothing, and stay invisible until something else repainted the window.
- **A caption's two state buttons wear the ink a state is read in** — **Always On Top** while the window is kept on top and **Detach** while it is a window of its own are drawn in the numbers’ ink, the one the same two buttons wear on a sound’s card, standing in the wash that side of the caption stands in and lighting a step toward white under the hand. Every other button of the strip is drawn as it was. The menus’ rows are unchanged: a detached window’s `Detach Window` row is still faded.
- **A detached sound continues where the pin had got to rather than where a hover of that file would start it** — a hand-off opened the file the way a hover is opened, which for a sound is the `Volume → Audio Seek` rule, so a card playing at 1:40 came up in its own window at whatever second a hover of that file was last left at (2:30, say): a seek that jumped the moment the window appeared. The tick that draws the card's clock now writes down the second it drew, and the hand-off carries it, so the new window is the window that was standing with the one thing about it that could have moved put back. A second drawn for another file is not this window's, and a card with no clock behind it hands over none.
- **The detach button in a sound's card lights where it is drawn, not only near the command bar** — the four window buttons stand in a band at the top of the card, and three of them were answered anywhere in it while the detach was asked for only inside the bar's own row below them, so a hand on the button was a hand on the artwork. It is answered with the three beside it now.
- **A sound's card states its facts in full** — the line breaks on a fact boundary, and its box is narrowed to the last fact it holds whole, so a narrow card scrolls the rest rather than clipping one of them; it travels only while a pointer rests on it and comes home when the pointer leaves; the format is drawn in the numbers' ink, the sample rate and the bit rate in the ordinary ink the name is set in, and the channels and the room the file takes in the muted gray; a bit rate the probe states none of is filled in from the file's own size over its length — or from `ffprobe`'s container average where not even that is known — rather than left out of the line; and the card is headed with the file's name rather than with the extension the format fact carries. A scrolled line ends on a character rather than on a parting `·`.
- **A sound's track is answered from the disk before anything is opened, and a read that found nothing is asked again** — a probe's answer was held only for the run that made it, and a failed read was held as an answer for the rest of the run: opening a folder, or a pinned sound's band, re-probed every file it touched, while one read that came back empty left a file this machine can play with no card and no player. The memo holds a `Track` and nothing else, and the track is written to the general disk cache, one file per answer, read back before Media Foundation is opened or `ffprobe` started.
- **A sound Windows cannot decode is read by `ffprobe` even where `ffplay` is not installed** — the probe was gated on the player, so a build shipping `ffprobe` alone gave a FLAC no track at all: no card, no player, and every row of a band left with its extension and its size. `ffprobe_available` is a question of its own now.
- **A pin goes behind the window you work in when you click into it** — a press inside the window that is already active moves no foreground at all, so a lowering wired to "Explorer came to the front" waited for a transition the hand never makes, and the pin stayed over the listing it follows. What asks now is the press itself, read in the process that draws the window and acted on where the point is inside none of this app's windows, behind the *frame* of the window it landed in rather than the child a click in a listing lands on — a press on the desktop gives the band back, and a pin raised over a listing is not lowered by a front it never took.

## [0.4.11] - 2026-11-08

### Added

- **The `Images` group of the `Components` menu reports the camera raws and WebP too** — the two rows the README calls optional are rows about the machine rather than about the app: the camera raws are asked of the Raw Image Extension by the file extensions it claims (`.nef`, `.cr3`, `.dng` and every other name from `3fr` to `x3f` are one decoder to it, so one row stands for them all), and `WebP` asks the WebP Image Extension instead of answering for the libwebp in the binary. A missing row is pickable and opens the Store page its extension is installed from, beside the HEIF, AVIF and JPEG XL rows that already did. Neither changes what a preview does: a still WebP is still decoded in-app and a raw is still developed by ImageMagick where the codec is absent.
- **`Components → Install` installs a missing engine with `winget` in a console window, and the rows say when it is done** — the `Components` submenu (renamed from `Codecs`) gained an `Install` group listing any of the seven engines this machine is missing whose package id is known (mpv, FFmpeg, LibreOffice, ImageMagick, PeaZip, Calibre, f3d): picking one asks first, then launches `winget install` in its own console window unelevated, so the menu stays responsive and progress is visible. Nothing is offered where no `winget` was found by looking rather than by starting it, and a machine that has every engine sees no such group at all. One install at a time: while one is in flight its row reads `… — installing…` and nothing in the group can be picked. A failure winget blames on its sources is answered with `winget source update` and one more attempt, never with a source removed and never with a prompt-driven installer; a failure that stays one leaves the console window open showing why. After a successful install the `PATH` is re-read from both environment keys before the re-probe — winget only broadcasts the change, and a running process keeps the `PATH` it started with — so the engine that was just installed is a preview this run can use rather than one the next start finds. The installer's own engines page shares this same install script.
- **`Engine → F3D TTL` decides how long a hovered model's viewer is kept, and a repeat hover of that model is a re-show rather than a launch** — the fourth TTL beside `MPV TTL` and the two office engines: `Indefinitely` keeps the viewer for the run, a number of seconds keeps it exactly that long, `Until Away (Default)` keeps it while Explorer can be reached and lets it go once the away timer has run, and `Never (0 seconds)` ends it with the hover that began it (`f3d_idle` in `config.ini`). What is kept is the process, the host window and the Shell's registration drawn into it, so the next hover of the same file is one instant picture with no launch and no spinner — the 200 to 400 ms a cold viewer costs, and the host made and registered again, are the whole of what the row buys. It is only ever that one file: f3d draws the file it was begun with and knows no way to open another, so a hover of a different model lets the kept viewer go and begins its own. The row is greyed on a machine with no f3d, and a kept viewer is one resident process and one window off the screen, with nothing of it drawn anywhere.
- **`Preview Types → 3D` and the `[f3d]` list say which names a model is** — the kind is on by default and closes the graphics group of the tray, and `[f3d]` carries the 58 names f3d 4.0.1 reads that no other kind already claims, from `stl`, `3mf`, `gltf` and `ply` to `step`, `las`, `obj` and `vtk`; `f3d_path` names a copy installed anywhere other than beside the executable, on the `PATH` or under Program Files. A model's box is placed by **Image** scaling and asks **Image Background** for the colour the scene clears to (`0.565` for the checkerboard), and those names route to f3d rather than to the picture reader, which is what makes a `.stl` a model instead of a failed picture. A machine without f3d shows no preview for one rather than a broken one.

### Changed

- **A DXF drawing routes to f3d or LibreOffice by the geometry it holds rather than by its name** — `.dxf` sits in both `[f3d]` and `[libre]`: the front of the file (up to 256 KB and 20,000 group-code pairs, stepping past any UTF-8 BOM) is parsed for 3D entities (`3DFACE`, or a `POLYLINE` whose flags mark a 3D polyline, mesh or polyface) to route 3D models to f3d, while 2D drafting sheets or drawings past the bound route to LibreOffice. Where f3d is not installed or the 3D preview gate is off, the drawing is left to LibreOffice alone.
- **The build is aimed at the SSE4.2 level of the instruction set, so a picture preview uses the vector units the machine has without leaving any machine out** — every profile in this repository now compiles with `-C target-cpu=x86-64-v2` (`.cargo/config.toml`) instead of the 2003 x86-64 baseline: SSE4.2, SSSE3, POPCNT and CMPXCHG16B in the decoders (`image`, `jxl-oxide`), the Markdown parser, the highlighter's own scan and the scaling this app does itself. What does not change is everything compiled outside rustc — the standard library is not rebuilt, and the C engines (libwebp, the archive and document converters) keep asking the CPU what it has at run time. v2 rather than the AVX2 a Haswell or an Excavator has, because that is the level with no machine left out: every processor Windows 11 supports is above it, and the AVX2 level would exclude an ARM64 Windows device, whose x64 emulation reaches AVX2 only from 24H2. The installer and the `github` profile that produces it are otherwise as they were: fat LTO, with the merged module now split into sixteen codegen units after its passes, which shortens the build and costs nothing at run time.
- **A model's picture is this app's host window drawing the engine's, not the engine's own window standing at the box** — 0.4.10 put f3d's chrome-less window at the hover box, which is a window the Shell cannot be asked to draw into a pin; the picture is a DWM thumbnail of that window in the hover's host now, so what a pin takes up is the picture already on the screen rather than a second f3d, and f3d's own window is never on a screen at all. Under Pin Mode off no host is taken, and the engine's chrome-less window stands at the box as before.
- **A pinned model's band is the scene's, and every button in it is the engine's** — a left drag orbits the model, a middle drag pans it, a right press opens f3d's own menu and the wheel zooms it, all posted to the engine and none of them activating it. The band answers `HTCLIENT`, so a hand on the picture turns the scene instead of carrying the window it is drawn in, and the caption strip is the only chrome this app answers, its own menu opening there. A middle press over a model is the engine's pan and never the pin's put-up, so a model is pinned with `Space` or the pin key.
- **A model's turn is posted one move at a time rather than one per pointer sample** — the engine draws a whole frame for every message it is handed, measured at about 31 ms at 480x360 and 70 ms at 900x700, so a hand reporting a thousand positions a second queued a scene still turning long after it had let go. The moves are coalesced now: the engine is handed the position the hand has reached when it is ready for one, and the turn stops with the hand.
- **Beginning a model's viewer no longer holds the thread that draws until the engine has made its window** — the launch waited for that window on a 5 ms poll, which measured as about 1.2 s of a frozen preview with nothing on the screen and the cursor spinner only coming up afterwards. The wait is off the drawing thread now, so the spinner is up on the first tick after the hover commits and the window is adopted whenever the engine makes it; a window that arrives after the hover or pin that began it has let the player go is ended unseen rather than adopted.

### Fixed

- **The engines page of the installer opens its `Download` links, and opens them in your own browser** — the seven rows hung their handler off `BN_CLICKED`, which a `SysLink` never sends, so the links were inert; and `ExecShell` hands a URL to the token the installer runs elevated with, which lands it in an administrator's profile or nowhere. The click is a notification now, the address is handed to `explorer.exe` so it opens as the interactive user at medium integrity, and FFmpeg is looked for beside the app before the `PATH`, which is where the app itself looks. The seven rows are one macro.
- **A file whose name is in `[f3d]` is a model only where its own head says it is, so a `.bin` that is not a point cloud no longer starts the viewer for a second only to be turned down with a black window** — the name was the whole of the claim, and `bin` is a name half the machine's own formats share, so a file of that name which was nothing of the sort was handed to f3d anyway, which spent the launch and a window finding out. Every one of the list's names is now held to the front of the file before the kind is claimed: a `.las` to its magic, a `.vtk` to the line that names the format, a `.step` to the header every STEP document opens with, a `.stl` to either its `solid` line or a triangle count that fits its length, a `.3mf`, a `.fcstd` and a `.usdz` to the zip they arrive in, a `.bin` to the two words of the TerraScan header PDAL reads, and four names — a QFIT cloud, an SBET trajectory, a gaussian splat cloud and an OpenCASCADE cache — whose formats declare nothing in their front at all, to nothing at all: their name is the whole of the claim, so the viewer is started and answers. A file that fails the question is not a model: it previews as nothing and starts nothing, which is the answer a name outside every list already had. A name you add to the `[f3d]` list yourself keeps the old answer, since nothing here knows the format it stands for, and so does a head that cannot be read — a file on a cloud volume is asked no question a signature could answer.
- **Hovering a model no longer flashes a black window, at the preview box or in the corner of the screen** — the engine shows the window it made itself, measured on f3d 4.0.1 at 42 to 182 ms after it is begun, and it makes it at the top-left of the desktop as a 300x300 decorated window some 30 ms before the place it was asked for lands: that was a titled black rectangle over the box, and a second one in the corner of the screen. A model's viewer is begun hidden now — a `STARTUPINFO` asking for `SW_HIDE`, which the engine obeys — and past the right edge of every display, so no window of it is ever on a screen before this app has one. The box is populated only by the step that already holds the window: the frame comes off, the window is hidden, placed at the box, made the transparent layered source a thumbnail is cut from, and shown.
- **The picture opens on the model instead of on the engine's blank** — a scene's first render is not its last: the surface is cleared to the backdrop colour before the file is in it, which is the black, then grey, then model a cold hover was seen as. The host is shown only once the viewer has said the file is loaded — its own `100%` loading line, written to standard output and flushed within 100 to 200 ms — plus three frames of grace for the renderer to put a scene in the picture. A viewer that reports nothing at all is sampled for lit pixels after 1.5 s instead, and one whose report never reaches its marker is capped at 8 s inside the 10 s a start is given, so a format this build does not report on still shows, even if it shows the old way. What is left of a cold hover is the spinner, and then the model.
- **A hover that ends leaves nothing of a model on the screen** — a kept viewer's host is taken off the screen with the hover that showed it, and with it the one picture that used to stand over the listing after the pointer had left; the viewer itself stays behind it, off the screen, until its TTL or the pin that took it up ends it.

## [0.4.10] - 2026-11-06

### Added

- **Camera raws and system picture formats decode through Windows natively** — `[image]` handles camera raws (`.raw`, `.nef`, `.cr2`, `.cr3`, `.dng`, etc.) via the Windows Raw Image Extension and system bitmap/cursor formats (`dib`, `rle`, `cur`) with WIC, falling back to ImageMagick only when the native codec is missing.
- **The pinned sound card context menu configures both hover and pin seek modes** — right-clicking a pinned sound card offers separate `Hover Seek` and `Pin Mode Seek` flyout menus.
- **3D models, CAD exchange files, point clouds and scientific datasets preview by hovering or pinning them** — a new `3D` kind beside the pictures, drawn by f3d where one is installed and by nothing where it is not: f3d's own chrome-less window stands at the hover box (or, under Pin Mode, the hover's host mirrors it, which is the window a pin promotes), and the `[f3d]` list in `config.ini` names the extensions asked of it — everything f3d 4.0.1's own reader list carries that no other kind already claims, from `.stl` and `.obj` to `.step`, `.gltf`, `.las` and `.vtk`. `f3d_path` names a copy installed anywhere other than the `PATH` or under Program Files, the tray's **Preview Types → 3D** row switches the kind off and on, a pinned model is orbited by dragging in its band and zoomed by the wheel, and a machine without f3d shows no preview for a model rather than a broken one. Models are drawn with f3d's contact shading (ambient occlusion) on, so a mesh that carries no texture of its own reads as a solid rather than a flat grey cut-out. The picture itself is the engine's to answer: dragging turns the scene, the wheel zooms it, the middle button pans it and the right one opens f3d's own menu, while the pinned window's menu stays on its caption strip.

### Changed

- **The `Engine` submenu reads in the order its rows are used** — `Video Engine`, `Office Engine`, a separator, `Away Timer`, a separator, then the four TTLs: `Microsoft Office TTL`, `LibreOffice TTL`, `WebView2 TTL`, `MPV TTL`.

### Fixed

- **Every `… TTL` submenu lists its idle times longest first** — `Indefinitely` at the top, then `1 hour` down to `30 seconds`, with `Never (0 seconds)` second to bottom and the default now reading `Until Away (Default)` at the bottom.

## [0.4.9] - 2026-11-04

### Changed

- **A pinned caption collapses buttons one by one rather than dropping the strip** — as a window narrows, its title is shortened, then dropped, and buttons are removed from the left (`Previous` first, `Close` last) so the strip remains as a bare hairline bar rather than disappearing; the title reappears only when all buttons fit without shifting under the pointer.

### Fixed

- **A pinned animation keeps playing through a maximize, and through a drag past the size it was decoded at** — a box the frames in hand do not cover is the one decode a resize still owes, and a decode begins a GIF, an animated WebP, an APNG, a HEIF sequence or an animated JPEG XL at its opening frame: the resize meant to sharpen the picture restarted it instead, once in a session for a GIF, whose frames then cover every later box, and on every maximize for one whose frames never cover the display. That decode is now asked for from the place the animation is at, and each frame carries where it is in its file, so the frame that lands is the one carrying that place, with the wait it had already served — whether the pin has played on since the box changed, whether its player has released the frames behind it, and whether the file has looped. A file decoded from a place is answered its tail and then its head, the file in play order, and the pass stops where it began rather than decoding the file on under it, so a pin can no longer loop inside the part of the file a resize happened to catch: a media that has played to the end of what it holds wraps onto the frame carrying the file's first frame. And the answer is not installed before it is the frame the picture is on: a decode lands a tick or more after the box changed, so what it begins with is behind the place the pin has played to, and installing it then was the picture put back by the decode's own duration — the half-second loop a maximize showed and the stutter on every step of a pulled edge. The answer now waits until its own stream reaches that place, the frames drawn for the new box being stretched until it does.
- **A resize no longer puts a pinned animation back at its first frame, and no longer softens one it shrank** — a pinned picture that plays is decoded at the box it is drawn in, and every box the hand left it at was laid out again. A decode begins a GIF, an animated WebP, APNG, a HEIF sequence or an animated JPEG XL at its opening frame, so a drag of an edge, a maximize or a double-press reset put the animation back at the beginning; and the box between was decoded for as well, so a window dragged small and opened again played back out of the thumbnail it had just been decoded into. Two answers now, the pair the other two gestures already give. A box the frames in hand already cover is no decode at all, which is the answer a still picture has always been given: those frames are every pixel the smaller box would have been drawn to, and every later enlargement is stretched from them, so a pin shrunk and pulled back out is as sharp as it was and keeps playing where it was. And a box they do not cover is decoded for — the pin laid out at the size the hand asked for — with the place the animation had got to carried across: the frame the pin was on and the wait that frame had already served, the new media being the same file's frames in the same order (`keep_animation_place`), so the new size sharpens the picture instead of restarting it, and the frame the pin was showing is not held for one more of its own delays.
- **A picture carried inside its pinned window no longer freezes the animation it is showing** — a picture zoomed past its window is carried about by a press and a drag, and that pan painted the whole band on every position the pointer reported. It is the one gesture whose paint is a composed band rather than a copy of rows — 2.3 ms of a 1920x1080 band off a 3840x2160 frame, before the surface is cleared and the layered window is handed it — and a mouse reports up to a thousand positions a second, so the pan asked for several bands per frame the display could show, on the same thread the preview loop's tick runs on. The tick that advances a playing picture therefore did not come while the hand moved, which is seen as an animation that stops, then jumps when the hand stops, with the gap between one frame and the next long enough to read. The move now only writes where the picture has got to and the loop draws it on its own tick, its wait paced by the compositor while a pan is in flight — the same flush that paces a wheel's travel — so the picture is drawn once per frame the display shows, the pointer's positions between them coalesced into the one the hand has reached, and the pan's paint is the animation's own. **A hand pulling an edge is paced the same way**, though its step stays where it was: that step is one `UpdateLayeredWindow` that is also the box's own commit, so it cannot be handed to the loop without splitting the box from the picture in it. It waits on the compositor after it instead, so a step is committed once per frame the display shows, and the tick that follows it paints the pin only if nothing has since the pointer's message did — a resize that used to be two composed bands a frame is one. And the message pump dispatches one pointer position a tick while a resize is in flight, leaving the rest for the tick after it: a step per position is a pump that never empties, and the tick it starves is the one that advances a playing picture — which is why a resize froze the animation for as long as the hand kept moving and it played again the instant the button was let go. The positions left behind are coalesced by the system to where the hand has got to, and the tick reads the pointer live anyway.
- **A wheel zoom no longer puts a pinned animation back at its first frame** — a picture zoomed past its window is decoded again at the size it is drawn at, and a decode of a GIF, an animated WebP or APNG, a HEIF sequence or an animated JPEG XL begins the file at its opening frame. So the decode meant to sharpen the picture restarted the animation on every notch the wheel settled at, and a hand turning the wheel in and out watched the same opening seconds over and over. A frame that *plays* is now the one kind a zoom does not re-read: the frame the pin holds is stretched into the box the picture is drawn at — the answer a picture that fills its window is given, and the one every still picture is drawn from while its decode is in flight — so the animation plays on through the zoom, softened above the size its frames were decoded at. A box change and a take-up still decode, being a pin put at a size the hand asked for and one built for a file it has not stood on.
- **A pinned film is not trimmed of eight rows it does not have** — the crop detector was asked to floor what it measures to a 16-px grid, and 1080 is not a multiple of it, so a whole 1920x1080 picture came back as `1920x1072` with four rows off the top and four off the bottom, inside the slack both guards allow. A pin maximized on a 1080-row screen was drawn 1920x1072 and left a 4-px band of desktop above and below it. The grid is 8, which every common frame height is a multiple of, so a whole frame measures as itself and is refused as the full-frame crop it already was; and a crop that trims under 16 px off *both* axes is refused too, that being codec padding (H.264 pads 1080 to 1088) or rounding rather than a letterbox. A 1.85:1 picture, 43 rows off, is still cropped to; a 2.40:1 one stays outside the 10% cap and is not cropped, as before.
- **A pinned film keeps its crop when carried across displays of different scales** — mpv rescales on `WM_DPICHANGED`, giving a pinned film carried across a DPI boundary a client twice the size it was placed at; the crop is now fitted into the source's live client geometry rather than the initial placement client, so the film is no longer shown zoomed into its top-left quarter.
- **A pinned window survives display and DPI changes instead of closing** — `WM_DPICHANGED` and `WM_DISPLAYCHANGE` no longer tear down a pinned preview or its media. The pin remains alive and is re-boxed for the display it landed on by the next tick: a maximized pin re-maximizes to the new monitor's work area, and captions and transport bars are re-measured at the new scale.
- **A closed or collapsed pin takes its caption popup off the desktop immediately** — the popup caption used over document and specimen previews is a top-level desktop window owned by the pin and is now explicitly hidden when the pin is hidden, collapsed, or closed, preventing an unclickable titlebar from lingering over the desktop.

## [0.4.8] - 2026-11-03

### Added

- **`Pin Mode → Navigation → Image`** — the walk's anchors are four now, and the picture is the first of them: above Video, with the same **All Files** / **Same Category** pair, starting at `Same Category` (`pin_nav_image` in `config.ini`). A file holding only the old `pin_nav_file_types` seeds it with the other three. Pictures used to be Others files, so a walk anchored on one steps through the folder's pictures rather than end to end; a document still walks end to end.
- **`Preview Settings → Text → Preview All Extensionless`** — off by default: on, a file with no extension at all (`README`, `notes`, a source file a repository left bare) is previewed as text, where before only the names list (`LICENSE`, `Makefile`, `.gitignore` and the rest) counted. `text_show_extensionless` in `config.ini`.
- **`Preview Settings → Text → Don't Preview Secret Files`** — on by default: `.env` and its variants, `id_rsa`/`id_ed25519`/`credentials` and their suffixed copies, key, certificate, keystore, VPN and password-database extensions, and anything under `~/.ssh`, `~/.aws`, `~/.gcp`, `~/.kube`, `~/.docker` or a coding agent's credential path are not previewed at all, rather than shown as the text they are. `*.pub` and the `.env.example`/`.sample`/`.template`/`.tpl`/`.defaults` templates are still read. `text_dont_preview_secrets` in `config.ini`.

### Changed

- **A pinned page's caret keys are the page's only once a press inside it has given it the focus** — a page came up answering the arrows, `PgUp`/`PgDn`, `Home`/`End` and their `Ctrl` forms with its caret, so the walk the caption offers could not be stepped from the keyboard. It is drawn unfocused now, with no caret and every one of those keys stepping the folder as it does over a picture; a press in its body focuses it — the same press that puts the caret down or begins a selection — and a press on the caption (its walk, its buttons and the empty drag area) gives the focus up again, clearing none of the caret, its column or the selection, so a page pressed into again comes back where it was left. `Ctrl+A`/`C`, `F3` and `Ctrl+F` read the page rather than move a caret in it and are the page's either way.

### Fixed

- **An image pin moved from the bubble into the taskbar keeps its picture in the button's hover.** A pin that stands in a window of its own wears its own taskbar button, and the row that moves one from the bubble into the taskbar minimized a window that had been hidden since the collapse — a window with no composition for the Shell to freeze, and no picture taken of it — so the hover fell back to the icon. The picture is now taken at the collapse, while that window is still on the screen, and the window is made supplying the still its button is drawn of and answers the Shell's ask for it; a pin restored, ended, or up again gives the still back and forgets the picture, so the direct minimize keeps the Shell's own freeze it has always had.
- **A press on a pin's own menu is the pin's gesture** — the menu is a layered popup that takes no input of its own, so its presses arrive at the card's window and were read by the Explorer hook as presses on the listing underneath: on a menu clamped under the pointer at a screen edge, a press on a row lowered the pin behind that listing and the menu came away. Such a press is neither a pick nor a no-pick now, it spends the rest of the hand, and the menu's own window counts as the pin's when the dismiss ask is read, so a press that lands on the menu puts away nothing.
- **The caption's chevrons step the folder over a pinned page of text** — a chevron asked for `Previous`/`Next`, which are the arrow keys' commands and became the page's caret wherever a page held one, so a press on the chrome moved the caret and never reached the walk. The chrome, the menu's rows, a bubble's rows and the taskbar's buttons now ask `PreviousFile`/`NextFile`, which are the walk whatever the pin holds.
- **The pin's own window and the taskbar stand-in wear this app's icon** — neither was given one, so a pinned picture's button (and the stand-in a bubble's button is made from) drew whatever Windows falls back on. Both sizes are set on both windows, the small one being what a taskbar button draws.

## [0.4.7] - 2026-11-03

### Changed

- **A pin's move roads name no band they drop** — `apply_pin_drag` and `centre_pinned_window` passed `HWND_TOPMOST` beside `SWP_NOZORDER`, which drops that argument: the call moved the window and made no raise, while reading in the source as one it did. The insert-after argument is now empty, and no move claims a raise it never made.
- **The pin road's trace names the window in front, and what stands over one** — `RHP_PIN_TRACE` describes a window rather than leaving it as `other`: `class:pid (image)` for any window Windows can still be asked about, `none` for a handle that names no window and `invalid` for one that names none any more, and this app's own by the words they already had (`pin`, `host`, `preview`, `bubble`, `stand-in`). Every line that reads the front carries it — `set_foreground … -> foreground=… pin above=…`, the band flip with the road that asked for it (`band taken and given back: a press`, `a preview update`, `a press on a running page`, `the pin appeared`, `the setting named the ordinary band`, `the setting was turned off`), the host's show, `pin above:` after a show, the keyboard hand-back at a collapse and at an end, the player's topmost show — and every message a pin's window is handed carries an `above=` beside its `foreground=` and `focus=`. A pin another program put down, or one left behind by a box change, is read from those lines rather than guessed at from the hole it left on the screen. Turning **Always On Top** off is traced on its own: `setting names <band>: pin … caret in … holds-band …`, `appwindow <0|1> of <window>: the user is in it, read at its next show`, `settle after the setting moved: caret in … stands-over … raisable …` and `settled: …`.

### Fixed

- **A pin is not put behind the listing by its own gesture** — a maximize, its restore, a reset size, the end of a resize and a double press on a pin's own picture are all made inside the pin, and the press that ends one used to be read against whatever the window had moved over: a film's host answers `HTTRANSPARENT`, so the hit test under the pin's picture named the listing the pin was fitted over, the point held the gap between the rows, and a press that named no file was answered by lowering the pin behind that listing until a click brought it back. A press whose point is inside the pin's own box is now the pin's own whatever the hit test names under it, and a press read on the very tick this app's own window moved is neither a pick nor a no-pick, since the hand did not move and what reads under the point is whatever the move uncovered — a gesture that changed the box leaves the point *outside* the new one, which is why the box alone cannot refuse that press. Neither reading is answered as a pick of a row either, so a pin carried over a file by its own gesture no longer picks it.
- **A press on a sound card's own controls is not a pick of the file under it** — the hook answered a pin's caption buttons as the pin's chrome and nothing else, and a sound has no caption, so every press on its card — the always-on-top mark included — arrived with the file the card stood over. `pin_button_covers` now asks the card's controls of the same geometry the card's own press is read against.
- **`Pin Mode → Always On Top` turned off leaves the pin in front of the ordinary band, with no hole under the hand** — three steps of that click moved the caret: `HWND_NOTOPMOST` puts a demoted window just under the foreground one, so the demotion is now the band flip and leaves the pin in front of the listing it was picked in; the Shell's button bit costs a visible window a hide and a re-show, and the pin under the hand is the window the user is in, so its bit is written and read at the pin's next show while every other window still pays the show; and a hidden window hands the caret to the window next in the z-order, so the foreground is read before that put-down and the pin's place is settled after it — raised only where the window in front is its own listing, the pin itself or the desktop. A pin behind a program the user chose is left where their own click put it.

## [0.4.6] - 2026-11-03

### Added

- **`Pin Mode → Always On Top`** — whether a pinned window stays above everything else, on by default (`pin_always_on_top`); the same switch is the mark left of the window buttons in a pin's caption. Off, a pin is an ordinary window: it keeps the place the user's own clicks gave it, other programs may cover it, and it wears this app's own taskbar button while it is up. The wheel over it is the pin's only while the pin is the window the user is in, and where mpv draws the film the player is told the same band down its own pipe, so a film under a pin that is not always on top no longer keeps itself above the program the pin stands over.
- **A pin's taskbar button is the pin.** The stand-in is borderless — the Shell's hover is the picture and nothing of Windows' own title bar — wearing this app's own icon and the pinned file's own name (the app's name only while there is no file), and its hover holds the pin's picture: the live one while the pin is on the screen, mirrored with a DWM thumbnail from the window the picture is really in — the player's or the engine's where there is one, this app's own otherwise — and the frame the collapse took once the pin is put away, a sound being pictured by its card. A film's or a sound's hover carries **Previous**, **Play/Pause** and **Next**, which are the pin's own commands and read the same Navigation settings, shuffle and end of file the caption's do.
- **A pinned window's own right-click menu** — the panel a bubble opens, over a window that is still standing: the hold, **Next File**, **Previous File**, **Pause on Minimize** where the kind behind it plays something, the two picks of where a minimize sends the pin (**Minimize to Bubble** / **Minimize to Taskbar**, the one in force carrying the disc), then **To Bubble** and **To Taskbar** — which put the window away at once — and **Close**, the groups parted by rules. A page of text carries **Select All**, **Copy**, **Find** and **Find Next** above them, read against what is on screen, so a walk off the text leaves them out and a walk back brings them; a sound's card keeps its own menu with the flyouts its **End of File** and **Seek** hang from. Where the menu opens is the kind's own answer: a card's body, a picture's body and title bar, and a film's title bar alone, since a band another process's window fills — FFmpeg's player, a rendered page — takes the clicks in the picture for itself. A film is left in its own band while the panel is up rather than raised over it, and any key or a press outside puts the panel away.
- **A pinned page of text is read, not only looked at.** `Up`, `Down`, `Page Up` and `Page Down` work the page — a screenful at a time for the two page keys, and a caret's line for the two arrows since the page became a read-only editor (see below) — `Home` and `End` take the caret to the ends of the line it is on, and the folder still walks for a pin holding anything else. `F3`, and a **Find Next** row in the page's menu, take it to the next place what is selected appears: the search is exact and case-sensitive, starts just after the selection, wraps to end where it began, and leaves the page exactly where it was when there is nowhere to go. **Every pinned page keeps a column of its own line numbers down the left** — source, prose, a listing or a rendered document, always on while the page is pinned and never on a hover — as wide as the widest number the page can reach, so the column does not move as it is scrolled from line 9 to line 10; a wrapped line carries its number on its first row and none on the rest, and a `Ctrl`+`A` and `Ctrl`+`C` of the page still copy the text without them. `Ctrl` and a wheel steps that page's text size through the sizes **Text → Font Size** offers and stops at both ends, and the size is the page's own: it rides across a resize and the next file of a walk, and closing the pin is what gives it up.
- **A pinned page has a find bar.** `Ctrl`+`F` — or the **Find** row above **Find Next** in the page's own right-click menu — opens a card over the page's top-right corner: the query with `current/total` beside it, `Aa` for case and `W` for whole words, and `↑` `↓` `✕` to step through and close. Every keystroke searches the whole document as it is drawn, every place the query appears is highlighted with the one the reader is on drawn apart, and the page is taken to it when it is off screen; `Enter`, `↓` and `F3` step on, `Shift`+`Enter` and `↑` back, and both wrap at the ends. A new query starts at the first match at or after the line the reader was on. While the bar is up it owns the keyboard — the page's own keys and the polled `Ctrl`+`A`/`Ctrl`+`C` are inert. **The query is a real field**: a press in it places the caret (a double press takes the word under the pointer, `Shift` extends the selection), `←`/`→` move a character and `Ctrl`+`←`/`→` a word with `Home`/`End` at the ends, `Shift` grows the selection, typing replaces it, and `Ctrl`+`A`/`C`/`X`/`V` select, copy, cut and paste — a paste becoming one line, capped — while `Ctrl`+`Z`, `Ctrl`+`Y` and `Ctrl`+`Shift`+`Z` undo and redo a run of typing at a time. The caret blinks at the system's pace and is solid from every edit, the selection is washed in the field, `Ctrl`+`F` over an open bar selects the query rather than appending to it, and `Esc` empties a query with text before it closes the bar (a second `Esc`, or the `✕`), leaving the page where it is and giving up the highlights while keeping the query for the next `Ctrl`+`F`; **Find Next** steps that query where the bar is up and the selection where it is not. A box change keeps the bar, and another file closes it.
- **A pinned page is a read-only editor.** `↑`/`↓` move a caret a line at a time and keep their column over the short lines in between, `←`/`→` cross the ends of lines, `Ctrl` and an arrow take a word by the page's own run rule, `Home`/`End` go to the line's two ends and `Ctrl`+`Home`/`End` to the document's, `PgUp`/`PgDn` are a screenful, `Shift` grows the selection and a bare move collapses it — and the page scrolls only as far as the caret needs, where the arrows used to scroll it a screenful at a time. The file is never touched: a typed character, `Backspace`, `Delete`, `Ctrl`+`X` and `Ctrl`+`V` all change nothing, while `Ctrl`+`A` and `Ctrl`+`C` still read the page. And the caption says so, with a **Read only** pill carrying a hand-drawn padlock, immediately left of its buttons.
- **A pinned page is selected with the hand.** A press begins a selection, `Shift` grows it from the anchor, and a second press takes the word under the pointer — letters, digits and the underscore are one run, a mark is its own kind, so `->` comes out whole. A third press inside the same time and box takes the whole document line the word is on, break and all, and the word a double press took stays whole for the drag after it, which grows a run at a time rather than a character. A drag carried above or below the box takes the page three lines a tick toward where it left and grows the selection to the line that comes back at that edge, so more than a screenful can be selected with the pointer. A selection, and the place a copy is cut from, are measured in the document rather than in the frame: a line too long for the box copies whole, **Select All** means the page rather than the screenful, and the selection survives a resize and a scroll.
- **A taken-up sound's `End of File` is answered without rebuilding its player.** A pin that comes up over a sound keeps the player the hover began, so a pass end the pin owes is read where the file comes round rather than by killing and beginning that player again.
- **A pinned sound card's menu offers another program** — **Open in Default App** and **Open With...** below its **Seek** row, handing the file over and ending the pin the way the card's own two buttons do.
- **`Pin Mode → Update Preview → Move To Top`** — on by default (`pin_update_move_to_top`): a file an update shows also puts the pin at the top of its own band, without taking the keyboard from the listing. Greyed while **Follow Selection** is off. And `toggle_key` (`f7` by default) throws `preview_enabled` while Explorer is in front, never swallowing the key; the tray's **Enable Preview** row names it.
- **A pinned SVG, font specimen or rendered HTML page is a pin like any other** — the three kinds the browser engine draws now stand in the pin's own window: it is the window Windows activates, lists and gives a button, its caption floats over the page, and the page follows a drag, a resize, a maximize, a restore and a walk between files. A page that runs — a page of HTML with **Render HTML** on — keeps its own window in front of the pin and its caption in bands above it, a caption drawn over it being one underneath it.
- **A pinned page's picture is drawn into the pin rather than nested in it** — the page's window is lowered, invisible at one part in 255 and click-through, and the band is the Shell's own thumbnail of its client: the picture rides the pin's client through a drag, the pin's taskbar hover holds the page rather than a hole, and a press on the band is the pin's own.
- **The installer, its uninstaller and the installed-apps entry carry the app icon** — the uninstaller kept NSIS's stock glyph, and the entry's icon named the exe an update replaces; the icon now ships beside it as `app.ico`.

### Changed

- **The engine a preview was built under is the engine it keeps.** `Engine → Video Engine`, its **Fallback** switch and `Engine → Office Engine` were written when a row was clicked and read again on every question the preview asked after that, so a resize, a maximize, a seek, a transport key or a step came back with the engine of now: a film playing in one player was ended and begun again in another mid-pass, and a page keyed by the engine that drew it was asked of one that had never seen the document. The choices are read once, where a preview is built — a hover, and a pinned window being shown a file it is not already showing — and a pin taken up over a hover needs no read of its own, the window adopting the player the hover began. A choice reaches the next preview; the probed geometry is given up where the choice is read, since a geometry measured under one engine is not the one the next player wants.
- **A pinned film plays under a hand on the seekbar.** A press on the track used to park and kill FFmpeg's player behind a cover, so the film stopped the moment the hand landed and stayed stopped for the whole of the drag; the press now takes the aim alone, and the kill and the relaunch happen at the release, where the second the hand chose is known — the cover raised over the frame the hand let go on and drawn at that second rather than flashing back to where the thumb was. An mpv film was hidden behind a frozen frame for the whole gesture and for the swap bound after it, over a seek that ends nothing: mpv is told a second down its pipe and goes on playing, so that park is refused for the route and for the volume knob, and a seek whose pipe cannot be reached still falls back to the relaunch that raises the cover.
- **`Engine → Video Engine` lists FFmpeg's player above the engine Windows ships** — **Best**, **MPV**, **FFmpeg**, **Native**, **Native (FFmpeg above 3.2MP)** — so the two players a film is handed to follow the machine's own answer and the engine that draws into this window's band comes after them, which is the order the engines are reached in.
- **Every kind's box is measured off the preview thread, and a hover that comes to nothing ends as the cross.** Text, design pages and pictures now ask for their box the way PDF, comic, engine, audio and video already did, so what a hover — or a pin — is given while the read runs is the wait for the box rather than a tick with nothing to draw: on a file syntect takes seconds to highlight, the spinner the `250 ms` setting asked for used to arrive only as the page was about to be placed. A wait that ends with no preview at all — the readers answering nothing, a load answering no media, the cap on a wait for an engine — no longer blinks the spinner out, which cannot be told from a wait still running, but ends as the cross a pin shows for the same failure, in the box the wait had, and goes three seconds later.
- **Names two kinds share are settled by the file's own bytes.** A `.ts` or `.mts` — the pair both video lists and the text list carry — was called a film by the name-only answer, so a TypeScript source waited on a shape probe that never answered and a pin held its swap on that same wait; a `.vhd` of VHDL source was a disk image the listing engine was started for, a `.dif` spreadsheet was the film the video list claims, and ImageMagick's own `.mpc` cache was an audio card the sound engine was asked for — waits that never answered, over source and over pictures. A kind the bytes name outright is that kind, a format no kind previews is drawn as nothing rather than as the film or the card the name list claims, and a pin takes up only the drawing the loader would have made — which is also what keeps an `.htm` with **Render HTML** off the text page the hover showed rather than a pin onto an engine that was never asked, and a metafile or a PostScript program under a name no vector list claims the drawing the replaying layer draws.
- **The tray's Text settings reach a page a pin has already put up.** **Theme** and **Markdown** lay a pinned page out again from the configuration, at the size the reader put it to; **Font Size** is the one setting that takes a page already up to another size, so the page being read changes under the pick, while a size hand-edited into the file, or one a `Ctrl` and a wheel gave that page, is still left alone.
- **Groups in the tray where exactly one answer is in force carry the disc rather than the tick**, the way the rows that already used a radio mark do; the switches keep their ticks. And the **Open With** mark in a pin's caption is drawn as the external-link mark it stands for, in whole pixels on the glyph square rather than as a blended staircase, with the always-on-top mark's own square filled the same way.
- **A pinned film's level is written to its player's Windows mixer session.** FFmpeg's player used to be ended and begun again for a level, so the film stopped while it was turned; the level now goes to that player's mixer session and the film plays on, where mpv and the media engine were already told theirs while they ran.
- **The wheel over a pinned film's volume control turns it.** A notch steps the level `5%`, each notch re-bases on the level in hand, and a level this app wrote is not read back off the knob under the pointer.
- **A `config.ini` volume edit reaches a pin that is already playing** — the file's watcher and the tray's own reload each publish the half the file moved, and the half this app last wrote is left alone.
- **Every engine TTL defaults to `away`** — `libreoffice_idle`, `office_engine_idle`, `webview_idle` and `video_engine_idle` keep their engine while Explorer is reachable and let it go after **Away Timer**, where a number of seconds is that long after the last file. The old `office_engine_persistent`/`libreoffice_persistent`/`webview_persistent` switches are read once and dropped.
- **The box a pin is given is the box the user last chose** — a maximize, its restore and a double-click's reset each write the pin's bound the way a pulled edge does, so the files picked after one are fitted into that box up as well as down rather than into the size before it; a maximize a caption double-click asks for is the pin's own toggle rather than a native box neither its restore nor its bound ever hears about. A page the browser draws is laid out at its own page box and fitted into the bound, so a pin walking between a page and a picture keeps the size the hand gave it.
- **A film's hovered mpv is kept warm between hovers as one resident**, parked off-screen at 1×1 and ended by **MPV TTL** (`video_engine_idle`), so a hover no longer pays a cold launch. A resident a pin took over leaves a fresh one owed.

### Fixed

- **A caret on an empty line stands inside the text, not over the numbers** — the bar was placed at the frame's own left edge when the line under it had nothing on it, because an empty line has no run to be measured against: the caret was painted across the column of line numbers a pinned page keeps, rows like `21`, `22`, `23`. The column a line's text begins in is now part of the painted line itself — past the numbers and past the indent the line carries — so a place on an empty line stands on that edge: `Home`/`End` and `←`/`→` to it, `↑`/`↓` onto it, a press on the line and a press in the gutter beside it all land at column 0, which is that edge. The same at 150% and at 200%, where the numbers and the room after them are wider.
- **`Ctrl`+`C` under a find bar copies from the surface the reader was last in** — it was decided by the query's selection being empty, so a query with anything selected in it made the page's copy unreachable, and one with nothing selected took the chord even though the reader had just clicked into the page. The query is what a `Ctrl`+`F` or a press in it focuses, the page is what a press or a drag in it focuses, and the focused surface's selection is the one copied; a surface with nothing selected gives the chord back to the other, which is what it has always done with an empty query.
- **A pinned page's arrow is answered when it is pressed** — the key was counted on the keyboard hook's thread and swallowed there, and the loop read the count at the end of its own wait: a pinned static page waits `50 ms` rounded up to the system timer's own tick, measured at 41–62 ms per press. The hook now signals the loop where the count is written, as the wheel already did; the presses a hand leaves behind are drained in one tick rather than one per tick, so a held arrow stops when the hand does rather than replaying a queue of lines; a move reads the page's own document rather than asking the disk whether the file changed; and a press that scrolls the page shifts the frame already on screen instead of laying the screenful out and painting every run of it again. Measured end to end, handle to the frame on the display: 1.0–1.7 ms for an arrow that moves the caret (was 1.6–6.8 ms, and 41–62 ms when the wait swallowed it) and 4.1–4.8 ms for one that scrolls the page (was 8.9–9.3 ms).
- **A pin whose bubble was never carried comes back at its own box** — a restore placed the window beside the bubble every time, and the bubble stands on the minimize button of the window the restore has just brought back, so a pin cycled through the bubble without the hand moving anything walked sideways by most of its own width per click until it was against the edge of the screen.
- **A pin's taskbar button survives what the Shell does to it** — a minimize this app did not ask for is answered by bringing the pin back, a button the Shell took away is made again rather than needing the app restarted, and the Shell's own **Close** on it ends the pin with a fresh button made for the next one. An activation of a put-away stand-in is no click at all, so a collapse no longer queues the restore that showed the window over the desktop and left it standing; a pin restored from the button comes back in front of what was opened over it rather than in the slot it went down in; and the picture the collapse took is the picture the hover holds, rather than one settled again against a player that is no longer on the screen.
- **`Ctrl+A` and `Ctrl+C` answer for a pinned page only while the pin is the window the user is in** — the chords are polled out of the keyboard rather than received as messages, and a keyboard polled from anywhere is a keyboard pressed somewhere else: `Ctrl+A` used to select the page behind Chrome, and `Ctrl+C` put that page's stale selection over what the user was copying there.
- **A find bar's field takes a space and a `t`** — the keyboard hook swallowed the pin's `Space` and `T` for the whole of a bar's life, and `TranslateMessage` only makes the `WM_CHAR` a text field types from out of a key-down nothing swallowed, so a query could hold neither character. The hook now stands down from the pin's keys while a bar is up and the pin's own window answers them, which leaves the bar's one key table the only reader; `PgUp`/`PgDn` join `↑`/`↓` as steps through the matches, `Tab` is inert, and a held arrow repeats at the machine's own key rate.
- **A press on a pin caption button is not a pick of the file under it** — the hook read a press on this app's own window as a press on the listing beneath it, so the Minimize or Close the user aimed at also handed the pin the item under the chrome.
- **A find bar's `↑`/`↓` step on the press and then repeat while held** — a 350 ms delay and a 90 ms interval, disarmed by the release, by a close and by a capture taken away.
- **A find's marks out-rank the selection band in both themes** — a theme naming neither find colour gets a band derived at 0.65 from the page and its foreground, every other match a 0.75 wash of it, and the current one opaque, so a find reads stronger than the selection's 0.25 rather than as the same grey.
- **`To Bubble` from a pin's right-click menu puts the bubble on the point the row was pressed**, not on the minimize button.
- **A hand-off is not a close** — a pin whose file went to another program is noted as handed off, and hovers are held back until the pointer moves, so no card opens over the program that was just launched.
- **A pinned sound's command bar is asked out only by a hand near its own row**, so a hand on the artwork lights nothing.
- **A hand one pixel above a pin's caption asks for the caption** — the near margin is no place a window can stand over the pin, so only a point inside the pin's box is asked what stands under it, and a move that lands on the caption shows the strip on the spot rather than leaving it as state the loop's next tick finds already true.
- **A pin's caption over a page follows the window** — it rides in a popup of its own, mirroring the pin's band, placed on the pin's own motion, hidden with a minimized or invisible pin, and passing the press through to the pin rather than eating it.
- **A pinned page is no longer left behind by a raise** — with **Always On Top** off, a page is put back above the raised pin by claiming topmost and giving it up, and every activation, restore and display change places it again.
- **A hidden hover no longer empties a pinned page's band**, and **a rendered page keeps the box the engine was handed** rather than being measured as text a second time and placed in a frame the engine never saw.
- **Version bumped** — `0.4.6` in `Cargo.toml` and `Cargo.lock`.

## [0.4.5] - 2026-10-18

### Added

- **A wheel zooms a pinned picture.** Over a pinned picture — a still, an animation, a texture, a developed picture, a design, a drawing, or a page (a PDF, a comic's plate, a book's, a page Office, the render engine or Calibre drew) — the wheel is the pin's: the window grows about the picture's centre until it reaches the size **Fit to Screen** would give it, and the picture then grows inside the window that has stopped, about the cursor over it. A wheel back out takes it down the way it came, and the last of it lands with a small swing past its place. A film is the one refusal: its picture belongs to a player's window rather than to the pin. A picture zoomed past the box it is drawn at is the file laid out again at that size — a page is rasterized at it — so the zoom is sharp as the source allows rather than a stretched copy of the last frame.
- **`Preview Settings → Image → Zoom → Background`** — what fills the band a hand carries a zoomed picture off its window leaves behind it: **Black** (default), **White** or **Checkerboard** (`zoom_background` in `config.ini`). The see-through backdrop is not offered: the band is the window's rather than the file's, and a layered window is hit-tested by the shape of its pixels, so a band left transparent is a band the hand clicks through to whatever stands under it.
- **`beat_hz`** — the band a sound's card follows, which the mark drawn beside the name beats with: the bass under the sound sends ripples travelling out from the dot, and a pause brings them home. `off`, or a top of band between `20 Hz` (the fixed floor) and `16 kHz`; `250 Hz` by default. A setting of `config.ini` alone — the tray carries no row for it.
- **The caches go up to `16 GB` and `128 GB`** — **Cache → Image (RAM)** offers `16 GB` at the top and the three disk caches `128 GB`; a size that is a whole number of gigabytes is named in it (`4 GB`, `128 GB`) rather than as the megabytes it is.
- **`audio_mark_offset_y`** — a vertical shift, in pixels, for the mark beside a sound's name: it is centered on the name line's own ink and this moves it up (`-100`) or down (`100`) from there. `0` by default. A setting of `config.ini` alone, like `beat_hz`; a file naming it `audio_mark_vertical_offset`, `audio_mark_y_offset` or `audio_mark_vertical_alignment` is read the same way.
- **`pin_zoom_bounce_ms`, `pin_zoom_bounce_gate`, `pin_zoom_bounce_speed_ms` and `pin_zoom_bounce_power`** — the landing a wheel zoom out ends with, all four in `config.ini`: how long the image takes to swing back to its place once a zoom out has brought the picture within a notch of the fit (`100 ms` by default), whether the swing past its place is on (on by default), how fast it snaps back (`0` by default), and how far past its place it drifts, as a share of the offset it is coming home from (`0.04` by default).

### Changed

- **A wheel over a pinned picture is the pin's, not Explorer's** — the low-level wheel hook counts the notch for the pin and swallows the message, and the preview loop is woken where it stands: a notch counted while the loop waited for a pin used to be read at the end of the wait, which measured 62 ms — four frames of a 144 Hz display, and the whole of what made a zoom start unevenly.
- **A zoom's travel is paced by the compositor rather than by a sleep** — `DwmFlush` answers "when is the next frame" with the display's own period (6.94 ms on a 144 Hz one) instead of the loop's timer-paced wait, so a zoom moves at the rate the screen can show it, on a machine that takes its frames twice as often as well as one that does not.
- **`Image → Zoom → Background` is `Image → Pin Mode → Zoom Background`** — the tray built `Image > Zoom > Background > Background`, a level holding nothing but a level holding the three backdrops; the backdrops now hang directly inside the picture's **Pin Mode**, below **Shuffle** (`zoom_background` in `config.ini` unchanged).
- **A zoomed picture with a transparent pixel keeps its own backdrop** — such a picture is composited over, and banded with, the backdrop **Background → Image** asks for — see-through included — rather than the zoom's own, so a picture meant to show the desktop through it keeps doing so at any size. An opaque picture still gets **Zoom Background** for the band, and a fill of a transparent backdrop is now left as the caller left it rather than written black, which is what lets the band show the desktop through.
- **A caption narrowed past the point of naming the file gives the name up** — and one narrowed past ten pixels gives the strip itself up, rather than drawing a row of window buttons over the top of somebody's picture. Both come back as the window is widened.
- **What earlier versions left on disk is taken by the installer rather than at every start** — the folders older builds cached their pages in, the video log one of them wrote for every hover, and the update check's leftover time and fetched installer are removed once, by the installer's own pre-install step; a start now sweeps only what a render ended mid-flight left in the temp folder and the browser profiles of the runs that are gone.
- **Version bumped** — `0.4.5` in `Cargo.toml` and `Cargo.lock`.

### Fixed

- **A zoom no longer jumps to the size a notch asked for** — the ask is carried out a frame at a time, nine tenths of what is left of it within a tenth of the second and the rest of it behind that, so a spin of notches is a movement the eye can follow rather than a series of steps; a notch in and a notch out leave the picture exactly where it was.
- **A window coming down is placed about its own middle** — a picture a hand has panned sits off its window's centre, and a zoom that placed the smaller window about the picture's carried centre walked the window across the screen with the pan; the window is placed about itself, and the pan goes on moving only the picture within it.
- **The mark beside a sound's name is centred on the name line's own ink** — the middle of the line it marks rather than the middle of the line box, so a short name and a tall one are marked at their own text; `audio_mark_offset_y` above is the hand's own nudge from there.

## [0.4.4] - 2026-10-17

### Added

- **A collapsed film's bubble keeps showing the film.** The picture is a second decode of the file, read beside whichever player is playing it — mpv included — and cropped to the circle, so a pin put away is the film rather than the still grabbed when it went down; a pause holds the frame the film stopped on, and the ring takes that frame's colour.
- **A bubble's bars are read from this app's own sound** — seven bands, thirty times a second, off a process-loopback capture of this app and its players — so a film's bars move with its soundtrack and another window's audio cannot move them. A machine without process loopback keeps the peak-shaped row.
- **`pin_double_click_center` and `pin_double_click_reset_size`**, both on by default: a double-click on a pinned window puts it back to the size its kind's scaling setting asks for, and in the middle of the screen it stands on. Off, the reset is left out and the move stands alone.
- **A raw `.aac` states its own length** — counted from the stream's ADTS frames rather than read off the bit rate, so the card's bar and clock match the sound. A stream cut off inside its last frame, one followed by an ID3v1 tag, and headers naming any object type are all counted.

### Changed

- **Hardware acceleration is mpv's switch alone** — `Performance → Hardware Acceleration (MPV Only)`: FFmpeg's player is given no decode device, and the probe that chose one is gone, every device it walked having died in the graphics driver on a real machine. A machine with no `mpv.exe` shows the row greyed and unchecked, and a `config.ini` that says on is read as the off it means there.
- **A pinned window keeps the pixels it already has when its box shrinks** — a picture, a PDF page, a page Office or the render engine drew, and a comic plate are no longer decoded again for a smaller box; the larger frame is stretched instead, so enlarging back (the double-click above, above all) is sharp at once. A page of text, a listing and a sound's card are still laid out again at the box they are given.
- **`Image (RAM)` holds `128 MB`** rather than `64`, which is a full-screen frame and the three after it, so a hover sweep no longer evicts the frame a pinned window is decoded at.
- **A walk landing behind a collapsed pin begins its player off the desktop** rather than leaving a window where the pin's band was.
- **Version bumped** — `0.4.4` in `Cargo.toml` and `Cargo.lock`.

### Fixed

- **A step of a pin's walk that cannot be shown no longer takes the bubble down** — what a bubble shows is a picture this app holds, so a film whose player has gone leaves the circle standing on that picture rather than coming apart.
- **A held click is given up when the pin's own window moves** — a double-click that centers a pin no longer answers the press against the point the move uncovered.
- **The caption's walk chevrons, the transport bar's marks, the close cross and the collapsed pin's bubble are drawn with coverage**, not in whole columns, so an edge is a curve rather than a staircase at a scaled display.

## [0.4.3] - 2026-10-16

### Added

- **A collapsed pin's bubble holds a `Pause on Minimize` row** — the switch a film's and a sound's own `Pin Mode` carries, now reachable where the pin is away: a right-click on the bubble lists it below the playback rows and above the ways out, and a press turns `pin_pause_video`/`pin_pause_audio` over and leaves the panel up with the mark it now carries. Only a bubble whose kind plays something has the row — a picture's and a document's keep the menu they had, the same rule the hold above it answers — and the row spells the switch the way the tray spells it.

### Changed

- **`Pin Mode → Pause Minimized` is `Pause on Minimize`** — the film's row and the sound's row, one under **Preview Settings → Video** and one under **Preview Settings → Audio**, renamed to the word the bubble's own row spells, so the bubble and the tray name the one switch alike (`pin_pause_video`/`pin_pause_audio` unchanged).
- **`Volume` is a submenu of the tray's own** — one menu with a **Video** half and an **Audio** half, below **Background** and above **Performance**, instead of a level row in each kind's half of **Preview Settings**; the film's own rows are now **Subtitles**, **Loop** and **Pin Mode**, the sound's **Loop**, **Seek** and **Pin Mode**. Every key in `config.ini` is unchanged.
- **`Preview Settings → Image → Pin Mode`** — the picture's one row, **Shuffle**, now hangs under a `Pin Mode` of its own the way a film's and a sound's do.
- **The pinned sound card's right-click menu holds the whole of what a pin does** — the two ways out, the file's own playback, then the **Shuffle** / **End of File** / **Seek** rows it already had, with hairline rules between the groups; the bubble's menu gained the same playback rows. It floats in a popup window of its own, so the card no longer clips its own rows, and its hold row reads `Pause` or `Play` for what it will do rather than what it already does.
- **Version bumped** — `0.4.3` in `Cargo.toml` and `Cargo.lock`.

### Fixed

- **A pinned sound's `End of File` is the rule its player is begun with** — a walk step began the new sound's player with the hover's `Loop` instead of the pin's row, so it went round on its own for ever with the card's clock held at the whole of the file. The rule is now asked of the pin rather than of the file, and a sound a pin takes up over is begun again at the second it is at where the two disagree. (A rule changed while a self-looping player is already going is not read until that player is begun again.)
- **`config.ini` is written whole, or left as it was** — a save cut short left a zero-length file that neither read could read, and the write it then asked for put every default over the whole file. The text is now written beside the file and moved into place, and a file holding no setting of its own is not read as a configuration at all.
- **A read of `config.ini` no longer writes it** — the read that runs while you hold the file open used to put right what it found wrong _in the file_, and an editor writes that file in place, so a read a second later took half of what you were writing and put the whole of the app's own view back over the rest of it (and an outside write was answered with the app's own agreeing with it). What the file says is now taken, and what it has wrong — a value that cannot be read, a key of your own, a name an older build used — is put right in what the app is using; the file keeps what it said until the next start, which is what writes it, the way it always did.
- **A save is on the disk before it is moved, and a move the machine refuses no longer loses the setting** — the staged text is flushed rather than left in the write cache when the move puts it under the app's own name, so a machine that lost the power after the move is not left with a file holding nothing; and where the file is held open where it stands, shared without the delete a move needs, the text is written into the file that is there rather than dropping a setting for the next read to take back off the app.
- **A level moved up on a film begun at `Volume → Video` 0% is heard** — a film begun at nothing is launched with `--aid=no` rather than `--volume=0` (the decoder is saved the whole soundtrack), and mpv takes a level as a property, so a knob dragged up moved a number nothing played at and the film stayed silent for the whole drag — only on mpv, since FFmpeg's player and the media engine took the level in hand. The launch now records that its player was given no audio, and the first level above nothing asks the track back with the level already in hand, so the audio opens at the level dragged to rather than at mpv's own default of full; the rest of the drag and a release's re-assertion are the level alone.
- **A press on a collapsed pin's bubble gives the park back** — with **Pin Mode → Pause on Minimize** on, collapsing a pin parks what is playing, and a press on the bubble's **Play** did nothing because the toggle it reached read the park as a hold the presses had to live with. A collapsed pin now answers a play/pause for itself: a park standing is given back the road a restore gives one back, a bubble with nothing parked — a film the bar had paused before the pin went down — takes the ordinary toggle, and either way the press claims the bubble, so the switches cannot write a park over the playback just asked for. The bubble's own row also names what the press will do.
- **A level is claimed only where the player heard it** — the media engine now answers whether a session took a level, so a pin let go of while its knob was still under the hand no longer leaves the bar claiming a level nothing is playing at; the level stays owed to the next player.
- **A player left behind by a killed run can no longer answer for the next run** — mpv's pipe name carried a counter alone, which begins at one every run, so a player still listening from a killed run held the first name the next run asked for and answered its lines as though they were meant for it (the app reported success for a command the player on screen never heard). The name now carries the app's own process id beside the counter.

## [0.4.2] - 2026-10-14

### Added

- **`Preview Settings`** — every kind's preview settings under one row, below **Preview Types**: **Image**, **Video**, **Audio** and **Text** are its halves, named for the kinds and nothing else. The three top-level `Video Preview`, `Audio Preview` and `Text Preview` rows and the old top-level `Volume` menu are what it holds (the film's own and the sound's own `Volume` halves, with **Subtitles**, **Loop**, **Pin Mode** and the two **Seek** rows under the kinds that have them).
- **`Preview Settings → Image → Shuffle`** — whether a _pinned_ picture's walk takes the next file at random, the question the film's and the sound's own **Shuffle** rows ask (`pin_mode_image_shuffle`, off by default). A picture has no end of file to jump from, so its shuffle is the caption's buttons and the keyboard's alone.

### Changed

- **The pinned sound card's `End of File` choice is called `Jump`** — the word the tray's own `End of File` submenu lists the walk's next file under, so the card and the tray name the one choice alike; the setting in `config.ini` is unchanged (`continue`).
- **`Theme` moved into `System`** — the look is the app's own rather than a text preview's, so it sits between **Run at Startup** and **Edit Config.ini**, beside the other rows about the app (the `theme` key in `config.ini` is unchanged and now reads in the `General` group).
- **`Subtitles` moved out of the film's `Volume` list** — a switch about a film's picture rather than a level, so it stands beside `Volume` under `Preview Settings → Video`, above **Loop**.
- **`Pin Mode → Minimize → Pause` is `Pause Minimized` under each kind's own `Pin Mode`** — one row under **Video** and one under **Audio**, because what should go quiet while a pin is away is a question about one kind of file and each kind's own submenu is the one that knows which of the two is on screen (`pin_pause_video`/`pin_pause_audio` unchanged).
- **`Pin Mode → Navigation Files` is `Pin Mode → Navigation`** — what the three anchors under it are.
- **A sound's two seek rows are both `Seek`** — `Preview Settings → Audio → Seek` (was `Audio Seek`) and `Pin Mode → Seek` (was `Pin Mode Audio Seek`); **Pin Mode** now sits below **Seek**, so the rows a hovered sound plays by come before the ones only a pinned sound has.
- **The walk a pin steps along is the pin's own session** — one playlist spawned when the pin is taken up and stepped along, rather than a fresh draw on every press. A pick in the walk's own folder carries the playlist on (the next press re-anchors to the file picked) and one in another folder starts fresh, the walk rides with the window across a take-up in the same folder, and it is parked while its file's box is still waited on. The playlist is reconciled against the folder on every step, so a file copied in joins it and one moved or deleted leaves it.
- **Version bumped** — `0.4.2` in `Cargo.toml` and `Cargo.lock`.

### Fixed

- **`Volume → Audio` 100% is heard at full** — a sound takes its level through an FFmpeg `volume=` filter at every level now, the way a film's soundtrack already did; the player's own `-volume` knob is silent at 100. A level of nothing is still a player playing silence, so the card's clock moves and the file stays seekable.
- **A pinned sound's play/pause press works again** — the media engine is asked whether it is _holding_ a sound, so the second press lets a held sound go instead of asking it to hold again, and the card's own play button reads the same answer so the glyph says which of the two the sound is at. The bubble parked an engine-held sound as a playing one and played it on the restore; what is not going is not parked now.
- **A tray `Volume` row reaches a pin that is already playing** — the level is applied at once rather than at the next file the pin is shown, pinned and collapsed alike.
- **A sound that loops on its own keeps its clock going round** — a player FFmpeg begins with `-loop 0` never exits, so the card's clock was held at the whole of the file from the second pass on; it wraps the way a pinned film's transport clock does (`elapsed % duration`), read off the two facts the player was begun with so the clock and the flag cannot drift.
- **A swap onto a film FFmpeg's player or mpv draws holds for that player's window** — the wait is asked the way each route can answer it, the engine's own frame for a native film and the player's window for one of this app's own: a portrait file swapped for a landscape one had its last frame stretched across the new box for as long as the replacement took to open, seek and present, and a second pick landing fast behind a first left the same stretched frame behind.
- **A right-click at the middle of a pinned sound's card opens the menu at the click and as wide as its own rows measure to** — the tier that decides which side a flyout opens on reserved a fixed room on each side, so a window too narrow for the two panels split them between its edges and moved the menu to the left edge; the flyout is narrowed into the room the roomier side leaves beside the menu, and the two panels are split only where the window is narrower than the menu's own panel.
- **A press anywhere other than the collapsed pin's bubble puts that menu away** — the bubble is `WS_EX_NOACTIVATE` and only the foreground window's capture carries a press that lands elsewhere to it, so the ask the Explorer hook publishes for a press outside the pin's own window now counts the bubble's window as the pin's, and the loop puts the menu away the way it puts the card's, with the pin left standing.
- **A flyout that opens to the left of the pinned sound card's menu stands tight against it** — the flyout's panel is measured from its own rows, but the side it was placed on was answered in the room the placement reserves, so a panel narrower than that reserve stood a whole reserve of empty space between itself and the menu it came from. It now stands the same few pixels off the menu's own left edge that a flyout to its right stands off its right.
- **`End of File` is taken on the native and FFmpeg routes the way mpv's already was** — a film is taken to its top a tenth of a second _before_ the end of its pass while it is still playing, so what a press then plays is a held film from the top rather than the last frames of a player standing at its end. The engine's own end is read where the walk's end already was, so `End of File → Pause` no longer leaves the bar counting past the film; a film the media engine plays takes its loop from the film on screen rather than from the hover it was adopted from, so a pin set to `Loop` is not rewound by a hover's own loop and one set to `Jump` is never begun again; and a film that has finished is not asked for frames, so a finished film is not read as a file this side cannot draw.
- **`End of File → Pause` holds a pausing FFmpeg film instead of beginning it again** — that player can be told nothing while it runs, so the tick's rewind answered the end of a pass by ending the player and beginning another at zero, playing, which made a `Pause` play the film again pass after pass. The film is now stopped where it stands by the pause key the play button already posts, with the bar held at its own length and the play button a finished film is owed.

## [0.4.1] - 2026-10-14

### Added

- **`Pin Mode → Navigation Files → Video / Audio / Others`** — the single All/Same Category switch is now three anchors, one per kind of first file pinned: Video and Audio start at `Same Category`, Others at `All Files` (`pin_nav_video`, `pin_nav_audio`, `pin_nav_others` in `config.ini`; a file holding only the old `pin_nav_file_types` seeds all three). The walk is anchored on the first file pinned, so `PDF → MP3 → DOCX` walks end to end while `MP3 → FLAC` never reaches a document.
- **Shuffle plays every sound once before repeating** — a shuffled walk draws from a bag and removes each pick, rebuilding minus the file on screen when spent, so one permutation is every sound in some order; a deleted file is tried once then gone.

### Changed

- **The pinned sound card's menu** — both of its rows that open a flyout carry the submenu arrow `▶` rather than the last row alone, each flyout's panel is measured from its own labels instead of being held at one fixed width — so a flyout of short rows hugs them rather than carrying an empty side — and the **End of File** flyout opens beside the **End of File** row it was opened from, where it used to hang off the **Seek** row.
- **`Video Preview` and `Audio Preview` submenus** — a film's settings and a sound's are two menus rather than one `Volume`: each kind's own submenu carries its **Volume** (the levels, with **Normalize (Expensive)** and **Remember Level** above them and the film's own **Subtitles** row at the top of its half), a **Loop** row for whether a _hovered_ one goes round at the end of its file, and a **Pin Mode** submenu for what a _pinned_ one does. The sound's `Audio Seek` is its **Seek** row, and where a _pinned_ sound starts is a second **Seek** inside `Pin Mode`, beside the pinned rows it shares with a film — so every row of a pinned film or sound sits under that kind's own **Pin Mode** rather than beside the rest of the kind's settings.
- **Preview menus carry Loop, End of File and Shuffle rows** — the hover's `Jump → Enabled (Loop)` row is a plain `Loop` check of the kind's own submenu, `Pin Mode Jump` is `End of File` (`Pause` / `Loop` / `Jump`, written in `config.ini` as `pause`/`loop`/`continue`, where `Pause` is what the master switch's off meant), and a new `Shuffle` check is asked both by a forward step and by an end of file that is `Jump` (`video_loop`/`audio_loop`, `pin_mode_*_end_of_file` and `pin_mode_*_shuffle` in `config.ini`; a file that still holds `pin_mode_*_jump_enabled = false` is read as `Pause`, `pin_mode_*_jump = shuffle` as `Continue` with `Shuffle` on, an old `pin_mode_*_loop` as `Continue`, and `video_jump_enabled`/`audio_jump_enabled` as `video_loop`/`audio_loop`). The pinned sound card's own menu carries the same three rows instead of its switch and its rule.

### Fixed

- **`End of File → Pause` takes a pinned mpv film back to its first frame and holds it there** — mpv stands on the last frame instead of exiting, so the end of the pass is read off this app's own clock, and what it does is what a loop does: the film is sent back to the beginning down the player's own pipe and left standing there, with the seek bar and the play button at the start. Pressing play is then the ordinary resume every held film already has — one command, no seek — where a film left standing at its _own_ end had to be taken to the top by the press, and a seek written against a player that has stopped at the end of its file is a restart of the film's whole decoding chain, window and all: the band showed the desktop for as long as that took.
- **Two mpv commands written in one breath both reach the player** — mpv serves one client at a time and frees the next instance of its pipe only once the one before it has been let go of, so the _second_ of the two lines a wrap is written as — the seek, and the line that settles the state the film is left in — was refused with `ERROR_PIPE_BUSY` about once in twenty pairs (measured against mpv 0.41.0). A refused line is a command the player never reads, and for the hold that is a film playing on from its first frame instead of standing there. A busy pipe is now waited out rather than answered `false`.
- **`End of File → Jump` waits for an mpv film's own end** — the five-second grace for reading a _gone_ player's exit as the film finishing was applied to a player still up, so the next file began with five seconds of the last one still playing and the bar sweeping past them. A player that is still up has done no going: the walk is asked at the film's length and no earlier, and the bar is held at the end while the walk is out.
- **An mpv film's bar and clock keep step across a wrap and a seek** — a wrap is a pipe command rather than a relaunch, so the pin's seek bar was never moved with it and stood a whole pass behind the picture after the first wrap, while a seek taken into the last moments of a film was undone by the very next tick, which wrapped the film back to zero. Both clocks are now moved onto the second a pass begins or is taken to, and a pin taken up on a film the hover was playing starts its bar where the picture is rather than at zero.
- **A walk taken under a bubble no longer raises a second window** — with `End of File → Jump`, a pinned sound minimized to its bubble (or its taskbar stand-in) advances to the next file with the window still collapsed: the next file's path, box and media are swapped in behind the bubble, and the restore brings the window up on that file where the take-up used to put the window up beside the bubble.
- **`End of File → Loop` loops a pinned mpv film** — mpv is the one player a take-up does not begin again, so the clock a pass is measured by carried the _hover's_ end of file into the pin: with `Video Preview → Loop` off and `End of File → Loop` on, a pinned film was never begun again, and a pin set to `Jump` was rewound by a hover's own loop. Which end of file a film is looped under is now asked when its end comes, of the film on screen, and the clock is kept for every film mpv is begun with.
- **An mpv film plays again when its loop wraps** — a pass that ended before the wrap reached the player left it paused at the film's first frame, silent, and only a pause-and-play press brought it back: mpv paused a film at the end of its pass and kept that pause across a seek, so the wrap sends the play beside the seek. The loop's clock is also started where the film does — when the player's window comes up, rather than when its process was spawned (`rebase_video_loop_clock`) — so the rewind is posted at the end of the pass instead of cutting the player's own startup time off the film's tail on every pass.
- **A pinned sound shows a play button again when it finishes** — with `End of File → Pause`, a sound that plays to the end of its file now stops there: the card reads `0:00` with its seek bar empty and the button a play button, and pressing it plays the file again from the beginning. Until now the button stayed on pause for a sound that had already ended, on both players. The file is also left at its beginning for `Audio Preview → Seek → Remember`, rather than remembered at the end it stopped at.
- **Pin walk stays anchored on the first file pinned** — every **Next**/**Previous** press reuses the first file's Navigation Files anchor instead of recomputing it from the file the pin is standing on, so a walk taken up on a document (`Others → All Files`) no longer collapses to sounds-only after stepping onto a sound (`PDF → MP3 → MP3` is `PDF → MP3 → DOCX → …` again), and the shuffle bag follows the same anchor. A listing pick (or anything else that clears the walks) re-anchors on the file then pinned.
- **Same-file shuffle no longer leaves the seekbar standing** — a swap onto the file already playing restarts it at the swap's start instead of carrying on.
- **Version bumped** — `0.4.1` in `Cargo.toml` and `Cargo.lock`.

## [0.4.0] - 2026-10-13

### Added

- **MPV backend for video** — where mpv is installed it plays films, pickable under Engine → Video Engine or automatic under Best.
- **PIN MODE (Space) QuickLook** — press Space on any preview to pin it as an always-on-top window; arrows walk sibling files, Esc closes.
- **Best video routing** — Best plays small files with the built-in engine and large ones with FFmpeg, with automatic fallback.
- **Videos play through `mpv` where it is installed** — a third video engine beside the media engine Windows has and FFmpeg's player: `mpv.exe` is looked for beside the app, in your `PATH`, and in the two folders its installers use (`MPV Player` under Program Files, and SVP 4's own `mpv64` — a `winget` install and an SVP install each leave one), **Best** plays every video through it where one is found (a machine without it behaves exactly as it does today), and **Engine → Video Engine** offers **MPV** — greyed where no `mpv.exe` is installed — written as `video_engine=mpv`. Where more than one is found, **Codecs → Videos → MPV** lists them by path and remembers your pick as `mpv_path`. mpv decodes on the graphics card by default (`--hwdec=no` where **Performance → Hardware Acceleration → Video** is off) and draws its own subtitles — the track the film marks as its default and any `.srt` beside it, so the app extracts no subtitle copy for it and the pinned `T` key does nothing on that route (a film whose own track is unmarked, as FFmpeg's muxer writes them, shows none: mpv follows the file).
- **`Scaling → Image / Video / Animated` shares of the display** — the three bitmap submenus now offer the display's fitted size reduced to a share of it — `75%`, `50%`, `25%`, `10%`, listed under a `By Screen` row — beside the shares of the file's own size (`400%`–`25%`), listed under a `By Own Size` row, with a separator above and below that row. A reduced fit is a scale of its own in `config.ini`, written `screen 75` (and read as `75 of screen`, `screen-75` or `screen75` too), so a share picked from the new group is still the share after a restart; a plain number keeps meaning a share of the file's own size, and the document and sound scales are unchanged.
- **`System → Check for Updates` switch** — the update check is now a toggle, on by default (`check_for_updates` in `config.ini`): on, the app asks GitHub for a newer release at startup and when the menu is opened, at most once every six hours (was every hour), offering `Update Available (vX.Y.Z)` above the `System` submenu where one is found; off, nothing is asked at any moment and the row never appears. The "You're up to date." dialog is gone — a check that finds nothing is a menu that stays as it was. Turning the switch on asks at once rather than at the next menu opening.
- **`Scaling → Audio` `7%`** — the sound's-card scale offers `7%` between `10%` and `5%`; the default stays `10%`.
- **`Pin Mode → Enable (Space)`** — Press `Space` while a preview is up to turn it into a captioned, movable, always-on-top window that stays when the pointer leaves; key set by `pin_key` (`space` default), feature toggled by `pin_enabled`.
- **Pinned caption controls** — Minimize collapses to a draggable round bubble (click to restore, right-click to close), Maximize fits the media to the screen centered while keeping its shape, and Close ends the pin.
- **Move by picture** — A pinned window can be dragged by the picture as well as the caption, except over a text preview's own text/scrollbar and a video's FFmpeg player.
- **Pinned video transport bar** — Play/pause, draggable seek bar and two clocks for media-engine video; FFmpeg video shows a read-out bar instead because that player can be told nothing.
- **Previews held back while a pin is up** — Nothing is raised or dismissed until the pin closes.
- **Caption Previous / Next / Open With** — Step through sibling files in the pin's own folder, in Explorer listing order, only onto previewable files, wrapping at both ends and stepping over broken/unopenable files; Open With uses the Windows-registered app.
- **`Open With...` button** — Opens the Windows "How do you want to open this?" dialog, steps the pin out from on top while the list stands, and restores it after.
- **Hand-off buttons name themselves** — Hovering Open With shows the program it would use (read once when pinned), Open With... says its name, and the name hangs below the caption over the picture.
- **Left/Right and Up/Down arrows walk pinned files** — Same as caption Previous/Next, works whether Update Preview is on or off, but only once the pinned window has been clicked for keyboard focus.
- **Pinned loading spinner** — A pinned swap reads and decodes on a separate thread, keeps showing the old file, and draws the spinner over it after `spinner_delay_ms`, so the window never freezes and is never hidden while waiting.
- **`Pin Mode → Update Preview`** — A pinned window can be shown the file you click or keyboard-select while it is up, in place; Enabled is default, On Hover adds pointer hover.
- **`Pin Mode → Minimize → To Bubble / To Taskbar`** — Where a pin put away by its Minimize button goes: the round bubble on the desktop (default — the app never appears in the taskbar), or the app's own taskbar button, which brings the window back where it stood when clicked and closes it on a right-click. The preview and pinned windows themselves never touch the taskbar, whichever is chosen; written as `pin_minimize_to`, old files read as `bubble`.
- **`Pin Mode → Minimize → Pause`** — A pin put away (into its bubble or the taskbar) pauses audio/video and resumes at the stopped second when brought back; Video and Audio are separate switches, both on by default.
- **`Pin Mode → Nav File Types`** — All steps through every previewable file, Category narrows to the pinned file's own kind; written as `pin_nav_file_types`, old files read as All.
- **Pin key restores minimized pin** — Pressing the pin key while a bubble is up and Explorer is in front restores the window on the file picked since, in the same place and size; with nothing picked it does nothing, and right-click closes the bubble.
- **`Timing → Trigger Key → Affect Pin Mode`** — Off by default, the trigger key is not read while a preview is pinned; on, holding it brings the pin down with the previews it stops.
- **Pinned sound card controls** — Previous, Play/Pause and Next on the left, Volume on the right opening the same compact vertical level panel as pinned video; drawn on the card, with the bar row as tall as a button and the bar centered.
- **Pinned sound volume belongs to the window** — A pinned sound uses `Volume → Audio` rather than Video, the knob is heard as it moves, and FFmpeg takes the settled release level; hover cards remain buttonless and full-width.
- **Pinned sound bar easier to click** — The clickable band now reaches eight scaled pixels below the bar as well as above, clamped at the card bottom; a lengthless file only refuses seek, not its buttons.
- **Pinned sound Space pause/resume** — Click the window, press `Space` to hold and resume from the stopped second; only a keyboard-focused pin answers, pictures/pages swallow it, 0% audio still plays silently and pauses, and a video with failed geometry probe may also answer.
- **Pinned sound Normalize seek fixed** — A sound sent to FFmpeg by Normalize gain can now be seeked/paused because the actual player, not the probe, decides which engine answers.
- **Pinned sound bar click-to-seek** — Clicking the bar seeks to that second whether playing or paused; the clickable row includes the gap above, the margin below still drags the window, and lengthless streams only drag.
- **`Engine → Select Engine → Video`** — Best (default) uses media engine at/under 3.2MP and FFmpeg above or unmeasured; Native, FFmpeg, and Native (FFmpeg above 3.2MP) are explicit; Fallback on by default; written as `video_engine` and `video_engine_fallback`.
- **Video format lists split** — `[video]` is what the media engine is asked to play, `[ffmpeg]` is FFmpeg-only; existing config is divided on next run, edited lists left alone.
- **Letterbox cropped** — A video's letterboxed picture is cropped to its content whichever engine plays it, so black-barred files fill their box.
- **Video scaled up to fill** — A video shown larger than its picture is scaled up to fill the box instead of drawn native-size in the middle.
- **Animated JPEG XL plays** — Decoded by a built-in JPEG XL decoder, using the same machinery as GIF/APNG/animated WebP, so Animated Scaling and Images gate apply; animated AVIF and HEIF sequences still show first frame.
- **`Scaling → Text Scaling`** — Default Fit to Screen caps the text preview box size for plain text, code and Markdown, while short files still get a small box; Text Size still scales inside it.
- **`Text Preview → Render HTML`** — Default Off; on, `.htm`/`.html` is run by the browser engine at Document Scaling, sandboxed with no forms/popups/top-frame navigation and no fetched links; SVG and font specimens stay drawn, not run.
- **`Background → HTML Background`** — Default White; offers White, Black, Checkerboard only, because a page is not drawn over transparency; old `transparent` reads as White, while Vector and Font backgrounds still decide for their kinds.
- **Pinned picture caption/bar on top** — The window is exactly picture-sized, caption and bar fade in/out with the pointer, and only the strip under the pointer shows.
- **Pinned video volume own** — Speaker button opens a knob over the video, level belongs to that window alone and is independent of hover `Volume → Video`.
- **`Volume → Video → Remember` and `Volume → Audio → Remember`** — Off by default; on, the pin knob level is written to `config.ini` (`remember_audio_volume`, `remember_video_volume`) and the next hover uses it, including across a sound-to-film-and-back walk.
- **`Scaling → Audio Scaling`** — A sound's card is sized as a share of the display, like every other preview kind: `25%`, `20%`, `15%`, `10%` (default) or `5%`, in a new submenu between **Video Scaling** and **Animated Scaling**. The whole card scales with the share — font, height and width — so the card at any share is the `10%` card uniformly smaller or larger (~188×50 at `5%` to ~936×250 at `25%` on a 3440×1440 display). The card is built at the share's own font (the default text size, `125%`, at the `10%` anchor), so **Font Size** no longer resizes it; the Theme setting still applies. Saved to `config.ini` as `audio_scale`, read back on startup; a hand-edited value is sanitized rather than fatal.

### Changed

- **`Volume → Remember Level` on by default** — both halves of the row now start on (`remember_audio_volume` and `remember_video_volume` default to `true`), so a level turned with a pinned window's own knob is the level the next preview is played at, and letting go of the knob writes it to `config.ini`.
- **`Volume → Normalize` off by default** — both halves now start off (`normalize_volume` and `normalize_video_volume` default to `false`), so a hover measures nothing until one asks for the single level: the measurement costs a decode of the file — the whole film, for a film — which the rows now say, reading `Normalize (Expensive)`. A `config.ini` that names either key keeps its value.
- **`Codecs` answers kept per process** — the decoder and picture-codec probes behind the `Codecs` submenu are asked of the machine once per process rather than on every menu opening, so opening the menu no longer re-runs the MFT and WIC enumerations; a codec installed while the app is running shows up at the next restart, while a newly installed FFmpeg is still picked up at the next menu opening.
- **`Volume → Video → Subtitles (Expensive)`** — the subtitles row moved from between the halves to the top of the `Video` half, above `Normalize`, and is renamed for the subtitle copy a hover pays for. Labels and positions only — every command id and every `config.ini` key is unchanged.
- **`Scaling` submenus open with a separator** — the greyed `By Screen` row every `Scaling` submenu opens with now has a separator above it, as well as the one below it, so it stands between separators the way the bitmap submenus' `By Own Size` row does.
- **Tray menu regrouped and reworded** — `Pin Mode → Update Preview → Follow Selection` (was `Enabled`), `Pause in Bubble` (was `Pause Preview`), `Navigation Files → All Files` / `Same Category` (was `Nav File Types → All` / `Category`), singular `Preview Types` names in three separated groups (what is looked at and heard, what is read, what is drawn), `Hover Delay` (was `Delay`), `Avoid → Nothing` / `Filename` / `Filename Column` / `Details` (the `Avoid` prefixes dropped), `Scaling` and `Background` submenu names drop their `Scaling`/`Background` suffixes with `Animated` (was `Animated Image`) listed above `Audio` and the seven display-share submenus opening with a greyed `By Screen` row, `Volume → Remember Level` (was `Remember`), `Performance → Explorer Poll` (was `Tick`) with a flattened `Hardware Acceleration (Video)` row (was a submenu holding one `Video` row), `Engine → Away Timer` (was `AFK Timer`) with `Video Engine` and `Office Engine` in place of `Select Engine → Video` / `Select Engine → Office`, and `Update Available (vX.Y.Z)` (was `Update is available! (vX.Y.Z)`) above a new `System (vX.Y.Z)` submenu holding `Check for Updates`, `Run at Startup`, `Edit Config.ini` and the two resets (was the version on `Config.ini (vX.Y.Z)` with the resets inside it and `Run at Startup` at the top level). Labels only — every command id and every `config.ini` key is unchanged.

### Fixed

- **An mpv film opens at the preview box on a display drawn at another scale** — the window mpv put up was twice the box on a display at 200% (twice as wide and twice as tall: 200% of the screen for a fit) and stayed there until the preview tick put it right a second later, which is the huge window that snapped small on a second display and never happened on the primary. mpv creates its window on the primary display and Windows rescales it to the display it is moved to, keeping its _logical_ size, and mpv takes that rectangle as it stands, so the box is now named to mpv on the primary display's scale and Windows' own scaling lands the window on the box (measured on mpv 0.41.0: the box `2864x1611` came up as `5728x3222`, and asked for as `1432x806` it comes up as the box). FFmpeg's player and the media engine were never affected.
- **`Scaling → Video → Fit to Screen` fills the display** — a video's fit was answered as the file's own size, so a film smaller than the screen was watched at the size it was shot at however large the screen was, while a pinned window and a maximize over the same screen enlarged it; a hovered film's fit is the room now, up as well as down, for every engine. The shares below the fit are unchanged: `By Own Size` percentages and `By Screen` shares are shares of the film's own size.
- **mpv no longer plays a film on the primary display whatever box it was asked for** — a preview box on a monitor left of or above the primary one has a negative coordinate, and the launch dropped the position for such a box, which is what made mpv centre the film on the primary display instead; the geometry names the box whenever it names a size, and `+-2160` is the negative coordinate mpv reads it as (measured against mpv 0.41.0 with a second display above the primary: the size alone opens at the centre of the primary, the position opens on the second display). FFmpeg's player and the media engine were never affected.
- **`Background → Image` `White` and `Checkerboard`** — the two rows carried command ids the `Pin Mode → Navigation Files` rows had also taken, so a click on either backdrop was answered as a click on the navigation rows instead of setting the backdrop; the navigation rows now sit in the free ids above the pin's own rows.
- **Pinned sound has no title bar** — The window is only the card: name at top, controls on its own row, no caption band or gap; Space, arrows and Escape still work from the pin's own window.
- **Maximized pin no longer maximizes text, archive listing or page** — These are already measured against display room, so maximize leaves them laid out as they are, deliberately unlike shaped files.
- **HTML page can be pointed at and typed into** — The page rectangle holds the hand, drags starting there survive leaving it, clicking gives the page keyboard, and pictures/videos still dismiss on hover; page still cannot have sound, side files, fullscreen, right-click menu, tools or find bar.
- **Dragging a maximized pin gives up maximize** — Any drag that actually moves the box ends maximize, the caption reverts to a maximize glyph, and a zero-move press leaves it standing.
- **Pin key uses low-level keyboard hook** — Pinning now uses `WH_KEYBOARD_LL` to catch press/release rather than sample state; disabling Enable Pin unbinds it; this is the second low-level hook, and `PRIVACY.md` says keystrokes are never recorded, stored or sent.
- **Version bumped** — `0.4.0` in `Cargo.toml` and `Cargo.lock`.
- **`Text Preview → Full Mode` removed** — `text_preview_full_mode` is gone because pinned text now always comes up in full mode for scroll/select/copy.
- **Paused pinned video play triangle removed** — A paused pin now shows the last frame with nothing over it.
- **New config keys** — `pin_enabled`, `pin_key`, `pin_update_enabled`, `pin_update_on_hover`, `pin_pause_audio`, `pin_pause_video` and `trigger_key_affect_pin_mode` are new; old files keep old behavior.
- **`video_engine_probe` diagnostic** — `RHP_VIDEO_PROBE` now plays the file as well as probing it and can report a seek.
- **Docs updated** — `README.md`, `ARCHITECTURE.md` and `PRIVACY.md` describe pinning, Pin Mode submenus, the two video lists and the media engine's role.
- **Pinned window no longer freezes or leaves pointer stuck** — Slow reads, re-decodes, folder walks and Shell queries run on their own threads; stuck presses end quickly, stale walks are dropped, lost pointer captures are released, and a pin whose thread stops is taken down as a last resort.
- **Pinned window no longer closes on unplayable video/sound** — A file nothing could draw is stepped over; if nothing is left, the window stays on the failed file and shows a large cross on a plain panel while the caption still names it, unlike a no-preview file.
- **Step over unshowable files** — Previous/Next and arrows keep walking until they find a showable file, bounded by the folder, instead of stopping dead; a file you picked in Explorer is still not stepped over.
- **Pinned window can walk onto another video** — A second media-engine video is held for the first frame, so the old picture stays until the engine draws.
- **First click after double-click folder open works** — A gesture is now two presses inside Explorer's double-click time, so the click on a file in a newly opened folder updates the pin.
- **First keyboard selection after folder change works** — The baseline is re-established when the shell cannot answer for the place, so the first arrow-key pick updates the pin instead of being lost.
- **First click in Explorer listing updates pin** — Clicks are read through this app's own windows and Explorer's, falling back to the focused item in the click's own place, so a pin standing over the listing no longer eats the first click.
- **Explorer View/Sort popups no longer change pin** — A press is a pick only if it landed on Explorer's or this app's own window and that window is still there; presses taken by another window are dropped, not retried.
- **Arrow keys only walk when keyboard is in pin** — A pin must be clicked before its keys answer, and Explorer no longer moves its own selection while the pin is on screen; Update Preview no longer follows keyboard while the pin holds it.
- **Clicking pin takes keyboard; left-click bubble restores** — Taking keyboard commits any inline rename in Explorer behind it; the pin stays out of Alt+Tab; only right-click closes the bubble.
- **Pin key never hides a pinned preview** — It does nothing to a pin wherever the keyboard is, still restores a minimized pin with Explorer in front, and Alt+F4 cannot destroy a pin.
- **Pin key works over browser-engine files; HTML stops when closed** — The engine is asked as well as app media, so pinning works over HTML/SVG/font specimens, and the engine is told to stop when its window is off screen to stop animated pages burning GPU.
- **Pinned window keeps Explorer answered as in use** — A reachable Explorer with an open pin is treated as active whichever has keyboard, so tick cadence and idle timer stay correct.
- **Pinned sound no longer closes after every pass** — A sound player not running is treated as the moment between passes, not a dead window; video/document still come down if their player/browser is gone.
- **Pinning video or sound no longer freezes app** — Fixed the freeze when pinning media.
- **Half-written subtitle copies are repaired** — Cache reads only byte-holding `sub<i>.<ext>` files from a folder with the pass mark; failed zero-byte folders are ignored, deleted and recopied next time.
- **Film with uncopyable subtitles still previews** — Failed subtitle copies no longer name the film's own embedded track or use PGS `.sup`; only small filter-drawable files are named, failed passes are removed, and the film plays without subtitles.
- **Only one film's subtitles read at a time** — One extraction slot, requests drop the previous, copies stop when hover ends/pin closes/pin swaps, request moved from probe to launch, and a pinned film restarts its player with subtitles when ready.
- **Pinned video seek bar works again** — Seek works at any playback point, far-left restarts, paused seeks follow instead of springing back, and the thumb lands under the press wherever on the bar.
- **Pinned video no longer flashes sheared picture or blank backdrop** — Resize release no longer shears, and media-engine hover no longer flashes the previous preview or blank backdrop at start.
- **Dragging pinned video faster and FFmpeg holds last frame** — Moving no longer repaints everything, resizing no longer resamples per pixel, FFmpeg pins hold the last played frame while dragged, and playing film continues across FFmpeg reload.
- **Pinned FFmpeg video no longer shows player chrome** — The app's caption/bar are drawn over the player band, the player window is held below and never takes keyboard, so all pinned videos look and behave the same.
- **Preview loop routes video like loader** — Every video no longer uses FFmpeg's own window on FFmpeg machines, so pinned videos can resize, maximize and seek.
- **Media-engine play check fixed** — Ordinary `.mp4`, `.mkv`, `.webm`, `.avi` now get the right answer, and a file accepted but not drawable falls back to FFmpeg instead of previewing as an empty box.
- **Pinned sound card cut off fixed** — The pin box is measured with controls on, so the button row and bar are on the card and the bar click works.
- **Previous button drawn correctly** — It is now the exact mirror of Next and the same size, instead of a wrong-facing triangle.
- **0% audio plays silently and stays seekable** — A zero level still uses a running player as silence instead of no player, so the card keeps its clock and seek; truly unplayable sound still has no clock.
- **Pinned sound stops when pin shows a film** — A pin swap now ends the standing sound player while still holding the media-engine video frame.
- **Pinned sound no longer killed by leftover-player sweep** — The once-a-second sweep leaves a pin's own player alone, so pinned sound can be sought and walked.
- **Pinned media scales with resize** — Media now scales as edges are dragged; all edges/corners resize, smaller as well as larger; pointer shape matches the edge.
- **Top-pinned caption no longer drawn off screen** — Caption and buttons stay visible when pinned at screen top.
- **Pinned window restores centered** — Coming out of the bubble centers where it is; maximized restore centers on the screen it is on.
- **Bubble placement fixed** — Bubble lands on the minimize button, repeated collapses do not wander, old position is forgotten, dragging is smooth and stays under the grab point.
- **Pinned swap no longer shrinks** — New file fits the window's longest side, so portrait-to-widescreen does not step down sizes, and the window stays where the hand put it.
- **Text/archive/HTML laid out for themselves** — These now use their kind's Scaling and are centered in the existing window box instead of inheriting the previous file's shape; sound cards already worked this way.
- **Maximized pin honours Scaling on walk** — A maximized pin now lays out the next file at its kind's scale rather than always fit-to-screen; text/listing/sound cards are still measured against display room.
- **HTML page uses Document Scaling in pinned window** — It is no longer fitted into whatever box the pin was standing in.
- **Text preview measured before pinned load** — A waiting text measure shows the pin spinner instead of a placeholder square.
- **Maximized window no longer shrinks or stretches on walk/restore** — Each file is fitted to the display afresh, and restore measures the file actually on screen at the chosen size.
- **Maximized pin stays maximized across a sound card** — The card itself is not maximized, but the window's maximize state carries across so files after the sound are fitted to the room and restore returns the pre-maximize box.
- **Maximized pin draws every walked file as large as display** — The walk uses the same fit as maximize, so small files are enlarged while the restore glyph is showing.
- **Sound card drawn own size centered** — A sound card no longer fills the previous file's box; showing a card while maximized gives up the maximize.
- **Pinned SVG/font specimen draggable again** — Press is read from the Explorer hook count and drag end from the same level reading, with movement-threshold drag start and no browser image drag stealing the pointer.
- **Dragging pinned animated SVG no longer wedges app** — Browser moves now use a single `SetWindowPos` instead of re-putting the document, bounds only reset on true resize, and boxes are coalesced.
- **Caption buttons redrawn correctly** — Previous/Next are same size, centered and point opposite ways; Open With is a proper open-corner box with arrow, not an upload glyph.
- **Still AVIF with sequence brand recognized; single-image HEIC safe** — The probe reads all ISO brands, so `avif`+`avis` is recognized as still and drawn as first frame, `mif1` HEIC is read as still, and JXL works as naked codestream or container.
- **Run at Startup points at running copy** — Every start rewrites the entry if it names a different copy, compares paths honestly for case/`\\?\`/short names/junctions, leaves arguments and missing entries alone, and never touches `config.ini`.
- **Normalize measures loudness not peak** — It now uses FFmpeg `ebur128` integrated loudness to `-14 LUFS` with true-peak limiting at `-1 dBTP`, so two files of the same loudness are heard the same; already-target files still take the filter, and Video Normalize uses the same measurement.
- **Open With opens on the pin's display** — The default program is launched with the pin's own window as parent and its monitor as the hint, and the `Open With` list is carried onto the pin's box once it is up, so a pin on a second display hands the file to a program on that display rather than on the primary one; a program that puts its window back where it was last closed still reopens there, and a list the user has already moved is left where they put it.

## [0.3.6] - 2026-09-27

### Added

- **`Audio` previews**: hovering a sound file now shows a card of what it holds — its name, format, sample rate, channels and bitrate — with the sound itself played behind it and a clock and bar under the title. The card follows **Theme** and **Text Size** like the rest of the painted previews, and nothing of the player is on screen.
- Sounds are played by **the media engine Windows has** where its decoders reach the format, and by **FFmpeg's `ffplay`** where they do not. A machine with neither still previews the card.
- **Which engine plays a file is asked of the machine rather than assumed**, and the answer is held per file, so a second hover costs no check. A container that really holds a sound and no picture — an `.mp4` that is really a song — is now answered as the sound it is.
- **`Volume → Video`** and **`Volume → Audio`**: the one volume setting becomes two. Both offer the same levels, and both are marked with their own default: a video starts at `0%` (silent, as before) and a sound at `10%`. A sound at `0%` still shows its card, with the clock still and the bar empty.
- **`Audio`** joins **Preview Types**, and **`Codecs`** gains an **Audio** group. A row that is missing and has a page asks before opening it, as the video and image rows do.
- **`[audio] extensions`** in `config.ini` is the list of what is previewed as a sound, written on first run and read back after.
- Sounds are recognized by their own bytes as well as by their names, so a renamed sound is still previewed as the sound it is.
- **A sound's name scrolls across its card when it has no room for it**, rather than being cut short with an ellipsis.
- `TODO.md` gains **`Unsupported Audio Formats`**: MIDI, the tracker modules, the protected files, the playlists and `.cda` — each with what it would take.
- **`Volume → Audio Seek`**: where in a file a hovered sound starts playing — **Remember** (`default`), **From the Start**, **From the Middle** or **Random**. It is read when a player is started, so a click reaches the next hover rather than moving the sound on screen; a video always plays from its beginning.
- **Remember**ed positions are kept in a small file under `%TEMP%\rust-hover-preview\audio`, so a file hovered again after a restart is picked up where it was left. Nothing is remembered while the tray is on any of the other three answers.
- A sound's own length is now read on the machine's side as well, so a card on a machine without FFmpeg has a clock from its first frame.
- **`Timing → Prioritize Keyboard`**: with it on, a pointer parked on a file no longer previews of its own while the keyboard is driving Explorer, until the pointer moves, the wheel turns, or a folder change hands the screen over. On by default.
- **`Volume → Video → Normalize`** and **`Volume → Audio → Normalize`**: a file's loudest sample is measured and brought to full scale before it plays, so a folder is heard at one level rather than at each file's own. The sound's row is on by default and the video's is off, and both are greyed out where FFmpeg is not installed.

### Fixed

- A sound no longer goes on playing after the pointer leaves its file.
- A sound card at volume `0%` no longer draws a clock that runs.
- **Sounds played by Windows' own media engine now play at all** — every one of them was silent, and a video it played on a machine without FFmpeg was refused the same way.
- **A sound started part-way through a file now goes round to the beginning** on its next pass, for every format either engine plays.
- A file's name typed in Explorer now previews it, as an arrow key does.
- A preview no longer outlives the folder it belongs to.
- A key pressed onto a file with no preview of its own no longer takes the pointer's preview down and puts it back.
- A sound no longer plays on when the keyboard takes the screen from a mouse hover.
- A preview no longer sticks when Show Desktop is pressed (Win+D).

### Changed

- The `Volume` lists now run loudest first: `100%` at the top, `0%` at the bottom.
- `README.md`, `ARCHITECTURE.md` and `PRIVACY.md` describe the sound kind and what typing a name previews.

## [0.3.5] - 2026-09-26

### Added

- **`Cache → Image (Disk)`**: a budget for developed pictures, each kept as a file under `%TEMP%\rust-hover-preview\image` (`image_disk_cache_mb`, `512` by default), so a camera raw hovered again — or again after a restart — is a read rather than another conversion. `0` keeps nothing between hovers.
- **`Reset to Recommended Settings`** and **`Reset Extension Lists`**: two rows inside the tray's `Config.ini` item, each asking first and each offered only while there is something to put back. The first returns every setting to what this build recommends and leaves the extension lists alone; the second returns the lists and leaves every other setting alone.
- The installer asks the same two questions on a page of its own, with both boxes clear and neither one shown to a silent install — so an update taken with `Auto` changes nothing. What a box asks for is applied the next time the app starts.

### Fixed

- **A hover no longer stalls on the files it is worst at** — a PDF, an archive, a comic, an SVG, a metafile or a font. Those measurements now run on a thread of their own, and the answer is held for the file, so a second hover waits for nothing.
- Repainting a video or an animation at the size of a display no longer costs a pass over every one of its pixels.
- A document's page is no longer stamped on the volume, and the page cache is no longer walked on every hover.
- A hover asks the volume about a file once instead of five or six times.
- The folder behind a view is now read from the view the pointer is in, rather than from every open window and tab.
- The keyboard is polled in one pass instead of two, and the pointer is read once per tick.
- The tray wakes for its own messages rather than a hundred times a second.
- **A hover on a video can no longer end in a spinner that never goes away** — measuring a video is now given a ten-second deadline and killed when it outruns that.
- The file that answers for a run's engines is written when something starts, not when something ends.
- A text preview with long wrapped lines no longer covers the filename it was moved clear of.
- **A folder that was just entered no longer stops previewing until something else happens.**
- A read that came apart no longer leaves its file waiting behind a spinner that never goes away.
- **The launch no longer waits for the housekeeping**, and a hover works from the first moment after it.

### Changed

- Version bumped to `0.3.5` in `Cargo.toml` and `Cargo.lock`.
- `image_cache_mb` starts at `64` rather than `32` and `document_cache_mb` at `256` rather than `128`, so a picture shown at the size of a large display is held at all and one converted drawing no longer fills the folder on its own. An installation that already has a `config.ini` keeps the value it wrote.
- A workbook's fallback page is written as a PNG rather than a BMP: the same picture, a few times smaller.
- The render engine is asked for as soon as the pointer settles on a document it draws, so the first hover of a session overlaps the launch with its own wait.

## [0.3.4] - 2026-09-25

### Added

- **`Calibre` previews** for the ebooks nothing here opens: the Kindle and Mobipocket families, `epub`, `fb2`, `djvu`, `lrf`, `lit`, and the `pml`/`snb`/`tcr` of the dedicated readers. An installed Calibre converts the book and the app draws the first page of the PDF it wrote, exactly as it draws a PDF. Nothing is bundled, the Calibre window is never opened, and a second hover starts no conversion at all.
- **`Calibre`** appears in **`Codecs → Engines`** to show if it is installed, and the conversion runs without a console window.
- `[calibre] extensions` in `config.ini` controls which formats are asked about; an existing installation is given the section and the built-in list on its next run, and a name the engine cannot read is remembered so it costs one conversion and never another.
- Books are recognized by their own bytes as well as by their names, so a renamed one still previews.
- **`Comic` previews**: hovering a `.cbz`, `.cbr` or `.cbc` now shows the comic's **first page** instead of a page of contents. Only that one plate is read out of the container, so a hundred-megabyte comic costs a page rather than an unpacking, and nothing needs to be installed. Plates are ordered by name counting the digits (`2.jpg` before `10.jpg`), and a two-page spread is shown whole.
- **A new `[ebook] extensions` section** in `config.ini`: `pdf`, `pdfa`, `epub` and the three comic containers — one list answering one question, what is a book.
- Comics are previewed at the **book** kind's scale and backdrop, under the same **`Ebook`** switch a PDF answers to.

### Changed

- Version bumped to `0.3.4` in `Cargo.toml` and `Cargo.lock`.
- **`cbz` moved out of `[archive]`** and is now previewed like a comic, and `lit` moved out of `[peazip]` and into `[calibre]` — one name, one answer. An existing `config.ini` is brought up to that on the next run. `chm` stays with the archiver, because drawing a help file takes two to three seconds and a hover should not pay for it.
- There is **no `Calibre TTL`**: the engine is a converter that exits once it has written its PDF, so there is no instance to hold open between books.
- A converted book's page is kept in the same page cache every other engine's page is kept in, named for the book, its version and the engine that drew it.
- `TODO.md` gains `Unsupported Calibre File Format` and `Unsupported Comic Formats`, with what each would take.
- **`Confirm File Type` is gone, and checking a file's own bytes against its name is not optional any more** — every hover asks the bytes what a file is before its name is asked. An installation that had turned it off starts confirming every file; one that had it on sees no change.
- **A still picture and one that moves are told apart by the file's own bytes rather than by its name**, so a renamed file or a `.docx` holding an animated GIF is shown as what it is.
- The head of a file is read once and shared, so the kind of a file, the reader chosen for it and the box it is placed at all come from one read.

### Fixed

- **A preview no longer stays on screen when the pointer is swept over it at speed.**
- **A mouse hover is placed for the hand that actually asked for it**, rather than for a point sampled at the top of the tick.
- **A preview no longer arrives under the pointer** and is immediately dismissed by it.
- **The waiting spinner is kept off the pointer**, so a hand waiting on a file can click and probe through it.
- **A book whose first page says nothing is previewed from the page behind it** — a book is no longer shown as a rectangle of one flat colour.
- A `.pdb` that is a **Mobipocket book** is no longer handed to the render engine, which cannot read one. A `.pdb` that is the other thing the name means is answered exactly as it was.

## [0.3.3] - 2026-09-24

### Added

- **`Engine → AFK Timer`**: an engine that is not marked `Persistent` is let go once no Explorer window has been reachable for the time you pick — 1 hour down to 15 seconds, 1 minute by default.
- A **`Persistent`** toggle at the top of each **`… TTL`** submenu: on, the engine is kept for its TTL whatever you are doing; off, which is how they all start, the AFK timer bounds it.
- New `config.ini` keys: `afk_timer_seconds`, `office_engine_persistent`, `libreoffice_persistent`, `webview_persistent`.
- **`PeaZip` previews** for the archives nothing here reads — `cab`, `iso`, `udf`, `wim`, `msi`, `deb`, `rpm`, `arj`, `lzh`, `hfs`, `vhd`, `dmg` and the rest of the `[peazip]` list. An installed PeaZip lists them and the app shows the same page of contents a `.zip` is shown as; nothing is bundled and a second hover starts nothing.
- A **`Peazip`** switch in the tray **`Preview Types`** submenu, below **`Magick`**; `[peazip] extensions` in `config.ini` controls which formats are asked about, and a name the engine cannot list is remembered so it costs one launch and never another.
- **`PeaZip`** appears in **`Codecs → Engines`** to show if it is installed.
- Archives are recognized by content as well as by name, so a renamed one still previews.
- **PeaZip previews now drive the rest of the tools PeaZip ships**, each for the format only it reads, so `zst` reports how large the stream was before it was compressed where the 7-Zip console leaves that blank.
- `br`, `bcm` and `lpaq8` — single-stream compressors whose tools print nothing about what is inside — preview as the one member an extraction would write, with nothing started at all.

### Changed

- Version bumped to `0.3.3` in `Cargo.toml` and `Cargo.lock`.
- The update installer is downloaded only after you click the update row and confirm, not as soon as a newer release is found; a check now costs one small request.
- The update check now runs at every startup as well as when the tray menu is opened.
- The update prompt now asks with three answers: **`Auto`** installs the update, **`Manual`** opens the release page in your browser, and **`Cancel`** does nothing.
- **The `Cache` submenu has two entries** where it had five: **`Image (RAM)`** and **`Document (Disk)`**. **Text** and **Ebook** previews are no longer cached at all — they are the cheapest things here to make again and the dearest to hold.
- **The pages both document engines draw are one cache, on disk.** `document_cache_mb` replaces `office_cache_mb` and `libre_cache_mb`, and a `config.ini` holding either older key is read once for the larger of the two and written without them. A page outlives the run and the engine that drew it, and is given up by when it was last _read_, not when it was converted.
- The LibreOffice engine's own profile and stub document moved out of the folder that is deleted at startup to `%LOCALAPPDATA%\rust-hover-preview\libreoffice`.

### Fixed

- A restart no longer hides an available update until the hour is up.
- The update row appears whether or not the installer could be fetched, and a download that fails says so.
- An installation made from a pre-release is offered the stable release its version names.
- A preview of an archive PeaZip listed is no longer drawn stretched to the display instead of at the size the layout planned.
- Hovering a file whose preview an engine makes no longer leaves the spinner up for good when the file is left and taken up again while that engine is still working.
- The `Cache` budget is evicted by when a page was last read rather than when it was converted, which is what "the oldest first" was always meant to be.
- A document an engine would not draw is no longer refused for good: the mark ages out after two minutes.
- The tray's `Cache` submenu no longer says everything it sizes is held in memory, which stopped being true when converted pages landed on disk.

## [0.3.2] - 2026-09-24

### Added

- **`ImageMagick` previews** for camera raws (`nef`, `cr2`, `cr3`, `arw`, `dng`, `raf`, etc.) and niche images (`xcf`, `sgi`, `jp2`, `dpx`, `fits`, `dcm`, etc.). Uses your installed copy or a portable copy beside `config.ini`; nothing is bundled.
- A **`Magick`** switch in the tray **`Preview Types`** submenu, below **`Libre`**; `[magick] extensions` in `config.ini` controls which formats are asked about and remembers unsupported names.
- **`ImageMagick`** appears in **`Codecs → Engines`** to show if it is installed.
- Raw files are recognized by content and name, so renamed raws still preview. Scaling, background, and rotation work; conversions leave no files; hover frames use `image_cache_mb`; no `ImageMagick TTL`; no console window.
- More formats/spellings work: `pict`/`pct`, `sun`/`ras`, `pcds`/`pcd`, `dxt1`/`dxt5`/`dds`, raw sample dumps (`rgb`, `rgba`, `bgr`, `gray`, `cmyk`, etc.), `[vector]` (`epsf`, `epi`, `ept`, `ept2`, `ept3`), `[image]` (`avci`), and PDF gate (`pdfa`/`epdf`). Exclusions are explained in the module and `TODO.md`.
- **`Performance → Tick`** / `tick_ms` now defaults to **15 ms** (up to **78 ms**), changed from **30 ms**, so Explorer changes are noticed sooner. Larger values are lighter on CPU.

### Changed

- Version bumped to `0.3.2` in `Cargo.toml` and `Cargo.lock`.

### Fixed

- `[libre]` in `config.ini` is now read, and **`Preview Types → Libre`** works correctly. New built-in format lists also reach existing installations.
- Previews no longer blink, vanish, reappear, stay after the pointer leaves, or cover the pointer. This works at any `Timing → Delay`, including `0 ms`.
- Fewer false “pointer left” events; empty Explorer reads and different place names no longer cause blinking. Document/specimen previews now swap cleanly.
- Stuck spinners are cleared. Waits for documents, specimens, browsers, and the engine are bounded, so a stopped browser or preview loop cannot block or hold the app open.
- A document or specimen closes when the pointer touches it, even inside child windows. Held previews are released when their window is hidden, so old holds cannot block closing.
- A preview now closes when the pointer moves to an item with no preview, such as an application, folder, or unknown name. A failed read at the same item keeps the preview and asks again.
- A preview no longer stays on screen when the pointer leaves a **clipped item** — the last row of a scrolled `Extra large icons` or `Large icons` view — for the toolbar above it or past the bottom edge of the window.
- **Camera raws no longer preview at a fraction of their size.** **`ImageMagick`** now gets the display’s available room, so raws fill the preview like normal pictures.
- **`Avoid Nothing`** now places keyboard previews like **`Avoid Filename`**, not like **`Avoid Details`**; mouse previews are unchanged.
- The engine path is no longer polled; newer requests wake it immediately, and replaced navigations are dropped. An unresponsive Explorer no longer keeps the app open.

## [0.3.1] - 2026-09-24

### Added

- Third-party attribution. [`THIRD-PARTY.md`](THIRD-PARTY.md) lists every crate the app links, grouped by licence, with each one's copyright holders and a link to the text that applies; [`LICENSES/`](LICENSES) holds those texts. Both are generated from the dependency tree by `cargo tribute` and refreshed by `generate-attribution.ps1`. Nothing about the app itself changes.
- `tribute.toml`, which is what that generator reads: the licences this project accepts, and the entries for the two dependencies whose own declarations do not describe what they ship — `onig_sys`, which declares MIT for the Oniguruma sources it vendors and compiles in, and `unrar_sys`, which declares MIT for the UnRAR sources README already carries the terms of.

### Changed

- The README's License section points at `THIRD-PARTY.md` instead of carrying the UnRAR terms alone.
- Bump version to 0.3.1 in `Cargo.toml` and `Cargo.lock`.

### Fixed

- A preview no longer blinks on hover — closing and coming straight back. A frame that landed just after the pointer left is dropped instead of putting the preview up again.

## [0.3.0] - 2026-09-23

### Added

- Opening the tray menu can check for updates at most once an hour. If a newer version exists, the installer downloads and a row appears above Run at Startup; clicking it asks whether to install.
- `Timing → Settling Delay`: how long the pointer must be still before a preview may open for anything, 0 ms down to 1000 ms, and 0 ms by default. Written to `config.ini` as `settling_delay_ms`.
- `Engine → Select Engine → Office`: which engine an Office document's page is asked of. **Microsoft Office** is the default and asks the application that owns the format; **LibreOffice** asks the render engine for every Office document. The LibreOffice row is greyed out where no LibreOffice is installed.
- `Engine → LibreOffice TTL`: how long the LibreOffice engine is kept after the last document it converted — 10 minutes by default. The next document is handed to an engine that is already up rather than paying for another start: measured on one document, 1.2 s against 0.2 s. `0 seconds` keeps no engine at all.

### Changed

- `Performance → Office Engine TTL` is now `Microsoft Office TTL`, and `SVG Engine TTL` is now `WebView2 TTL`: the same settings under the names of the engines they are about.
- `Select Engine` and the three engine TTLs sit in a new `Engine` section below `Performance`, and `config.ini` is grouped the same way. No key changes and no value moves.
- New Libre preview type for documents LibreOffice can read but this app cannot, such as CorelDRAW `cdr` and older office formats. Previews stay sharp when resized, and use new scaling and a 32 MB cache.
- CorelDRAW `cdr` previews no longer use the small embedded image, and without LibreOffice installed they show no preview.
- Office documents use LibreOffice when Microsoft Office is not installed, under the same Office type.
- LibreOffice conversions run in the background: hovering no longer freezes the preview, tray, or pointer.
- A stuck LibreOffice conversion is ended instead of blocking everything; one bad file no longer breaks later previews.
- The `[libre]` list lost 25 file types LibreOffice does not support; supported names can be added back by hand. `.swf` is now video-only.
- Previews follow a file's content rather than its extension, and formats the signature table does not carry are now recognized by their own bytes — so a renamed file is previewed as what it is whatever it is called.
- File types whose bytes carry no signature are routed by extension instead, and `.pdb` is told apart: a Palm OS ebook is drawn by LibreOffice, a compiler's program database is left alone.
- `Confirm File Type` is on by default; an installation that already exists keeps the value its `config.ini` holds.
- Building from source now needs Rust 1.98.1 or newer.
- Source files are organized into folders by role. No behavior change.
- **A new file under the cursor now gets its preview while the mouse is still moving**, instead of waiting for the pointer to stop first. `Timing → Settling Delay` asks for the old behavior, at any length.
- `Timing → Delay` and `Timing → Rehover Delay` offer more steps — 0 to 1000 ms in 15 steps — in place of Instant, Fast, Medium, Relaxed and Slow. A `config.ini` holding the removed 750 ms step keeps the value.

### Fixed

- A preview of an Office document no longer shows a smaller version of itself first on a machine that also has LibreOffice installed.
- Flash animations (`.swf`) no longer hang previews; they are in the video list only now.
- File types are checked in the same order everywhere, so videos are no longer mistaken for documents.
- A file renamed to another type's extension is now drawn by the whole of the type its content belongs to, size rules included.
- A file whose content is not a document no longer starts Office, and a video whose name is not in the video list is played rather than left on its first frame.
- **Files preview on one monitor while a maximized or fullscreen window is in front on another.**
- A video player left behind by a crash, a forced close, or a Task Manager kill is ended on the next run.

## [0.2.14] - 2026-09-23

### Changed

- New defaults, for new installations: previews are placed at their best position, appear instantly, and wait 200 ms before the same file previews again. Transparency is shown over a checkerboard rather than black, and `DDS Background` offers only Black and White, starting at white. An installation that already exists keeps the values its `config.ini` holds, so if you see black where you expected a checkerboard, that is your file and not a bug.
- `config.ini` is grouped under the same headings as the tray menu, so a setting is easy to find, and the tray marks the item each setting starts at with `(Default)`.
- `config.ini` is checked and tidied every time the app reads it: a missing setting comes back, a value the app cannot read is replaced with the value it is actually using, and any line that is not one the app writes is removed. A list you edited yourself is left exactly as it is.
- Settings that older versions stored under a different name are no longer carried over — `svg_scale`, `svg_background`, `svg_preview_enabled`, `off_trigger_key`, `avoid_filename`, `transparent_background` — so their lines are removed and the settings go back to their defaults.
- The installer no longer writes into `config.ini` and no longer adds the startup entry: the app does both on its first run.
- Bump version to 0.2.14 in `Cargo.toml` and `Cargo.lock`.

### Fixed

- A CorelDRAW document shows its drawing instead of a blank white page.
- Editing `config.ini` by hand now takes effect as soon as you save it, and a value the app cannot read is written back as the value in use.

## [0.2.13] - 2026-09-22

### Added

- Preview for design documents: Photoshop `psd` and `psb`, Krita `kra`, OpenRaster `ora`, and the project containers other drawing tools save (`sketch`, `fig`, `xd`). A layered document is shown from the finished picture its format keeps inside it, so it arrives as it was saved.
- Preview for Illustrator `ai` files, drawn as a PDF the same way a PDF is.
- `Design` under the tray's **Preview Types**, with `design_preview_enabled` and a `[design]` extension list in `config.ini`.
- `Design Scaling` under the tray's **Scaling** menu: how much of the screen a design preview covers — Fit to Screen (default), or 75%, 50%, 25%, 10%.
- `Design Background` under the tray's **Background** menu: what a design preview is drawn over, black by default.
- Vector previews: Windows metafiles (`wmf`, `emf`) and Illustrator files saved as encapsulated PostScript (`eps`, `epsi`), drawn by Windows at the preview's size so they stay sharp. An `.eps` shows the picture its writer saved inside it; one without such a picture shows nothing.
- `Vector` under **Preview Types**, with `Vector Scaling` and `Vector Background` in the tray, and `vector_preview_enabled`, `vector_scale`, `vector_background` and a `[vector]` extension list in `config.ini`.
- `ai` files that are not PDFs show the preview saved inside them, under the **Design** kind.

### Changed

- `Vector Scaling` now starts at Fit to Screen rather than half the display.
- `svg` and `svgz` moved from the `[image]` list to the `[vector]` list, where the other drawings are; existing `config.ini` files are updated on the next run.
- Bump version to 0.2.13 in `Cargo.toml` and `Cargo.lock`.

### Fixed

- A name in the text list _and_ in a drawing or document list is previewed as that kind again, not as text.
- SVG previews are back: a document is drawn by the engine again.
- A Photoshop document smaller than the screen shows a preview again, instead of being refused whenever the preview was enlarged past the document's own size.
- EPS files whose preview is a palette picture now preview.

## [0.2.12] - 2026-09-22

### Changed

- The scaling options now live in a `Scaling` menu of their own in the tray, right below `Placement`.
- `Font Background` now defaults to white; `font_background` in `config.ini` still sets it.
- Tray labels renamed for consistency: `Image Scaling`, `Video Scaling`, `Avoid Nothing`, and `Videos` in `Codecs`.
- Preview hover checks now put far less load on Windows Explorer, so the file list stays responsive while previews are running.

### Fixed

- Keyboard previews in `Details` and `Content` views now follow `Avoid Filename` and `Avoid Filename Column` instead of behaving like `Avoid Details`.
- A failed startup of the Explorer lookup could leave hover previews off for the rest of the run; it is now retried until it works.
- The internal timeout that stops a stalled Explorer from blocking the app is now verified instead of assumed.

## [0.2.11] - 2026-09-21

### Added

- Video previews without FFmpeg: where `ffplay` is not installed, videos are decoded by the media engine Windows already has, played in the same preview window as everything else, with sound and looping. **FFmpeg is now optional rather than required.**
- `Codecs` in the tray menu: what this machine has of every engine and codec a preview can lean on, with a check or a cross per row and the missing ones greyed. The rows are for reading only — nothing in the menu does anything, and there is no setting behind it.
- Sample lines for Arabic, Hebrew, Thai and Devanagari, so a font of one of those scripts is drawn as its own script rather than by the first characters its map happens to hold.
- `Font Face` under the tray's **Placement** menu, with `ttc_face` in `config.ini`: which face of a `.ttc` collection a specimen is drawn from. The specimen's heading says which face came out — `(2 of 4)` — so what was asked for and what was drawn cannot be taken for each other.
- DDS texture previews now support almost all DDS formats, including compressed, uncompressed, cubemaps, texture arrays and mip chains; only the first face and first level are shown.
- Signed DDS textures now display correctly: zero is in the middle, and missing color channels show as neutral gray.
- Signed HDR DDS textures now get a preview and use the same HDR tone mapping as other light-based images.
- New `DDS Background`, `hdr_tone_map` and `hdr_exposure` settings for how DDS textures and HDR images are shown, and a new `spinner_delay_ms` for how long to wait before showing the loading spinner.
- New `Videos Scaling` under the tray's **Placement** menu, with `video_scale` in `config.ini`: how large a video is shown, 100% by default.
- New `Animated Scaling` beside it, with `animated_scale` in `config.ini`: how large an animated GIF, WebP or PNG is shown. A check of the file itself tells an animation apart from a still, and a still follows `Images Scaling` like any other picture.

### Changed

- `README.md` describes what FFmpeg adds rather than requiring it, and lists the free Microsoft Store codec extensions.
- Bump version to 0.2.11 in `Cargo.toml` and `Cargo.lock`.
- A specimen's lines carry their own direction, so the Arabic and Hebrew lines are laid out from the right; every other line is drawn as it was.
- A pan-script font is drawn at smaller type rather than past the bottom of the specimen's box.
- Video files are now checked in the background with a spinner, and the result is remembered so they are not checked again every time.
- Video previews show the spinner until the video player window appears, and players that fail to open or hang are closed automatically.
- The loading spinner is now the same small pointer spinner for every preview type, not a preview-sized box, and its delay is unified at 250 ms.
- EXR and HDR previews are now tone mapped instead of clipped, so bright areas fade naturally instead of burning out.
- DDS previews now use the best detail level for the displayed size, and truncated files are handled safely using the real file length.
- DDS is now in the built-in image list, and older config files are updated automatically.
- Animated GIF, WebP and PNG previews follow their own `Animated Scaling`, separate from still images; a `config.ini` written before this gets the animation scale from `preview_scale`.
- `Font Face` is out of the tray menu; `ttc_face` in `config.ini` still picks the face of a `.ttc`.

### Fixed

- **Animations no longer stop at the end of their first play.** This affected GIF, animated WebP and animated PNG previews.
- **Animations with a long frame in them no longer freeze on that frame** — a long hold is now simply a long hold.
- An animation that fits the memory it is kept in stays whole instead of being taken apart frame by frame.

## [0.2.10] - 2026-09-21

### Added

- Font previews for `ttf`, `otf`, `ttc`, `woff` and `woff2`, drawn by the WebView2 engine the SVG previews already use: the name the font calls itself, the pangram _The quick brown fox jumps over the lazy dog._, and a line each for Japanese, Chinese, Korean, Cyrillic and Greek that the font's own character map covers. A line is drawn only where every character of it is in the font, so nothing is ever shown in a system font and passed off as the font.
- `Font Scaling` under the tray's **Placement** menu, with `font_scale` in `config.ini`: how much of the screen a specimen is drawn over — `Fit to Screen`, or 75%, 50% (the default), 25%, 10%.
- `Fonts` under **Preview Types**, and a `[font]` extension list in `config.ini`; both are written on first run.
- `Font Background` under the tray's **Background** menu, with `font_background` in `config.ini`: a specimen is a page of text, so its ink follows the backdrop.
- A `.ttc` previews its first face, which is written out as a font of its own beside the browser's profile folder.

### Changed

- The released executable is now **867 KB smaller** (11.5%) from three build changes taken together: deploy artifacts build with a `github` profile, still WebP is decoded by the Windows codec where it is installed, and SVG previews are drawn by WebView2 rather than in-app.
- `.exr` previews decode single-threaded, and GIF is unified on the same decoder version the rest of the image pipeline uses.
- SVG preview is dropped on machines without WebView2, since no fallback reader remains.
- Show the spinner immediately on cold-engine document hovers, and not at all when warm, and move the engine window with the pointer wait so documents draw where the wait ended.
- Stand down failed engines for one minute instead of five, costing only that hover and clearing its spinner.
- Bump version to 0.2.10 in `Cargo.toml` and `Cargo.lock`.

## [0.2.9] - 2026-09-21

### Added

- HEIC (`.heic`, `.heif`), AVIF (`.avif`) and JPEG XL (`.jxl`) previews, decoded by the codec Windows has rather than by one shipped with the app. The codec extensions they need are listed in the README; a machine without one shows no preview for those files, and a multi-image file (a burst, an animated AVIF) shows its first frame.
- A picture of one of those formats is decoded at the size of the preview rather than the size of the file, so a 48-megapixel photograph costs what its preview costs, and it arrives at the codec as the frame is composed rather than through a resample and two conversions.
- `avif`, `heic`, `heif` and `jxl` in the built-in image list; a `config.ini` written by an earlier version is brought up to it rather than left without them.
- `PDF Scaling` and `Office Scaling` under the tray's **Placement** menu, with `pdf_scale` and `office_scale` in `config.ini`: how much of the screen a page is drawn over — `Fit to Screen` (the default), or 75%, 50%, 25%, 10%.
- `110%` in the tray's **Text Preview → Font Size**.

### Changed

- The `image` crate is compiled with its decoders named instead of its defaults, which takes its AV1 encoder out of the build graph: this path decodes pictures and never writes one.
- PDF and Office pages no longer follow `preview_scale`: each page kind has a share of the display of its own, so a picture's scale leaves a page alone.
- Tray menu regrouped: `Text Preview` sits below `Preview Types`, `Trigger Key` moved into `Timing` above `Delay`, `Confirm File Type` moved into `Performance`, and the two engine idle-time submenus are named for what they set — `Office Engine TTL` and `SVG Engine TTL`.
- Bumped version to 0.2.9 in Cargo.toml and Cargo.lock.

## [0.2.8] - 2026-09-20

### Added

- New default “Avoid Filename” keeps previews from covering the file name itself.

### Changed

- Tray menu gets an **Avoid** submenu, and `avoid_filename` is replaced by `avoid_mode`.
- Slide previews now use your screen width (640–1920) instead of fixed 1280, while Word/Excel pages stay the same.

### Fixed

- `Avoid Filename` now measures names using the item’s own display zoom, fixing half-covered names on scaled screens.
- Preview spacing and mouse-move distances now scale correctly with screen zoom at 100%, 150%, and 200%.
- Previews now use the screen your active window is on, fixing multi-monitor fullscreen and missing-preview problems.
- If a preview can’t attach to its screen, it now goes to the main screen instead of spanning two monitors.
- Screen/zoom changes or wake-from-sleep now close and reopen browser document previews at the mouse, not on a missing screen.
- The app now notices monitor rescaling or primary-monitor changes, so preview positions update correctly.
- PDF page size is remembered per file version, so a re-exported PDF is measured fresh.
- Screen zoom is now read from the window under the point, with the monitor as backup.
- PDF and Office-exported pages now fit inside the preview box instead of running off-screen.

## [0.2.7] - 2026-09-19

### Added

- SVG previews (`svg`, `svgz`), drawn at the size the preview is shown at and sized like a picture: `100%` is the size the document asks for, `50%` that at half.
- Animated SVGs are played by the WebView2 runtime Windows 11 ships with, and by this app's own reader where it is not installed. The engine is pointed at a page of this app's own that draws the document as an image, so it fills the preview box at every scale.
- `webview_idle` and a `Performance → Keep Animated SVG Engine` entry, ten minutes by default: the browser is kept warm between hovers rather than started for each one.
- The engine keeps its state in a folder per run, cleared at startup; one that fails is retried, then stood down for five minutes so this app's own reader plays the document.
- `trigger_key_enabled` in `config.ini` and a check in the tray `Trigger Key` submenu, to switch the trigger key off without changing its mode.
- `svg_background`, the backdrop an SVG document is drawn over: Transparent, Black, White or Checkerboard, the same four a picture is offered.
- `svg_scale`, how much of the screen an SVG document is drawn over, in `config.ini` and as `Placement → SVG Scaling` in the tray: `Fit to Screen`, or `75`, `50` (default), `25` and `10` percent. A vector is drawn at whatever size it is asked for, so a document's percentage is of the room the display has rather than of the size the file asks for.
- `svg_preview_enabled` and an `SVG` entry under `Preview Types`, below `Office`: a document is its own kind even though `svg` and `svgz` are entries of the image list, so the two are switched independently.
- `decode_budget_gb`, what one hover may decode or read for in gigabytes (default `1`), in `config.ini` and as `Performance → Decode Budget` in the tray: a file past it gets no preview instead of memory the app may not get.

### Changed

- Installing over an older version no longer asks: the previous version is uninstalled first and a running copy of the app is closed instead of prompted for.
- Video previews no longer write `%TEMP%\rust-hover-preview-video.log`, and one left by an earlier version is deleted at startup.
- The tray's `Background` submenu is above `Volume` and holds an `Image Background` and an `SVG Background` half; `transparent_background` is read as both `image_background` and `svg_background`, and written out under the two names.
- Disabling Office/SVG now kills its engine immediately, whether toggled in UI or config.ini, and re-enabling Office previews it without waiting out backoff.

### Fixed

- **An animated SVG no longer stops moving once the engine has been let go for idle** — every document after that was left on its still frame for the rest of the run.
- The WebView2 browser no longer outlives the app when the app is killed, and one left behind by an earlier run is ended by the next launch.
- **Every process the app starts is now put in a Windows job object**, so a crash, a kill from Task Manager or a logoff ends them with the app, and the next launch ends whatever the job could not take. Nothing is acted on by id alone: a record is used only when the process still carries the image _and_ the start time it was recorded with.
- One engine per Office family is enforced rather than assumed, and exiting while a document is mid-render no longer leaves the engine behind.
- **Pictures over 40 megapixels preview again**: the pixel cap is gone, and every reader now asks the decode budget above before it allocates.

## [0.2.6] - 2026-09-17

### Added

- Office previews for Word, Excel and PowerPoint, rendered by the installed Office.
- `office_preview_enabled`, `office_cache_mb`, an editable `[office] extensions` list, and an `Office` entry under `Preview Types`.
- Editable `[image]` and `[video]` extension lists in `config.ini`, so which pictures and videos preview is a file edit like the text, archive and office lists.
- A deleted `extensions=` key comes back with its built-in list, in the file as well as in memory.
- `pdf_cache_mb` and `text_cache_mb`, with `PDF` and `Text` entries in the new tray `Cache` submenu; memory-only, capped at `2048`, default `32` for PDF and `0` for text.
- Tray `Cache` submenu for image, text, PDF and Office caches (`0 MB`–`2 GB`), plus `90%`, `80%` and `70%` font sizes.
- A `Performance` submenu holding the caches and a new `Keep Office Engine` setting: `0 seconds`, `1 minute`, `5 minutes`, `10 minutes` (default), `30 minutes`, `1 hour` or `Indefinitely`, with `office_engine_idle` in `config.ini` behind it.

### Changed

- The built-in extension and file-name lists are written in alphabetical order, and a list still holding them is rewritten in that order on upgrade.
- Office previews render pages instead of using saved thumbnails; rendered pages stay in memory (`office_cache_mb`, default `64 MB`).
- A document's page is asked for as soon as it is hovered rather than after a two-second rest, so a preview waits for the render instead of for a timer in front of it.
- Each family keeps its own Office engine, so a folder holding a document, a workbook and a deck starts each application once rather than quitting one and starting another every time the pointer crosses between them.
- The settings a render needs of an Office instance are taken for that render and put back when it is over, instead of being held for as long as the engine lives — which is what makes `Indefinitely` safe for an instance that is the user's own Word or Excel.
- PDF and Office pages use fit-to-screen sizing, but preview scales below `100%` now reduce it.
- The waiting spinner is now a transparent haloed arc, appears immediately, follows the pointer, and is placed flush at the pointer's corner.
- A page arriving over an existing preview replaces it without taking the preview down first.
- `image_cache_mb` defaults to `32` rather than `64` and `pdf_cache_mb` to `32`, so the decodes a folder is swept back over are already done; the text cache still starts at `0`.
- Removed the `Office Preview` submenu; `office_render_enabled` is no longer read.
- An Office engine let go because it refused a page is ended where it stands rather than asked to quit, so the retry reaches the fresh instance without the wait in front of it.

### Fixed

- PowerPoint decks and Excel workbooks on printerless machines now preview.
- Office engines no longer survive quit, and failed or unresponsive instances are replaced.
- A preview that crossed a display boundary is now laid out again at the new display's scale and put back, rather than staying gone until the pointer moved.
- Non-document files no longer start an Office engine.
- `config.ini` is written in a fixed order instead of being reshuffled on every save.
- A page landing over a waiting spinner no longer flashes the spinner stretched across the page's box.
- A pointer that drifts onto a waiting spinner no longer dismisses the hover it belongs to, so the page being waited for is not thrown away with the hover.
- Explorer crashing or being ended no longer leaves previews dead until the app is restarted.
- Office's own "Publishing…" progress window no longer flashes over a hover.

## [0.2.5] - 2026-09-17

### Added

- Archive previews: hovering an archive shows a summary line and a capped tree of what it holds, read from its own table of contents without unpacking anything.
- `archive_preview_enabled` and an `[archive] extensions` list in `config.ini`, plus an `Archives` entry in the tray's `Toggle Preview Types` submenu.
- Archive listings are painted with the text preview's themes, fonts and margins, and follow the `Text Preview Font Size` setting.
- `Avoid Filename` in the tray's `Preview Position` submenu, or `avoid_filename` in `config.ini`: a preview is moved clear of the name of the file it is about, and resized where the display leaves no room for it beside the name. On by default, and applies to both positions.

### Changed

- The tray menu is grouped into categories — `Text Preview`, `Timing`, `Placement` and `Volume` among them — with shorter labels, and `Config.ini` carries the running version.
- The minimum supported Rust version is now 1.88, the `zip` crate's floor.
- The GDI painting a text preview and an archive listing share moved into `text_paint.rs`.
- Archive listings keep room between an entry's icon and its name.
- The tray's `Preview Position` entries carry radio marks, and `Avoid Filename` a checkmark of its own.
- RAR archives are read through RARLAB's UnRAR sources compiled in by the `unrar` crate. See the licence note in README.

## [0.2.4] - 2026-09-17

### Added

- `image_cache_mb` in `config.ini` (default `64`) sets how much memory decoded image previews may be kept in, so hovering back over a folder no longer decodes the same pictures again. `0` turns the cache off, and the value is capped at `2048`.

### Changed

- The preview thread no longer wakes on a timer while nothing is on screen: it waits on the hover channel instead, so an idle app stops waking sixty times a second, and a hover is answered as it arrives rather than on the next tick.
- Animated GIF, APNG and WebP previews open on their first frames instead of waiting for a startup buffer.
- Video previews read a file's dimensions and detect its letterboxing at the same time instead of one after the other.
- A PDF's page size is remembered from the render that read it, so a file is not opened twice for one preview.
- Bumped version to 0.2.4 in Cargo.toml and Cargo.lock

### Fixed

- A PDF is no longer read into memory in full before its first page is rendered, so a large one costs memory in proportion to the page rather than to the file.
- A OneDrive or SharePoint file that has not been downloaded no longer starts downloading when the pointer rests on it.
- A very large image can no longer take the app down with it.
- Hovering no longer stalls indefinitely when Explorer stops answering.

## [0.2.3] - 2026-09-17

### Changed

- Hover previews in a search results view are resolved from the item under the pointer instead of its file name, so a search of any size previews as fast as a folder does.
- Keyboard previews resolve the same way, from the item the focus is on.
- Removed the name-based fallbacks and the search-result indexing behind them: no directory walks, no background scans, no index caches, no MSAA.
- A file nothing can vouch for is left without a preview rather than guessed at by name.
- Documentation updated: ARCHITECTURE.md describes the resolution, and the search-results known issue is gone from TODO.md.
- Text previews wrap long lines instead of cutting them off at the right edge.

### Fixed

- A text preview of a file with long lines is now tall enough to show the rows the line wraps into, instead of cutting them off below the first one.
- Search results that share a file name each preview their own file.
- A search result that lives in another folder previews from the keyboard too, not only under the pointer.
- A Details or Content row previews from anywhere on it, not only from its text.
- A keyboard preview of a Content view row is placed in the empty tail past the row's last column — the edge the row's own text stops at, read from the view — instead of in the middle of the display, and the space to the right of the columns is what sizes it.
- A search result previews in any tab of an Explorer window, and follows the tab when it changes.
- Hovering a folder, an executable or any other item this app does not preview no longer shows another tab's file.
- Bumped version to 0.2.3 in Cargo.toml and Cargo.lock

## [0.2.2] - 2026-09-16

### Added

- New tray menu **Toggle Preview Types** to turn image, video, text, and PDF previews on or off separately.
- **Select All** in the text preview right-click menu.
- Better detection for `.ts` and `.mts` files (video vs. text).

### Changed

- Removed the old **Enable Text Preview** tray item; it's now under **Toggle Preview Types**.
- Documentation updated.
- Version bumped to 0.2.2.

### Fixed

- Search results with the same file name are now told apart correctly.
- Keyboard previews respond faster, especially in search results.
- Text previews no longer accidentally respond to Ctrl+A.
- Previews no longer get stuck or fight between mouse and keyboard.
- Many other small fixes for folders, search, and keyboard navigation.

## [0.2.1] - 2026-09-16

### Added

- Text previews: see the first screen of code, Markdown, logs, `.nfo`, `.rtf`, and more.
- Syntax highlighting and rendered Markdown.
- Light and dark themes, plus custom themes from a `theme` folder.
- Font size options (100%–400%).
- Full mode: scroll, select, and copy text.
- Toggle text previews on/off.
- Better encoding detection.

### Changed

- Text previews size themselves to fit content.
- Previews are faster after first load.
- Documentation updated.
- Version bumped to 0.2.1.

### Fixed

- Scrolling and Markdown preview fixes.

## [0.2.0] - 2026-09-16

### Added

- PDF previews: see the first page of a PDF using Windows’ built-in PDF reader.

### Changed

- PDF previews always use the best available size for sharp text.
- Documentation updated.
- Version bumped to 0.2.0.

### Fixed

- PDF previews now work in normal folder views.

## [0.1.14] - 2026-09-16

### Added

- More image formats: APNG, TGA, HDR, EXR, QOI, and more.
- Animated PNG support.
- Many more video formats.
- **Preview Scaling** menu: fit to screen or 25%–400%.
- Only one copy of the app can run at a time.
- Better sleep/resume behavior.

### Changed

- Previews stay on the correct monitor.
- Smoother, flicker-free previews.
- Keyboard previews take priority over the mouse.
- Wheel scrolling refreshes the preview.
- Documentation updated.
- Version bumped to 0.1.14.

### Fixed

- Many fixes for animated images, video cleanup, keyboard/mouse switching, and folder changes.

## [0.1.14-rc.10] - 2026-09-16

### Added

- Animated PNGs recognized inside `.png` files.

### Fixed

- Animated WebP, APNG, and GIF no longer stop part-way.

### Changed

- Smoother preview window and video playback.
- Explorer hook uses less memory.

## [0.1.14-rc.9] - 2026-09-15

### Added

- More image formats (APNG, TGA, HDR, EXR, QOI, farbfeld).
- Many more video formats.
- Better `.ts`/`.mts` detection.

### Changed

- Video format list moved to one place.

### Fixed

- No stray video processes left behind.
- Folder previews work without moving the mouse.
- First arrow key press shows keyboard preview after folder change.

## [0.1.14-rc.8] - 2026-09-15

### Added

- System-wide mouse wheel detection.

### Fixed

- Wheel scrolling no longer leaves the preview stuck.
- Wheel scroll takes over from keyboard preview.
- Scroll probes only act on stable items.

## [0.1.14-rc.7] - 2026-09-14

### Added

- Single-instance enforcement (only one copy runs).

### Fixed

- Keyboard previews take priority over the mouse.
- Cursor jitter no longer cancels keyboard previews.
- Mouse takes over cleanly from keyboard.

## [0.1.14-rc.6] - 2026-09-14

### Added

- **Preview Scaling** tray menu (Fit to Screen, 25%–400%).
- `preview_scale` config key with hand-editable values.

### Changed

- Previews scale to fit screen edges.
- Smoother upscaling for GIF/WebP.
- Version bumped to 0.1.14-rc.6.

## [0.1.14-rc.5] - 2026-09-14

### Changed

- Documentation for display-aware placement.
- Installer asset name corrected.

### Fixed

- Previews bounded to nearest display.
- No flicker when changing previews.
- Reposition before installing new frame.

## [0.1.14-rc.3] - 2026-07-03

### Added

- Sleep/resume resilience for preview and tray windows.
- Cleanup on suspend/standby.

### Changed

- Installation instructions clarified.
- Config example updated.
- Version bumped to 0.1.14-rc.3.

## [0.1.14-rc.2] - 2026-07-01

### Changed

- Faster Explorer detection (less COM usage).
- Input-aware probing.
- Stationary hover probe runs only once per hover.
- Version bumped to 0.1.14-rc.2.

## [0.1.14-rc.1] - 2026-06-24

### Changed

- Better multi-monitor and display change handling.

## [0.1.13] - 2026-06-03

### Changed

- Release 0.1.13: version bump and changelog update.

## [0.1.13-rc.2] - 2026-05-13

### Added

- Features section in TODO.md for document support.

### Changed

- Increased cache limits for performance.
- Simplified deploy workflow.
- Version bumped to 0.1.13-rc.2.

## [0.1.13-rc.1] - 2026-05-05

### Added

- Per-monitor DPI awareness.

### Changed

- Removed MSI installer references.
- Switched to rust-lld.
- Documentation updates.
- Added ARCHITECTURE.md.

### Fixed

- Fixed high-DPI scaling artifacts.

## [0.1.12] - 2026-04-30

### Added

- Shell view index sync limits and cache clearing.

### Changed

- Refactored media path resolution.
- Enhanced hover preview logic for large result sets.

### Fixed

- Fixed hover preview state management.

## [0.1.11] - 2026-04-30

### Added

- WebP playback FPS configuration.

### Changed

- Refactored file handling in Explorer hook.
- Improved Windows resource description.
- Better search view metadata handling.

## [0.1.10] - 2026-04-29

### Changed

- Restored default NSIS older-version prompt.
- Limited automatic startup to first install/run.
- Removed custom installer taskkill actions.
- Updated release metadata.

## [0.1.9] - 2026-04-29

### Added

- Transparent background modes for PNG/WebP.
- Configurable same-file rehover delay.
- Installer migration cleanup.

### Changed

- Switched to Google's libwebp for animated WebP.
- Moved installer output to `%LOCALAPPDATA%`.
- Config path uses `directories` crate.
- Updated tray labels and tooltip.

### Fixed

- Installers stop running app before upgrade.
- Config default completion.
- Stuck video previews hidden more aggressively.
- Explorer slow-probe backoff.
- Repeated same-file hover timing.
- Transparent PNG/WebP rendering.
- Removed dead code.

## [0.1.8] - 2026-04-29

### Added

- Optional off-trigger key.
- Active Explorer Shell view detection.
- Media indexing from search roots.

### Changed

- Improved path normalization and URL handling.
- Cached Explorer folder lookups.
- Updated installer build orchestration.

### Fixed

- Removed branch-triggered release deployment.

## [0.1.7] - 2026-04-28

### Added

- Windows installer packaging via `cargo packager`.
- `build-installers.ps1` helper.

### Changed

- Updated deploy workflow to publish installers.
- Refactored preview window and media loading.
- Improved installer build orchestration.

### Fixed

- Added Windows Installer availability checks.
- Improved installer error handling.

## [0.1.6] - 2026-04-06

### Changed

- Optimized animated GIF/WebP streaming.
- Limited animation to 300 frames and 30 FPS.
- Added **Confirm File Type** tray option (off by default).

### Fixed

- Reduced CPU spikes for animated WebP.
- Improved rapid-hover behavior.
- Fixed `.jpeg` hover preview.
- Mislabeled images load with correct decoder.
- Prevented previous image flash.

## [0.1.5] - 2026-04-01

### Changed

- Improved Explorer folder caching.
- Optimized media file resolution.

## [0.1.4] - 2026-03-03

### Changed

- Refined folder-navigation input gate.

### Fixed

- Eliminated residual previews after folder open.

## [0.1.3] - 2026-03-03

### Added

- Post-folder-navigation input gate.

### Changed

- Mouse hover target validates against cursor.
- Prioritized media resolution in folder under cursor.

### Fixed

- Prevented auto-preview of first item.
- Keyboard preview starts only after real input.
- Removed dead-code warnings.

## [0.1.2] - 2026-03-03

### Added

- Separate cursor-over detection for image and video previews.
- Startup grace period for video previews.

### Changed

- Refined dismissal logic.
- Improved ffplay window discovery.
- Reasserted topmost styles during video playback.
- Updated ffprobe/ffplay flags.

### Fixed

- Prevented premature video dismissal.
- Reduced false preview closures.

## [0.1.1] - 2026-03-03

### Added

- Keyboard preview support.
- Animated WebP and improved GIF/WebP streaming.
- Loading spinner overlay.
- Tray options: follow cursor and video volume.
- GitHub Actions workflows.

### Changed

- Refactored preview window and media streaming.
- Enhanced animated media playback.
- Optimized CPU polling rates.
- Config uses INI format with auto-save.

### Fixed

- Preview window hides correctly during keyboard hover.
- Corrected preview delay menu wording.
- Improved frame decoding reliability.

### Miscellaneous

- Updated README.
- Initial config generation.

## [0.1.0] - 2026-02-03

### Added

- Image preview on hover: JPG, JPEG, PNG, GIF, BMP, ICO, TIFF, WebP.
- Animated GIF and WebP playback.
- Video preview: MP4, WebM, MKV, AVI, MOV, WMV, FLV, M4V.
- System tray controls.
- INI config file in `%APPDATA%\rust-hover-preview\config.ini`.
