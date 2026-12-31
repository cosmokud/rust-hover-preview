# Rust Hover Preview — Glossary and Agent Handoff

Windows 11 tray app in Rust 2021 (`windows` crate, raw Win32, no GUI framework, no async runtime): hovering a file in Explorer (or another supported listing) shows a preview in-process or through an external engine; middle-click or Space pins that preview to a window of its own. A long-lived **Tray Host** senses input and owns configuration; one or more **Viewers** (separate processes) draw hovers and pins.

This file is the handoff vocabulary for agents. `README.md` is the user's side, `ARCHITECTURE.md` is the engineering ground truth. **When this glossary and the code disagree, the code wins**; fix the glossary in the same change.

## 0. Reading order and conventions

1. Read the `ARCHITECTURE.md` section named in an entry before changing behaviour (the file has one section per subsystem; you do not need the whole file).
2. Read the actual source module listed next to the symbols. `ARCHITECTURE.md` explains why and in what order; it does not replace the code.
3. Check `docs/tray.md` and `docs/configuration.md` for user-visible menu labels and keys.

Notation:

- `snake_case` = a `config.ini` key or a code identifier (the entry says which).
- **Title Case** = a tray menu label (strings live under `tray.*` in `lang/<locale>.json`).
- `PascalCase` = a Rust type or a window class (`RustHoverPreview…`).
- `path/file.rs` = module relative to `src/` unless it starts with another root (`crates/`, `lang/`, `docs/`).
- `_Avoid_`: misleading synonyms. Do not use them in code, comments, docs, or commit messages; they hide real distinctions.

The most dangerous collisions in this codebase:

- **Hover Preview** (the ephemeral preview) vs **Pin Mode** (the menu and the domain of persistent pins). "Preview" alone is not a Pin.
- **Preview Mode** (tray menu controlling what may open: Both Mode, Hover Preview + Promotion, Hover Preview Only, Pin Mode Only) vs **Full Mode / Preview Mode** in the Document settings (how a pinned PDF/document is drawn: WebView2 PDF viewer vs a single rendered page). Always qualify which one you mean.
- **Pin** (a persistent window, one per Viewer process) vs **Detached Window** (a pin that left the Serving Viewer and became its own process; no longer a pin the Tray Host drives).
- **Pin Bubble** (round desktop stand-in) vs **Taskbar Stand-in** (hidden/own taskbar button window). A minimized pin goes to exactly one of them, never both.
- **Hover Chrome** (the click-through popup strip on a hover preview) vs **Info Panel** (the captioned panel, either on hover or persisted beside a pin) vs **Caption** (the pin's own top strip).
- **Serving Viewer** (receives hovers and the tray's pin commands) vs **Detached Viewer** (a former Serving Viewer that now owns only itself).
- **Engine** (out-of-process converter/player, or WebView2) vs **Reader** (in-process decoder/parser such as WIC, PDF page reader, text parser).

---

## 1. Process and window model

**Tray Host**:
The long-lived process (`main.rs`) that owns the tray icon and menu, the Explorer hook, the wheel/key hooks, configuration publication, update checks, startup/elevation handling, and supervision of Viewers. It never draws preview pixels. It claims `Local\rust-hover-preview-single-instance` (`app::single_instance::InstanceGuard`), opens the run's Seam section, reaps leftovers (`app::engine_processes`), and starts a Viewer with `--viewer <tray pid>`. Key statics: `RUNNING: AtomicBool`, `CONFIG: Lazy<Mutex<AppConfig>>`, `TRAY_HWND`, `TASKBAR_CREATED`. A tray message is handled by `populate_context_menu` from one `AppConfig` snapshot and an RAII `MenuGuard` owns every `CreatePopupMenu` handle.
_Avoid_: Main app, controller, parent process
_See_: "Runtime threads" and "Config, tray, processes, build" in `ARCHITECTURE.md`; `shell/tray/`, `main.rs`, `app/`.

**Viewer**:
A rendering process (`ui/preview_window.rs` + `ui/preview_window/*.rs`) begun with `--viewer <tray pid>`. It maps the Tray Host's Seam section (it does not create one), claims one Viewer Slot, reads `PreviewMessage`s from the tray ring, and sends `TrayMessage`s back. A Viewer is either the **Serving Viewer** or a **Detached Viewer**; both use the same executable and window classes. Internally "a Viewer" is also the set of processes matching `window_is_a_viewers` for pick/input judgments. The preview window is layered (`WS_EX_LAYERED | TOOLWINDOW | TOPMOST | NOACTIVATE`, `UpdateLayeredWindow`), and it runs a channel-driven loop that sleeps when idle and repaints on messages rather than on a fixed 60 fps tick.
_Avoid_: Renderer, worker, child window
_See_: `ui/preview_window/`, `app::viewer`; cadences: `STATIC_WAIT_MS`=150, `STATIC_PIN_WAIT_MS`=50, `IDLE_WAIT_MS`=1500, `STATIC_MEDIA_REFRESH_MS`=500, `POINTER_HOLD_HEARTBEAT_MS`=500, `HOVER_TOPMOST_REASSERT_MS`=1s.

**Serving Viewer**:
The single Viewer that currently receives hover previews and the Tray Host's pin commands. Its pid is published as `THE_VIEWER`; `app::viewer::ViewerCoordinator` keeps a monotonic **Viewer Generation** so a timed-out respawn cannot clobber a newer Viewer. It holds `PIN_STATE` and the pin machinery for the run. A detached window is still a Viewer process, but it is no longer the Serving Viewer.
_Avoid_: Active viewer, primary viewer, hover process

**Detached Window**:
A Pin that has become an independent window owned by its own Viewer process (`app::detach::is_detached`; flag set by `pin_detach::detach_the_pinned_window` → `app::detach::this_window_is_its_own`). It keeps the same window, media, playback, state machine, bubble and taskbar stand-in, caption, walk, and drop roads, but it is inert to Explorer: no hooks run in it, the tray sends preview messages only to the new Serving Viewer, and listing clicks, hovers, or pin-key shortcut modes never reach it. A run may have several detached windows under the app's one taskbar button; closing the app closes all of them, closing one leaves the others open. Each detached window has its own volume (`app::detach`/`pin_window`) and can switch a document between Full Mode and Preview Mode live. Its own **Detach Window** row is disabled, and its block is released when it ends. The old `--detach` spawn road has been removed. A detach is refused before the flip when no free Viewer Slot remains.
_Avoid_: Pop-out window, floating pin, hand-off window
_See_: "Detach Mode" in `ARCHITECTURE.md`; `ui/preview_window/pin_detach.rs`, `ui/preview_window/detach_open.rs`, `app/detach.rs`.

**Detach Window (action)**:
The pin context-menu row that performs the detach above (also the caption's detach control road). It is not a second pin: the process itself leaves the hover ring (`seam::the_preview_ring_is_ours`), `PIN_UP` goes false in the tray's copy while `pin_window::PIN_UP_HERE` stays true for the window's own loop, `TrayMessage::ViewerDetached(pid)` is sent before the flip, and the tray waits for a new Serving Viewer's ready event (`begin_the_viewer_again`) before continuing.
_Avoid_: Reparent, move to new window

**Viewer Slot**:
One per-Viewer record ("block") inside the Seam, represented by `ViewerFacts` in `SeamFacts.viewers` (`SEAM_VIEWERS = DETACHED_VIEWERS + 4`). A Viewer claims one at start-up by compare-and-swap on an `owner` pid through the transitional `CLAIMING_OWNER` sentinel, which zeroes all mutable fields (`ViewerFacts::reset`) before publishing the new pid, so readers never see stale dead-Viewer state. The slot holds the Viewer's published window geometry, input counters, live facts, pin facts, hover facts, key counters, wheel ticks, and `PublishedRegion`s. Path reads use seqlocks (`PinnedPathReader`, bounded by `SEQLOCK_MAX_ATTEMPTS = 64`). Blocks whose owner process is gone are skipped (`SeamFacts::blocks`, `OWNER_ALIVE_CACHE`/`OWNER_ALIVE_FOR_MS = 500`) and later reclaimed.
_Avoid_: Block, bucket, lane (in prose prefer "Viewer Slot" or "block of the Seam"; in code `ViewerFacts` is the block)
_See_: `app/seam.rs`; "Two viewers, so one facts block each" in `ARCHITECTURE.md`.

**Slot Reclaim**:
The transfer of a Viewer Slot from an exited or crashed Viewer to a new Viewer after `release_this_block` clears the owner and resets every fact, or after `claim_a_block` finds an owner pid that is no longer alive. A Viewer with no free slot stops at start-up rather than drawing from a slot that is not its own. The pool is sized for the windows a run may leave standing, not for the number of Viewers begun over a session.
_Avoid_: Slot reuse, slot takeover
_See_: `app::seam::claim_a_block`, `release_this_block`.

**Viewer Generation**:
A monotonically increasing identity owned by `ViewerCoordinator` for each Serving Viewer launch, distinguishing the current Serving Viewer from superseded or timed-out launch attempts. It is separate from **Configuration Generation** (settings revision) and from the pid-based **Preview Ready Event** (`<seam>-up-<pid>`).
_Avoid_: Viewer epoch, launch version, spawn id

**Preview Ready Event**:
The named event a Viewer sets when its preview loop is running: `<seam>-up-<its own pid>` (`seam::preview_ready_event`). Named per Viewer because a detached window keeps its own loop alive while a fresh Serving Viewer starts. The tray waits on it (`begin_the_viewer`) before routing previews; the old Viewer keeps turning its own loop after detaching but no longer reads the preview ring.
_Avoid_: Up flag, viewer heartbeat

**Seam**:
The shared coordination surface in `app/seam.rs` through which the Tray Host and all Viewers exchange commands, notices, window state, and counters in the run's shared section. Cross-process records are `#[repr(C)]`: `ViewerFacts`, `SeamFacts`, `SeamRing`, `SeamMessage`. It contains the run's two rings (`SeamRing` each 64 slots, `SEAM_RING_SLOTS = 64`), per-run `RunFact`s, per-Viewer `Fact`s, `PublishedRegion`s, and `SeamFacts` fields such as `config_generation: AtomicU64` and `shutdown_requested: AtomicBool`. The rings stay single run-wide; readers filter by category (hover admission, pointer boxes, screen rect, engine state, stall clock come only from the Serving Viewer's block; key facts, find bar, and key-owner facts are read from every standing block; a pin's own facts come only from the block holding that pin). Text crossing the Seam is bounded (`SEAM_TEXT_UNITS = 512`, `SEAM_NUMBERS = 10`, `PIN_BUTTONS = 10`).
_Avoid_: IPC channel, bridge, shared buffer
_See_: "The seam" and "Two viewers" in `ARCHITECTURE.md`.

**PreviewMessage / TrayMessage**:
The two `PreviewMessage` directions on the Seam rings: `PreviewMessage` is Tray Host → Viewer (show/hide/replay, config changed, pin commands, tray volume, restore, etc.); `TrayMessage` is Viewer → Tray Host (ready/up, pin state, detached notice `ViewerDetached(pid)`, etc.). Messages are fixed-layout values in the ring; large payloads (paths, text) travel through bounded fixed arrays and helpers (`PinnedPathReader`, `PublishedRegion`), not pointer-bearing structs. `PREVIEW_SENDER` is the tray-side channel for the same protocol inside one process.
_Avoid_: Queue event, window message, signal

**Seam Facts / Facts block**:
`SeamFacts` is the run-wide record; `ViewerFacts` is one Viewer Slot's record. `Fact<T>` maps a field of the Viewer's block so a single Viewer edits it; `RunFact<T>` maps a run-wide field that every process can read or write. The viewer's Serving facts are also called the "serving block"; other viewers' blocks hold their own window, input, and pin state. Never add a non-`repr(C)` field, reorder fields, or store a pointer in either record.
_Avoid_: Globals, shared state bag

**Published Region**:
A `PublishedRegion` is a seqlock-guarded screen rectangle or box published across the Seam (for example `PIN_WINDOW_BOX`, `HOLD_REGION_PREVIEW`, `HOLD_REGION_JOURNEY`, `POINTER_ITEM_BOX`, `PIN_PLAYLIST_BAND`, `MODELS_BAND`, `PIN_VOLUME_REGION`, `TEXT_SCROLL_REGION`). Writers bump a sequence counter before and after writing the fields; readers retry up to `SEQLOCK_MAX_ATTEMPTS`. These boxes are how hooks (which may take no lock) learn whether a point lies over our windows, a listing item, or a pin band.
_Avoid_: Hit-test cache, rect global

**Hover Preview Window**:
The single layered window (`RustHoverPreviewWindow`) in the Serving Viewer that displays hover previews. Only one hover is shown at a time; `show_preview`/`show_preview_keyboard` are the entry points (`ui/preview_window/requests.rs`), and a pin being up refuses new hovers. It is made topmost unless `pin_always_on_top` is off (`TOPMOST` dropped) and uses `UpdateLayeredWindow` with premultiplied BGRA. A hidden hover still exists between hovers; its layered surface is forgotten once a pin stands in its own window.
_Avoid_: Hover box, tooltip window

**Hover Chrome Popup**:
The layered click-through popup `RustHoverPreviewHoverChrome` (`ui/preview_window/hover_chrome.rs`) that draws a hover's **Chrome Bar**, **Chrome Bar (Transparent)**, or **Info Panel**. It has `WS_EX_TRANSPARENT`, so presses, wheels, and hover pass through to the preview and listing. It is created lazily, kept for the process lifetime, and synced once per preview tick after the windows are placed. `visible_media_rect()` picks the media client rect (film/WebView host or preview window, `None` while loading); `sync` hides it when a pin is up, a take-up is in flight, a custom preview window is live (bar the Info Panel handover), the style is `None`, opacity is 0, or no `ChromePalette` loads.
_Avoid_: Hover header, footer strip, preview toolbar
_See_: "Information chrome and the Info Panel" in `ARCHITECTURE.md`.

**Pin Window**:
The persistent layered window `RustHoverPreviewPin` (`ui/preview_window/pin_window.rs`, `pin_window/window.rs`, `PinWindow`, `RecordedPinWindow`, `pin_real_window.rs`). One pin per Viewer process (`PIN_STATE`), because pin machinery is process-wide. It owns the caption, transport strip, resize bands, focus state, and the surface/film-host lifecycle. Focus is `WS_EX_NOACTIVATE` toggled (`pin_set_focusable`, `pin_take_focus` on `WM_LBUTTONDOWN`; `pin_is_focused` asks `GetFocus`, never a remembered bit). `PinWindow` routes pin surface install/swap (`install_pin_surface`) and bubble lifecycle (`show_pin_bubble`, `hide_pin_bubble`, `destroy_pin_bubble`); film host lifecycle goes through `film_surface::{FilmSurface, FilmHostSession, HostGuard, ThumbnailGuard}` for 1:1 HWND/DWM thumbnail create/destroy parity.
_Avoid_: Sticky window, floating window

**Pin State Machine**:
`PinState` (`pin_window.rs`) has exactly one exit path: anything that ends a pin calls `PinExit`/`end_pin`, so no window survives its own state. `Hung` is the state after which the watchdog may kill, and only by posting to the loop; killing from the watchdog thread would leave the loop painting a dead window. `PIN_UP_HERE` is this process's own "a pin is up" copy (survives detach); `seam::PIN_UP` is the tray's copy (cleared on detach). `pin_media_is_alive` decides whether the media is still there per kind (a `BubblePause` is still alive; a gone video player or document browser ends the pin).
_Avoid_: Pin flags, window state bag

**Pin Bubble Window**:
The round desktop stand-in `RustHoverPreviewPinBubble` (`pin_bubble.rs`), created when a pin minimizes **To Bubble** (default `pin_minimize_to`) and draggable on the desktop. Lifecycle: `show_pin_bubble`, `hide_pin_bubble`, `destroy_pin_bubble` (called on Viewer shutdown so the HWND never leaks); `PIN_BUBBLE_HWND` and `PIN_BUBBLE_CARRIED` are published to the Seam. A collapsed film keeps playing or shows its paused frame: the circular picture is decoded from the file at the player's own position (`bubble_stream.rs`, `BubblePause`), and the row of bars is painted from a process-loopback capture of this app and its children (`audio_meter.rs`, Hann window over 4096 samples, one transform, loudest bin per band, 60 dB floor). Right-clicking the bubble offers playback controls, Pause on Minimize, and close options; clicking it restores the pin. A bubble hidden by Show Desktop is shown in the taskbar until restored.
_Avoid_: Floating dot, mini pin, tray orb
_See_: "Bubble picture" and "Bubble bars" in `ARCHITECTURE.md`.

**Taskbar Stand-in**:
A borderless `WS_EX_APPWINDOW` window `RustHoverPreviewPinTaskbar` (`pin_taskbar.rs`, `pin_taskbar_mirror.rs`, `pin_taskbar_buttons.rs`) whose taskbar button is this app's own entry, named for the pinned file (`pin_taskbar_title`, `set_pin_taskbar_title`, `refresh_pin_taskbar_title`). It is the option opposite the bubble when minimizing **To Taskbar**. The Shell's hover preview shows the pin, with **Previous**, **Play/Pause**, and **Next** for video and audio; clicking the button restores the pin; right-clicking closes it. A film pin put away into the taskbar is its host minimized (`ShowWindow(host, SW_MINIMIZE)` after hiding the DWM source), and the button's picture is a still this app takes itself at every collapse (`keep_the_pins_picture_for_the_taskbar`, `pin_taskbar_mirror::take_the_picture_of`), because the film is a DWM thumbnail composed over the host's client and a naive capture would be black. A detached pin has no host, so its own window provides the button. While a pin is minimized either way, new hover previews are held back until restore. Every pin also shows the app's taskbar button while open (one button for the whole run, grouped by executable identity; Always on Top and detached pins show it too).
_Avoid_: Taskbar thumbnail (that is the Shell's hover popup, not this window), tray button

**Film Host**:
The dedicated presentation surface that owns a pinned video's chrome, carries its taskbar identity, and composites the live video feed cleanly across resizes, swaps, and display changes. Win32 class `RustHoverPreviewPinFilmHost` for a pin and `RustHoverPreviewHoverFilmHost` for a hover (`hover_film_host.rs`, `pin_film_host.rs`, `film_surface.rs`). It is a borderless, non-activating, topmost host shown only once the Shell has the picture, drawing a DWM thumbnail (`DwmRegisterThumbnail`) of the player window into itself at whatever rate the player presents. It owns the pin's chrome via `own_the_pin_window` on the taskbar road. Film host state is unified behind `FilmSurface` traits (`HostGuard`, `ThumbnailGuard`) so attach/resize/display-move/swap/teardown never leak an HWND or thumbnail registration.
_Avoid_: Video container, player wrapper, backdrop window
_See_: "The film road" in `ARCHITECTURE.md`; `pin_film_thumbnail.rs`.

**Pin Info Panel Popup**:
The interactive companion popup `RustHoverPreviewPinInfoPanel` (`pin_info_panel.rs`), active only when `hover_info_panel_persist_in_pin_mode` is true and `hover_chrome_bar == InfoPanel`. It sits beside the pin, follows it (`follow_pin`), and re-reads style, position, columns, and verbosity each sync. Its text can be selected (left drag), copied (`Ctrl+C` through `text_selection::write_clipboard_text`), and right-clicked for the pin menu's `PinMenuPage::InfoPanel` page with **Copy Details** at the top. Dragging the panel off the text moves the pin and panel together (`begin_pin_drag(..., PinDragAction::Move, true)`). A press on the pin's own window clears panel selection.
_Avoid_: Footer window, sidecar panel

**Custom Preview Host / Custom Preview Editor**:
`RustHoverPreviewCustomPreviewHost` is the host window that displays a custom-preview program's window inside the preview box (`custom_preview.rs`). The editor (`custom_preview_settings.rs`, `RustHoverPreviewCustomPreview`/its own thread and native `EDIT`/`LISTBOX`/`COMBOBOX`/`msctls_trackbar32` children) is a separate settings window opened by **Custom Preview → Edit**.

**Details Card**:
A pin's modal metadata card (`ui/details_card.rs`), opened from the pin menu's **Details…** row (or the `Details` entry) to show the file's metadata families (EXIF, IPTC, XMP, C2PA, ICC, MakerNotes per `metadata_*` switches). It is a card of facts, not the hover Info Panel.
_Avoid_: Metadata sheet, properties dialog

**Pin Menu**:
The themed menu window `RustHoverPreviewPinMenu` (`pin_menu.rs`, `pin_menu_window.rs`) opened over a pin. `PinMenuPage` picks the page: `Chrome` (title-bar right-click: settings and window rows), `CaptionText` (caption right-click: the three copy commands above the window rows), `Body` (media right-click: playback, walk, and exits, no settings), `Text` (pinned page text's own Select All/Copy above the window rows), and `InfoPanel` (persistent Info Panel right-click: Copy Details above the pin rows). The menu is a layered popup that takes no input itself; `pin_menu_window_is_at` and `note_pin_menu_pressed` make a press on it the pin's own, and the menu is kept up through held modifier repeats. `QoL → Plain Right Click Navigates` is the tray setting `pin_ctrl_right_click_menu`.
_Avoid_: Right-click popup, context menu window

**Pin Tooltip**:
`RustHoverPreviewTip` (`pin_tooltip`/`PinTooltip`, `PinTooltipAnchor`, `refresh_with_text`) — a popup tooltip that can be wider than the pin window, used for whole caption text, hover chrome/Info Panel labels, and buttons. It is distinct from the Shell's taskbar button hover preview.
_Avoid_: Hint window, balloon

**Ask Card**:
The themed question card `ask_card.rs` (`RustHoverPreviewAskCard`) asked over a window of this app's own — the `Custom Preview` editor's delete-preset confirmation (`custom_preview_settings.rs::delete_selected`), owned by the editor and disabling it for the length of the question. Resets, elevated hand-off warnings and other prompts go through the platform `MessageBoxW` dialogs (`app::dialogs::confirm*`). It is not the details card.

**WebView2 Host Window**:
`RustHoverPreviewWebView` — the browser host window created by the shared WebView2 layer (`webview_preview` + `webview_preview/environment`), used on the hover HTML/SVG/font road and by the pinned Full Mode PDF viewer (`pdf_viewer`).

---

## 2. Hover Preview vs Pin Mode, modes and gates

**Hover Preview**:
The ephemeral preview the Serving Viewer shows for the file under the pointer (or under the keyboard selection, when keyboard ownership is in effect) in a supported listing. It lives in the single **Hover Preview Window**, may wear **Hover Chrome**, ends when the pointer leaves/dismisses, when the folder changes, or when the file is taken up as a pin, and is re-placed on display changes (unlike a pin, which keeps its window and playback). A hover never has a taskbar button, bubble, caption transport strip, or walk state of its own; pinning copies a **Hover Snapshot** and starts Pin Mode machinery. The frozen hover in a pin is not a "hover" anymore.
_Avoid_: Tooltip, preview popup, sticky hover
_See_: `ui/preview_window/hover_session.rs`, `hover_facts.rs`, "Hover pipeline" in `ARCHITECTURE.md`.

**Pin Mode**:
1) The tray submenu (second top-level row after Enable Preview) that holds the pin's own settings: Always on Top (`Enable`, `Shared Across Windows`), Update Preview (`Follow Selection` = `pin_update_enabled`, `Move to Top` = `pin_update_move_to_top`, `On Hover` = `pin_update_on_hover`), Scaling (`Until Resized` default / `Use Scaling Settings`), Navigation (Image/Video/Audio/Others → All Files / Same Category), Minimize (`To Bubble` default / `To Taskbar`), Shortcuts (Global Mode / Explorer Only / In-Focus Only default, Prioritize Shortcuts, Affect Always On Top), Out of Focus (`Nothing` default / `Close`, Affect Always On Top), and QoL (`Plain Right Click Navigates`). 2) The domain of persistent pinned windows, as opposed to Hover Preview. 3) The pin gate state (`pin_enabled`). Do not use "Pin Mode" for the menu value that disables hovers; that is **Pin Mode Only**.
_Avoid_: Pinned preview, sticky mode
_See_: `shell/tray/menus.rs` (`append_pin_*`), `docs/tray.md#pin-mode`.

**Pin**:
(noun) The persistent interactive preview window (one per Viewer process) that remains after the pointer leaves or the listing changes; see Pin Window, Pin State Machine. (verb, "to pin" / **Take-up** / **Promotion**) the act of turning the hovered or listed file into that window via the `pin_key` (default `mouse3,space`). A pin is taken up either from a settled hover or as a **Cold Pin**. Taking up a hover sets `PIN_UP` and enters the pin branch of the preview loop; `hide_preview` is how the hover side closes that pin. A pinned window survives display/DPI changes (`WM_DISPLAYCHANGE`, `WM_DPICHANGED`): unlike hovers, it keeps its window, media, and playback, and is re-boxed on the next tick (`replace_pinned_window`).
_Avoid_: Sticky preview, locked preview, modal preview
_Note_: "Promotion" is also a custom-preview preset field (`promotion_technique`); qualify it when both subsystems are in view.

**Take-up / Promotion / Pin Key**:
Taking a file into Pin Mode. From a hover, the hover's `HoverSnapshot` and `PinInfo` are carried over. A **cold pin** is a pin raised with no hover on screen; `PreviewMode::allows_cold_pin` allows it only in `Both` and `PinOnly` (`COLD_PIN_PROMOTION_OWED` covers a press that arrives while a hover is still settling in `Both`). `PinnedTakeUp` is the state of the take-up in flight. The pin key is `pin_key` (default `"mouse3,space"`), parsed by the same key syntax as `toggle_key`; the tray labels it on **Preview Mode → Pin Mode Only**, e.g. `(Space, Mouse3)`. A press on a file already being installed is dropped (`pin_file_in_flight`) rather than restarting the swap.
_Avoid_: Freeze, pin request

**Preview Mode (tray menu)**:
The tray submenu directly below **Pin Mode** (above **Preview Types**) that controls what the app may show. Values (`preview_mode`): **Both Mode** (`both`, default), **Hover Preview + Promotion** (`hover_promotion` — hovers and promotion of a hover on screen; a cold press with nothing on screen does nothing), **Hover Preview Only** (`hover_only` — no pinning), **Pin Mode Only** (`pin_only` — no hover previews; the pin key pins the file under the pointer, loading when needed). Also holds **Trigger Key** (Enable Trigger Key, Affect Pin Mode, Hold to Disable/Enable) and **Toggle Key** (Toggle Both Modes / Toggle Hover Preview Only default / Toggle Pin Mode Only; greyed outside Both Mode). Changing the mode turns both default gates (`preview_enabled`, `pin_enabled`) back on. Distinct from **Full Mode / Preview Mode** document modes.
_Avoid_: Mode switch menu, solo mode (that is a specific variant)
_See_: `PreviewMode` in `config/config/setting_types.rs`; `docs/tray.md#preview-mode`.

**Solo Pin Mode**:
The state where hover previews cannot open and only manual pinning works: either `Preview Mode → Pin Mode Only` with the pin gate on, or `Both Mode` with `preview_enabled` off and `pin_enabled` on. `solo_pin_mode` in `config.ini` is the **Full Mode in Solo Pin Mode** setting for documents: off by default, so in a solo pin mode new document pins open as a single page unless it is turned on.
_Avoid_: Pin-only flag (the mode vs the document setting differ)

**Hover Gate / Pin Gate**:
Two booleans that stand *after* `preview_mode`: `preview_enabled` (hover gate, default true) and `pin_enabled` (pin gate, default true). `AppConfig::hover_gate_allows` / `pin_gate_allows` / `toggle_key_switch_is_on` combine mode and gate; `toggle_key_target_in_effect` collapses the target in non-Both modes to the only gate present. With the hover gate off, the pin key still pins the file under the pointer. Turning the pin gate off closes any standing pin and prevents new ones. The **Enable Preview** tray row's checkmark is `toggle_key_switch_is_on()` and it names the toggle key.
_Avoid_: Master switch, enabled flag

**Toggle Key**:
`toggle_key` (default `f7`) flips the gate selected by `toggle_key_target` (`hover_only` default, `both`, or `pin_only`; labels Toggle Hover Preview Only / Toggle Both Modes / Toggle Pin Mode Only). It works in every app and is never swallowed, so the program in front still gets the key; holding it counts once. In a mode other than Both there is only one gate and the target row is greyed. Presses arrive through the key watcher (`shell/key_input.rs`) and, when the key is a mouse button, through the mouse hook (`note_toggle_mouse_button`), both through one latch; a missed release is let go by the tick's `resync_toggle_main_down`. See **Enable Preview** in the tray.
_Avoid_: Enable switch, hotkey

**Trigger Key**:
`trigger_key` (default `alt`), `trigger_key_enabled` (default true), `trigger_key_mode` (`disable` default = hold to hide, or `enable` = previews only while held), `trigger_key_affect_pin_mode` (default false; also closes pinned previews in disable mode). A modifier is verified with the **Trigger Chord Latch**: a lone main key does not block or enable previews. The trigger gate is checked inside `allows_previews(trigger_key_down)` and in the hook's sleep path; while a pin is up, the hook sleeps past the trigger gate except for `Update Preview`.
_Avoid_: Modifier key option

**Trigger Chord Latch**:
The keyboard hook's record of a trigger shortcut's main key combined with live verification that all companion modifier keys are also held, preventing a lone main key from falsely blocking or enabling previews. It lives in `shell/key_input.rs`/`app/seam.rs` key counters, not as sticky config.
_Avoid_: Sticky trigger, key bit, modifier cache

**Pin Shortcuts Mode**:
Where the pin key can reach a pin that does not hold focus (`pin_shortcuts_mode`): **In-Focus Only** (`in_focus_only`, default — the pin holding the keyboard, its focused bubble, or a pin following an item focused in a supported listing in front), **Explorer Only** (`explorer_only` — while Explorer or another supported listing is foreground), **Global Mode** (`global` — from any app). A pin raised from a hovered file in a foreground listing still works in `Explorer Only` and `In-Focus Only`. Each mode closes a standing pin on the second press and brings a bubble back where its reach allows. `pin_shortcuts_global_mode_affect_always_on_top` (default true) decides whether an always-on-top pin without focus is reached; a detached window is never reached whatever the row says. Legacy switches `pin_shortcuts_global_mode` / `pin_shortcuts_explorer_only` are kept in sync by migration. The tray labels the Shortcuts row with the pin key (`Shortcuts (Space, Mouse3)`).
_Avoid_: Global hotkeys (specific mode), pin hotkey scope

**Prioritize Shortcuts**:
`pin_shortcuts_prioritize` (default false): makes the pin key the pin's own where a Space shortcut would collide with it (a video's or sound's play/pause, a Chromium document page's Space scroll), disabling that conflict while the pin key is a bound Space. The find bar's and the playlist band's search fields keep typing spaces either way.
_Avoid_: Shortcut priority

**Pin Win Chords**:
`pin_win_chord` (`shell/key_input.rs`): with a focused pin and `Win` held, `Win+Down` minimizes the pin, `Win+Shift+Left/Right` carries it to that display, and other arrow chords are swallowed; counted in `app::seam::PIN_WIN_CHORDS`, not the normal key table.
_Avoid_: Win hotkeys

**Preview Types**:
The eleven enable switches under the tray's **Preview Types** (one gate per `PreviewType`, on by default), in three separator groups: media — Image (`image_preview_enabled`), Video (`video_preview_enabled`), Audio (`audio_preview_enabled`); things read — Text (`text_preview_enabled`), Ebook (`ebook_preview_enabled`), Archive (`archive_preview_enabled`), Document (`document_preview_enabled`); graphics — Vector (`vector_preview_enabled`), Font (`font_preview_enabled`), Design (`design_preview_enabled`), 3D (`f3d_preview_enabled`). One gate covers both the built-in reader and the engine-drawn version: Camera RAW uses Images; Office/LibreOffice use Document; PeaZip uses Archive; Calibre books/PDF pages/comic pages use Ebook. Turning a type off does not erase its extension list; turning it back on restores those files. Changing a gate rebuilds that kind in place (`Refresh`: recomposite for most, full frame rebuild for text) without restarting.
_Avoid_: File type filter, kind list

**Preview Settings**:
The tray submenu below **Preview Types**. Its halves are `General` (listing/dialog switches: Enable in Browse Dialogs = `browse_dialog_preview_enabled`, Enable in Everything = `everything_previews`, Enable in Q-Dir = `q_dir_previews`, Enable in rustyfiles = `rustyfiles_previews`, Enable in Arke = `arke_previews`, Enable in GPUI App = `gpui_app_previews` off by default), `Image` (Apply Metadata switches, Pin Mode Shuffle, Zoom Background), `Video` (Subtitles, Loop, Pin Mode: Pause on Minimize, Shuffle, End of File), `Audio` (Loop, Seek, Pin Mode: Pause on Minimize, Shuffle, End of File, Seek, Playlist), `Text` (Font Size, Markdown, Render HTML, Preview All Extensionless, Don't Preview Secret Files), and `Document` (Pin Mode: Full Mode, Get Focused, Full Mode in Solo Pin Mode). Volume lines are deliberately not here; they live in **Volume** and are built once (`volume_menu`). Rows are generated from one builder per kind (`append_pin_mode_menu`, `append_pause_minimized_item`, `append_shuffle_item`, `append_end_of_file_menu`).
_Avoid_: Per-kind settings, advanced options

**Volume menu**:
The tray's one **Volume** submenu with a `Video` half and an `Audio` half. Each half holds `Normalize (Expensive)` (`normalize_video_volume` for Video, `normalize_volume` for Audio), `Remember Level` (`remember_video_volume`/`remember_audio_volume`, on by default), then levels loudest first. Video starts `0%` (hovered videos silent), Audio `10%`. A pinned item's own volume is the pin's, changing tray settings only when Remember Level is on; a detached window always has its own volume. Volume level rows are built once and hung from the tray (`volume_menu`, `menu_flyout_tier` shares geometry with the pinned sound card's menu).
_Avoid_: Sound settings, loudness menu

**Information menu**:
The tray submenu between **Scaling** and **Background** (`append_information_menu`). It holds **Verbosity → Hover Preview** (`hover_info_mode`: `standard` default, `verbose`, `extremely_detailed` → More Verbose), **Verbosity → Pin Mode** (`pin_info_mode`: `filename_only`, `standard` default, `verbose`), then the hover chrome rows: **Chrome Bar** (`chrome_bar`), **Chrome Bar (Transparent)** (`chrome_bar_transparent`), the **Info Panel** submenu (`Persist in Pin Mode`, `Position`, `Columns → Horizontal/Vertical`), and **None** (default). The panel row is a submenu and carries no command id; the selected style is checked instead of using one radio range with the bars.
_Avoid_: Chrome menu, footer settings

**Timing / Placement / Scaling / Background / Performance / Engine / Components / Custom Preview / System**:
Top-level tray submenus in this order (with **Enable Preview**, **Pin Mode**, **Preview Mode**, **Preview Types**, **Preview Settings**, and **Information** above them; then a separator, `Restore Pin Mode Window` only while a pin is alive, **System**, **Exit** at the end). `Timing` covers Prioritize Keyboard, Hover Delay, Rehover Delay and Settling Delay; `Placement` covers Follow Cursor (default off → Best Position) and Avoid mode (`avoid_mode`: `filename` default, `filename_column`, `details`, `off`); `Scaling` holds Bypass Placement (first row) and the per-kind scales; `Background` holds per-kind backdrops (Image, Vector, HTML, Font, DDS, Design); `Performance` holds Disk Cache (Document/Image/General), Memory (Respect Away Timer, Decode Budget, Image, Animated Image, Others), Explorer Poll (`tick_ms` options 15 default/31/47/63/78), and Hardware Acceleration (MPV Only); `Engine` holds Away Timer, Video Engine, Office Engine, and one TTL list per engine (`Office Engine TTL`, `WebView2 TTL`, `WebView2 PDF TTL`, `MPV TTL`, F3D TTL); `Components` is presence-checked (Videos/Audio/Images/Engines) with `Install` when `winget` exists; `Custom Preview` has `Enable` (`custom_preview_enabled`) and `Edit` (the editor's thread); `System` holds update, startup, elevation, language, theme, Edit Config.ini, and the reset rows; **Exit** is the last top-level row after `System`.
_Avoid_: Settings menu (the whole tray is settings)

**Hover Session**:
The active lifecycle of a single hovered file in a Viewer (`hover_session.rs`), owning the displayed file, its pending replay or failure state, its resolved file assessment, and its layout/scale choices until the file changes, the hover hides, or it is promoted into a Pin. A hover hide clears the session; a replay (config/display change) rebuilds from the stored file and pointer state. It is not the Explorer **Hook Session** (that is the hook loop's sensing state).
_Avoid_: Preview flags, hover bookkeeping, replay slots

**Hover Snapshot**:
The point-in-time assessment of a hovered file's kind, drawing path, measured box, and active scale preferences carried from initial hover layout into Pin promotion so both views agree on how the file is measured and sized. Populated from `HoverFacts`/`head::Facts`; `PinInfo` captures its `PinInfo` facts at take-up from the same store.
_Avoid_: Cached probe, file metadata copy, layout facts

**Hover Facts**:
`HoverFacts` (`hover_facts.rs`) and the `head::Facts` entry keyed by file identity/version. The assessment holds the routed kind, size, modified date, and measured box/orientation; `capture_hover_info` uses it to build the hover's `PinInfo`, and `capture_pin_info` reads it at take-up so no caption read opens the file. Created/accessed dates come from the directory entry: always on a pin capture, and on hover only when the hover had no facts or the mode is More Verbose. `MEASURED_BOXES` and `VIDEO_GEOMETRY_CACHE` hold measured geometry (never measured for the strip; a hover measures once and the pin reads the result).
_Avoid_: File cache, metadata copy

**Bypass Placement**:
`bypass_placement` (default false). A hover-sizing mode that measures a preview against the whole work area and drops `Placement` and `Avoid` rules; it still stays clear of the pointer and lands in the largest pointer-free half of the display. Pins and the pre-preview spinner are unaffected. The layout function is in `ui/preview_window/layout.rs` (`at_the_pointer_corner`, placement `Follow` vs `Best`, `AvoidRegion`).
_Avoid_: Free placement, ignore-avoid mode, full-screen sizing

**Placement / Avoid**:
`follow_cursor` (default false: Best Position; true: follow the cursor) and `avoid_mode` (`AvoidMode::Filename` default: keep clear of the drawn name; `FilenameColumn`: the whole Name column; `Details`: everything the item draws; `Off`: position alone). The hook publishes an `AvoidRegion` and `HoverLocation` each tick; `layout.rs` fits the preview around them. `Bypass Placement` overrides both for hovers only.
_Avoid_: Position rules, collision box

**Hover Timing**:
`hover_delay_ms` (0 default, tray 0–1000 ms), `same_file_rehover_delay_ms` (200 ms — a dismissed hover is not reopened at the same spot immediately), `settling_delay_ms` (0 allows previewing while the pointer moves), `prioritize_keyboard` (true: a stationary pointer does not open a preview while the user is working by keyboard; moving the pointer, wheeling, or changing folders gives control back to the mouse), `tick_ms` (Explorer poll cadence, 15 default). On leave, the preview hides after the hover machine's leave timing; the wheel reopens a suppressed preview and returns control to the mouse. The hook backs off to `HOOK_IDLE_BACKOFF_MS`=120 while nothing is hovered or pinned, woken by the first mouse/key/wheel edge (`HOOK_IDLE_BACKED_OFF`); wait logic is event-driven (`IDLE_WAIT_MS`=1500 with nothing on screen).
_Avoid_: Hover speed, delay settings

**Pre-preview Spinner / Waiting Box**:
While a hover is being read and nothing is ready yet, the preview window shows a spinner/waiting box after `spinner_delay_ms` (`loading_paint.rs`, `WAITING_PREVIEW_HOLDING`, `HOLD_REGION_*`, `WAITING_BOX`). It is affected by placement/avoid rules (unlike bypass placement's pins), and is published in the hold region so picks inside it count as ours and the listing does not treat it as a pick. The loading arc is suppressed over an active film band during a held swap so a slow transition never paints a spinner over moving frames. A refusal shows the failed mark after `FAILURE_MARK_MS`.
_Avoid_: Loading popup, busy cursor

---

## 3. Pinned window behaviour

**Pin Surface**:
The unified boundary through which a Pin's chrome, collapsed bubble, focus handover, and media installation are coordinated without coupling lifecycle decisions to desktop window handles (`PinWindow`/`RecordedPinWindow`, `install_pin_surface`, `FilmSurface` sessions). It is the abstraction that lets tests record a pin without real Win32 windows.
_Avoid_: Pin handle wrapper, window helper, UI bridge

**Pin Frame**:
`PinFrame` (and `pin_geometry.rs`, `pin_resize_probe.rs`): the pin's shape model. A picture frame scales; text reflows at its width; a sound card and a frameless `ffplay` window use an unframed shape. Resize uses eight hit-test bands around the edge (corners wider than sides), excluding the caption band because the caption has buttons. Dragging is a `SetWindowPos` and nothing else — no repaint per frame, no re-probe; a manual drag may go past the display top, keeping a caption's worth of bottom on screen. `PinKeyboard`/`pin_index.rs` handle keyboard geometry (line gutter for text, focus rings).
_Avoid_: Pin bounds struct, window rect helper

**Pin Chrome Strips**:
The painted strips on a pin (`pin_chrome_layout.rs`, `pin_chrome_strips.rs`, `RustHoverPreviewPinChromeStrip`): the **Caption** at the top (file name + detail facts + caption buttons: pin/Always on Top, minimize, maximize, close; the pin mark reflects `pin_always_on_top`, the detach button becomes disabled once detached), the **Transport Strip** for a film/sound (play/pause, previous/next, volume knob, seek bar, time, playlist toggle, 3D/FPS controls where applicable), and the **Text Caret/Finds** strips. Detached state or focus state is drawn from fresh queries, never cached across a detach.
_Avoid_: Toolbar, header frame

**Caption**:
The pin's top caption strip (`text/pin_chrome/caption.rs`, `Caption`, `CaptionStrip`, `Caption::detail`, `CaptionTextLayout`, `caption_text_layout`). Its text is the file name first, then the detail facts after a `·` separator. Layout keeps room for the name, cuts facts with an ellipsis where they do not fit whole, draws no separator when no facts follow (so `Filename Only` is the name alone), and omits facts when the name alone fills the strip. The same layout is the hit test: hovering the facts shows their whole wording in a caption tooltip; hovering the name where facts were cut shows the caption's whole line; a caption narrowed past even its name still answers over the empty title room at its top left. The painter fills the media band for a pinned PDF whose page is Chromium's — the margin between page and frame is the pin's own opaque pixels in the caption's colour, both frame and press claim.
_Avoid_: Title bar (that is the Chrome Bar's hover cousin or the OS frame), header

**Caption Details / Verbosity**:
`pin_info_mode` (Pin Mode verbosity): `filename_only`, `standard` (default), `verbose`. Tray: **Information → Verbosity → Pin Mode**. The hover's chrome bar / Info Panel reads the same `PinInfo` record through `hover_info_mode`: `standard` (category, size, video length, pixel dimensions), `verbose` (adds aspect ratio, video codec, frame rate, average bitrate, image bit depth/pixel format, EXIF line, modified date), `extremely_detailed` (tray **More Verbose**: adds created/accessed dates and metadata rows). For pins: `PinInfo` is captured once at take-up (`capture_pin_info`) and once per swap (`install_pinned_media`), with `refresh_pin_info` filling new facts off the paint when the verbosity moves under a standing pin (it replaces `pin.info` only if the path still matches). `PinInfoMode` formats the caption with captions stripped via `detail_in`; hover formatting uses `hover_facts(mode, captions)` and `detail_items_info_panel`/`info_panel_facts_in` (bare ` · ` joins on chrome bars except `Created <date>`, captions on the Info Panel). Only applicable facts appear; an aspect ratio reduces to `16:9` where readable and spells decimal (`2.37:1`) where the reduced terms are too large. `COMPACT_FACTS` memoizes the bounded metadata read per file version; `VIDEO_STREAM_FACTS` holds codec and pace; `MEASURED_BOXES`/`VIDEO_GEOMETRY_CACHE` hold geometry; the film length comes from `dimensions::video_duration`.
_Avoid_: Pin metadata (that is the Details Card), caption mode

**Caption Text Menu**:
Right-clicking the caption's name or facts opens `PinMenuPage::CaptionText`: **Copy Path**, **Copy Filename**, **Copy Details**, then a separator and the window's own rows (`caption_copy_menu_rows`). Copy Details copies the full detail string (the same road `copy_details_text` uses for the Info Panel); Copy Path quotes like Explorer's Copy as path; Copy Filename is the bare name. The painted strip is keyed beside the title so a mode change repaints it and a stationary one still copies correctly.
_Avoid_: Copy menu, selection menu

**Caption Tooltip**:
`caption_tooltip_text` + `CaptionTextLayout::tooltip_part_at` + `PinTooltip::refresh_with_text`/`PinTooltipAnchor`: a popup showing the whole facts wording, or the whole caption line (name + facts as written) when the name is cut, carried in its own popup so it can be wider than the pin. It is a hover read, distinct from the **Details Card**.
_Avoid_: Title tooltip

**Pin Keyboard / Pin Input**:
`pin_input.rs`, `pin_keyboard`/`PinStep`, `pin_open_key` (default `enter`: opens the pinned file in its default app and closes the pin; a detached window stays open; while a playlist row is selected it opens that file), Escape closes, arrow keys walk when the pin holds focus, Space plays/pauses a sound, `T` toggles embedded subtitles where applicable. A click on a pin gives it the keyboard (`pin_take_focus`); a click on the caption gives arrow keys back to the folder (text caret/selection stay). Key commands are counted through `PIN_KEY_COMMANDS` (13 commands) and `PIN_KEY_COUNTED`; the pin's own key counter is the loop's wakeup. Detached windows are not reached by the tray's shortcut modes; their own keys are routed through their block by `PIN_KEY_PRESSES`/`PIN_KEY_OWNER`/`PIN_KEYS_OWNER` facts.
_Avoid_: Focus hack, keyboard shortcut list (that is a setting)

**Pin Drag**:
`pin_drag.rs`: dragging the caption moves the window via `SetWindowPos`; `begin_pin_drag(..., PinDragAction::Move, true)` from an Info Panel press off text drags the pin and panel together; a drag may carry the window past the top of its display. Dropping files onto a pin (`pin_drop.rs`, `WM_DROPFILES`, `take_files_dropped_even_when_elevated` via `ChangeWindowMessageFilterEx` on elevated pins) swaps the pin to the dropped file(s); a drag outside the window (to Explorer or another app) is left to the source (Explorer's drag), and `PinDrag::delivered` is read off a press counter rather than a message for browser/engine pages.
_Avoid_: Move loop, drag controller

**Pin Walk / Navigation**:
`pin_walk.rs`, `pin_navigation.rs`, `pin_index.rs`. Previous/Next (buttons or arrows) step through the folder where the pin was taken up, in Explorer's current order, never into subfolders, wrapping at both ends, skipping files that cannot be shown, offering each other file at most once. Four anchors (`pin_nav_image`, `pin_nav_video`, `pin_nav_audio`, `pin_nav_others`) each choose **All Files** (`all`) or **Same Category** (`category`; image/video/audio default to category, Others defaults to All). Same Category uses the anchor's broad category (`PreviewType`-style grouping; Camera RAW counts as image, a book as document); All Files can mix kinds. A file picked by the user in the listing is not stepped over and starts a new walk anchored on that file. A kind disabled under Preview Types, or with no engine installed, is skipped. A pin whose file was handed off to another program (`take_pin_handed_off`) suspends previews on the pin-update side and re-takes the anchor from the pointer. Previous/Next work even when Update Preview is off.
_Avoid_: Slideshow, playlist (the playlist is the visible audio list)
_See_: `docs/tray.md#navigation`; `PinNavFileTypes`.

**Playlist / Shuffle / End of File**:
`pin_playlist.rs`, `pin_mode_audio_shuffle`, `pin_mode_video_shuffle`, `pin_mode_image_shuffle` (off by default; forward steps pick a random file of the same kind, Back returns to the previous file; a same-file swap restarts the bar). `Playlist` is the visible audio list band (`PIN_PLAYLIST_BAND`, `pin_playlist_search_up`) with **Always Open Playlist** (`pin_mode_audio_playlist_always_open`, off) and **Camera Follows on Seek** (`pin_mode_audio_camera_follows`, on). `pin_mode_video_end_of_file`/`pin_mode_audio_end_of_file` (`PinEndOfFile`: `Loop` default, `Pause` at the last frame, `Continue` = tray **Jump** to the next file in the walk; shuffle decides random vs adjacent). `pin_mode_audio_seek` and `audio_seek` use `AudioSeek` (`Remember`/`Start`/`Middle`/`Random`); hovered video always starts from the beginning. A walk between two documents navigates the existing viewer (`a_walk_between_documents_keeps_the_viewer`).
_Avoid_: Queue, autoplay

**Update Preview (Follow Selection / On Hover / Move to Top)**:
`pin_update_enabled` (**Follow Selection**, default true): a pin open on a file updates in place when the user clicks or selects another file in that folder (mouse or keyboard); files that cannot be shown leave the current file in place; keyboard following pauses while the pin has focus. `pin_update_on_hover` (**On Hover**, default false): also follow pointer hover. `pin_update_move_to_top` (**Move to Top**, default true): bring the pin to the front of its window band without taking focus from the folder; disabled when follow is off. `pin_swap.rs`/`pin_install.rs`: a swap fits the new file to the window's longest side (`PinnedPreview::bound`) so a portrait pin is not walked down a size at a time; the window stays where the hand put it. A second video is a **held swap** while the new film reaches the screen (`player_swap_wait`, `the_source_is_standing_try`), so the old picture stays up until the new source has taken the picture. `pin_file_in_flight` marks the file being installed; a press on that same file is dropped. Window placement/cold-pin arrival races are closed with `PinPressSnapshot`, `PIN_PRESS_SEQ`/`PIN_PRESS_ANSWERED_SEQ`, and event snapshots.
_Avoid_: Live preview update, sync pin

**Pin Scaling / Double Click**:
`pin_scaling_mode`: **Until Resized** (`until_resized`, default — keep the size the user gave when switching files) or **Use Scaling Settings** (`use_scaling_settings` — fit each new file by its kind's scale). Double-click on a pin: `pin_double_click_reset_size` and `pin_double_click_center` (both true) reset to the kind's scaling size and center on the pin's screen; both can be disabled. Scale preferences are `PreviewScale` (`fit_to_screen`, `fit`, percentages, `screen N` for custom presets); per-kind keys `preview_scale`, `video_scale`, `audio_scale`, `animated_scale`, `ebook_scale`, `document_scale`, `font_scale`, `text_scale`, `design_scale`, `vector_scale`, `model_scale`.
_Avoid_: Resize mode

**Zoom / Zoom Band**:
`pin_zoom.rs`: a wheel notch over a pinned picture is counted by the low-level wheel hook (the same hook that handles text scroll, size, and a 3D model's band; `wheel_input::take_pin_zoom_delta`, `pin_zoom_keep_alive_try`, `PIN_ZOOM_DELTA`, `PIN_ZOOM_REGION`), waking the loop on the count. Bounce parameters `pin_zoom_bounce_ms`, `pin_zoom_bounce_gate`, `pin_zoom_bounce_speed_ms`, `pin_zoom_bounce_power`. Zoomed-out area shows `zoom_background` (default Black; transparent pictures keep `image_background`). A settled zoom load is **not remembered** (`remember = false` from `PinRelayoutRoad::Zoom`): while the larger frame is on screen every smaller zoom box is already covered (`box_is_covered`), so storing one frame per notch would be dead weight. Zoom scaling uses one column map, SSE4.1, and physical cores (see "Zoomed band" in `ARCHITECTURE.md`). A PDF is not a kind the wheel zooms (`pin.zoom` is `None`).
_Avoid_: Magnify, image zoom cache

**Pin Resize / Relayout**:
`PinFrame` + `take_pin_relayout` + `replace_pinned_window`: a box change re-measures and repaints; a manual drag defers re-maximizing; a display change re-boxes the pin for the new display (clamped to destination work area, caption/transport re-measured at destination DPI, a maximized pin re-maximized in new room). A stretched animation frame is installed only when it is the frame the picture is on, to avoid a stutter on every pulled edge.
_Avoid_: Repaint tick, resize handler

**Minimize (To Bubble / To Taskbar)**:
`pin_minimize_to` (`PinMinimizeTo::Bubble` default or `Taskbar`): where the minimize button puts the pin; the two are one of two, never both. `pin_pause_video` and `pin_pause_audio` (**Pause on Minimize**, each on by default, under Preview Settings → Video/Audio → Pin Mode) say whether a film/sound pauses on minimize and resumes from the same second. A film bubble keeps showing the film or its paused frame; a film pin put away into the taskbar minimizes its host after hiding the DWM source; a pin minimized to taskbar shows the app's own button named for the file, with Previous/Play/Pause/Next in its hover preview for video/audio. While minimized either way, new hover previews are held back until the pin is restored. A collapse parks media as `BubblePause` (still considered alive by `pin_media_is_alive`); restoring puts it back (`settle_bubble_playback`, `placed_pin_box`, `PIN_BUBBLE_CARRIED`). `Restore Pin Mode Window` brings it back from either state (or from behind another window) through the Seam (`PreviewMessage::PinRestore`, `pin_lifecycle::restore_the_pin_from_the_tray`, with `AllowSetForegroundWindow(ASFW_ANY)` given before the ask).
_Avoid_: Tray minimize, hide pin

**Always on Top / Shared Across Windows**:
`pin_always_on_top` (default true): pins stay above other windows; the caption's pin mark changes the same setting; off lets pins be covered. `pin_always_on_top_affect_detached_window` is the tray's **Shared Across Windows** (renamed from **Affect Detached Window**, key unchanged; default false). On: Always on Top applies to detached windows too. Off: each detached window keeps the answer it was detached with, and its caption mark or the tray row moves that window alone (`pin_always_on_top_for`, `app::detach::detached_always_on_top`). The preview window drops `WS_EX_TOPMOST` while the setting is off; a focused detached window beside hovers keeps hover previews working behind it (see "Keep hover previews working behind a focused detached window" in `ARCHITECTURE.md`). **Every pin also gets the app's taskbar button while open** (not `pin_minimize_to`'s stand-in), including always-on-top and detached pins.
_Avoid_: Topmost toggle, affect detached window (old label)

**Out of Focus**:
`pin_out_of_focus` (**Nothing** default, or **Close**): what a normal (non-detached) pin does when it loses focus. `Close` closes it on the focus loss or on the first press outside every window of ours (a listing pick or toolbar press included); it never closes on a collapsed bubble, a taskbar-minimized pin, or a detached window, and never on the pin-key press that created it. `pin_out_of_focus_affect_always_on_top` (default false, greyed unless Close) extends closing to always-on-top pins.
_Avoid_: Auto close, focus loss behavior

**Band / Band Flip**:
The z-order band a pin lives in is managed by `window_state.rs`: `a_press_puts_us_behind` (from `wheel_input::note_a_press`) puts a standing window of ours behind the window a press landed in, and `take_the_band_and_give_it_back` lets a non-running page/pin be raised without foreground. A press on a pin's own menu or bubble is the pin's, not the listing's. `PinNoPick` on a desktop frame gives the band back rather than lowering a pin behind the wallpaper (`PIN_BEHIND_ASK`, `PIN_BUBBLE_CARRIED`). `Remove from the pin keyboard`/`a_press outside` rules are gated per the pick judgments; see **Picks**.
_Avoid_: Z-order hack, always-on-top band

**Document Full Mode / Preview Mode (two PDF roads)**:
`pdf_full_mode` (**Preview Settings → Document → Pin Mode → Full Mode**, default true): pinned PDFs and documents converted whole open in WebView2's PDF viewer (scrolling, search, selection, zoom) — Full Mode. Off (or **Preview Mode**) shows the same single page a hover shows. `pdf_autofocus` (**Get Focused**, default true, disabled when Full Mode is off): the PDF viewer gets keyboard focus when a pin appears/resumes; off keeps arrow keys walking the folder while the wheel still scrolls the page. `solo_pin_mode` (**Full Mode in Solo Pin Mode**, default false) forces new document pins in a solo pin mode to Preview Mode. The setting affects new pins only; an open pin (including a detached one) can switch modes from its own menu (`149408c6`). **A pinned page is never rasterised**: the load answers the kind and a one-pixel frame; Chromium draws the page. Books (whole PDF from Calibre) and ONLYOFFICE/ArtCraft/LibreOffice/Microsoft Office whole conversions join the Full Mode road through `pdf_viewer::viewer_pdf_for`/`chromium_draws` (the `-full` cache name in `document_cache::whole_engine`); Microsoft Office pins stay single-page for hover/first page and commission a whole-document PDF on pin request. A walk between two documents keeps the standing viewer and navigates it (`Host::navigates_to`); one pin holds one document of one kind at a time (`Seat::replaced_by`, `Command::Open`). A viewer that never commits within its 15 s navigation bound is closed, leaving the pin's frame around nothing (`Seat::placed`, `Life::navigated`).
_Avoid_: PDF preview mode, fullscreen mode

**The Page Road**:
The road for pinned documents, specimens, and HTML pages (`pin_page_thumbnail.rs`, `webview_preview`'s `Host`): one source, one registration, like the film road. **The page is the pin's picture** unless it is a running interactive page: `a_running_page_holds_the_band` is `webview_preview::the_shown_page_runs` (`SHOWING && RUNNING_DOCUMENT`, two atomics read without the engine lock); a running page keeps a top-level window in front of the pin, is clicked into, and its band is a hole (a press belongs to Windows). Every other page is placed once at the band (`Host::put_window`) and only moved after (`SWP_NOSIZE | SWP_NOZORDER`), styled `WS_EX_LAYERED | WS_EX_TRANSPARENT` at `SOURCE_ALPHA` on every placement, and sampled from its client area. HTML is only interactive when `render_html` is on; SVG and fonts are always drawn as pictures. A hover's late hide must not take down a page a pin stands on (`take_the_hover_down`).
_Avoid_: Web preview road, PDF road (the PDF pin road uses the same Host but has its own Full Mode rules)
_See_: "The page road" and "Two PDF roads" in `ARCHITECTURE.md`.

---

## 4. Information chrome, caption and Info Panel

**Hover Chrome**:
The optional strip a hover preview wears: an opaque **Chrome Bar**, a translucent **Chrome Bar (Transparent)**, an **Info Panel**, or **None**. It is painted in its own click-through layered popup (`RustHoverPreviewHoverChrome`, `hover_chrome.rs`) fitted around the preview's planned box rather than inside the preview's window. `hover_chrome_bar` parses `chrome_bar`/`bar`/`opaque`/`normal`, `chrome_bar_transparent`/`transparent`/`translucent`, `info_panel`/`preview_footer`, `none`/`off`/`disabled`; default is `None` (`DEFAULT_HOVER_CHROME_BAR`). Choosing Persist in Pin Mode or any Position/Columns row also sets `hover_chrome_bar = InfoPanel`. The style is shown in the tray's **Information** menu.
_Avoid_: Hover header, footer strip, preview toolbar
_Note_: `Preview Footer` is the earlier name (see entry); old `preview_footer_*` keys still parse.

**Chrome Bar (opaque)**:
A normal opaque title bar above a hover preview, without buttons; it takes rows from the preview box, reducing the space for the preview (layout must re-run when the style changes, so the viewer's `ConfigChanged` reload replays the hover on screen). Its caption text uses the same `PinInfo`/`hover_facts` facts with bare ` · ` joins.
_Avoid_: Title bar, caption (caption is the pin's strip)

**Chrome Bar (Transparent)**:
A translucent version of the pin's chrome bar, without command buttons, drawn over the top of the preview without shrinking it. Its transparency is `hover_chrome_transparency` (hand-edited 0–100, default 25, clamped on read); only the translucent bar reads it.
_Avoid_: Glass bar, overlay bar

**Info Panel**:
The themed panel that says a file's name and verbosity-dependent facts with captions (`Kind: Image`, `Modified: …`) beside or around a hover preview, and — with **Persist in Pin Mode** — beside a pinned window whose text can be selected, copied, and dragged by. On hover it is part of the **Hover Chrome** popup; the layout reserves room for it (`apply_info_panel_layout`) instead of covering the file, so the preview scales alongside. A side panel narrows columns when space is tight and then shrinks the preview, never pushing the preview onto the pointer (fixed side panels fit that way). `hover_info_panel_position`: `best` default, `top`, `bottom`, `left`, `right`. `hover_info_panel_horizontal`: `single_line` default, or one to five columns (applies above/below). `hover_info_panel_vertical`: one to five columns only; `for_vertical` turns a hand-written `single_line` into `one_column`, and the tray lists only `InfoPanelMode::VERTICAL`. Selecting the panel row in the tray makes it the hover style; it is not a separate switch.
_Avoid_: Footer, metadata sheet, details sidebar
_See_: "Information chrome and the Info Panel" in `ARCHITECTURE.md`; `text/pin_chrome/info_panel.rs`, `pin_info_panel.rs`, `hover_chrome.rs`.

**Preview Footer**:
The earlier name for the Info Panel (`preview_footer`, `preview_footer_single_line`, `preview_footer_two_columns`, …). A file from that build that put a mode directly in `hover_chrome_bar` still parses as `InfoPanel` and settles both sides' modes (`hover_info_panel_horizontal` to that mode, vertical through `for_vertical`). Do not use "Preview Footer" for new work.
_Avoid_: Info Panel (when you mean the legacy key spelling)

**Persist in Pin Mode**:
`hover_info_panel_persist_in_pin_mode` (default false): when on (and `hover_chrome_bar == InfoPanel`), the Info Panel stays with the pin and follows updates. Turning it on turns the hover Info Panel on. The **handover** keeps the panel's place filled: `hover_chrome::hand_over_to_pin` sets `INFO_PANEL_HANDOVER` and leaves the hover strip standing until `pin_info_panel::sync` calls `finish_handover()` once the pin's own painted and shown panel replaces it, so no desktop frame flashes through. The panel's selection is forgotten when it hides, is recreated, or its text changes (`forget_selection`); a left press off the text clears selection and starts a pin move drag; a right press opens the pin menu at `PinMenuPage::InfoPanel` with **Copy Details** above the pin's rows (`INFO_PANEL_MENU_ROWS`, disabled when details are empty). `Ctrl+C` is polled only when the pin is focused, the find bar is closed, a non-empty selection exists, and a fresh `VK_C` press is seen (`copy_requested`, `copy_selection`, `text_selection::write_clipboard_text`). The panel stays solid through the handover (`35c790ac`).
_Avoid_: Sticky footer, pinned details card

**Hover Info Mode / Pin Info Mode**:
See **Caption Details / Verbosity**. Tray labels: **Information → Verbosity → Hover Preview** (Standard/Verbose/More Verbose) and **Pin Mode** (Filename Only/Standard/Verbose). Keys: `hover_info_mode` (`standard`, `verbose`, `extremely_detailed`), `pin_info_mode` (`filename_only`, `standard`, `verbose`). `PinInfoMode` was moved here from `Pin Mode → Info`; hover says facts in the chrome bar/Info Panel, the pin in its caption.
_Avoid_: Caption verbosity, info level

**Readable Contrast Palette / Atom Themes**:
Info Panel captions and values are coloured from the active theme (`text/pin_chrome/primitives.rs`, `ChromePalette`) with readable contrast (Atom One Light captions use dark red/cyan-blue; values red-orange etc. from commits `097bd249`, `bee9cc00`, `1ce50fc9`, `ccb6f0bb`). Themes are `.tmTheme` files in the `theme` folder plus built-in Atom One Light and One Dark Pro (`theme` = `light`, `dark`, or `custom:<name>`). Changing a theme never changes geometry; a failed file theme paints with the default while the chosen name stays in `config.ini` (`text_theme::loaded`).
_Avoid_: Info panel colour constants (use palette names)

---

## 5. Explorer sensing, listings, and picks

**Explorer Hook**:
The sensing loop in `shell/explorer_hook/*.rs` (mouse/keyboard low-level hooks plus UI Automation / Shell COM polling on the hook thread, not joined because it blocks in Shell). `tick_ms`/`explorer_pace`/`ExplorerState` set the pace. It finds listing windows (CabinetWClass/ExplorerWClass, with a multimonitor rule), the item under the pointer, the hovered item box, folder-change suspension, scroll state, and page-drag state. Backs off to `HOOK_IDLE_BACKOFF_MS`=120 while nothing is hovered or pinned, woken by the first mouse/key/wheel edge; display changes are noted by the tray window and taken once (`note_display_change`); `selection_events` is a dedicated out-of-context `SetWinEventHook` thread publishing `SELECTION_EVENT_TICKET` when a listing's selection/focus changes. It publishes `HoverLocation`, `AvoidRegion`, the pointer-item box, the media press, the page drag, and pin-front facts, and reads the preview surface, hold boxes, and a pin's buttons from the Seam.
_Avoid_: Explorer watcher, polling thread (it is hook + poll)

**Hook Session**:
The owned sensing state of the hook loop (`shell/explorer_hook/hook_session.rs`): active mouse and keyboard hovers, hovered item bounds, folder-change suspension gate, scroll tracking, keyboard ownership, and `engine_page_drag` state. Explicit atomic reset transitions (`reset_for_env_change`, `reset_for_hold_back`, `reset_for_pin_resume`, `reset_for_focus_loss`, `reset_for_folder_change`, `reset_for_history_nav`, `reset_for_activation_key`, `reset_for_preview_hover_dismiss`) clear dependent fields atomically so stale state cannot survive a reset. A keyboard action and a mouse action are ticket-stamped (`LAST_KEYBOARD_ACTION`, `LAST_MOUSE_ACTION`, `INPUT_ACTION_TICKET`).
_Avoid_: Loop locals, hook flags, polling state

**Single-Tick Pointer Reading**:
One consistent capture of cursor position, display scale, and window under the pointer taken once per tick and shared across hover sensing, Pin follow-up logic, and layout/placement. It is the rule that keeps the pointer read atomic against display changes and pin movement (see `HoverLocation`, `pointer.rs`, `displays.rs`).
_Avoid_: Double cursor read, fresh hit test, pointer re-poll

**Listing**:
Any file view the app can preview in: an Explorer folder window, a standard Windows Open/Save **file dialog** (`browse_dialog_preview_enabled`), **Everything** (`everything_previews`, rows with no folder path cannot resolve), **Q-Dir** panes (`q_dir_previews`), GPU-drawn managers **Arke** (`arke_previews`), **rustyfiles** (`rustyfiles_previews`), other **GPUI apps** (`gpui_app_previews`, off by default because the class is shared by all GPUI apps such as Zed), and **Desktop icons** (`SHELLDLL_DefView`/`SysListView32` under `Progman`/`WorkerW`, `desktop_class_matches`, `desktop_listing_matches`; no separate switch, gated by the general UI; with Show desktop icons off the hidden list is no listing: no preview, count, or wake). Each kind is a predicate in `a_listing_is_previewed` (`a_dialog_is_previewed`, `an_everything_is_previewed`, `a_q_dir_is_previewed`, `an_arke_is_previewed`, `a_rustyfiles_is_previewed`, `a_gpui_app_is_previewed`), published as a Seam fact (`BROWSE_DIALOG_PREVIEWS`, `EVERYTHING_PREVIEWS`, `Q_DIR_PREVIEWS`, `RUSTYFILES_PREVIEWS`, `ARKE_PREVIEWS`, `GPUI_APP_PREVIEWS`). Class checks stay settings-free because they run inside `WH_MOUSE_LL`/`WH_KEYBOARD_LL` callbacks that may take no lock; the setting is read later in the preview decision.
_Avoid_: Explorer only, file list sources
_See_: "Explorer hook" and "Other listings" in `ARCHITECTURE.md`; `shell/explorer_hook/{desktop,everything,q_dir,file_dialog,arke,other_manager,list_view,resolver}.rs`.

**Desktop Listing**:
The desktop's icon view (`shell/explorer_hook/desktop.rs`). Rows come from the cross-process `LVM_*` reader (`list_view.rs`), and a row becomes a file through `IFolderView2::GetItem(index)` → `SIGDN_FILESYSPATH` from the desktop Shell view found with `IShellWindows::FindWindowSW(CSIDL_DESKTOP, SWC_DESKTOP)` (the desktop is not in `IShellWindows`' enumeration). Pointer, keyboard focus, and selection ask the list directly; the place is the desktop frame. The desktop counts as a reachable listing so the hook keeps probing while only the desktop is visible. `desktop_listing_matches` gates every desktop road; `PinNoPick` on a desktop frame gives the band back instead of lowering a pin behind the wallpaper.
_Avoid_: Wallpaper icons, desktop folder

**Q-Dir Listing**:
Q-Dir's frame class prefix is `ATL:` alone (`q_dir_class_matches`), never the hex address after it (that shifts with ASLR/updates). A frame is one place with four panes; the list is found from the item's or point's own window (`the_q_dir_list_of`, `the_q_dir_list_under`: visible `SHELLDLL_DefView` → `SysListView32` with room to draw a row), never "the first list in the frame". Rows come through `list_view`'s `LVM_*` reader; the folder comes from the visible `Edit` in the list's own `#32770` (memoized per list, `FOLDER_PROBE_MS`), and the file from `row_file_in_folder` (cell 0 display name joined to that folder; hidden extensions and plural stems refuse; absolute cell 0 is taken as-is). Keyboard pane is `q_dir::focused_list` via `GetGUIThreadInfo` on Q-Dir's own thread. UI Automation is never used for Q-Dir.
_Avoid_: Multi-pane Explorer

**GPU-drawn Listings (Arke, rustyfiles, GPUI)**:
Rows are drawn by the app and exposed through AccessKit's Windows UIA provider; `ElementFromPoint` and the row walk are the same as a dialog's, and the folder the window shows turns a row into a file. Arke class `ArkeWindow` (`arke_class_matches`; UIA plus Arke's integration API fallback when breadcrumbs cannot resolve; search selection gated to the focused pane). GPUI class is shared (`Zed::Window` for stock GPUI and older rustyfiles, `GPUI::Window` for rf-gpui and rustyfiles 1.3+; `GPUI::PlatformWindow` is GPUI's hidden platform message window and not a drawn window), so the process image (`window_process_image_matches`, `rustyfiles.exe`) distinguishes rustyfiles from other GPUI programs. Process lookup is one `OpenProcess` + `QueryFullProcessImageNameW` into a stack buffer (no lock, no allocation, callable from a low-level hook). rustyfiles split windows resolve the active pane; keyboard selection is read from its ListBox Selection pattern (`d0c5aad2`).
_Avoid_: GPU apps, custom file manager

**Picks (press judgments)**:
The four judgments that decide what a press or click means for a standing pin (`shell/explorer_hook/{input,main_loop,pin_front,window_state}.rs`): a gesture is two presses inside `GetDoubleClickTime`; an unanswered place carries its baseline; a press is a pick only where `press_is_a_listing` (window is Explorer's or ours, still there, not menu-popup chrome — current or previous tick) and `press_is_on_the_pin`/`press_is_the_pins_own_gesture` takes a press inside the pin's own box or read on the tick that box moved as the pin's (neither a pick nor a no-pick); a click read through own windows (`is_our_own_window` = preview, engine HWND/children, pin's own menu) else the focused item in the click's own place. The click is the mouse hook's event (`note_a_click`, `click_ticket`, `click_point`, `CLICK_TICKET`, `CLICK_POINT`, `CLICK_OUTSIDE_OURS`, `PRESSES_ELSEWHERE`) rather than a polled button bit, so a press from before the pin opened is baselined out and a fast scroll after the click cannot swap the row it named. A press on the pin's own menu (`note_pin_menu_pressed`, `press_is_on_the_pins_menu`) or on the bubble is the pin's. A press on a listing behind a following pin is answered by the pick road, not by `a_press_puts_us_behind`. A click that answers nothing is held and re-asked while the pointer stays put, and given up when our own window moves (`preview_window_rect`). Cold-pin promotion has its own press snapshot and owed flag (`COLD_PIN_PROMOTION_OWED`, `PinPressSnapshot`, `requeue_presses`).
_Avoid_: Click detector, pin hit test (that is just the point-in-box part)

**Selection Event Ticket**:
`SELECTION_EVENT_TICKET` (`seam::RunFact<AtomicU64>`), bumped by the out-of-context `SetWinEventHook` thread on a listing's selection/focus changes. The preview loop drains it on each tick to wake pinned **Follow Selection** updates without polling; a selection event and the pick event are separate signals so the pin reacts to the selection even if the click itself was handled as a take-up.
_Avoid_: Selection counter, focus event

**Focus Probe / PIN_LISTING_ITEM_FOCUSED**:
The hook publishes `PIN_LISTING_ITEM_FOCUSED` (from the focus probe and the press answer) so a pin following a listing knows whether an item is focused in the file view in front: a listing's toolbar, navigation pane, address/search bar, title bar, or an empty folder is not an item. `pin_update_enabled` follows mouse and keyboard picks alike. rustyfiles' ListBox Selection pattern provides its keyboard selection; Q-Dir reads the focused pane's list via `GetGUIThreadInfo`; the desktop asks the icon list directly. `PIN_KEYS_VIDEO`/`PIN_KEYS_OWNER`/`PIN_KEYS_TOPMOST` and `PIN_FOLLOWS_THE_LISTING` publish the key-routing picture from the same tick.
_Avoid_: Focus tracking flag

**Wheel Input**:
`shell/wheel_input.rs` (lives in the Viewer process with the preview it serves). `WH_MOUSE_LL`; wheel ticks are published in the run's facts (`app::seam::WHEEL_TICKS`) because the loop that reads them is the tray's. A notch scans blocks only while a wheel region is published (`app::seam::a_wheel_region_is_published`, one bit per block set by the publish). It counts and swallows a text scroll's notches, a pinned picture's zoom notches, and a pin's volume notches for their owners; pin presses when `pin_key` names a mouse button (`note_mouse_button`); and left/right presses outside every window of ours (`note_a_press` → `window_state::a_press_puts_us_behind`), except a press in a listing behind a following pin which the pick road answers.
_Avoid_: Wheel hook, scroll handler

**Cloud Files / Read Guards**:
`shell/cloud_files.rs` marks placeholder/cloud files so a hover can settle on the icon and not force a download; read guards in `formats/content_type.rs` (`Probe`, `Content`), `formats/head.rs` (`Facts`), and `formats/secret_files.rs` (`is_secret_file`) refuse or bound reads before a decoder opens a file. `text_dont_preview_secrets` (default true) refuses credential/secret files (`.env` variants, private keys, credential stores, VPN/password DBs, credential folders such as `.ssh` or `.aws`); public keys (`*.pub`) and templates (`.env.example`) still preview. `text_show_extensionless` (default false) allows no-extension files as text (built-in names such as `LICENSE`/`Makefile` always apply; folders never preview as text). `excluded_extensions` is the global veto (see entry) checked before opening or probing.
_Avoid_: Security filter, download guard

---

## 6. Preview pipeline: routes, kinds, and readers

**PreviewType (Kind)**:
The eleven kinds used for gates, categories, and scaling: Images, Videos, Audio, Text, Ebook, Archive, Document, Vector, Font, Design, Models (3D) (`PreviewType` in `config/config/setting_types.rs`; gates are `*_preview_enabled`, Models uses `f3d_preview_enabled`; labels come from `kind.*` translations). `kind_of`/`kind_of_name`/`named_as` classify files by list/extension, then content. A kind is a gate and a grouping; the actual drawing road is the **Route** and the **MediaType**. Camera RAW uses Images; Office/LibreOffice use Document; PeaZip uses Archive; Calibre books, PDF pages, and comic pages use Ebook.
_Avoid_: File type (ambiguous with extension), MIME type

**Route / Routing**:
`formats/routing.rs`: the ordered decision that maps a file to its reader or engine and a drawing road. Order: `excluded_extensions` (global veto, checked first before open/probe) → enabled custom presets (highest in `custom_preset_order` wins when two claim an extension) → list sections (17 `LISTS` rows in `formats/lists/list_store.rs`: `[image]`, `[vector]`, `[design]`, `[font]`, `[audio]`, `[video]`, `[ffmpeg]`, `[archive]`, `[office]`, `[ebook]`, `[libre]`, `[magick]`, `[peazip]`, `[calibre]`, `[f3d]`, and two `[text]` rows) → content sniff (`content_type::Probe` magic bytes). A route is a `Route` struct: `content` (what the bytes say), `named` (the kind the name's lists claim), `page` (`Page`, the ebook half), `drawing` (`Drawing`, the vector half), and `drawn_by` (`DrawnBy::Native(NativeJob)`, `MediaEngine`, `Card`, `WebView(WebPage)`, or `Nothing`). Each kind's `PreviewType` gate is checked inside routing, so a kind switched off yields no route (`PreviewType::enabled_in`). A hand-edited list is repaired by `repair_older_lists`; invalid entries are dropped.
_Avoid_: Format dispatch, loader table

**excluded_extensions / Exclusions**:
Global deny list in `[settings]` under the hand-edited `; Exclusions` heading (`("Exclusions", &["excluded_extensions"])` in `SETTING_GROUPS`, after `Custom Preview` and before the list sections; `AppConfig::excludes`). Default empty; no tray row. It overrides every type's extension list, every custom preset, and file content. An excluded file is rejected before it is opened or probed. Entries are case-insensitive, may have a leading dot, and may contain a dot to match the end of a file name (`tar.gz`); a bare entry matches the file's last extension (`archive_formats::claims_in`). Invalid entries and duplicates are removed (`sanitize_archive_extension_list`). The alias `exclude_extensions` is accepted and rewritten as `excluded_extensions`. **Reset to Recommended Settings keeps this list.**
_Avoid_: Blacklist, block list

**Reader vs Engine**:
A **Reader** decodes/parses in-process (WIC, DDS/BCn, RAW preview, WebP/JXL, HEIF sequence, PDF page reader, text preview, archive listing, SVG sizing/font parsing, comic, EPS, project image, tone map). An **Engine** is an out-of-process program or embedded browser used where in-process is insufficient (ImageMagick, PeaZip, Calibre, LibreOffice/Office COM/CLI Office/ArtCraft, mpv/ffplay, F3D, WebView2). Engine launches go through `engine_processes` and `engine_supervisor` rules (hidden `CREATE_NO_WINDOW`, NUL stdio handles, job object, give-up timeout, strict budget capture, staged-file cleanup); readers run on the preview thread or bounded worker threads with read guards.
_Avoid_: Renderer (for engines), decoder (for engines)

**Probes and Negative Memos**:
`content_type::probe`, `head`, `audio_formats`, `animation_frames`, `text_preview::document`, `text_paint`, `archive_listing`, `pdf_preview`, `comic_preview`, `eps_image`, `project_image`, `video_player::playback`, `video_probe`, `document_cache::SIZES`, `imagemagick_render`, `peazip_render`, `office_render::worker`, `pin_chrome::transport` share `cache::BoundedCache<K, V>`. Probe memos include `ProbedGeometry` (`Measured`/`Unmeasurable`), `video_player::plays`, `audio_track::{Probed, Track, gain}`, PDF/SVG size, font parse, archive listing, `.none`/refused markers. A negative answer is cached as deliberately as a positive one: an unplayable video costs one `ffprobe` per app life. Refusal clocks differ: Office document refused 2 minutes (the user may install something), engine-refused for the whole run, WebView failure 1 minute; browser `note_unanswered`. **Resume from sleep gives per-file marks back** (`video_player::clear_playable`, `imagemagick_render::clear_refused`, `peazip_render::clear_refused`; Calibre `.none` marks live on disk with a 2-minute age and are left to expire) because an answer given while the device/codec/GPU was going down describes the suspend, not the file.
_Avoid_: Cache of failures, negative cache (say "refusal mark" or "memo")

**Head / Facts**:
`formats/head.rs`: the cheap per-file assessment done before any decoder opens a file — file identity (`head::Key`: path, length, modified time), extension/name match, magic sniff, kind, and the `head::Facts` entry (size, modified date, measured box where cheap). `HoverFacts` uses it; `PinInfo` capture reuses it. It never opens the file for caption facts.
_Avoid_: File header (that is a byte format), metadata (that is `formats/metadata`)

**The Text Road**:
`text_formats.rs`, `readers`/`text_preview`, `text_paint`, `text_caret`, `text_find`, `text_find_field`, `text_selection`, `pin_chrome` text metrics. Text previews include Markdown rendered or source (`markdown_mode`), `.htm`/`.html` as a page when `render_html` is true (else as text), and archive lists (which follow `text_font_scale_percent`). A pinned text page has a caret (click inside), selection, `Ctrl+A`/`Ctrl+C`, `F3` find bar, `Page Up/Down`, `Home/End`, `Ctrl+arrows`; `text_scroll_far_edge_grace_pixels`, `PIN_TEXT_SIZE_DELTA`, `TEXT_SCROLL_DELTA`/`TEXT_SCROLL_REGION`, `TEXT_SIZE_REGION`; `Text Measurement Seam` (see entry) measures runs without a real DC. A pinned text page is interactive (its band is the page's, like a running HTML page) and a click on its caption returns arrows to the folder while the caret/selection stay.
_Avoid_: Source viewer, editor (it is read-only)

**The Image Road**:
`formats/image_format.rs`, `readers/{wic_image,raw_preview,dds_image,bcn,webp_image,jxl_image,heif_sequence,psd_image,metafile_image,project_image,tone_map}`, `image_cache.rs`, `picture_resize.rs`, `pixels.rs`, `animated.rs`, `formats/metadata.rs`. Decoded frames live in the shared image cache (`image_cache_mb`, one pool for hovers and pins, keyed by file/version/px, LRU trim, oversize uncached; `box_is_covered` avoids re-decoding a smaller box already covered by the frame on screen). **picture_resize**: 8-bit pictures resample through this crate (Triangle weights, same order, f32 accumulation, same rounding, one destination row at a time into the BGRA frame) instead of `image::imageops::resize`'s `Rgba32FImage` intermediate; 16-bit/float pictures still take `image`'s road. **Orientation map**: an EXIF-turned picture is read through the orientation's inverse map inside the same vertical pass (flipped/transposed/rotated; direct oriented copy when the box is the picture's own size), so no second native-size copy exists beside the decode (`9bbbfd8b`). **sRGB identity profile**: an embedded ICC profile that transforms every colour of a 32-cube to itself keeps the decoded pixels instead of paying WIC's copies. **Animation**: GIF/WebP/APNG frames share an animation budget (`animated_webp_budget_mb`, `animated_fps_max`, `webp_playback_fps`); `GifCanvas::dispose` handles background/previous disposal so moving shapes leave no smear; a pinned animation decodes from the place the animation is at, not from frame 0. **HDR**: tone map curve/exposure (`hdr_tone_map`, `hdr_exposure`). **Metadata families** (`metadata_exif` on, `metadata_iptc`, `metadata_xmp`, `metadata_c2pa`, `metadata_icc`, `metadata_maker_notes` off): only EXIF/XMP orientation and ICC-to-sRGB conversion change pixels; changing EXIF, XMP, or ICC clears the relevant cached image; C2PA is shown, not verified.
_Avoid_: Bitmap cache, image loader

**The Film Road (video)**:
`video_formats.rs`, `ui/preview_window/{video_playback,video_launch,video_probe,video_retire,video_hw,engine_render,ffplay_window,mpv_ipc,mpv_resident,pin_playback,pin_film_host,pin_film_thumbnail,hover_film_host,film_surface,playback_trace}.rs`. Three player roads (`VideoRoute::{MediaEngine, Ffplay, Mpv, NoPreview}` from `video_engine`/`video_engine_fallback`):
- **MPV**: a window of its own, wired by IPC (`mpv_ipc.rs`), optionally kept warm as a **Resident** (`mpv_resident.rs`, disabled by `RHP_NO_RESIDENT` in the environment; default road loads hovers on the one warm mpv). `video_engine` values `Best`/`Mpv`/`Native`/`Ffmpeg`/`Hybrid`: `Best` = mpv wherever installed, else the machine's own answer (the media engine for a film at or under `VIDEO_FFMPEG_ABOVE_PIXELS` = 3.2 MP, and ffplay for a larger or unmeasured film when FFmpeg is installed); `Mpv`/`Native`/`Ffmpeg` = that engine alone; `Hybrid` = the size rule without mpv. `video_engine_fallback` (on by default) lets a chosen engine that cannot play the file fall through to allowed others (a chosen MPV may try both; Native and FFmpeg may try each other).
- **FFmpeg**: `ffplay`, windowed, relaunched per film (no resident), piped stderr only when a reader exists (trace or guard), `-nostats` on verbose traced launches.
- **Native**: the Windows media engine drawn into the hover/preview window's own frame (`MediaFoundation`/WMF path; `video_hw_accel` controls mpv hardware decoding only, and reads off without mpv).
For a **pin**, the `Film Host` (DWM thumbnail host) composites the player's window: `pin_film_host`, `film_surface` (`FilmSurface`, `FilmHostSession`, `HostGuard`, `ThumbnailGuard`) guarantee 1:1 HWND and thumbnail teardown. On hover, `hover_film_host` does the same for the hover window. WGC/DWM thumbnails are used instead of capture because a GPU-drawn window captured with `PrintWindow` would be black. DWM thumbnail registration is the **dc** road; a film pin put away to the taskbar is its host minimized and the taskbar still is composed over the host.
Sound-related film controls: `video_volume` (0% default), `video_loop`, `video_subtitles`, `TEXT`/`T` subtitle toggle, `pin_mode_video_end_of_file`, `pin_mode_video_shuffle`, transport strip.
_Avoid_: Video player (the noun engine is mpv/ffplay/media engine), DWM cover (say DWM thumbnail/host)
_See_: "The film road", "Audio guard", "mpv has a pipe", "Player ownership" in `ARCHITECTURE.md`.

**The Audio Road (sound card)**:
`audio_formats.rs`, `ui/preview_window/{audio_engine,audio_guard,audio_meter,audio_session,pin_playback,pin_playlist}.rs`, `readers/{audio_track,aac_stream,audio_seek}`. An audio preview is a painted **sound card** (name, format, sample rate, channel count, volume) plus a player: Windows Media Foundation when the OS decodes natively, else the probe + FFmpeg `ffplay` path. Seek mode `audio_seek` (hover) and `pin_mode_audio_seek` (pin): `Remember`, `From the Start`, `From the Middle`, `Random`; remembered positions live under `%TEMP%\rust-hover-preview\audio` across restarts. Pinned sound card has its own menu/window and playlist band; `pin_mode_audio_camera_follows` scrolls the playlist; `pin_mode_audio_playlist_always_open`. Its volume is the pin's own, changing tray only when Remember Level is on. **Audio guard**: asks the player (`aid`, `audio-device`, `current-ao`, `audio-out-params`, `volume`, `mute`) and Windows' mixer (`audio_session`: session exists, active/inactive/**expired**, executable, slider/mute, per-channel volumes, endpoint vs default) and climbs a ladder once per rung for silence: `aid auto`, `audio-device auto`, re-assert last requested level + unmute; a pin's film is cured in place and begun once, a hover's only cured in place (both in-place rungs). Verdicts `heard`/`silent`/`session-muted`; a `heard` player is asked nothing further (sparse re-poll removed). `AUDIO_SETTLING` is the settle delay.
_Avoid_: Waveform player, music preview

**Document / Book / PDF roads**:
- Hover PDF page: `readers/pdf_preview.rs` via `Windows.Data.Pdf` (one page only; a card has nothing else).
- **Full Mode** pin: WebView2 PDF viewer (`pdf_viewer`, profile `<pid>-pin-<n>`) with the constraints described in **Document Full Mode / Preview Mode**.
- **Hover document (Office/LibreOffice/ONLYOFFICE/ArtCraft/Calibre)**: one page via engine; whole-document conversions are cached under `document_cache::whole_engine` (`-full` name) for Full Mode pins. Books via Calibre (`ebook-convert`); Office via Microsoft Office COM worker, LibreOffice, ONLYOFFICE Document Builder, or ArtCraft (`wordcraft-cli.exe`, `gridcraft-cli.exe`, `deckcraft-cli.exe`). `office_engine` (MicrosoftOffice default/LibreOffice/OnlyOffice/ArtCraft/WordCraft/GridCraft/DeckCraft), `office_fallback` (Best default). Microsoft Office worker runs in an STA thread (`office_render/{worker,engines,com}`), one `IDispatch` per family, read-only/hidden/no-MRU/unsaved docs, attach-aware (a visible user window is never hidden/quits/killed), uncancellable work is abandoned on next hover with generation++ and late process sweeps; a watchdog handles a hung worker. LibreOffice ranges hovers to one page; whole conversion on demand for Full Mode.
- **Preview Mode vs Full Mode** labels: see entry above.
- **Interactive document rules**: a running page or Full Mode PDF is clicked into; wheel over it goes to the WebView2 controller (`pin_zoom` is off for a PDF); `Get Focused` gives it the caret; a click on its chrome is the pin's.
_Avoid_: Office viewer, document renderer

**Ebook / Comic / Archive / Font / Vector / Design / Model / 3D roads**:
- **Ebook**: Calibre (`calibre_formats.rs`, `readers/comic_preview.rs`); supported formats list in `[ebook]`/`[calibre]`; Full Mode whole-PDF from Calibre's conversion.
- **Comic**: page preview through comic reader; uses Ebook gate and page road.
- **Archive**: PeaZip listing (`peazip_formats.rs`, `readers/archive_listing.rs`; `[archive]`/`[peazip_extensions]`), text-like list; refuses hostile sizes; `.none` marks 2 min.
- **Font**: `font_formats.rs`, `readers/font_preview/` through WebView2 font rendering (picture, not interactive); Font background options.
- **Vector**: `vector_formats.rs`, SVG size parse + WebView2/SVG rendering; backdrop options.
- **Design**: `design_formats.rs` (PSD etc.) with design background; shares Image reader machinery.
- **Model / 3D**: `model_formats.rs`, `ui/preview_window/{f3d_load,f3d_player}.rs`, `formats/f3d_render.rs`; F3D window host, `MODELS_BAND`/`MODELS_NOTCHES`/`MODELS_NOTCH_POINT`, `f3d_idle` TTL; a model is a scene, not a picture; a name outside the list is never started, and the file's magic must match the promised format.
- **ImageMagick / custom engines**: `magick_formats.rs` for engine-drawn pictures (counts as Images gate), `document_cache_mb`, `image_disk_cache_mb`, `general_disk_cache_mb`.
_Avoid_: Misc formats, other renderers

**Custom Preview (presets)**:
One preset per program in `[custom:<name>]` (`config/config/custom_presets.rs`, `ui/preview_window/custom_preview.rs`, editor `custom_preview_settings.rs`, hook `crates/custom-preview-hook/` → `custom_preview_hook.dll`). A file claimed by an enabled preset and not in `excluded_extensions` is handed to that program instead of built-in previewers. Presets take precedence over built-in lists; `custom_preset_order` (file order / editor drag order) decides two claiming the same extension; missing presets are appended, never lost. Keys per preset: `name`, `enabled`, `exe`, `arguments` (`{file}`, CRT-style quoting, single outer quoted span unwrapped), `path_method` (`plain`, `file_url`, `forward_slashes`, `short_path`, `file_url_literal`), `extensions`, `window_mode` (`normal`, `borderless`), `capture_technique` (`in_process_hook` default, `invisible_layered`, `behind_host`, `off_screen`, `direct_window`, `offscreen_staged`), `child_scope` (`disabled` default, `children`, `children_and_grandchildren`), `broker_fallback`, `sibling_windows` (`disabled`, `cloak`, `cloak_and_hide` default), `picture_window` (`newest_comparable` default, `largest`), `promotion_technique` (`direct_promotion` default, `open_as_new_process`), `placement` (`tray`, `tray_forced`, `tray_hook`; default `tray_hook` when the DLL exists else `tray`; written value never auto-changed), `scaling` (`tray` default or `fit`/`screen 100`/etc./percent), `volume_enabled`, `volume`. **The pin key on a custom preview does not create a pin picture**: it launches the program properly (or promotes its live window per `promotion_technique`), and `Custom Preview → Enable` is the master switch (`custom_preview_enabled`, default true). The preset editor runs on its own thread/window. A launched program's preview window is the new, comparable, titled/unowned/non-tool window in the launched tree or matching preset image (`census`, `owned_pids_for`); winit apps' 16 px `Thread Event Target` is not chosen (`THE_SMALLEST_PICTURE`). A program's other windows follow `sibling_windows`; a modal dialog is closed. Staged/off-screen windows and the hook DLL shared block (`cloak`, locked rect, forced placement) are torn down with the job object; `RHP_CUSTOM_PREVIEW_TRACE` enables the subsystem's own trace. `in_process_hook` needs `custom_preview_hook.dll` beside the exe or in `%LOCALAPPDATA%\rust-hover-preview`.
_Avoid_: App integration, plugin previewers

**Strict Budget Capture**:
A bounded read of converter output or staged files (`engine_supervisor` helpers) that fails explicitly when output exceeds the decode budget rather than silently returning truncated data. `decode_budget_gb` (Performance → Memory → Decode Budget, default 1 GB, range 512 MB–16 GB) bounds what one hover may decode/read; `engine_give_up_seconds` is the one give-up bound every converter reads. `document_cache_mb`, `image_disk_cache_mb`, `general_disk_cache_mb` are handled by cache budget trimming, not strict capture.
_Avoid_: Capped read, truncated stream, soft limit

**Engine Supervisor**:
The shared control layer for out-of-process converters (`engine_processes`, per-engine helpers): hidden process launch (`CREATE_NO_WINDOW`, `preview_creation_flags`, NUL stdio, `STARTF_USESTDHANDLES`), newest-wins work slots, generation counters, give-up termination (`engine_give_up_seconds`), strict budget-bounded capture, automatic staged-file cleanup, and process ownership. **Never kill by PID alone**: every record carries image, PID, and process start time; a kill is refused unless all three match (`%LOCALAPPDATA%\...\engines\<pid>.state`, atomic `.tmp` replace, job `KILL_ON_JOB_CLOSE` with the handle deliberately never closed while the app runs). Startup sweep reaps leftovers first; probes are adopted, not recorded; a discarded Viewer is reaped at once (engines, browsers, state file, webview profiles). Office ownership: a process started by `CoCreateInstance` is owned only if its start time is at/after activation (2 s slack) and a DCOM `svchost` launch is preferred over `explorer.exe`; a watchdog abandons a worker past give-up and sweeps only late DCOM-launched processes of that activation.
_Avoid_: Process runner, CLI wrapper, converter helper
_See_: "Started Processes" in `ARCHITECTURE.md`; `app/engine_processes.rs`.

**Engines and TTLs**:
`EngineIdle` values: `Away` (**Until Away**, the default for every list), `Seconds(n)` (tray offers `Indefinitely`, `1 hour`, `30 minutes`, `10 minutes`, `5 minutes`, `1 minute`, `30 seconds`, `Never (0 seconds)`), `Indefinite` ("Indefinitely"). Keys: `afk_timer_seconds` (**Away Timer**, default 60 s; lists in docs show 15 s, 30 s, 1 min default, 5/10/30 min, 1 h), `office_engine_idle` (one setting for Microsoft Office and LibreOffice, written to both), `webview_idle`, `webview_pdf_idle`, `video_engine_idle` (**MPV TTL**), `f3d_idle` (F3D TTL); ImageMagick, PeaZip, and Calibre have no TTL. **Until Away**: an engine is let go after `Engine → Away Timer` without hover/preview/pin activity (`LAST_ACTIVITY_TICK_MS`, `GetTickCount64`, no wall-clock jumps) **or** once that engine's own idle time has reached the Away Timer (`afk::engine_is_idle`, `afk::until_away`) — a per-engine cap; a local hover/pin still showing the engine's document spares it until the document goes. A specific time uses only that idle time. **No runtime flag** toggles the TTL design; the wheel-zip process is always live.
_Avoid_: Engine cache timeout, keep-alive

**Away Timer / Away Flush**:
`app::afk` counts from the run's last hover, preview, or pin event (`seam::LAST_ACTIVITY_TICK_MS`). `app::away_flush` (tray `Performance → Memory → Respect Away Timer`, `respect_away_timer`, on by default) runs when the timer expires: gives back decoded frames, pinned-picture walk runs, animation timelines, safe metadata memos, the preview thread's idle surfaces, unbudgeted caches, and `Memory → Others`; trims the working set. Once per away period; never while anything of ours is up or a preview is on screen (`nothing_of_ours_is_on_screen` includes take-up in flight, a deferred hide, a hosted player HWND, a visible preview window); refusal/failure/codec-probe tables are kept on purpose. A process with something on screen keeps the owed flush (so a pin left open all evening flushes when it closes). The clock is **activity**, not raw input: sitting still in Explorer keeps engines warm, leaving the machine alone overnight runs out. **Memory flush** is the tray-side name for this release.
_Avoid_: Idle timeout, sleep timer

**WebView2 Host**:
The shared single-threaded browser hosting foundation (apartment lifecycle, message pump, host window creation, bounds synchronization, navigation reveal state, `webview_preview` + `webview_preview/environment` + `webview_pdf`/`pdf_viewer`). Used for hover pages (SVG, font glyphs, HTML with `render_html`) and pinned Full Mode PDFs. WebView2 is newest-wins (a second navigation request supersedes the first; the first is dropped rather than queued). It runs on a per-run profile directory (`%LOCALAPPDATA%\...\webview\<pid>`; pinned PDF viewers use `<pid>-pin-<n>`), swept at startup (`stale_profile_pids`/`clear_stale_profiles`); its browser processes are recorded with `engine_processes`. On an elevated app it is passed `--no-sandbox` because Chromium refuses to start its own process from an elevated token (`app::elevation::is_elevated`). **Resume from sleep** releases the kept PDF environment (`pdf_viewer::release()` clears `ASKED`, closes hosts, drops environment/browser pids, clears `PLACE_ASKED`, `PLACED_BOXES`, `STANDING_BOXES`; the viewer thread stays alive) so the next open starts fresh rather than placing controllers over released browsers. A failed viewer creation also drops the environment rather than keeping a dead one; `SHUTTING_DOWN` is not latched on release. A hidden viewer is not suspended while behind another window (a suspended controller stops drawing, leaving an empty band); it suspends only when fully put away and resumes with `Resume`.
_Avoid_: Browser wrapper, WebView helper, Chromium shell

**MPV Resident / RHP_NO_RESIDENT**:
`mpv_resident.rs`: one warm mpv kept between hovers; a hover's film loads on it (or the pin adopts the hover's player). Setting environment variable `RHP_NO_RESIDENT` (presence only, value unread) disables the resident for A/B diagnosis: every hover launches its own player and ends it with the hover. It is a diagnostic knob, not a tray setting.
_Avoid_: Warm player, persistent player

**Player ownership / VIDEO_PID**:
`VIDEO_PID` and the film host registration decide which player window's picture the pin band shows. A held swap names its incoming player from the incoming media (`the_source_is_standing_try`); the retained picture is the one the standing registration draws (`pin_film_host::the_picture_stands_to_keep`, `the_player_on_the_band`), not the newest pid. A pinned film's player is exempt from the "sweep leftover players while nothing hovered" rule, and a pinned sound's player may be between passes. Playback traces (`playback_trace.rs`, `pin_trace.rs`, `player_logs.rs`) record launches and events; `RHP_*` diagnostic env vars (e.g. `RHP_SEAM_TRACE`, `RHP_CUSTOM_PREVIEW_TRACE`) are read from `.env.local` beside the exe or `%LOCALAPPDATA%\rust-hover-preview\.env.local` (unset variables only).
_Avoid_: Active player global

---

## 7. Caching, memory, and read guards

**Bounded Cache**:
A fixed-capacity in-memory memo (`cache::BoundedCache<K, V>`) that evicts the least-recently-used entry when full rather than clearing all remembered answers at once. Used by probe/metadata memos listed under **Probes and Negative Memos** and by `cache_size_label` for tray labels. Never call a cliff-clear on a cache in hot paths.
_Avoid_: Clearing map, cliff cache, ad-hoc memo

**Deterministic Disk Key**:
A stable digest from a file's identity and version using `cache::StableHasher` (fixed-key SipHash-2-4) rather than `DefaultHasher`, so cached disk entries stay valid across app restarts and Rust releases. Persistent disk caches: `document_cache` (rendered document pages, default 256 MB), `audio_track::disk` (sound info), `audio_seek` (under `%TEMP%\rust-hover-preview\audio`), `subtitle_files`, `webview_preview::pages`. A `Track`/entry carries schema version and stamp; a version/stamp/truncation/zero-length mismatch is a miss and removes the entry. Keys are `StableHasher` over path + length + modified time/version.
_Avoid_: Runtime hash, unstable key, session hash

**Disk Cache Budgets**:
`document_cache_mb` (Document, default 256 MB), `image_disk_cache_mb` (Image, default 512 MB), `general_disk_cache_mb` (General, default 128 MB; subtitles and cached sound info; `0` disables subtitle extraction and re-reads sounds). Tray offers sizes from `0 MB` to `128 GB`; trimming removes the oldest unit first; `0` means hold nothing on disk. Document pages are charged to `document_cache_mb` whatever kind drew them (`image_cache_mb` rule in `AppConfig` comments). WebView profile dirs are swept at startup.
_Avoid_: Temp cache, disk cleanup

**Memory Caches / Budgets**:
- `image_cache_mb` (decoded image frames, one pool for hovers and pins, live-read, LRU-counter trim, oversize uncached; `0` = hold no frames; default 128 MB).
- `others_cache_mb` (`Memory → Others`, shared for parsed text pages, archive listings, large ImageMagick results; default 128 MB; `0` = hold none).
- `animated_webp_budget_mb` (held frames for pinned animations; shared animation budget), `animated_fps_max`, `webp_playback_fps`.
- `decode_budget_gb` (per-file decode/read cap, default 1 GB; Decode Budget tray 512 MB–16 GB).
- `respect_away_timer` (Memory → Respect Away Timer; see Away Timer / Away Flush).
- `COMPACT_FACTS` (metadata compact facts memo per `head::Key`), `MEASURED_BOXES`, `VIDEO_GEOMETRY_CACHE`, `VIDEO_STREAM_FACTS`, `TEXT_*` memos; all are cleared or trimmed by the away flush where safe. The zoom road deliberately does not remember frames (`remember = false` + `box_is_covered`).
_Avoid_: RAM limit switch, frame pool

**Simple Picture Fast Path / picture_resize**:
`ui/preview_window/picture_resize.rs`: an 8-bit picture resamples through this crate's own row-by-row resampler with the same Triangle weights, order, f32 accumulation, and rounding as `image`'s resize, parity-tested for every 8-bit variant; 16-bit/float still use `image`'s road. Together with **Orientation map** and the sRGB identity ICC skip this avoids a second native-size copy and the `Rgba32FImage` intermediate (measured peaks in commit `2ef4a2f1`: 24 MP frame 209→81 MB; orientation-6 fit 137.3→74.2 MB in `9bbbfd8b`). The taskbar collapse picture is resampled straight from an opaque frame's bytes; a hidden hover preview forgets its layered surface once a pin stands in its own window; detaching gives the hover caches back while the picture on screen stays through the media's `Arc`.
_Avoid_: Image resize optimization, 8-bit path

**Resume from Sleep / Power Broadcast**:
`WM_POWERBROADCAST` (`RESUME_FROM_SLEEP`, `event_loop.rs`): suspend (`PBT_APMSUSPEND`/`PBT_APMSTANDBY`) and resume (`PBT_APMRESUMEAUTOMATIC`/`PBT_APMRESUMESUSPEND`) both call `custom_preview::hide()` (a custom program's window and DWM thumbnail belong to the restarted compositor) and `reset_preview_after_display_change(hwnd)`; resume also sets `RESUME_FROM_SLEEP`. On resume: sleep-sensitive engines and views are released (`9b2116f6`), rendered HTML previews keep working (`10050865`), per-file probe and refusal marks are cleared (`2aec32cd`: `video_player::clear_playable`, `imagemagick_render::clear_refused`, `peazip_render::clear_refused`), and the WebView2 pdf environment is released (`pdf_viewer::release()`). The next hover after resume behaves like a fresh one (see "Keep rendered HTML previews working after resume from sleep" and "Release sleep-sensitive engines and views on resume" in `ARCHITECTURE.md`).
_Avoid_: Wake handler, system resume event

**Display Scale**:
A sanitized representation of a monitor's scaling factor that falls back to standard scale when a display reports no valid density, preventing zero-sized chrome layout (`ui/preview_window/displays.rs`). `effective_preview_scale`/`scale_in_room` compute the hover's scale from the display room; a sanitized scale factor is passed to layout and painting; `WM_DISPLAYCHANGE`/`WM_DPICHANGED` reset hover previews and replay them from the pointer while a pin keeps its window and re-boxes on the next tick (`replace_pinned_window`).
_Avoid_: Raw DPI ratio, unchecked scale, pixel divider

**Text Measurement Seam**:
The boundary through which chrome layout measures label widths and character runs independently of desktop drawing surfaces (`text/pin_chrome/primitives.rs` measuring helpers, pooled measurement at runtime and deterministic headless tests). It allows layout tests to measure without a real HDC and lets paint and hit-test share the exact same layout (`caption_text_layout` is one such shared layout). Never measure text with an ad-hoc `GetTextExtentPoint32` in a layout path that a test must reproduce.
_Avoid_: Scratch surface, throwaway DC, inline GDI measure

---

## 8. Configuration, tray, and lifecycle

**config.ini**:
The user's configuration file: `%APPDATA%\rust-hover-preview\config.ini`, or `<exe folder>\rust-hover-preview\config.ini` in a portable run (a `.portable` marker beside the executable; `paths::portable()`, `paths::data_root()`). It is one file a run reads every second (`config watcher`) and writes back what it took. Layout: `[settings]` grouped by tray menu via `SETTING_GROUPS` (`headings_are_old`, `ordered_text` stable order, `; Ungrouped` catch-all), the hand-edited `; Exclusions` group (`excluded_extensions`) last before the list sections; then alphabetical list sections (17 `lists` rows in `formats/lists.rs`), then `[custom:<name>]` presets in `custom_preset_order`. `config_version`, `migrate.rs`, `repair_older_lists`, and alias readers keep old files readable (`exclude_extensions`, `preview_footer_*`, `libre_preview_enabled`→`document_preview_enabled`, etc.). Hand-edited settings with no tray row of their own include `excluded_extensions`, `hover_chrome_transparency`, `pin_key`, `pin_open_key`, `engine_give_up_seconds`, `spinner_delay_ms`, `pin_zoom_bounce_*`, `audio_mark_offset_y`, `text_scroll_far_edge_grace_pixels`, `ttc_face`, `webp_playback_fps`, `animated_fps_max`, `min_reader`, `hdr_exposure`, `hdr_tone_map`, and `config_version`; `custom_preset_order` is written by the editor.
_Avoid_: Settings file, preferences

**Configuration Publication**:
`config::{commit_config, publish_config_change, snapshot}`: the single ordered act of updating settings in memory, saving `config.ini`, bumping `seam::bump_config_generation()`, and sending `PreviewMessage::ConfigChanged` to Viewers **before** any dependent follow-up (`TrimCaches`, `TrayVolume`, `PinChanged`, `RefreshTypes`, `TrayTextSize`, `Refresh`, `StopEngines`, etc.). Every tray setter and toggle goes through `CONFIG` (recovering from poisoned locks) and publishes; never write `config.ini` or mutate a Viewer's copy directly. An externally hand-edited file is picked up by the config watcher, which reloads, saves what it took, and publishes through the same path while leaving a volume knob being dragged alone.
_Avoid_: Config flush, settings sync, save-and-notify

**Configuration Generation**:
`seam::config_generation: AtomicU64` inside `SeamFacts`, bumped on every publication. Both the Serving Viewer and Detached Windows check it and reload immediately instead of waiting for disk polling. A reload is applied on the Viewer's own loop; its load/frame generation (`current_generation` in `event_loop.rs`) and the hide counter `HIDDEN_EPOCH` keep a late frame or a stale hide from painting over the newer file. Distinct from **Viewer Generation**.
_Avoid_: Config epoch, settings version, mtime token

**Configuration Snapshot**:
A single point-in-time copy of `AppConfig` taken once by `populate_context_menu` when constructing the tray menu, so every row and submenu reflects one consistent state with zero `CONFIG` locks held. Also used for copied config cells in commands; avoid re-locking `CONFIG` per row.
_Avoid_: Config clone, settings copy, menu cache

**Tray Menu / TRAY_HWND**:
The tray icon and popup menu (`shell/tray/{menus,submenus,commands,ids,event_loop}.rs`, class `RustHoverPreviewTrayClass`). Rows are built in this order: **Enable Preview** (checkmark from `toggle_key_switch_is_on`, names the toggle key), **Pin Mode**, **Preview Mode**, **Preview Types**, **Preview Settings**, **Timing**, **Placement**, **Scaling**, **Information**, **Background**, **Volume**, **Performance**, **Engine**, **Components**, **Custom Preview**, a separator, **Restore Pin Mode Window** (only while a pin is alive: `seam::the_pin_is_up`, so a detached window counts; sends `PreviewMessage::PinRestore` and gives `AllowSetForegroundWindow(ASFW_ANY)` before crossing), **System**, **Exit**. `TRAY_HWND: AtomicIsize`, `TASKBAR_CREATED: AtomicU32`; `TaskbarCreated` rebuilds the icon after Explorer restarts; all popup HMENUs are owned by `MenuGuard`; `track` handles flyout geometry (`menu_flyout_tier`). `Restore Pin Mode Window` is the tray's one row that asks a pin for something rather than writing a setting, which is why it hangs at top level rather than in Pin Mode. `Exit` closes the run through the **Graceful Shutdown** path. Settings rows call commands (`shell/tray/commands/`), never touching Viewer windows directly.
_Avoid_: System tray popup (that is the Shell's), menu items

**Settings reset**:
`Reset to Recommended Settings` counts the difference and asks first (greyed with nothing to reset); it keeps user lists and custom presets, and it leaves `run_as_administrator` and `excluded_extensions` exactly as they are. `Reset Lists` is the separate list-only reset; both questions are platform message boxes (`dialogs::confirm_reset_settings`, `dialogs::confirm_reset_lists`), not an `ask_card`. The reset diff is computed with `settings_apart_from_recommended`, which excludes those two keys; the dialog offers what differs.
_Avoid_: Factory reset, clear config

**Startup / Elevation / Hand-off**:
`run_at_startup` (**Run at Startup**), `run_as_administrator` (**Run as Administrator**), `app::startup`, `app::elevation`, `app::hand_off`. Windows keeps two startup facts: the value under `Run` (the entry) and the enabled flag under `StartupApproved\Run` (whether logon is allowed to run it); the row reads both. Both mechanisms are asked because a logon can start the app two ways: the ordinary `Run` value, and a scheduled task (the elevated one, via `Run as Administrator`). The compatibility mark "Run this program as an administrator" is a third state; an entry under that mark starts nothing (Windows never starts a `Run` value whose file carries it), so the label says a task must replace it. **Which hive** the entry goes in is the account's, not the process's: `app::elevation` compares the SID of the Shell's own token (`explorer.exe`) with this process's and writes `HKEY_USERS\<desktop SID>\...` when they differ (fallback `HKEY_CURRENT_USER` if that hive is not loaded). `is_elevated()` is also what passes `--no-sandbox` to WebView2. **Hand-offs**: `elevate_hand_offs` (**Elevate Hand-Offs (Warning)**, off by default, greyed unless elevated) and `app::hand_off::through_the_shell()` — when an elevated process has `elevate_hand_offs` off, every hand-off (default app, Open With, Open Path, Edit Config.ini, release/engine pages, `winget`, installer) is started through the Shell's own unelevated token (`CreateProcessWithTokenW` with `explorer.exe`'s token; a path/address is handed to `explorer.exe` itself, whose `ShellExecute` resolves it; `Shell.Application` is not that road on this platform — `CoCreateInstance` returns `REGDB_E_CLASSNOTREG` — measured). Preview engines are **not** hand-offs: mpv, FFplay, LibreOffice, ImageMagick, Calibre, PeaZip, F3D run with this process's token because of DWM thumbnails, hook DLLs, pipes, and job objects; an elevated pin opts `WM_DROPFILES` back in (`ChangeWindowMessageFilterEx`, `pin_drop::take_files_dropped_even_when_elevated`). `updates::run_installer` goes through the same road.
_Avoid_: Admin mode, run-as tricks

**Components / winget install**:
Tray `Components` (`append_codecs_menu`) is presence-checked (Videos/Audio/Images/Engines; missing rows greyed/cross and open the README download page where supplied; Office has no Install row and opens Microsoft's page). `Components → Install` (`append_install_menu`) appears only when `winget` was found (looking in `%LOCALAPPDATA%\Microsoft\WindowsApps` and `PATH`, without starting it). Installs run **unelevated** on a **worker thread**, one at a time (static in-flight slot; row says `installing…`), visible in a `CREATE_NEW_CONSOLE` cmd script generated at `%TEMP%\rust-hover-preview-winget-<id>.cmd` with `%COMSPEC% /c`. The script itself handles the one retry: `if errorlevel 1` runs `winget source update` and the same install once (never removes sources), writes its exit code to a `.rc` beside itself before pausing; no output capture/deadline on our side, a closed window reads as aborted. After a successful install, both environment keys are re-read for `PATH` (expanding `REG_EXPAND_SZ` against themselves), engine probes re-run, and the installed engine is noted in memory (`codecs::note_installed`) because probes cache their first answer for process life. Installer (`packaging/nsis/installer.nsi`) writes the same script text.
_Avoid_: Package manager UI, auto-install

**Updates / Idle Gate**:
`check_for_updates` (default true), `silent_auto_update` (default false, disabled when checks are off), `update_check_hours` (default 6; 24 = daily). Checks run at startup, on every tray menu build, and on the tray's own timer (`TIMER_CHECK`, re-armed from the file each time so an edit applies on the spot); one memory throttle (`LAST_CHECK`/`due_for_check`) covers both switches. **Idle Gate** (`updates::the_app_is_idle`) is the condition that nothing an install would close is open: a pin, any active detached Viewer over the Seam, a hover's hold region, an engine page, this app's dialog, the tray menu, a pin's menu. A silent install runs only when it is clear; what a check finds over any of them is owed (`AWAITING_INSTALL`) to the tray's short tick (`TIMER_DUE`, 1 s) and taken when the screen empties. Failed silent installs leave Update Available in place. A **portable run** (`paths::portable()`) has no installer: `install`/`install_silently`/`start_the_install` answer with the release page. An update is an installer, not a patch: the running copy is handed over via `/S /R` (silent install + relaunch); the downloaded file is verified as a PE (`MZ`) and plausible before running; failing silent installs keep the Update Available row.
_Avoid_: Quiet check, update lock

**Graceful Shutdown**:
A coordinated exit: the Tray Host sets `shutdown_requested` in `SeamFacts` / sends shutdown to Viewers, climbs the staged ends (pins and menus from the loop, strips and popups, engines, players, WebView2, bubble/taskbar windows destroyed, blocks released), and only then lets the process end. Viewers release external engines and media players, close DWM thumbnails, destroy stand-in windows (`destroy_pin_bubble`, `hide_pin_taskbar`), and drop the kept WebView2 environment. The `KILL_ON_JOB_CLOSE` job is the crash-safe belt. **Exit** in the tray starts this path; closing a detached window does not shut the app down; closing the app closes all detached windows.
_Avoid_: Clean close, soft kill

**Language**:
`lang/` holds baked `<locale>.json` files and the language store (`lang::boot/resolve/seed/merge`, `ui_face`, `tr!`/`trf!` tables; `lang/README.md`, `docs/translations.md`). `language` setting is `system` (default, follows Windows UI language) or a locale code (`ja-JP`); an unknown code reads as English while the value stays written. `lang::boot()` runs at the start of the tray path and each detached Viewer so both processes start from the same snapshot; the tray menu calls `lang::sync_to(&snap.language)` when opened. A language file has a `_name` in its own script beside the code; a folder file with missing keys shows their count and may offer **Add Missing Keys to File (N)** / **Use Built-in Translation**; switching seeds a file only for the selected language and never overwrites existing files; edits to folder files apply on restart while a tray selection applies at once. `lang::tr!` keys follow the menu path under `tray.*`, `kind.*`, etc.
_Avoid_: Localization table, translation dictionary

---

## 9. Invariants and traps for agents

1. **No lock, no allocation in low-level hooks.** `WH_MOUSE_LL`/`WH_KEYBOARD_LL` callbacks run on the hook thread and may not take locks or allocate: class checks are stored atomics, process lookups use one `OpenProcess` + stack buffer, config is read later in the preview decision. Adding a config read or a mutex inside a hook predicate breaks input.
2. **Seam records are ABI.** `ViewerFacts`, `SeamFacts`, `SeamRing`, `SeamMessage` are `#[repr(C)]`, shared across processes. Never reorder/insert fields, add non-`repr(C)` types, or pass pointers across. Text is bounded by `SEAM_TEXT_UNITS`. Read `ARCHITECTURE.md` "The seam" and the matching code before editing either side; both processes must be built from the same layout.
3. **Slot ownership is explicit.** A Viewer claims a slot with `CLAIMING_OWNER`/`reset`/owner publish and releases it with `release_this_block` on every exit path; never write another block, never read a block whose owner is dead (`blocks` skips them). Hover facts come only from the Serving Viewer's block; pin facts only from the block holding the pin; key facts from every standing block.
4. **One pin per Viewer process.** The pin machinery is process-wide. A second pin is a Detached Window (new process) and costs a Viewer Slot; refuse the detach when none is free. Detaching clears the tray's `PIN_UP` but not `PIN_UP_HERE`; send `ViewerDetached(pid)` before the flip.
5. **Single exit for pins.** Everything funnels into `PinExit`/`end_pin`; do not add a path that hides a pin window without ending its state (or killing from the watchdog thread). Never kill a process by PID alone.
6. **Config has one publication road.** Use `commit_config`/`publish_config_change` → save → bump generation → `ConfigChanged` → dependent follow-ups. Viewers reload from generation changes; never mutate their copy or write the file behind the watcher's back. A config change that alters layout (chrome style, scale, placement) replays the hover on screen, because the popup/hover geometry changed.
7. **Hover vs Pin share data, not lifecycle.** `HoverSnapshot`/`HoverFacts`/`PinInfo` carry assessment into a pin, but a pin owns its own window, state, walk, and playback; a hover's late hide must never take down a pin or a page the pin stands on. Manual drag of a pin must not re-probe per frame.
8. **Read guards before decoders.** `excluded_extensions` is checked before opening/probing; secret/cloud/placeholder guards run before reading; probes and engine outputs are budget-bounded (`decode_budget_gb`, `engine_give_up_seconds`, strict capture); negative marks are remembered with the right clock and cleared on resume from sleep for per-file marks only.
9. **Engine process hygiene.** Launch hidden (`CREATE_NO_WINDOW`, NUL stdio), record state atomically, job `KILL_ON_JOB_CLOSE`, never close the job handle, startup sweep before registering new records, probes adopted not recorded, a discarded Viewer reaped at once. Re-read `PATH` after a winget install and note installed codecs in memory.
10. **Memory discipline.** Use `BoundedCache` (LRU), `StableHasher` for disk keys, don't remember zoom frames (`remember=false`/`box_is_covered`), honour the away flush only when nothing of ours is on screen, and keep the fast 8-bit resize/orientation path byte-compatible with `image`'s parity (tests guard it).
11. **Focus and press truth.** Ask `GetFocus` for pin focus, use `GetGUIThreadInfo` for Q-Dir's focused pane, read rustyfiles' ListBox Selection pattern, and treat presses on the pin's own box/menu/bubble as the pin's (not listing picks). Never poll a button bit where a hook event exists (`note_a_click`/ticket).
12. **User-visible strings and docs.** Tray labels are `tray.*` translation keys (all languages in `lang/`), not literals in `menus.rs`. When a menu row or default changes, update `docs/tray.md`/`docs/configuration.md`/`CHANGELOG.md` and the `ARCHITECTURE.md` paragraph that lists tray rows or keys, plus `GLOSSARY.md` if a term changed. No absolute paths or personal names in tracked files.
13. **Tests keep off the machine's folders.** Test builds use `ConfigFolderOfItsOwn`, `StateFolderOfItsOwn`, and `RHP_ENGINE_STATE`/`RHP_WEBVIEW_PROFILE` (fallback `%TEMP%\rust-hover-preview-tests`), never the user's real `config.ini`, engine records, or WebView profile. See "Test isolation" in `ARCHITECTURE.md`.

## 10. Where to change what (module map)

| Area | Module(s) | Start with |
| --- | --- | --- |
| App entry, single instance, `.env.local`, temp sweep | `src/main.rs`, `app/single_instance.rs`, `app/local_env.rs`, `app/engine_processes.rs` | Runtime threads table in `ARCHITECTURE.md` |
| Seam, messages, blocks, published regions | `src/app/seam.rs` | "The seam" / "Two viewers" |
| Viewer lifecycle, detach | `src/app/viewer.rs`, `src/app/detach.rs` | "Detach Mode" |
| Tray menus, commands, ids, event loop | `src/shell/tray/` | Tray section; `docs/tray.md` |
| Config schema, defaults, INI, migration | `src/config/config/` (`app_config.rs`, `setting_types.rs`, `settings_io.rs`, `ini_mapping.rs`, `migrate.rs`, `custom_presets.rs`) | "Config Publication" |
| Explorer hook, listings, picks, wheel, keys | `src/shell/explorer_hook/`, `shell/wheel_input.rs`, `shell/key_input.rs`, `shell/cloud_files.rs`, `shell/window_classes.rs` | "Explorer hook", "Picks" |
| Hover loop, layout, paint, loading | `src/ui/preview_window/{event_loop,tick,layout,load,load_dispatch,loading_paint,paint,hover_session,hover_facts,pointer}.rs` | "Hover pipeline" |
| Hover chrome, Info Panel, pin info, caption | `src/ui/preview_window/{hover_chrome,pin_info,pin_info_panel,pin_chrome_layout,pin_chrome_strips}.rs`, `src/text/pin_chrome/` | "Information chrome and the Info Panel" |
| Pin window, state, frame, input, drag/drop, menu | `src/ui/preview_window/{pin_window,pin_window/*,pin_geometry,pin_input,pin_drag,pin_drop,pin_menu,pin_menu_window,pin_lifecycle,pin_swap,pin_walk,pin_navigation,pin_zoom,pin_playlist}.rs` | "Pin mode" |
| Bubble, taskbar stand-in, film host, DWM | `src/ui/preview_window/{pin_bubble,bubble_stream,audio_meter,pin_taskbar,pin_taskbar_mirror,pin_taskbar_buttons,pin_film_host,pin_film_thumbnail,hover_film_host,film_surface,ffplay_window}.rs` | "The film road", "Bubble" |
| Video/audio engines, mpv, audio guard | `src/ui/preview_window/{video_playback,video_launch,video_probe,video_hw,video_retire,audio_engine,audio_guard,audio_session,mpv_ipc,mpv_resident}.rs`, `sound` readers | "The film road", "Audio guard" |
| Text, metadata, secret files | `src/formats/{text_formats,metadata,secret_files}.rs`, `readers/`, `text_preview`/`text_*` | "Text" notes |
| Routing, lists, content probe | `src/formats/{routing,content_type,head,lists,native_formats}.rs`, `formats/lists/` | "Routing" |
| Document/PDF/Office/WebView2 | `src/readers/{pdf_preview,office_preview,comic_preview}.rs`, `formats/{office_formats,libre_formats,calibre_formats,f3d_render}.rs`, `src/engines/{webview_preview,pdf_viewer,office_render}.rs` | "Two PDF roads", "The page road" |
| Images/readers/tone map | `src/readers/` (incl. `tone_map.rs`), `formats/image_format.rs`, `src/ui/preview_window/{image_cache,picture_resize,pixels}.rs` | "Image" notes |
| Custom previews | `src/ui/preview_window/custom_preview.rs`, `src/ui/custom_preview_settings.rs`, `crates/custom-preview-hook/` | "Custom previews" |
| Updates, startup, elevation, hand-off, winget | `src/app/{updates,startup,elevation,hand_off,winget}.rs` | "Updates" |
| Language and themes | `src/lang/`, `lang/`, `src/config/theme_files.rs` | "Languages" |
| Cache library, attribution | `src/cache.rs`, `generate-attribution.ps1`, `THIRD-PARTY.md` | — |

---

## 11. Quick config-key index

| Key | Meaning / values |
| --- | --- |
| `preview_mode` | `both` (default), `hover_promotion`, `hover_only`, `pin_only` |
| `preview_enabled`, `pin_enabled` | hover gate, pin gate (both default true) |
| `toggle_key`, `toggle_key_target` | default `f7`, `hover_only` default; target `both`/`hover_only`/`pin_only` |
| `trigger_key`, `trigger_key_enabled`, `trigger_key_mode`, `trigger_key_affect_pin_mode` | default `alt`, true, `disable`/`enable`, false |
| `pin_key`, `pin_open_key` | default `mouse3,space`, `enter` |
| `pin_always_on_top`, `pin_always_on_top_affect_detached_window` | true, false (Shared Across Windows) |
| `pin_update_enabled`, `pin_update_on_hover`, `pin_update_move_to_top` | true, false, true |
| `pin_minimize_to`, `pin_pause_video`, `pin_pause_audio` | `bubble`/`taskbar` (bubble default), true, true |
| `pin_scaling_mode`, `pin_double_click_center`, `pin_double_click_reset_size` | `until_resized`/`use_scaling_settings`, true, true |
| `pin_nav_image`, `pin_nav_video`, `pin_nav_audio`, `pin_nav_others` | `category` (first three default), `all` (others default) |
| `pin_out_of_focus`, `pin_out_of_focus_affect_always_on_top` | `nothing`/`close`, false |
| `pin_shortcuts_mode`, `pin_shortcuts_global_mode_affect_always_on_top`, `pin_shortcuts_prioritize` | `in_focus_only`/`explorer_only`/`global`, true, false |
| `pin_ctrl_right_click_menu` | Plain Right Click Navigates; false default |
| `pin_info_mode`, `hover_info_mode` | `standard`/`verbose`/`filename_only`; `standard`/`verbose`/`extremely_detailed` |
| `hover_chrome_bar` | `chrome_bar`, `chrome_bar_transparent`, `info_panel`, `none` (default `none`); legacy `preview_footer*` accepted |
| `hover_info_panel_position`, `hover_info_panel_horizontal`, `hover_info_panel_vertical` | `best`/`top`/`bottom`/`left`/`right`; `single_line` (default) or 1–5 columns; 1–5 columns (default `one_column`) |
| `hover_info_panel_persist_in_pin_mode`, `hover_chrome_transparency` | false; 0–100 default 25 |
| `hover_delay_ms`, `same_file_rehover_delay_ms`, `settling_delay_ms`, `prioritize_keyboard` | 0; 200; 0; true |
| `follow_cursor`, `avoid_mode`, `bypass_placement` | false; `filename` default (or `filename_column`/`details`/`off`); false |
| `browse_dialog_preview_enabled`, `everything_previews`, `q_dir_previews`, `rustyfiles_previews`, `arke_previews`, `gpui_app_previews` | true, true, true, true, true, false |
| `excluded_extensions`, `exclude_extensions` | global veto list; alias rewritten; no tray row; preserved by reset |
| `custom_preview_enabled`, `custom_preset_order` | true; order of `[custom:<name>]` presets |
| `*_preview_enabled` | one gate per PreviewType (all true by default) |
| `image_preview_enabled`, `video_preview_enabled`, `audio_preview_enabled`, `text_preview_enabled`, `ebook_preview_enabled`, `archive_preview_enabled`, `document_preview_enabled`, `font_preview_enabled`, `design_preview_enabled`, `vector_preview_enabled`, `f3d_preview_enabled` | Preview Types switches |
| `video_engine`, `video_engine_fallback`, `office_engine`, `office_fallback` | `best`/`mpv`/`native`/`ffmpeg`/`hybrid`; true; `microsoft_office` default / `libreoffice` / `onlyoffice` / `artcraft` / members; `best` default |
| `office_engine_idle`, `webview_idle`, `webview_pdf_idle`, `video_engine_idle`, `f3d_idle`, `afk_timer_seconds`, `engine_give_up_seconds` | TTLs (`away` default; `indefinitely`; seconds); 60 s; give-up seconds |
| `respect_away_timer`, `decode_budget_gb`, `image_cache_mb`, `others_cache_mb`, `animated_webp_budget_mb`, `animated_fps_max`, `webp_playback_fps` | true; 1 GB; 128 MB; 128 MB; animation budget; fps caps |
| `document_cache_mb`, `image_disk_cache_mb`, `general_disk_cache_mb` | 256 MB; 512 MB; 128 MB |
| `tick_ms`, `spinner_delay_ms`, `text_font_scale_percent` (tray Font Size), `markdown_mode`, `render_html` | 15 (15/31/47/63/78); delay; 125 default; `rendered`/`source`; false |
| `text_show_extensionless`, `text_dont_preview_secrets`, `secret` family | false; true; see `formats/secret_files.rs` |
| `pdf_full_mode`, `pdf_autofocus`, `solo_pin_mode` | true, true, false |
| `metadata_exif`, `metadata_iptc`, `metadata_xmp`, `metadata_c2pa`, `metadata_icc`, `metadata_maker_notes` | true, false, false, false, false, false |
| `video_volume`, `audio_volume`, `audio_seek`, `pin_mode_audio_seek`, `video_loop`, `audio_loop`, `normalize_volume`, `normalize_video_volume`, `remember_video_volume`, `remember_audio_volume` | 0%; 10%; seek modes; loops true; normalize false; remember true |
| `pin_mode_video_end_of_file`, `pin_mode_audio_end_of_file`, `pin_mode_video_shuffle`, `pin_mode_audio_shuffle`, `pin_mode_image_shuffle` | `loop` default (`pause`/`continue`); shuffles false |
| `pin_mode_audio_camera_follows`, `pin_mode_audio_playlist_always_open`, `beat_hz` | true, false, `Top(250)` |
| `image_background`, `zoom_background`, `vector_background`, `font_background`, `dds_background`, `design_background`, `html_background` | checkerboard/white/black/transparent defaults per kind (see `setting_types.rs`) |
| `run_at_startup`, `run_as_administrator`, `elevate_hand_offs` | true, false, false |
| `check_for_updates`, `silent_auto_update`, `update_check_hours` | true, false, 6 |
| `is_first_run`, `config_version`, `language`, `theme` | bookkeeping; `system` default; `light`/`dark`/`custom:<name>` |

Symbols and defaults in this index live in `src/config/config/setting_types.rs` (`DEFAULT_*`), `src/config/config/app_config.rs`, and `src/config/config/settings_io.rs` (`SETTING_GROUPS`). When you add or rename a key, update those three, `docs/configuration.md`, and this table.
