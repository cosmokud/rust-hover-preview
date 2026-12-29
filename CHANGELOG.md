# Changelog

## [0.6.17] - Unreleased

## [0.6.16] - 2026-12-30

### Added

- Hover previews, pinning, and keyboard navigation now work on Windows desktop icons when desktop icons are visible.
- New `excluded_extensions` setting in `config.ini` blocks chosen extensions from every preview, including custom previews.
- New version-bump script keeps `Cargo.toml`, `Cargo.lock`, and `CHANGELOG.md` in sync.
- Bundled syntax themes now appear in the third-party attribution files.

### Changed

- Rewrote configuration, tray, translation, contributor, privacy, and security documentation in clearer language.
- Rewrote `GLOSSARY.md` and `ARCHITECTURE.md` as an agent handoff, and pointed `AGENTS.md` to them.
- Attribution files now keep LF line endings, and the attribution script uses locked dependencies.

### Fixed

- Sleep and resume no longer break HTML, SVG, or font previews. Engines, PDF viewers, audio devices, custom previews, and pins now restart cleanly after wake.
- Previews are no longer blocked after resume by old failed checks.
- A focused detached window no longer disables hover previews in other supported file managers.
- Rust comments no longer point to renamed or removed code.

## [0.6.15] - 2026-12-24

### Added

- Hover previews work in rustyfiles, Arke, and other GPUI apps, each with its own switch under Preview Settings → General.
- New hover chrome and Info Panel, controlled from the Information tray menu.

### Fixed

- Lower memory use for simple pictures, idle detached windows, and zooming pinned pictures.
- A crashed pin window no longer leaves previews switched off.
- Keyboard previews now work in rustyfiles.

## [0.6.14] - 2026-12-21

### Added

- Pin Mode → Info controls how much detail the pinned caption shows.
- Full Mode can export a whole Microsoft Office document and open it in the built-in PDF viewer.
- Detached windows now have their own Always on Top, volume, and Full Mode controls.

### Changed

- Away timers now count from your last hover, preview, or pin. Idle engines and memory are released sooner.
- Every pin now has a taskbar button.
- Copy Path now matches Explorer's Copy as path.

### Fixed

- Fixed pin menus, out-of-focus behavior, keyboard selection, PDF aspect ratio, and several engine and process cleanup issues.
- Tray text is now translated in every bundled language.

## [0.6.13] - 2026-12-20

### Added

- Large Office documents now render only their first pages on hover, reducing time and memory use.
- New WebView2 PDF TTL keeps the pinned PDF viewer warm.

### Changed

- Text Font Size now scales with screen height, so the same percentage looks the same on different displays.
- Whole-document conversion runs only when a pin needs Full Mode.
- Converters share one give-up timeout.
- Pinned windows can now be dragged above the top of the screen.

## [0.6.12] - 2026-12-19

### Added

- Pinned document captions now include a Full Mode toggle and an external-link icon.
- New Full Mode in Solo Pin Mode option.
- New Pin Mode → Out of Focus options.
- New Pin Mode → Shortcuts settings.

### Fixed

- Tooltips over pinned PDFs are readable.
- Out of Focus → Close now works without clicking the pin first.
- Changing Full Mode no longer breaks open pins or detached windows.
- Document windows and two-process previews are cleaned up correctly.

## [0.6.11] - 2026-12-16

### Fixed

- Videos with audio codecs Windows lacks now preview as silent picture when no fallback player is installed.
- Video errors now hand over to FFmpeg's player immediately.
- Cleanup no longer stops a player in use.
- Video pins from solo pin mode open in the right place.
- Pressing the pin key during a cold pin keeps the chosen placement.

## [0.6.10] - 2026-12-16

### Added

- UI can now be translated with external language files.

### Changed

- Pin Mode now sits above Preview Mode in the tray, and the pin key is named on Pin Mode Only.

## [0.6.9] - 2026-12-16

### Added

- Pinned document menus can switch between Full Mode and page mode in place.
- New Hover Preview + Promotion mode.
- Preview Mode is now at the top of the tray menu, with the toggle key below it.

### Fixed

- Cold pins now arrive cleanly in every mode and target.
- Fixed pin mode becoming disabled after toggles or mode swaps.
- F7 now works globally.
- Pin Mode now works with Enable Preview off.
- Fixed Pin Mode → Update Preview behavior and scaling.

## [0.6.8] - 2026-12-10

### Added

- Pinned archives now open as searchable text pages.
- ArtCraft WordCraft, GridCraft, and DeckCraft are now one Office engine choice.
- Fully converted documents and ebooks open in the PDF viewer in Full Mode.
- New Plain Right Click Navigates option for pins.
- Enter now opens a focused pinned file in its default app.

### Fixed

- ArtCraft workbooks and presentations now open with the right app.
- Pin loading arc and document wait indicator now show correctly.
- Swapping pins no longer leaves the PDF viewer over the new file.
- Release test builds no longer close the running app.
- Renamed Preview Settings → PDF to Document and Autofocus on PDF to Get Focused.
- Get Focused now reaches PowerPoint pins revealed behind Explorer.
- Plain Right Click Navigates leaves full-viewer documents, sound cards, and text pages alone.

## [0.6.7] - 2026-12-10

### Added

- New image metadata switches under Preview Settings → Image → Apply Metadata.
- New Details card from a pin's right-click menu.
- Added ari and arq image support.
- ONLYOFFICE and WordCraft can draw Office documents.
- LibreOffice path can be chosen from the tray.
- WordCraft can be installed from the tray.
- Shared Office Engine TTL.
- mpv and FFmpeg paths can be chosen from the tray.

### Fixed

- Missing or changed Office engines no longer stop previews.
- Sideways pictures preview in the right orientation and position.
- Camera RAW previews now choose the right renderer and fallback, including Canon CR3 and black-frame fallback.

## [0.6.6] - 2026-12-08

### Fixed

- Animated pictures keep playing to the end when pinned.
- Large animations start faster in a pin.

## [0.6.5] - 2026-12-07

### Fixed

- GIFs no longer show frame trails.
- Pinned APNG, JPEG XL, and other animated pictures decode faster and keep playing.
- Failed or interrupted animation decodes no longer leave pins loading.
- Dragging the trackbar no longer freezes the picture.

### Changed

- Reordered Capture Method values and tray labels for clarity.
- Turning Elevate Hand-Offs on now asks for confirmation.

## [0.6.4] - 2026-11-27

### Added

- Custom previews no longer show black bars.
- New custom presets default to Placement + Hook when the hook DLL is available.
- Custom Preview Editor has clearer controls, including Path Method and Picture Window.
- New Run as Administrator and Elevate Hand-Offs options under System.
- New per-preset Child Processes, Broker Fallback, and Sibling Windows settings.
- New Respect Away Timer and Others memory settings.

### Fixed

- Custom previews keep the full box and choose the right window.
- Administrator and hand-off launches now run as the desktop user.
- Fixed quoted paths, path prefixes, Unicode pages, and missing glyph sizing.
- Tooltips are no longer mistaken for preview windows.

## [0.6.3] - 2026-11-25

### Added

- Open Path on pinned sound cards.
- Playlist rows can be highlighted for file actions.
- Run at Startup now reflects the actual Windows startup state.
- Document, ebook, page, and font previews work in elevated runs.

### Changed

- Startup entries are written quoted, and the startup key is created if missing. Failed writes show an error.

### Fixed

- Mixed Chinese and Latin text now lays out correctly.

## [0.6.2] - 2026-11-25

### Added

- Custom presets now support Arguments and Placement.
- Better launcher window detection.
- Hook support for child processes.
- Custom preview diagnostic tracing.

### Changed

- Preset deletion uses an in-app dialog.
- A preview closes when the pointer leaves and does not reopen at that spot.
- Previewed programs no longer show console windows, and editor labels are clearer.

### Fixed

- Hook no longer steals focus or resizing from the program.
- A preview is no longer dismissed by its own window.
- Closing a program no longer raises the terminal behind it.

## [0.6.1] - 2026-11-24

### Added

- Portable ZIP build with all required files.
- `.portable` marker keeps app folders beside the executable.

### Changed

- Hook DLL is found beside the executable, then in `%LOCALAPPDATA%\rust-hover-preview`.

### Fixed

- Missing hook DLL is reported and not selected.
- Installer updates no longer affect portable copies.

## [0.6.0] - 2026-11-24

### Added

- Custom previews let your own programs draw previews, from Tray → Custom Preview.
- Enable switch for custom previews.
- Drag to reorder presets; the top preset wins shared extensions.
- Per-preset capture, promotion, window, scaling, and volume controls.
- Preset deletion asks for confirmation.
- New app icon.

### Changed

- Custom Preview settings save automatically and apply immediately.

### Fixed

- Taskbar previews show the correct pin.
- Pinning videos no longer stutters or drops frames.
- Custom previews no longer flash when launched.
- Fixed preset toggle positioning.

## [0.5.11] - 2026-11-23

### Added

- Pin Mode → Scaling.
- Scaling → Bypass Placement.

### Fixed

- Swapping files in a pin no longer shrinks it twice.
- Multi-key trigger chords work correctly.
- Space in a focused media pin no longer triggers pinning.
- ImageMagick handles paths with brackets or a leading `@`.

## [0.5.10] - 2026-11-22

### Fixed

- Stale preview responses no longer blank the current preview.
- Scaling → Video → By Screen works correctly.
- Tray scaling changes apply to the next hover.
- ICO and CUR previews are no longer blurry.

## [0.5.9] - 2026-11-17

### Added

- Always Open Playlist and Camera Follows on Seek options for pinned audio.

### Fixed

- Pinned video chrome stays in sync when moved or snapped across displays.
- MPV pins stay correctly sized on monitors with different scale settings.
- Maximized pins keep their state and restore position when moved to another display.

### Changed

- Audio playlist follows the current track and reads A-Z when shuffled.

## [0.5.8] - 2026-11-15

### Fixed

- Pin Mode → Always On Top off is respected while working in a listing.

## [0.5.7] - 2026-11-15

### Added

- Pins can be opened with previews turned off.
- Home and End jump to the ends of a pin playlist.

### Fixed

- Remapped Alt no longer disables the trigger key.
- Invalid key settings report an error.
- Enable Preview no longer closes a standing pin.
- Cold HTML and font pins no longer flash the default app icon.
- Mouse picks no longer flash the listing over a pin.

## [0.5.6] - 2026-11-13

### Added

- Full Mode interactive PDF reader in pinned windows.
- New Autofocus on PDF option.
- Shared update check period for both update switches.
- Silent installs now wait for idle time.

### Changed

- Silent Auto-Update can install from any idle check.
- Memory settings regrouped and renamed.

### Fixed

- Faster cold pins for videos and documents, smoother swaps, and reliable edge resizing.
- Restored Disk Cache row in the tray.
- On Hover option is honored in Everything and Q-Dir.
- Pinned documents keep their size and position, and document walks reuse one viewer.

## [0.5.5] - 2026-11-11

### Added

- Seekbar and playback speed controls for pinned animations.
- Local environment loading at startup.
- Disable FFmpeg flag.
- In-process video header probing.

### Fixed

- mpv previews work without FFmpeg.
- Q-Dir uses the focused pane.
- Trailing-dot filenames are treated as extensionless.
- Resizing and maximizing no longer distort animations.

## [0.5.4] - 2026-11-11

### Added

- Previews in voidtools Everything results and Q-Dir panes.
- Switch to disable previews in Open/Save dialogs.
- Search field in the pinned audio playlist.
- Config file compatibility improvements for newer and older builds.

### Fixed

- Non-square video pixels, transparent pinned pictures, and animations after maximize work correctly.
- Pinned films keep their crop and no longer cover the screen while loading.
- Pins lower behind dialogs, and playlist rows animate smoothly.

## [0.5.3] - 2026-11-10

### Added

- Dropping files on a pin shows them.
- Restore Pin Mode puts a pin back on top.

### Fixed

- Bubble follows the current file.
- Shuffled playlists start around the current track.

## [0.5.2] - 2026-11-10

### Added

- Win key chords arrange a focused pinned window.

### Fixed

- Mouse picks no longer flash the listing over a pin.

## [0.5.1] - 2026-11-09

### Added

- Silent Auto-Update installs a release at startup without asking.

### Fixed

- Pins follow listing picks again.

## [0.5.0] - 2026-11-09

### Added

- Audio playlist panel with keyboard navigation, resizing, and scrolling.
- New 3D scaling option.
- Ctrl+F find bar for pinned pages, with selected text seeding, search history, and tooltips.
- Detached windows in their own process, with any number open, one tray icon, and one taskbar button.
- Detached windows follow config changes live.

### Changed

- Find bar redesigned as one row, with selection and history improvements.
- Previews moved to a separate viewer process.
- Caption and detach button updates.

### Fixed

- Find bar stays clear of scrollbars and shows full match counts.
- Detached audio continues from the pinned position.
- Pin focus and volume behavior fixed.

## [0.4.11] - 2026-11-08

### Added

- Components → Images reports camera RAW and WebP support.
- Components → Install installs missing engines with winget.
- New F3D TTL setting and 3D preview type.

### Changed

- DXF routes by geometry instead of file name.
- Build targets SSE4.2.
- 3D previews draw in the app's host window, and model rotation is smoother.

### Fixed

- Installer download links open in your browser.
- Non-model files no longer launch f3d.
- 3D previews no longer flash black windows or leave leftovers.

## [0.4.10] - 2026-11-06

### Added

- Native Windows decoding for camera RAW and system image formats.
- Pinned sound card menu configures seek modes.
- 3D model, CAD, point cloud, and scientific data previews.

### Changed

- Engine menu order improved, and TTL menus list longest durations first.

## [0.4.9] - 2026-11-04

### Changed

- Pinned caption collapses buttons one by one.

### Fixed

- Pinned animations keep playing through maximize, resize, pan, and zoom.
- Fixed film crop, DPI changes, display changes, and caption popup cleanup.

## [0.4.8] - 2026-11-03

### Added

- Pin Mode → Navigation → Image.
- Preview All Extensionless and Don't Preview Secret Files options.

### Changed

- Pinned page keyboard focus now requires a click inside the page.

### Fixed

- Taskbar thumbnail keeps the image after moving from the bubble.
- Pin menu presses, caption navigation over text, and pin icons fixed.

## [0.4.7] - 2026-11-03

### Fixed

- Pins no longer drop behind the listing during their own gesture.
- Sound card controls no longer pick the file underneath.
- Always On Top off keeps pins in the normal window order.

## [0.4.6] - 2026-11-03

### Added

- Pin Mode → Always On Top.
- Pin taskbar button shows the pin.
- Pinned window right-click menu.
- Pinned text pages are selectable, searchable, and read-only editable.
- End of File works for pinned sound without restarting the player.
- Pinned sound menu offers other programs.
- New Move To Top option.
- SVG, font specimen, and rendered HTML can be pinned.
- Updated installer and app icons.

### Changed

- Engines stay consistent during a preview.
- Pinned film seekbar, video engine order, preview measuring, file-type detection, tray settings, volume handling, and engine TTL defaults improved.

### Fixed

- Caret placement, Ctrl+C under find bar, arrow key handling, bubble/taskbar behavior, find bar typing and highlighting, caption button presses, and caption positioning fixed.

## [0.4.5] - 2026-10-18

### Added

- Mouse wheel zoom for pinned pictures.
- Image zoom background options.
- Beat marker settings for audio.
- Larger cache limits.
- Pin zoom animation settings.

### Changed

- Wheel over a pinned picture controls zoom.
- Zoom animation is smoother and background placement updated.
- Leftover file cleanup moved to the installer.

### Fixed

- Zoom jumps, window centering, and audio beat mark alignment fixed.

## [0.4.4] - 2026-10-17

### Added

- Bubble keeps showing a collapsed video.
- Bubble bars reflect app audio.
- New double-click pin options.
- AAC length display.

### Changed

- Hardware acceleration is controlled by mpv only.
- Pinned windows preserve pixels when shrinking, and default image cache increased.
- Hidden walks start players off-screen.

### Fixed

- Hidden walk steps no longer close the bubble.
- Held clicks are released when a pin moves.
- Caption and control icons redrawn.

## [0.4.3] - 2026-10-16

### Added

- Pause on Minimize in collapsed pin bubble.

### Changed

- Renamed Pause Minimized.
- Volume submenu reorganized.
- Pinned sound card menu completed.
- Config saving is now atomic and safer.

### Fixed

- End of File behavior, config save reliability, audio level at 0%, bubble interaction, and leftover player cleanup fixed.

## [0.4.2] - 2026-10-14

### Added

- Preview Settings menu.
- Image Shuffle option.

### Changed

- Renamed pinned sound End of File to Jump.
- Theme moved to System, and Subtitles moved out of the film volume list.
- Pin navigation labels and walk behavior improved.

### Fixed

- Volume 100% behavior and play/pause fixed.
- Live volume changes, looping, FFmpeg and mpv swaps, and sound card menus fixed.

## [0.4.1] - 2026-10-14

### Added

- Pin Mode → Navigation Files → Video / Audio / Others.
- Shuffle plays each sound once before repeating.

### Changed

- Pinned sound card menu, video/audio preview menus, and Loop/End of File/Shuffle rows improved.

### Fixed

- mpv pause, commands, end-of-file, playback, and loop behavior fixed.
- Pin walking and sound card fixes.

## [0.4.0] - 2026-10-13

### Added

- mpv video backend and improved video routing.
- Pin Mode with Space (QuickLook-style), caption controls, navigation arrows, minimize to bubble or taskbar, preview updates, trigger-key behavior, loading spinner, and window pinning controls.
- Pinned video transport bar, seekbar, volume, crop, and scaling improvements.
- Pinned audio card with controls, playlist, seek, volume, and normalization.
- Scaling controls for image, video, animated, audio, and text previews; HTML preview rendering and background; Remember Level and Normalize settings; Check for Updates switch.
- Pinned picture caption bar, own video volume, and open-with controls.

### Changed

- Volume remembering is now on by default; normalization is off by default.
- Tray menu regrouped and labels clarified.

### Fixed

- mpv positioning and sizing across monitors, fit-to-screen video, and pinned video playback fixed.
- Pinned audio playback, seeking, stopping, and leftover-player issues fixed.
- Subtitles, pin persistence, Explorer interaction, keyboard focus, maximizing, and layout issues fixed.

## [0.3.6] - 2026-09-27

### Added

- Audio previews with a sound card, seekbar, volume, and playback controls.
- Sounds play through Windows' media engine or FFmpeg's player, depending on the format and what is installed.
- Audio preview type, audio extension list, separate video and audio volume settings, and audio seek options.
- Renamed sounds preview by content.
- Video Normalize option and Prioritize Keyboard option.

### Fixed

- Audio stops when the pointer leaves and no longer plays on with keyboard focus or after leaving a folder.
- Audio card clock fixes.
- Typing a filename in Explorer now previews it.
- Previews close when leaving a folder or pressing Show Desktop.

### Changed

- Volume lists run loudest first.

## [0.3.5] - 2026-09-26

### Added

- Image disk cache.
- Reset to Recommended Settings and Reset Extension Lists.
- Installer asks the same setup questions on its own page.

### Fixed

- Faster hover by caching file info, reading the active view only, and reducing tray wakeups.
- No permanent spinners on video or failed reads.
- Text preview no longer covers the filename it avoids.
- Newly opened folders preview correctly, and startup no longer waits on housekeeping.

### Changed

- Image cache starts at 64 MB and document cache at 256 MB.
- Fallback workbook pages use smaller PNG files.
- Document engines start as soon as the pointer settles.

## [0.3.4] - 2026-09-25

### Added

- Calibre previews for ebooks, and comic previews for CBZ, CBR, CBC, and similar files.
- New ebook extension list.
- Renamed books preview by content.

### Changed

- CBZ moved from archives to ebooks.
- Calibre converts to PDF and exits, so it has no TTL.
- File type is always checked by content; Confirm File Type removed.
- Shared file-head reading improves speed.

### Fixed

- Previews no longer stay on screen when the pointer sweeps at speed.
- Placement, spinner position, empty first pages, and Mobipocket PDB handling fixed.

## [0.3.3] - 2026-09-24

### Added

- Engine → AFK Timer and Persistent toggles for engine TTL menus.
- PeaZip previews for extra archive formats.
- Renamed archives preview by content.
- PeaZip companion tools supported for some single-stream formats.

### Changed

- Update installer downloads only after confirmation; update prompt offers Auto, Manual, and Cancel.
- Update checks run at startup and when opening the tray menu.
- Cache menu simplified; document pages share one disk cache.
- LibreOffice profile kept in its own folder.

### Fixed

- Update checks no longer hide available updates after restart; failed downloads report errors.
- Unsupported document refusals expire after two minutes.
- PeaZip preview sizing, spinner cleanup, and cache eviction fixed.

## [0.3.2] - 2026-09-24

### Added

- ImageMagick previews for camera RAW and extra image formats.
- Magick preview switch and extension list.
- ImageMagick shown in Codecs → Engines.
- More image and vector format names supported.
- Faster tick interval default.

### Fixed

- Preview flicker and stuck spinners fixed.
- Previews close cleanly with pointer movement.
- Clipped last rows and Avoid Nothing placement fixed.
- Camera RAW previews now fill the preview correctly.
- Engine idle polling removed.

## [0.3.1] - 2026-09-24

### Added

- Third-party attribution files listing every dependency and licence.
- Generator config for the attribution files.

### Changed

- README licence section points to THIRD-PARTY.md.

### Fixed

- Previews no longer blink when closing and reopening quickly.

## [0.3.0] - 2026-09-23

### Added

- Updates can be checked once an hour from the tray menu, with installer download and prompt.
- Settling Delay and engine keep-alive settings.
- Libre preview type for CorelDRAW and other documents LibreOffice can read.
- Background LibreOffice conversions.

### Changed

- Engine settings grouped under Engine.
- Previews follow file content, not only extension.
- New files preview while the mouse is moving; more delay steps added.
- Confirm File Type default and Rust version updated.

### Fixed

- Office, SWF, file-type order, renamed-file routing, and multi-monitor preview issues fixed.
- Leftover video players from crashed runs are cleaned up.

## [0.2.14] - 2026-09-23

### Changed

- New defaults: best position, instant previews, and 200 ms rehover delay.
- config.ini grouped like the tray menu and tidied when read.
- Old renamed settings are no longer migrated.
- Installer no longer writes config.ini or startup entry; the app does it on first run.

### Fixed

- CorelDRAW previews no longer show blank pages.
- Hand edits to config.ini apply when saved.

## [0.2.13] - 2026-09-22

### Added

- Design document previews for PSD, PSB, Krita, OpenRaster, Sketch, Figma, and XD.
- Illustrator AI files preview as PDFs, with an embedded preview fallback.
- New Design preview type, scaling, and background options.
- Vector previews for WMF, EMF, EPS, and EPSI, with Vector settings.

### Changed

- SVG files moved from images to vectors.
- Vector scaling starts at Fit to Screen.

### Fixed

- Text vs drawing priority, SVG preview, PSD scaling, and EPS palette preview fixed.

## [0.2.12] - 2026-09-22

### Changed

- Scaling options moved into their own Scaling menu.
- Font background defaults to white; tray labels clarified.
- Lower Explorer load during previews.

### Fixed

- Keyboard previews in Details and Content views respect Avoid options.
- Explorer lookup retries after failure instead of leaving hover previews off.
- Stalled Explorer timeout verified.

## [0.2.11] - 2026-09-21

### Added

- Video previews without FFmpeg using Windows' media engine, with sound and looping.
- Codecs tray menu lists available engines and codecs.
- Font samples for Arabic, Hebrew, Thai, and Devanagari; Font Face option for TTC files.
- Expanded DDS support, signed DDS and HDR handling, DDS background and HDR settings.
- Videos Scaling and Animated Scaling options; configurable spinner delay.

### Changed

- README explains optional FFmpeg and Store codec extensions.
- Arabic and Hebrew specimens use right-to-left layout.
- Video probing runs in the background with a spinner; failed players close automatically.
- One small pointer spinner for all previews, with 250 ms delay.
- EXR and HDR previews use tone mapping; DDS previews choose detail level; DDS added to default image list.
- Font Face moved out of the tray; config still supports it.

### Fixed

- Animated GIF, WebP, and PNG no longer stop after the first play or freeze on long frames.
- Animations kept whole when memory allows.

## [0.2.10] - 2026-09-21

### Added

- Font previews for TTF, OTF, TTC, WOFF, and WOFF2 using WebView2.
- Font Scaling, Font Background, and Fonts preview type settings.
- TTC previews show the first face.

### Changed

- Smaller executable and faster SVG and font loading.
- EXR and GIF decoding updates.
- SVG preview removed on machines without WebView2.
- Spinner timing and failed-engine stand-down improved.

## [0.2.9] - 2026-09-21

### Added

- HEIC, HEIF, AVIF, and JPEG XL previews using installed Windows codecs.
- Decoding at preview size for lower memory use.
- Added those formats to the default image list.
- PDF Scaling, Office Scaling, and 110% text font size.

### Changed

- PDF and Office pages no longer follow overall preview scale.
- Tray menu regrouped.

## [0.2.8] - 2026-09-20

### Added

- Avoid Filename default keeps previews from covering file names.

### Changed

- New Avoid submenu and improved screen-aware placement.
- Preview spacing and mouse distances scale with display zoom.
- PDF page size remembered per file version.

### Fixed

- Avoid Filename uses display zoom.
- Previews follow the active screen and recover after zoom or sleep changes.
- PDF and Office pages fit inside the preview box.

## [0.2.7] - 2026-09-19

### Added

- SVG previews for SVG and SVGZ files, including animated SVG through WebView2 or the built-in reader.
- SVG engine keep-alive, trigger switch, background, scaling, and preview type settings.
- Decode Budget setting to cap memory and read cost per hover.

### Changed

- Upgrades remove older versions automatically; old video log removed.
- Background menu reorganized and engine disable behavior improved.

### Fixed

- Animated SVG keeps playing after engine idle.
- WebView2 processes close with the app, and all child processes join a job object.
- One Office engine per family; large pictures preview again.

## [0.2.6] - 2026-09-17

### Added

- Office previews for Word, Excel, and PowerPoint using installed Office.
- Editable Office, image, and video extension lists.
- Cache controls and new Keep Office Engine setting under Performance.

### Changed

- Extension lists sorted alphabetically; Office renders pages directly.
- Render settings restored after each page; separate Office engines per family.
- Spinner and page replacement improvements; text cache default 0.
- Removed old Office Preview submenu.

### Fixed

- PowerPoint and Excel preview on printerless machines.
- Office cleanup and failed instance handling fixed.
- Display-scale crossing, non-document Office launch, config ordering, spinner flash, Explorer crash recovery, and Publishing window fixed.

## [0.2.5] - 2026-09-17

### Added

- Archive previews with a summary and capped table-of-contents tree.
- Archive preview switch and extension list.
- Archive listings use text preview themes and font size.
- Avoid Filename option.

### Changed

- Tray menu grouped with shorter labels.
- RAR support uses UnRAR; Rust minimum version 1.88.
- Text and archive listings share the same painting.

### Fixed

- Archive listing spacing improved.

## [0.2.4] - 2026-09-17

### Added

- Image cache size setting.

### Changed

- Idle preview thread sleeps instead of polling.
- Animated previews start faster; video measuring reads dimensions and letterboxing together.
- PDF page size cached per render.

### Fixed

- Large PDFs no longer load fully into memory.
- OneDrive and SharePoint placeholders no longer start downloads.
- Huge images no longer crash the app.
- Unresponsive Explorer no longer stalls hover.

## [0.2.3] - 2026-09-17

### Changed

- Search-result previews resolve the item under the pointer or focus instead of its filename.
- Removed directory walks, background scans, and search indexing.
- Text previews wrap long lines.

### Fixed

- Search results with the same name preview their own file.
- Keyboard, Details and Content rows, multi-tab views, non-previewable items, and wrapped text height fixed.

## [0.2.2] - 2026-09-16

### Added

- Toggle Preview Types tray menu.
- Select All in the text preview menu.
- Better TS and MTS detection.

### Changed

- Enable Text Preview moved under Toggle Preview Types.

### Fixed

- Same-name search results, keyboard speed, Ctrl+A behavior, mouse and keyboard conflicts, and navigation fixes.

## [0.2.1] - 2026-09-16

### Added

- Text previews for code, Markdown, logs, NFO, RTF, and more.
- Syntax highlighting, rendered Markdown, themes, font size, full mode, toggle, and encoding detection.

### Changed

- Text sizes to its content; previews are faster after first load.

### Fixed

- Scrolling and Markdown fixes.

## [0.2.0] - 2026-09-16

### Added

- PDF previews of the first page using Windows' PDF engine.

### Fixed

- PDF previews work in normal folders and use the best available size.

## [0.1.14] - 2026-09-16

### Added

- More image formats (APNG, TGA, HDR, EXR, QOI) and more video formats.
- Animated PNG support.
- Preview Scaling menu.
- Single-instance mode and better sleep/resume handling.

### Changed

- Previews stay on the correct monitor, render smoother, and give keyboard previews priority.
- Wheel scrolling refreshes the preview.

### Fixed

- Animated image, video cleanup, keyboard and mouse switching, and folder-change fixes.

## [0.1.14-rc.10] - 2026-09-16

### Added

- Animated PNGs recognized inside .png files.

### Fixed

- Animated WebP, APNG, and GIF no longer stop part-way.

### Changed

- Smoother preview window and video playback.
- Explorer hook uses less memory.

## [0.1.14-rc.9] - 2026-09-15

### Added

- More image formats (APNG, TGA, HDR, EXR, QOI, farbfeld) and many more video formats.
- Better TS and MTS detection.

### Changed

- Video format list centralized.

### Fixed

- Stray video processes, folder previews, and first arrow-key preview after folder change fixed.

## [0.1.14-rc.8] - 2026-09-15

### Added

- System-wide mouse wheel detection.

### Fixed

- Wheel scrolling no longer leaves the preview stuck and takes over from keyboard previews.
- Scroll checks act only on stable items.

## [0.1.14-rc.7] - 2026-09-14

### Added

- Single-instance enforcement.

### Fixed

- Keyboard previews keep priority over the mouse.
- Cursor jitter no longer cancels keyboard previews.

## [0.1.14-rc.6] - 2026-09-14

### Added

- Preview Scaling menu and config option.

### Changed

- Previews fit screen edges; smoother GIF and WebP upscaling.

## [0.1.14-rc.5] - 2026-09-14

### Fixed

- Previews stay on the nearest display, avoid flicker, and reposition before showing a new frame.

## [0.1.14-rc.3] - 2026-07-03

### Added

- Sleep/resume handling and cleanup for preview and tray windows.

## [0.1.14-rc.2] - 2026-07-01

### Changed

- Faster Explorer detection and input-aware probing.
- Stationary hover check runs once per hover.

## [0.1.14-rc.1] - 2026-06-24

### Changed

- Better multi-monitor and display-change handling.

## [0.1.13] - 2026-06-03

### Changed

- Release version update.

## [0.1.13-rc.2] - 2026-05-13

### Changed

- Increased cache limits.
- Simplified deploy workflow and updated docs.

## [0.1.13-rc.1] - 2026-05-05

### Added

- Per-monitor DPI awareness.

### Changed

- Installer and build updates.

### Fixed

- High-DPI scaling artifacts fixed.

## [0.1.12] - 2026-04-30

### Changed

- Improved shell view indexing, cache clearing, and hover resolution for large result sets.
- Fixed preview state handling.

## [0.1.11] - 2026-04-30

### Added

- WebP playback FPS configuration.

### Changed

- Improved Explorer file handling, resource description, and search metadata.

## [0.1.10] - 2026-04-29

### Changed

- Restored installer upgrade prompt and limited automatic startup to first install.

## [0.1.9] - 2026-04-29

### Added

- Transparent background modes for PNG and WebP.
- Configurable same-file rehover delay and installer migration cleanup.

### Changed

- Switched to libwebp for animated WebP.
- Moved installer output to `%LOCALAPPDATA%` and updated config path handling.
- Updated tray labels and tooltip.

### Fixed

- Installer upgrade handling, startup, stuck video previews, slow Explorer probing, hover timing, and transparent image rendering fixed.

## [0.1.8] - 2026-04-29

### Added

- Optional off-trigger key, active Shell view detection, and media indexing from search roots.

### Changed

- Improved path normalization, folder caching, and installer build steps.

### Fixed

- Removed branch-triggered release deployment.

## [0.1.7] - 2026-04-28

### Added

- Windows installer packaging and build helper script.

### Changed

- Deploy workflow publishes installers; preview window and media loading refactored.

### Fixed

- Windows Installer checks and installer error handling improved.

## [0.1.6] - 2026-04-06

### Changed

- Optimized animated GIF and WebP streaming.
- Limited animations to 300 frames and 30 FPS.
- Added Confirm File Type tray option.

### Fixed

- Reduced CPU spikes, improved rapid hover, and fixed JPEG preview, mislabeled images, and image flash.

## [0.1.5] - 2026-04-01

### Changed

- Improved Explorer folder caching and media file resolution.

## [0.1.4] - 2026-03-03

### Fixed

- Residual previews after folder open removed; navigation input gate refined.

## [0.1.3] - 2026-03-03

### Added

- Input gate after folder navigation.

### Fixed

- Prevented automatic preview of the first item and started keyboard preview only after real input.

## [0.1.2] - 2026-03-03

### Added

- Separate cursor-over detection for images and videos.
- Startup grace period for video previews.

### Changed

- Improved ffplay window discovery and topmost behavior.
- Updated ffprobe and ffplay flags.

### Fixed

- Reduced premature video dismissal and false preview closures.

## [0.1.1] - 2026-03-03

### Added

- Keyboard preview support.
- Animated WebP and improved GIF/WebP streaming.
- Loading spinner overlay.
- Follow-cursor and video volume options.
- GitHub Actions workflows.

### Changed

- Refactored preview window and media streaming.
- Improved animated media playback and CPU polling.
- Config uses auto-saving INI format.

### Fixed

- Keyboard hover visibility, preview delay wording, and frame decoding fixed.

## [0.1.0] - 2026-02-03

### Added

- Image preview on hover: JPG, JPEG, PNG, GIF, BMP, ICO, TIFF, WebP.
- Animated GIF and WebP playback.
- Video preview: MP4, WebM, MKV, AVI, MOV, WMV, FLV, M4V.
- System tray controls.
- INI config file in `%APPDATA%\rust-hover-preview\config.ini`.
