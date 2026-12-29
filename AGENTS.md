# AGENTS.md

## What this is

Windows 11 tray app in Rust: hovering a file in Explorer previews it in-process or through an external engine; middle-click or Space pins that preview to a window of its own.

- **Stack:** Rust 2021 (`windows` crate, raw Win32 — no GUI framework, no async runtime), GDI/D3D11 into layered windows, WebView2 for SVG/font/HTML pages, and external tools (mpv, ffplay, LibreOffice, ImageMagick, PeaZip, Calibre) as child processes. `README.md` is the user's side; `GLOSSARY.md` and `ARCHITECTURE.md` are the engineering side.

## Where to start

1. **[GLOSSARY.md](GLOSSARY.md) first.** It is the handoff vocabulary: the terms agents get wrong, the process and window model, config keys and defaults, tray row order, module map, and invariants/traps. Use it to find the right words and the right files fast.
2. **[ARCHITECTURE.md](ARCHITECTURE.md) for detail.** Each glossary entry names the section to read. `ARCHITECTURE.md` says why, and in what order, one section per subsystem; read only the section your change touches.
3. **User-visible labels and keys:** `docs/tray.md` and `docs/configuration.md`.
4. **The code is the final answer.** Neither document substitutes for reading the code before changing behaviour. When a change alters a menu row, default, key, or term, update `GLOSSARY.md` and the matching `ARCHITECTURE.md` paragraph in the same change.
