# Language files

Each `<locale>.json` here is one language, baked into the build. `en-US.json` is the template and the master: copy it to `<locale>.json`, translate the values and leave the keys and their `{name}` placeholders alone. A partial file is fine — English answers for any key it leaves out. The file the app seeds into the language folder holds only the keys a built-in translation carries, never English lines; **Add Missing Keys to File** appends the rest on request.

The full guide — how the layers fall back, the language folder beside `config.ini`, the tray rows that write to it, and what is deliberately not translated — is [docs/translations.md](../docs/translations.md).

`cargo test --test language_files` checks every file here against `en-US.json`.
