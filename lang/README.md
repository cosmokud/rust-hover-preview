# Language files

Each `<locale>.json` file here is one language, baked into the app. `en-US.json` is the master template and the base translation: copy it to `<locale>.json`, translate the values, and leave the keys and their `{name}` placeholders alone. A partial file works. English fills any key you leave out.

The file the app seeds into the language folder holds only keys that the built-in translation has, never English lines. **Add Missing Keys to File** adds the rest on request.

Read [docs/translations.md](../docs/translations.md) for the full guide: the fallback order, the language folder beside `config.ini`, the tray commands that write to it, and what is not translated.

`cargo test --test language_files` checks every file here against `en-US.json`.
