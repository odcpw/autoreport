# AutoBericht skill

With repository access, ask Work to fetch `https://github.com/odcpw/autoreport`, read **[source/SKILL.md](source/SKILL.md)** and run its maintained helpers. No ZIP upload is needed. The [root README](../README.md#use-the-skill) has a ready-to-use prompt.

Without repository access, attach **[autobericht-skill.zip](autobericht-skill.zip)** to a chat that can read ZIP files. If ZIP extraction is unavailable, attach **[AutoBericht_portable.md](AutoBericht_portable.md)** instead. These contain the same complete instructions and executable helpers. Reading them does not automatically install a permanent skill or grant tools.

For a visit, provide the recording, project Sidecar and your style guide. The library is already in the Sidecar. For initial setup, provide anonymised past reports and ask for a Masterbericht, personal library and style guide. Photos stay on the work computer. Available transcription and file tools depend on the chat environment.

The `source/` subfolder is both the maintained source and the executable entry point for Work. The recording becomes a saved transcript and structured evidence record before it is reconciled into the Sidecar. Progress, individual tags, chapter destinations and corrections can be checked and resumed. Personal guides and libraries are not bundled here.

## Maintenance

Edit [source/SKILL.md](source/SKILL.md) and its resources, then run from the repository root:

```sh
python3 skill/source/scripts/build_distribution.py
```

Commit the source changes, the ZIP and portable document in this folder, and `program/build/skill-manifest.json`. CI rebuilds them and checks for differences. There is one distributed copy of each format; temporary builds can use `--output` outside the source folder. To install directly from source, copy `skill/source/` into the destination's `autobericht` skill directory.
