# Changelog

## Unreleased

- **Windows-safe saves.** Document writes now stage beside the target and replace it through a retrying
  `replace_file`; a persistent lock (file open in Word/Excel/PowerPoint, or read-only) is refused with a clear
  `file_locked` message and the original file is left untouched instead of surfacing a raw WinError 5.
- **`nth` is consistently 0-based** for `docx_tracked_edit` and `docx_comment`; the 0-based tool value is converted
  to paper-docx's 1-based `find_one` index at the boundary, so `nth=0` edits the first occurrence.

## v0.1.1

- **Plugin id is now `office-desk`.** `hermes-office` is already taken by another plugin in the Hermes plugin
  catalog, and Hermes installs a plugin under its manifest name, so the two would collide. The repository keeps its
  name. Enable `office-desk` in `config.yaml`; an existing Desk in `plugin-data/hermes-office` is still used.
- **Settings through Hermes.** `plugin.yaml` declares `config_schema` (`folders`, `default_author`,
  `recalc_timeout`). Hermes renders them under Desktop Settings > Plugins > office-desk and stores them under
  `plugins.entries.office-desk.settings`. The plugin has no settings UI of its own.
- Manifest: declares `provides_hooks` (`pre_llm_call`, `post_llm_call`), `author`, `homepage`, `api_version`.
- README: settings and a disclosure section (files, LibreOffice subprocess, session store, no network).

## v0.1.0

- First public release: 14 guarded Office tools, the Desk page, receipts and revert.
