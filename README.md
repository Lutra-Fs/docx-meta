# docx-meta

Read and edit internal metadata of Office documents (`.docx` / `.xlsx` / `.pptx`)
without unzipping them. Pure Python standard library; no auth, no network.

## Install

    make install-local    # installs wrapper into ~/.local/bin

## Agent Skill

This repository bundles an [Agent Skill](https://agentskills.io) at `skills/docx-meta/` (`SKILL.md`) and a Claude Plugin manifest under `.claude-plugin/` so coding agents can inspect and safely edit Office metadata via the `docx-meta` CLI.

- **Claude Code / Claude Plugin:** add this repository as a plugin marketplace (`lutra-docx-meta`) and install the `docx-meta` plugin.
- **Magpie / skill loaders:** import this repository directly; `.claude-plugin/plugin.json` exposes `./skills/docx-meta`.

Install the CLI first (`make install-local`) so `docx-meta` is on `PATH`.

## Commands

    docx-meta doctor                       # self-check (offline)
    docx-meta show FILE [--json]           # revision, total_time_min, dates, title, author...
    docx-meta set FILE [flags]             # edit metadata
    docx-meta parts FILE                   # list package parts
    docx-meta raw FILE PART [--json]     # dump a part verbatim (escape hatch)

## set flags

    --revision N            save count (docProps/core.xml, cp:revision); N >= 0
    --total-time M          total editing time, minutes (docProps/app.xml, TotalTime); M >= 0
    --created ISO           e.g. 2024-01-01T10:00:00Z
    --modified ISO
    --title TEXT
    --author TEXT
    --output FILE           write to a new file instead of in place
    --backup                keep FILE.bak next to the original
    --dry-run               validate flags, write nothing

In-place `set` builds the new package in `FILE.tmp`, verifies it, then copies its bytes
over `FILE` — same file, same inode, so creation time, xattrs, flags and permissions
stay put — and puts atime/mtime back. Finder and Word for Mac keep showing the
document's own dates; only the inode change time moves (it cannot be set on macOS).
Run `touch FILE` afterwards if you want the dates refreshed. Files written with
`--output` are new files with normal new-file timestamps.

The overwrite is not atomic: if the process dies mid-copy, `FILE` is corrupt but
`FILE.tmp` holds the complete new package and can be renamed over it by hand.
Pass `--backup` for a `FILE.bak` of the original as well.

## JSON policy

All commands accept `--json` (before or after the subcommand; `raw` then returns
`{"ok": true, "file", "part", "content"}` instead of the bare part). Success: `{"ok": true, ...}`.
Errors go to stderr as `{"ok": false, "error": "..."}` with exit code 1. Invalid flag values,
such as `--revision abc` or a negative count, are usage errors: exit code 2, with the same
JSON error line on stderr when `--json` is given. No credentials involved.
`set` also reports `fs_times`: `preserved` (in place), `fresh` (`--output`), or
`not-preserved` (restore failed; a warning goes to stderr).

## Examples

    docx-meta show report.docx --json
    docx-meta set report.docx --revision 42 --total-time 180 --backup
    docx-meta set report.docx --title "Final" --output final.docx
