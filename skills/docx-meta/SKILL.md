---
name: docx-meta
description: "Read and edit Office metadata (revision/save count, TotalTime editing minutes, created/modified timestamps, title, author) for .docx/.xlsx/.pptx via the docx-meta CLI."
license: MIT
---

# docx-meta

Offline CLI for Office Open XML package metadata (no auth, no network).

## Requirements language

`MUST`, `MUST NOT`, `SHOULD`, and `MAY` carry BCP 14 meanings ([RFC 2119](https://www.rfc-editor.org/rfc/rfc2119), [RFC 8174](https://www.rfc-editor.org/rfc/rfc8174)) only when capitalized.

## Preflight

```bash
command -v docx-meta && docx-meta doctor --json
```

If `docx-meta` is missing, report it; if setup or repair was requested, follow the install steps in the `docx-meta` repository (`make install-local`) and then resume the document task.

## Workflow

1. **Read:** `docx-meta show FILE --json` (fields: `revision`, `total_time_min` in `docProps/app.xml`, `created`, `modified`, `title`, `author`, plus read-only `last_modified_by`, `application`, `pages`, `words`).
2. **Inspect parts (when needed):** `docx-meta parts FILE --json` or `docx-meta raw FILE docProps/core.xml`.
3. **Preview and edit:** State the exact fields changing, run `docx-meta set FILE ... --dry-run`, then run `docx-meta set FILE ...` with `--backup` (in-place `.bak`) or `--output NEW.docx` (`set` edits in place by default).
4. **Verify:** Re-run `docx-meta show FILE --json` and confirm every requested field matches.

## Safety boundaries

- **Single-file writes:** You MUST NOT overwrite a user document in place without first stating the exact fields changing and passing `--backup` or writing to a new `--output` path.
- **Bulk edits:** You MUST obtain explicit user approval for the target file list before running `set` across multiple files.

## Done when

`docx-meta show FILE --json` read back after `set` matches every requested field and the backup or output path is reported.

## Examples

```bash
docx-meta show report.docx --json
docx-meta set report.docx --revision 42 --total-time 180 --modified 2025-05-05T09:00:00Z --backup
docx-meta set report.docx --title "Final" --output final.docx
```
