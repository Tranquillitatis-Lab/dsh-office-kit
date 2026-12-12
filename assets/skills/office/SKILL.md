---
description: Route Office work across the format skills and the Office tools — render, convert, and recalculate activate when this skill loads.
---

# Office

The entry point for Office files. Load it when the format is not settled, or when
the job needs `office_render`, `office_convert`, or `office_recalculate`: those
three tools activate only after an Office skill loads, and this one always does.

## Route

| Job | Skill |
| --- | --- |
| DOCX create, read, edit, render; tracked changes, comments, fields, TOC, watermarks, templates | `office-documents` |
| PDF create, extract, forms, redact, stamp, merge, split, render | `office-pdf` |
| PPTX create, edit, inspect, render; charts, notes, templates | `office-presentations` |
| XLSX create, edit, recalculate, render; workbook diff, charts, styles | `office-spreadsheets` |
| A workbook already open in Excel or WPS must change live (Windows) | `excel-live-control` |

Load the one format skill the job needs; never load the same format twice.

## Tools

- `office_render` — pages, slides, or worksheet areas as images, returned in memory.
  Use it whenever appearance, layout, or a visual check matters; skip it when asked.
- `office_convert` — Office inputs only, never PDF. Word to `pdf` / `docx` / `odt` / `txt`;
  Excel to `pdf` / `xlsx` / `ods` / `csv`; PowerPoint to `pdf` / `pptx` / `odp`.
  `csv` needs the worksheet name. Legacy `.doc`, `.xls`, and `.ppt` enter through here.
- `office_recalculate` — `xls` / `xlsx` / `ods` in, `xlsx` or `ods` out. Writing a
  formula never calculates it; stale or absent cached values are not results.

Converted and recalculated files are temporary: copy one to the destination before
delivering, and never write over the source. For PDF export alone, check the copy is
non-empty and starts with `%PDF-`, then deliver it without rendering.

When those three tools are absent, the helper CLI does the same conversion:
`"<python>" "<cli>" convert --input <file> --to <format> [--out <path> | --temp]`.
`--temp` writes into the managed output store and returns an absolute path; copy it
to the destination before delivering. Prefer the tools when they are present.

## Runtime

Call `office_status` first, then read the `## Office runtime` block appended to this
file for the verified `python`, `cli`, `skill`, and `shared` paths, and quote them.
Without a working runtime, name the missing Python packages and say the Office skills
need them; never invent a file or claim success, and never install packages into a
global environment without the user's agreement.

## Without Python

`office_render`, `office_convert`, and `office_recalculate` run on the bundled
LibreOffice kit, so they keep working when no Python runtime is available. Creating or
editing DOCX, PPTX, or XLSX content, PDF scripting, and live Excel/WPS control do not:
never approximate them with the three tools, and never report a file you did not write.

Say which Python packages are missing, give the user the command that prepares them,
and do not install into a global environment without their agreement. Check again with
`office_status` after they install; it re-checks rather than trusting a cached record.

## Delivery

Deliver with `present` and a one-sentence summary; a bare path is not delivery. Never
overwrite an original — write `<original>-edited.<ext>`. Reopen the file to verify
content and structure, and render it when appearance changed.
