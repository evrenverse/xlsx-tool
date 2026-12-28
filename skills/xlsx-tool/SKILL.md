---
name: xlsx-tool
description: Inspect, search, read, edit, batch-update, and validate Microsoft Excel XLSX workbooks with the xlsx-tool CLI. Use when an agent must understand or modify an .xlsx file while keeping reads bounded, producing machine-readable JSON, preserving workbook structure, and verifying every write.
---

# XLSX Tool

Use `xlsx-tool` instead of writing a one-off spreadsheet script.

## Prepare

1. If `command -v xlsx-tool` finds nothing, run `go install ./cmd/xlsx-tool` in
   a checkout of this repository, otherwise
   `go install github.com/evrenverse/xlsx-tool/cmd/xlsx-tool@latest`.
2. Run `xlsx-tool schema batch` before you write structured input.
3. Work on a copy unless the user explicitly wants an in-place edit.
4. `recalc` and `validate` need LibreOffice. Run `xlsx-tool doctor --json` before
   you use them; it shows whether LibreOffice is installed.

## Inspect before editing

1. Run `xlsx-tool info <file> --json`.
2. Use `find --json`, a bounded `read --range`, or `read --cells`.
3. Avoid dumping complete large sheets into context.

## Edit and verify

1. Prefer one `batch` operation for multiple changes.
2. `write` stores a value with a leading `=` as a formula. In `batch` use the
   `formula` field; a `value` that starts with `=` is stored as text.
3. A sheet may have check boxes that lie over the cells: `info` counts them,
   `read` lists them after the cells. Tick them in the same `batch` with
   `"checkbox": "<name>"` instead of `"cell"`. Nobody can click a box marked
   `locked` in Excel, `batch` ticks it all the same. A check box inside a cell
   is a TRUE/FALSE cell.
4. Heed the notes that `read` lists last: comments, the messages of input rules
   and text boxes. They often say what a cell expects.
5. Read every changed cell back with `--json`. Check `skipped_locked` and
   `warnings` in the write result too: a locked cell on a protected sheet is not
   written although the exit code is 0.
6. `write` and `batch` do not calculate: until `recalc` or `validate` has run,
   `read` shows the old result of every formula that depends on a changed cell.
   Run `recalc` before you read or pass on a calculated value, unless step 7
   applies.
7. If a baseline is available and LibreOffice is installed, run `validate`.
8. Report the output path and any validation limitation.

Never overwrite the only copy of an important workbook. Do not claim complete
format preservation without checking the resulting file.

Read [references/cli.md](references/cli.md) when command syntax or exit behavior
is needed.
