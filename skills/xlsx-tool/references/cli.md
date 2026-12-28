# CLI reference

Use `xlsx-tool <command> --help` as the authoritative option reference.

## Agent discovery

```bash
xlsx-tool capabilities --json
xlsx-tool doctor --json
xlsx-tool doctor --json --require libreoffice
xlsx-tool schema
xlsx-tool schema batch
xlsx-tool version --json
```

Use the bundled schema as the authoritative batch shape. The contract reports
hard input limits and whether each command mutates files.

## Discovery and reading

```bash
xlsx-tool sheets workbook.xlsx --json
xlsx-tool info workbook.xlsx --json
xlsx-tool find workbook.xlsx "Total" --json
xlsx-tool read workbook.xlsx Summary --range A1:D20 --json
xlsx-tool read workbook.xlsx Summary --cells B5,C5 --json
```

After the cells, `read` lists the notes of the sheet or of the range (`notes` in
JSON): comments, the messages of input rules and the text of text boxes, each
with the cells it stands at. `--cell` and `--cells` leave them out.

`find` returns exit code 1 when nothing matches. It compares with the text a cell
displays, number format applied: a cell showing `1,250.00` is not found by
`1250`.

Multi-sheet reads over 10,000 cells require `--confirm-large`. A read of one
whole sheet is not limited: check its dimension with `info` first.

## Editing

```bash
xlsx-tool write workbook.xlsx Summary C5 "1250.00" --json
xlsx-tool write workbook.xlsx Summary C6 "=SUM(C2:C5)" --json
xlsx-tool batch workbook.xlsx changes.json --json
```

Check boxes that lie over the cells have a name instead of a cell:

```json
[{"sheet": "Form", "checkbox": "Check Box 1", "value": true}]
```

`read` lists them after the cells (`checkboxes` in JSON) with their label, the
range they cover and their state. Setting a box also sets the cell it is linked
to; a box whose linked cell is locked is reported under `skipped_locked`. When
two boxes of a sheet have the same name, the error names their numbers, which
work in place of the name.

Inspect `xlsx-tool batch --help` and `xlsx-tool schema batch` before
constructing the JSON payload. Writes replace the target atomically after a
successful save.

Pass numbers without thousands separators, in `batch` as JSON numbers. A single
comma is read as the decimal comma: `"1,234"` is stored as 1.234, and
`"1,234.56"` as 1.23456 with an entry in `warnings`. Dates stay text; write the
Excel serial number into a cell with a date format.

## Recalculation

```bash
xlsx-tool recalc result.xlsx
```

Recalculation requires LibreOffice on `PATH` and refreshes the cached formula
results in place; formula text, formats and everything else in the file stay as
they are. Its exit code covers recalculation only:
formula errors and unfilled required cells are content, not failure, and leave
it at 0. Use `validate` to judge them.

## Validation

```bash
xlsx-tool validate result.xlsx --baseline original.xlsx --json
```

Validation requires LibreOffice on `PATH`, recalculates the result in place,
and compares formulas and fillable cells to the baseline.
