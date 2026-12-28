# Changelog

All notable changes are documented here. This project follows Semantic
Versioning and keeps an [Unreleased] section.

## [Unreleased]

## [0.2.0] - 2026-12-29

Replaces 0.1.0, until now the only version that
`go install github.com/evrenverse/xlsx-tool/cmd/xlsx-tool@latest` found. If you
use it, install this one.

- Recalculate workbooks that already carry formula results. In 0.1.0 `recalc` and
  `validate` left such results in place and reported success, so totals stayed
  old after a changed input.
- Show and set the check boxes that lie over the cells of a sheet. `read` lists
  them with name, label and state, `info` counts them, and `batch` ticks one with
  `{"sheet": "Form", "checkbox": "Check Box 1", "value": true}`; the cell it is
  linked to follows. Until now nothing told that a sheet had such boxes. A box
  that the sheet's protection keeps a person from clicking is marked as locked.
- Show what a sheet tells beside its cells. `read` lists its comments, the
  messages of its input rules and the text of its text boxes under `notes`, each
  with the cells it stands at. Until now a rule written there went unseen.
- Keep three things that a save lost: the check boxes inside cells, which turned
  into the text TRUE or FALSE; drop-down lists with a comma in an entry, which
  came back empty; and the older kind of password that protects the structure of
  a workbook.
- Keep the workbook as it is on `recalc` and `validate`: only the cached formula
  results are taken over from LibreOffice. Before, the file was replaced by
  LibreOffice's own export, which rewrote formula text (`FALSE` to `FALSE()`,
  `SUM(B1:B1)` to `SUM(B1)`), number formats, colors, fonts, page setup and
  printer settings.
- Calculate formulas that look for a line break in a text cell. LibreOffice
  drops the break when a formula refers to the cell, so `SEARCH(CHAR(10),A1)`
  came back as an error in a workbook that is right in Excel.
- Keep the protection options of a sheet on `write` and `batch`. A protected
  sheet that names no option for formatting cells or inserting and deleting rows
  and columns locks them; the saved sheet allowed them.
- Recalculate without asking the print service. LibreOffice waited 30 seconds for
  it on every run on a machine where none answers.
- Accept `--json` on `sheets`, as the README, the skill and `capabilities` say.
- Warn when a value such as `1,234.56` is written as text: one comma is the
  decimal comma, so 1.23456 is stored. The stored value stays as it was.
- Say for each locked cell that `write` or `batch` skips whether it holds a
  formula or a value that is now missing from the file. Until now the plain
  output called every locked cell a formula cell.
- Show the range that holds content as the `dimension` of `info`. Before, it was
  the stored one, which can be wrong; an empty sheet now has an empty one.
- Quote the sheet names in the error for an unknown sheet.
- Update Excelize to 2.11.1 and the golang.org/x modules. Building needs Go
  1.26.12 or newer.
- Describe in the help and the skill what `find` compares with, which cells a
  write skips, when formula results are stale and which reads are limited.

## [0.1.0] - 2026-07-24

- Prepare the independent public release.
- Add an Agent Skill and Codex plugin manifest.
- Isolate LibreOffice recalculation behind a private temporary profile.
- Update Excelize and transitive dependencies.
- Add a versioned, machine-readable Agent Contract with capabilities, doctor,
  version, and bundled JSON Schema commands.
- Add a `recalc` command that refreshes formula caches in place and reports
  only whether recalculation succeeded, leaving content judgement to
  `validate`.
- Add explicit workbook expansion and batch limits, fuzz tests, race-tested
  coverage enforcement, and a real CLI locate-edit-verify eval.
- Add CI, CodeQL, dependency review, OpenSSF Scorecard, SBOMs, and provenance
  attestations with commit-pinned GitHub Actions.
- Add architecture, threat-model, compatibility, release, support, governance,
  and public-publishing documentation.

[Unreleased]: https://github.com/evrenverse/xlsx-tool/compare/v0.2.0...HEAD
[0.2.0]: https://github.com/evrenverse/xlsx-tool/releases/tag/v0.2.0
[0.1.0]: https://github.com/evrenverse/xlsx-tool/releases/tag/v0.1.0
