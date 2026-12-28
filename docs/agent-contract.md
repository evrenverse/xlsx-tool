# Agent contract

Contract version `1` makes the CLI self-describing:

```bash
xlsx-tool capabilities --json
xlsx-tool doctor --json
xlsx-tool schema
xlsx-tool schema batch
xlsx-tool version --json
```

`capabilities` reports commands, mutation behavior, addressing conventions,
optional dependencies, safety properties, schemas, and resource limits.
`doctor` performs read-only runtime checks and can require LibreOffice with
`--require libreoffice`. `schema` prints bundled JSON Schema documents without
network access.

## Stable conventions

- Contract and schema versions are independent from the binary version.
- JSON data is written to stdout; diagnostics are written to stderr.
- Workbook sheet names are explicit and cell addresses use Excel A1 notation.
  A check box that lies over the cells is addressed by its name.
- Success exits `0`; so does a write that skipped locked cells, which the result
  lists under `skipped_locked`. Failures exit `1` with an `Error:` message on
  stderr, including a `validate` run that finds `must_fix` errors or frozen
  formulas. Search with no match exits `1` with the empty result on stdout and
  nothing on stderr.
- Agents should inspect, make a backup, perform a bounded operation, and read
  every changed cell back.

Backward-incompatible contract changes require a new contract major version.
Additive JSON fields and new schemas are allowed within version `1`.

The executable schemas are embedded from `internal/commands/schemas`. The
portable runtime guidance is in `skills/xlsx-tool`.
