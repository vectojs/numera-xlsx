# @vectojs/sheets-xlsx

> Guarded XLSX import and export for the VectoJS Sheets family.

`@vectojs/sheets-xlsx` converts between environment-neutral `Uint8Array` XLSX
archives and the pure `@vectojs/sheets-core` workbook model. It owns OOXML
mapping, resource limits, ZIP preflight, and Excel unit conversion; it has no
Canvas, DOM, filesystem, CLI, or MCP responsibility.

## Status

The package is under initial implementation and is not published yet. Its first
release will expose asynchronous encode/decode functions after fixture,
security, and browser verification.

## Development

```bash
bun install --frozen-lockfile
just verify
```

## Release

Public interface changes require a Changeset. Publishing is triggered only by
an exact `@vectojs/sheets-xlsx@<version>` Git tag after CI and CodeQL pass.

## License

[MIT](./LICENSE) © 2026 Xuepoo
