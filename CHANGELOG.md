# Changelog

All notable changes to this project are documented in this file.

## Unreleased

### Added

- Initial repository, package, governance, and verification contracts.
- Bounded ZIP central-directory preflight with typed malformed-archive, ZIP64,
  encryption, unsupported-content, and resource-limit errors.
- Sparse Core workbook encoding to XLSX with ordered sheets, active tab,
  literals, formulas, basic formats, and logical row/column metric conversion.

### Changed

- Renamed the package and repository to `@vectojs/numera-xlsx` and adopted the
  exact published `@vectojs/numera-core@0.3.1` document model, including
  boolean cell literal fidelity.
