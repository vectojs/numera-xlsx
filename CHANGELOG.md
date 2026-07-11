# Changelog

## 0.1.2

### Patch Changes

- ec0bf05: Align the exact Numera Core dependency to 0.5.0 so consumers share one
  Workbook type while using range sorting and XLSX together.

## 0.1.1

### Patch Changes

- dbae281: Align the exact Numera Core dependency to `0.4.0` so applications use one
  Workbook type across Core and XLSX boundaries.

## 0.1.0

### Minor Changes

- Publish guarded XLSX encode/decode for Numera Core workbooks, including ZIP
  preflight, typed resource errors, sparse formats, dimensions, and active tabs.

All notable changes to this project are documented in this file.

## Unreleased

### Added

- Initial repository, package, governance, and verification contracts.
- Bounded ZIP central-directory preflight with typed malformed-archive, ZIP64,
  encryption, unsupported-content, and resource-limit errors.
- Sparse Core workbook encoding to XLSX with ordered sheets, active tab,
  literals, formulas, basic formats, and logical row/column metric conversion.
- Guarded XLSX decoding into Core snapshots with post-parse workbook limits,
  sparse format-only cell preservation, and explicit unsupported-content errors.

### Changed

- Exact-pin `@vectojs/numera-core@0.5.0` so consumers share one nominal
  Workbook type while adopting stable range-row sorting.
- Exact-pin `@vectojs/numera-core@0.4.0` so consumers share one nominal
  Workbook type while adopting formula-aware range-transfer primitives.
- Renamed the package and repository to `@vectojs/numera-xlsx` and adopted the
  exact published `@vectojs/numera-core@0.3.1` document model, including
  boolean cell literal fidelity.
