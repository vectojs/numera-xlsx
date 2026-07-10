export interface XlsxLimits {
  maxInputBytes: number;
  maxArchiveEntries: number;
  maxUncompressedBytes: number;
  maxSheets: number;
  maxRowsPerSheet: number;
  maxColumnsPerSheet: number;
  maxPopulatedCells: number;
}

export const DEFAULT_XLSX_LIMITS: Readonly<XlsxLimits> = Object.freeze({
  maxInputBytes: 64 * 1024 * 1024,
  maxArchiveEntries: 4096,
  maxUncompressedBytes: 512 * 1024 * 1024,
  maxSheets: 256,
  maxRowsPerSheet: 1_048_576,
  maxColumnsPerSheet: 16_384,
  maxPopulatedCells: 5_000_000,
});

export function resolveXlsxLimits(
  overrides: Partial<XlsxLimits> = {},
): XlsxLimits {
  return { ...DEFAULT_XLSX_LIMITS, ...overrides };
}
