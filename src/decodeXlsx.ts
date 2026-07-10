import {
  type CellFormat,
  type PopulatedCell,
  type SheetAxisMetricsSnapshot,
  type SheetSnapshot,
  Workbook,
} from "@vectojs/numera-core";
import ExcelJS from "exceljs";
import { XlsxError } from "./XlsxError";
import { resolveXlsxLimits, type XlsxLimits } from "./XlsxLimits";
import { preflightXlsxArchive } from "./ZipPreflight";
import {
  columnWidthToLogicalPixels,
  rowHeightToLogicalPixels,
} from "./unitConversion";

type XlsxLoadBuffer = Parameters<ExcelJS.Xlsx["load"]>[0];

const CORE_NUMBER_FORMATS: Readonly<
  Record<string, NonNullable<CellFormat["numberFormat"]>>
> = {
  General: "general",
  "0.00": "number",
  "$#,##0.00": "currency",
  "0.00%": "percent",
};

export interface DecodeXlsxOptions {
  limits?: Partial<XlsxLimits>;
}

interface DecodedSheet extends SheetSnapshot {
  name: string;
}

interface SparseCellModel extends Omit<ExcelJS.CellModel, "address"> {
  address: string | ExcelJS.Address;
}

interface SparseRowModel extends Omit<ExcelJS.RowModel, "cells"> {
  cells: SparseCellModel[];
}

function resourceLimit(message: string): never {
  throw new XlsxError("RESOURCE_LIMIT", message);
}

function unsupportedContent(message: string): never {
  throw new XlsxError("UNSUPPORTED_CONTENT", message);
}

function validateLimits(limits: XlsxLimits): void {
  Object.entries(limits).forEach(([name, value]) => {
    if (!Number.isSafeInteger(value) || value < 1) {
      resourceLimit(`${name} must be a positive safe integer.`);
    }
  });
}

function argbToCss(
  color: Partial<ExcelJS.Color> | undefined,
): string | undefined {
  const argb = color?.argb;
  if (!argb || !/^[0-9a-f]{8}$/i.test(argb)) return undefined;
  return `#${argb.slice(2).toLowerCase()}`;
}

function cellFormat(cell: ExcelJS.Cell): CellFormat | undefined {
  const format: CellFormat = {};
  const fill = cell.fill;
  if (fill?.type === "pattern" && fill.pattern === "solid") {
    const background = argbToCss(fill.fgColor);
    if (background) format.background = background;
  }
  if (cell.font?.bold !== undefined) format.bold = cell.font.bold;
  if (cell.font?.italic !== undefined) format.italic = cell.font.italic;
  const foreground = argbToCss(cell.font?.color);
  if (foreground) format.foreground = foreground;
  const alignment = cell.alignment?.horizontal;
  if (alignment === "left" || alignment === "center" || alignment === "right") {
    format.horizontalAlign = alignment;
  }
  if (typeof cell.numFmt === "string") {
    const numberFormat = CORE_NUMBER_FORMATS[cell.numFmt];
    if (numberFormat) format.numberFormat = numberFormat;
  }
  return Object.keys(format).length > 0 ? format : undefined;
}

function cellRaw(cell: ExcelJS.Cell): string {
  if (cell.type === ExcelJS.ValueType.Formula) {
    if (!cell.formula)
      unsupportedContent(`Cell ${cell.address} has no formula source.`);
    return `=${cell.formula}`;
  }
  if (cell.type === ExcelJS.ValueType.Number) return String(cell.value);
  if (cell.type === ExcelJS.ValueType.Boolean)
    return cell.value ? "TRUE" : "FALSE";
  if (cell.type === ExcelJS.ValueType.String) {
    if (typeof cell.value !== "string") {
      unsupportedContent(`Cell ${cell.address} has an invalid string value.`);
    }
    if (cell.value.startsWith("=")) {
      unsupportedContent(
        `Text cell ${cell.address} starts with = and cannot be represented without escaping.`,
      );
    }
    return cell.value;
  }
  if (cell.type === ExcelJS.ValueType.Error) {
    const error = (cell.value as ExcelJS.CellErrorValue | null)?.error;
    if (error === "#REF!") return "=#REF!";
    unsupportedContent(
      `Excel error ${error ?? "unknown"} in ${cell.address} is unsupported.`,
    );
  }
  if (cell.type === ExcelJS.ValueType.Null) return "";
  unsupportedContent(
    `Cell ${cell.address} uses an unsupported XLSX value type.`,
  );
}

function metricSnapshot(
  defaultSize: number,
  overrides: Array<{ index: number; size: number }>,
): SheetAxisMetricsSnapshot {
  if (!Number.isFinite(defaultSize) || defaultSize <= 0) {
    unsupportedContent("The XLSX sheet has an invalid default axis size.");
  }
  return { defaultSize, overrides };
}

function decodeSheet(
  worksheet: ExcelJS.Worksheet,
  limits: XlsxLimits,
): DecodedSheet {
  // ExcelJS's public row iterator omits style-only cells. Its serialized model
  // remains sparse and includes them, which preserves Core format-only cells.
  const model = worksheet.model as ExcelJS.WorksheetModel & {
    rows?: SparseRowModel[];
  };
  const persistedRows = model.rows ?? [];
  let rows = Math.max(1, worksheet.rowCount);
  let cols = Math.max(1, worksheet.columnCount);
  persistedRows.forEach((row) => {
    rows = Math.max(rows, row.number);
    row.cells.forEach((cell) => {
      const address =
        typeof cell.address === "string" ? cell.address : cell.address.address;
      cols = Math.max(cols, worksheet.getCell(address).fullAddress.col);
    });
  });
  if (rows > limits.maxRowsPerSheet) {
    resourceLimit(
      `Sheet ${worksheet.name} has ${rows} rows; the limit is ${limits.maxRowsPerSheet}.`,
    );
  }
  if (cols > limits.maxColumnsPerSheet) {
    resourceLimit(
      `Sheet ${worksheet.name} has ${cols} columns; the limit is ${limits.maxColumnsPerSheet}.`,
    );
  }

  const rowDefault = rowHeightToLogicalPixels(
    worksheet.properties.defaultRowHeight ?? 15,
  );
  const columnDefault = columnWidthToLogicalPixels(
    worksheet.properties.defaultColWidth ?? 8.43,
  );
  const rowOverrides: Array<{ index: number; size: number }> = [];
  const columnOverrides: Array<{ index: number; size: number }> = [];
  const cells: PopulatedCell[] = [];

  persistedRows.forEach((row) => {
    if (row.height !== undefined) {
      rowOverrides.push({
        index: row.number - 1,
        size: rowHeightToLogicalPixels(row.height),
      });
    }
    row.cells.forEach((cellModel) => {
      const address =
        typeof cellModel.address === "string"
          ? cellModel.address
          : cellModel.address.address;
      const cell = worksheet.getCell(address);
      const raw = cellRaw(cell);
      const format = cellFormat(cell);
      if (raw === "" && !format) return;
      if (cells.length >= limits.maxPopulatedCells) {
        resourceLimit(
          `Sheet ${worksheet.name} exceeds the ${limits.maxPopulatedCells} populated-cell limit.`,
        );
      }
      cells.push({
        row: cell.fullAddress.row - 1,
        col: cell.fullAddress.col - 1,
        raw,
        format,
      });
    });
  });

  worksheet.columns.forEach((column) => {
    if (column.width !== undefined && column.number !== undefined) {
      columnOverrides.push({
        index: column.number - 1,
        size: columnWidthToLogicalPixels(column.width),
      });
    }
  });

  return {
    name: worksheet.name,
    rows,
    cols,
    cells,
    rowMetrics: metricSnapshot(rowDefault, rowOverrides),
    columnMetrics: metricSnapshot(columnDefault, columnOverrides),
  };
}

export async function decodeXlsx(
  bytes: Uint8Array,
  options: DecodeXlsxOptions = {},
): Promise<Workbook> {
  const limits = resolveXlsxLimits(options.limits);
  validateLimits(limits);
  preflightXlsxArchive(bytes, limits);

  const input = new ExcelJS.Workbook();
  try {
    await input.xlsx.load(bytes as unknown as XlsxLoadBuffer);
  } catch (error) {
    throw new XlsxError(
      "INVALID_ARCHIVE",
      `The XLSX parser could not read this archive: ${error instanceof Error ? error.message : "unknown error"}`,
    );
  }

  if (input.worksheets.length === 0) {
    unsupportedContent("The XLSX workbook contains no worksheets.");
  }
  if (input.worksheets.length > limits.maxSheets) {
    resourceLimit(
      `XLSX workbook has ${input.worksheets.length} sheets; the limit is ${limits.maxSheets}.`,
    );
  }

  const sheets = input.worksheets.map((worksheet) =>
    decodeSheet(worksheet, limits),
  );
  const activeTab = Math.min(
    Math.max(0, input.views[0]?.activeTab ?? 0),
    sheets.length - 1,
  );

  try {
    return Workbook.fromSnapshot({
      version: 1,
      activeSheetId: `sheet-${activeTab + 1}`,
      sheets: sheets.map((sheet, index) => ({
        ...sheet,
        id: `sheet-${index + 1}`,
      })),
    });
  } catch (error) {
    throw new XlsxError(
      "UNSUPPORTED_CONTENT",
      `The XLSX workbook cannot be represented by Numera: ${error instanceof Error ? error.message : "unknown error"}`,
    );
  }
}
