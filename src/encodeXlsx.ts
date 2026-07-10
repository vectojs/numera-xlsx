import { type Value, type Workbook } from "@vectojs/numera-core";
import ExcelJS from "exceljs";
import { applyCellFormat } from "./styleMapping";
import {
  logicalPixelsToColumnWidth,
  logicalPixelsToRowHeight,
} from "./unitConversion";

const EXCEL_ERROR_VALUES = new Set([
  "#N/A",
  "#REF!",
  "#NAME?",
  "#DIV/0!",
  "#NULL!",
  "#VALUE!",
  "#NUM!",
]);

function formulaResult(value: Value): ExcelJS.CellFormulaValue["result"] {
  if (value === null) return undefined;
  if (typeof value !== "object") return value;
  return EXCEL_ERROR_VALUES.has(value.error)
    ? { error: value.error as "#REF!" }
    : value.error;
}

function cellValue(raw: string, value: Value): ExcelJS.CellValue {
  if (raw.startsWith("=")) {
    return {
      formula: raw.slice(1),
      result: formulaResult(value),
    };
  }
  if (value === null) return null;
  if (typeof value === "object") return { error: value.error as "#VALUE!" };
  return value;
}

export async function encodeXlsx(workbook: Workbook): Promise<Uint8Array> {
  const output = new ExcelJS.Workbook();
  const snapshot = workbook.toSnapshot();
  const activeTab = Math.max(
    0,
    snapshot.sheets.findIndex((sheet) => sheet.id === snapshot.activeSheetId),
  );

  output.creator = "Numera";
  output.calcProperties.fullCalcOnLoad = true;
  output.views = [
    {
      x: 0,
      y: 0,
      width: 0,
      height: 0,
      firstSheet: activeTab,
      activeTab,
      visibility: "visible",
    },
  ];

  snapshot.sheets.forEach((sheetSnapshot, sheetIndex) => {
    const source = workbook.sheets[sheetIndex]!;
    const rowMetrics =
      sheetSnapshot.rowMetrics ?? source.model.rowMetrics.toSnapshot();
    const columnMetrics =
      sheetSnapshot.columnMetrics ?? source.model.columnMetrics.toSnapshot();
    const worksheet = output.addWorksheet(sheetSnapshot.name, {
      properties: {
        defaultRowHeight: logicalPixelsToRowHeight(rowMetrics.defaultSize),
        defaultColWidth: logicalPixelsToColumnWidth(columnMetrics.defaultSize),
      },
    });

    rowMetrics.overrides.forEach(({ index, size }) => {
      worksheet.getRow(index + 1).height = logicalPixelsToRowHeight(size);
    });
    columnMetrics.overrides.forEach(({ index, size }) => {
      worksheet.getColumn(index + 1).width = logicalPixelsToColumnWidth(size);
    });

    sheetSnapshot.cells.forEach(({ row, col, raw, format }) => {
      const target = worksheet.getCell(row + 1, col + 1);
      target.value = cellValue(raw, source.model.getValue(row, col));
      if (format) applyCellFormat(target, format);
    });
  });

  const buffer = await output.xlsx.writeBuffer();
  const bytes = buffer as unknown as {
    buffer: ArrayBufferLike;
    byteOffset: number;
    byteLength: number;
  };
  return new Uint8Array(
    bytes.buffer,
    bytes.byteOffset,
    bytes.byteLength,
  ).slice();
}
