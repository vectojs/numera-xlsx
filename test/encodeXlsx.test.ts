import { describe, expect, it } from "bun:test";
import { Workbook } from "@vectojs/numera-core";
import ExcelJS from "exceljs";
import { encodeXlsx } from "../src";

describe("encodeXlsx", () => {
  it("writes ordered sheets, typed values, formulas, and active-sheet intent", async () => {
    const workbook = new Workbook({ name: "Budget", rows: 50, cols: 20 });
    const budget = workbook.activeSheet.model;
    budget.setCell(0, 0, "Revenue");
    budget.setCell(0, 1, "42.5");
    budget.setCell(0, 2, "TRUE");
    budget.setCell(0, 3, "=B1*2");
    const forecast = workbook.addSheet("Forecast", { rows: 20, cols: 10 });
    forecast.model.setCell(0, 0, "Next quarter");
    workbook.setActiveSheet(forecast.id);

    const bytes = await encodeXlsx(workbook);
    const decoded = new ExcelJS.Workbook();
    await decoded.xlsx.load(bytes as unknown as Buffer);

    expect(decoded.worksheets.map((sheet) => sheet.name)).toEqual([
      "Budget",
      "Forecast",
    ]);
    const decodedBudget = decoded.getWorksheet("Budget")!;
    expect(decodedBudget.getCell("A1").value).toBe("Revenue");
    expect(decodedBudget.getCell("B1").value).toBe(42.5);
    expect(decodedBudget.getCell("C1").value).toBe(true);
    expect(decodedBudget.getCell("D1").value).toEqual({
      formula: "B1*2",
      result: 85,
    });
    expect(decoded.views[0]?.activeTab).toBe(1);
  });

  it("maps supported formats and sparse logical axis sizes to Excel units", async () => {
    const workbook = new Workbook({ name: "Styled", rows: 50, cols: 20 });
    const model = workbook.activeSheet.model;
    model.setCell(1, 1, "12.5");
    model.setFormat(1, 1, {
      background: "#fef3c7",
      foreground: "#1d4ed8",
      bold: true,
      italic: true,
      horizontalAlign: "center",
      numberFormat: "currency",
    });
    model.setFormat(4, 3, { background: "#dcfce7" });
    model.setAxisSize("row", 1, 40);
    model.setAxisSize("column", 2, 140);

    const bytes = await encodeXlsx(workbook);
    const decoded = new ExcelJS.Workbook();
    await decoded.xlsx.load(bytes as unknown as Buffer);
    const sheet = decoded.getWorksheet("Styled")!;
    const cell = sheet.getCell("B2");

    expect(cell.font).toMatchObject({
      bold: true,
      italic: true,
      color: { argb: "FF1D4ED8" },
    });
    expect(cell.fill).toMatchObject({
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFFEF3C7" },
    });
    expect(cell.alignment).toMatchObject({ horizontal: "center" });
    expect(cell.numFmt).toBe("$#,##0.00");
    expect(sheet.getCell("D5").fill).toMatchObject({
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFDCFCE7" },
    });
    expect(sheet.properties.defaultRowHeight).toBeCloseTo(18, 5);
    expect(sheet.properties.defaultColWidth).toBeCloseTo(15.285714, 5);
    expect(sheet.getRow(2).height).toBeCloseTo(30, 5);
    expect(sheet.getColumn(3).width).toBeCloseTo(19.285714, 5);
  });
});
