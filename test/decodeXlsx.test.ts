import { describe, expect, it } from "bun:test";
import ExcelJS from "exceljs";
import { decodeXlsx, XlsxError, type XlsxLimits } from "../src";

async function independentWorkbookBytes(): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  workbook.views = [
    {
      x: 0,
      y: 0,
      width: 0,
      height: 0,
      firstSheet: 1,
      activeTab: 1,
      visibility: "visible",
    },
  ];
  const budget = workbook.addWorksheet("Budget", {
    properties: { defaultRowHeight: 18, defaultColWidth: 15.285714 },
  });
  budget.getCell("A1").value = 42.5;
  budget.getCell("B1").value = "Revenue";
  budget.getCell("C1").value = true;
  budget.getCell("D1").value = { formula: "A1*2", result: 85 };
  budget.getCell("B2").style = {
    font: { bold: true, italic: true, color: { argb: "FF1D4ED8" } },
    fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FFFEF3C7" } },
    alignment: { horizontal: "center" },
    numFmt: "$#,##0.00",
  };
  budget.getCell("D5").fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFDCFCE7" },
  };
  budget.getRow(2).height = 30;
  budget.getColumn(3).width = 19.285714;
  workbook.addWorksheet("Forecast").getCell("A1").value = "Next quarter";

  return Uint8Array.from(await workbook.xlsx.writeBuffer());
}

function expectCode(
  operation: () => Promise<unknown>,
  code: XlsxError["code"],
): Promise<void> {
  return operation()
    .then(() => {
      throw new Error(`Expected ${code}`);
    })
    .catch((error) => {
      expect(error).toBeInstanceOf(XlsxError);
      expect((error as XlsxError).code).toBe(code);
    });
}

function limited(overrides: Partial<XlsxLimits>): {
  limits: Partial<XlsxLimits>;
} {
  return { limits: overrides };
}

describe("decodeXlsx", () => {
  it("imports an independently-created workbook into Core snapshots", async () => {
    const workbook = await decodeXlsx(await independentWorkbookBytes());

    expect(workbook.sheets.map((sheet) => sheet.name)).toEqual([
      "Budget",
      "Forecast",
    ]);
    expect(workbook.activeSheet.name).toBe("Forecast");
    const budget = workbook.sheets[0]!.model;
    expect(budget.getValue(0, 0)).toBe(42.5);
    expect(budget.getValue(0, 1)).toBe("Revenue");
    expect(budget.getValue(0, 2)).toBe(true);
    expect(budget.getRaw(0, 3)).toBe("=A1*2");
    expect(budget.getValue(0, 3)).toBe(85);
    expect(budget.getFormat(1, 1)).toEqual({
      background: "#fef3c7",
      foreground: "#1d4ed8",
      bold: true,
      italic: true,
      horizontalAlign: "center",
      numberFormat: "currency",
    });
    expect(budget.getFormat(4, 3)).toEqual({ background: "#dcfce7" });
    expect(budget.rowMetrics.default).toBeCloseTo(24, 5);
    expect(budget.columnMetrics.default).toBeCloseTo(112, 5);
    expect(budget.getAxisSize("row", 1)).toBeCloseTo(40, 5);
    expect(budget.getAxisSize("column", 2)).toBeCloseTo(140, 5);
  });

  it("enforces sheet, row, column, and populated-cell limits after parsing", async () => {
    const sheetLimit = new ExcelJS.Workbook();
    sheetLimit.addWorksheet("One");
    sheetLimit.addWorksheet("Two");
    const sheetLimitBytes = Uint8Array.from(
      await sheetLimit.xlsx.writeBuffer(),
    );
    await expectCode(
      () => decodeXlsx(sheetLimitBytes, limited({ maxSheets: 1 })),
      "RESOURCE_LIMIT",
    );

    const dimensions = new ExcelJS.Workbook();
    const dimensionSheet = dimensions.addWorksheet("Dimensions");
    dimensionSheet.getCell("J11").value = 1;
    const dimensionBytes = Uint8Array.from(await dimensions.xlsx.writeBuffer());
    await expectCode(
      () => decodeXlsx(dimensionBytes, limited({ maxRowsPerSheet: 10 })),
      "RESOURCE_LIMIT",
    );
    await expectCode(
      () => decodeXlsx(dimensionBytes, limited({ maxColumnsPerSheet: 9 })),
      "RESOURCE_LIMIT",
    );

    const populated = new ExcelJS.Workbook();
    const populatedSheet = populated.addWorksheet("Populated");
    populatedSheet.getCell("A1").value = 1;
    populatedSheet.getCell("B1").value = 2;
    const populatedBytes = Uint8Array.from(await populated.xlsx.writeBuffer());
    await expectCode(
      () => decodeXlsx(populatedBytes, limited({ maxPopulatedCells: 1 })),
      "RESOURCE_LIMIT",
    );
  });

  it("rejects unsupported rich text rather than coercing it into a string", async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet("Rich").getCell("A1").value = {
      richText: [{ text: "Numera" }],
    };
    const richBytes = Uint8Array.from(await workbook.xlsx.writeBuffer());

    await expectCode(() => decodeXlsx(richBytes), "UNSUPPORTED_CONTENT");
  });

  it("rejects text beginning with = until Core has an explicit literal escape", async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet("Literal").getCell("A1").value = "=not a formula";
    const literalBytes = Uint8Array.from(await workbook.xlsx.writeBuffer());

    await expectCode(() => decodeXlsx(literalBytes), "UNSUPPORTED_CONTENT");
  });
});
