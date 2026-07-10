import type { CellFormat } from "@vectojs/numera-core";
import type ExcelJS from "exceljs";

const NUMBER_FORMATS: Readonly<
  Record<NonNullable<CellFormat["numberFormat"]>, string>
> = {
  general: "General",
  number: "0.00",
  currency: "$#,##0.00",
  percent: "0.00%",
};

function cssHexToArgb(color: string | undefined): string | undefined {
  if (!color) return undefined;
  const short = /^#([0-9a-f]{3})$/i.exec(color);
  if (short) {
    const [red, green, blue] = short[1]!.split("");
    return `FF${red}${red}${green}${green}${blue}${blue}`.toUpperCase();
  }
  const full = /^#([0-9a-f]{6})$/i.exec(color);
  return full ? `FF${full[1]}`.toUpperCase() : undefined;
}

export function applyCellFormat(cell: ExcelJS.Cell, format: CellFormat): void {
  const foreground = cssHexToArgb(format.foreground);
  if (format.bold !== undefined || format.italic !== undefined || foreground) {
    cell.font = {
      ...(format.bold !== undefined ? { bold: format.bold } : {}),
      ...(format.italic !== undefined ? { italic: format.italic } : {}),
      ...(foreground ? { color: { argb: foreground } } : {}),
    };
  }

  const background = cssHexToArgb(format.background);
  if (background) {
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: background },
    };
  }

  if (format.horizontalAlign) {
    cell.alignment = { horizontal: format.horizontalAlign };
  }
  if (format.numberFormat) {
    cell.numFmt = NUMBER_FORMATS[format.numberFormat];
  }
}
