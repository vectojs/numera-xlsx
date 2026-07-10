import { describe, expect, it } from "bun:test";
import ExcelJS from "exceljs";
import {
  DEFAULT_XLSX_LIMITS,
  preflightXlsxArchive,
  XlsxError,
  type XlsxErrorCode,
  type XlsxLimits,
} from "../src";

interface ArchiveEntry {
  name: string;
  compressedSize: number;
  uncompressedSize: number;
  encrypted?: boolean;
}

const encoder = new TextEncoder();

function makeArchive(entries: ArchiveEntry[]): Uint8Array {
  const names = entries.map((entry) => encoder.encode(entry.name));
  const centralSize = names.reduce((size, name) => size + 46 + name.length, 0);
  const bytes = new Uint8Array(centralSize + 22);
  const view = new DataView(bytes.buffer);
  let offset = 0;

  entries.forEach((entry, index) => {
    const name = names[index]!;
    view.setUint32(offset, 0x02014b50, true);
    view.setUint16(offset + 8, entry.encrypted ? 1 : 0, true);
    view.setUint32(offset + 20, entry.compressedSize, true);
    view.setUint32(offset + 24, entry.uncompressedSize, true);
    view.setUint16(offset + 28, name.length, true);
    bytes.set(name, offset + 46);
    offset += 46 + name.length;
  });

  view.setUint32(offset, 0x06054b50, true);
  view.setUint16(offset + 8, entries.length, true);
  view.setUint16(offset + 10, entries.length, true);
  view.setUint32(offset + 12, centralSize, true);
  view.setUint32(offset + 16, 0, true);
  return bytes;
}

function limits(overrides: Partial<XlsxLimits>): XlsxLimits {
  return { ...DEFAULT_XLSX_LIMITS, ...overrides };
}

function expectError(
  operation: () => unknown,
  expectedCode: XlsxErrorCode,
): XlsxError {
  try {
    operation();
  } catch (error) {
    expect(error).toBeInstanceOf(XlsxError);
    expect((error as XlsxError).code).toBe(expectedCode);
    return error as XlsxError;
  }
  throw new Error(`Expected ${expectedCode}`);
}

describe("preflightXlsxArchive", () => {
  it("accepts a standard XLSX archive produced by an independent writer", async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet("Budget").getCell("A1").value = "Numera";
    const buffer = await workbook.xlsx.writeBuffer();
    const summary = preflightXlsxArchive(new Uint8Array(buffer));

    expect(summary.entryCount).toBeGreaterThan(5);
    expect(summary.totalCompressedBytes).toBeGreaterThan(0);
    expect(summary.totalUncompressedBytes).toBeGreaterThan(
      summary.totalCompressedBytes,
    );
  });

  it("summarizes declared central-directory sizes without decompressing entries", () => {
    const bytes = makeArchive([
      {
        name: "[Content_Types].xml",
        compressedSize: 25,
        uncompressedSize: 100,
      },
      { name: "xl/workbook.xml", compressedSize: 40, uncompressedSize: 240 },
    ]);

    expect(preflightXlsxArchive(bytes)).toEqual({
      entryCount: 2,
      totalCompressedBytes: 65,
      totalUncompressedBytes: 340,
      centralDirectoryOffset: 0,
      centralDirectorySize: bytes.length - 22,
    });
  });

  it("rejects input without an end-of-central-directory record", () => {
    expectError(
      () => preflightXlsxArchive(new Uint8Array(64)),
      "INVALID_ARCHIVE",
    );
  });

  it("rejects a malformed central-directory entry signature", () => {
    const bytes = makeArchive([
      { name: "xl/workbook.xml", compressedSize: 4, uncompressedSize: 8 },
    ]);
    new DataView(bytes.buffer).setUint32(0, 0x01020304, true);

    expectError(() => preflightXlsxArchive(bytes), "INVALID_ARCHIVE");
  });

  it("rejects ZIP64 sentinels before reading unsupported 64-bit metadata", () => {
    const bytes = makeArchive([
      { name: "xl/workbook.xml", compressedSize: 4, uncompressedSize: 8 },
    ]);
    const eocdOffset = bytes.length - 22;
    new DataView(bytes.buffer).setUint16(eocdOffset + 10, 0xffff, true);

    expectError(() => preflightXlsxArchive(bytes), "ZIP64_UNSUPPORTED");
  });

  it("rejects archives above the input-byte limit", () => {
    const bytes = makeArchive([
      { name: "xl/workbook.xml", compressedSize: 4, uncompressedSize: 8 },
    ]);

    expectError(
      () =>
        preflightXlsxArchive(
          bytes,
          limits({ maxInputBytes: bytes.length - 1 }),
        ),
      "RESOURCE_LIMIT",
    );
  });

  it("rejects excessive central-directory entry counts", () => {
    const bytes = makeArchive([
      { name: "a.xml", compressedSize: 1, uncompressedSize: 2 },
      { name: "b.xml", compressedSize: 1, uncompressedSize: 2 },
    ]);

    expectError(
      () => preflightXlsxArchive(bytes, limits({ maxArchiveEntries: 1 })),
      "RESOURCE_LIMIT",
    );
  });

  it("rejects excessive declared uncompressed bytes", () => {
    const bytes = makeArchive([
      { name: "a.xml", compressedSize: 4, uncompressedSize: 100 },
      { name: "b.xml", compressedSize: 4, uncompressedSize: 200 },
    ]);

    expectError(
      () => preflightXlsxArchive(bytes, limits({ maxUncompressedBytes: 299 })),
      "RESOURCE_LIMIT",
    );
  });

  it("rejects encrypted entries with a stable error", () => {
    const bytes = makeArchive([
      {
        name: "xl/workbook.xml",
        compressedSize: 4,
        uncompressedSize: 8,
        encrypted: true,
      },
    ]);

    expectError(() => preflightXlsxArchive(bytes), "ENCRYPTED_UNSUPPORTED");
  });
});
