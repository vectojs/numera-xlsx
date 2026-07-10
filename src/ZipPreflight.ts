import { DEFAULT_XLSX_LIMITS, type XlsxLimits } from "./XlsxLimits";
import { XlsxError } from "./XlsxError";

const END_OF_CENTRAL_DIRECTORY_SIGNATURE = 0x06054b50;
const CENTRAL_DIRECTORY_ENTRY_SIGNATURE = 0x02014b50;
const MIN_END_OF_CENTRAL_DIRECTORY_SIZE = 22;
const MAX_ZIP_COMMENT_SIZE = 0xffff;
const CENTRAL_DIRECTORY_ENTRY_SIZE = 46;
const ZIP64_UINT16_SENTINEL = 0xffff;
const ZIP64_UINT32_SENTINEL = 0xffffffff;

export interface XlsxArchiveSummary {
  entryCount: number;
  totalCompressedBytes: number;
  totalUncompressedBytes: number;
  centralDirectoryOffset: number;
  centralDirectorySize: number;
}

function invalidArchive(message: string): never {
  throw new XlsxError("INVALID_ARCHIVE", message);
}

function resourceLimit(message: string): never {
  throw new XlsxError("RESOURCE_LIMIT", message);
}

function findEndOfCentralDirectory(view: DataView): number {
  if (view.byteLength < MIN_END_OF_CENTRAL_DIRECTORY_SIZE) {
    return invalidArchive("The file is too small to contain a ZIP directory.");
  }

  const firstCandidate = view.byteLength - MIN_END_OF_CENTRAL_DIRECTORY_SIZE;
  const lastCandidate = Math.max(
    0,
    view.byteLength - MIN_END_OF_CENTRAL_DIRECTORY_SIZE - MAX_ZIP_COMMENT_SIZE,
  );

  for (let offset = firstCandidate; offset >= lastCandidate; offset -= 1) {
    if (view.getUint32(offset, true) !== END_OF_CENTRAL_DIRECTORY_SIGNATURE) {
      continue;
    }
    const commentSize = view.getUint16(offset + 20, true);
    if (
      offset + MIN_END_OF_CENTRAL_DIRECTORY_SIZE + commentSize ===
      view.byteLength
    ) {
      return offset;
    }
  }

  return invalidArchive("The ZIP end-of-central-directory record is missing.");
}

function validateLimit(name: keyof XlsxLimits, value: number): void {
  if (!Number.isSafeInteger(value) || value < 0) {
    resourceLimit(`${name} must be a non-negative safe integer.`);
  }
}

export function preflightXlsxArchive(
  bytes: Uint8Array,
  limits: XlsxLimits = DEFAULT_XLSX_LIMITS,
): XlsxArchiveSummary {
  validateLimit("maxInputBytes", limits.maxInputBytes);
  validateLimit("maxArchiveEntries", limits.maxArchiveEntries);
  validateLimit("maxUncompressedBytes", limits.maxUncompressedBytes);

  if (bytes.byteLength > limits.maxInputBytes) {
    resourceLimit(
      `XLSX input is ${bytes.byteLength} bytes; the limit is ${limits.maxInputBytes}.`,
    );
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const eocdOffset = findEndOfCentralDirectory(view);
  const diskNumber = view.getUint16(eocdOffset + 4, true);
  const centralDirectoryDisk = view.getUint16(eocdOffset + 6, true);
  const entriesOnDisk = view.getUint16(eocdOffset + 8, true);
  const entryCount = view.getUint16(eocdOffset + 10, true);
  const centralDirectorySize = view.getUint32(eocdOffset + 12, true);
  const centralDirectoryOffset = view.getUint32(eocdOffset + 16, true);

  if (
    entriesOnDisk === ZIP64_UINT16_SENTINEL ||
    entryCount === ZIP64_UINT16_SENTINEL ||
    centralDirectorySize === ZIP64_UINT32_SENTINEL ||
    centralDirectoryOffset === ZIP64_UINT32_SENTINEL
  ) {
    throw new XlsxError(
      "ZIP64_UNSUPPORTED",
      "ZIP64 XLSX archives are not supported.",
    );
  }

  if (
    diskNumber !== 0 ||
    centralDirectoryDisk !== 0 ||
    entriesOnDisk !== entryCount
  ) {
    throw new XlsxError(
      "UNSUPPORTED_CONTENT",
      "Multi-disk ZIP archives are not supported.",
    );
  }

  if (entryCount > limits.maxArchiveEntries) {
    resourceLimit(
      `XLSX archive declares ${entryCount} entries; the limit is ${limits.maxArchiveEntries}.`,
    );
  }

  const centralDirectoryEnd = centralDirectoryOffset + centralDirectorySize;
  if (
    !Number.isSafeInteger(centralDirectoryEnd) ||
    centralDirectoryEnd > eocdOffset ||
    centralDirectoryOffset > view.byteLength
  ) {
    return invalidArchive("The ZIP central-directory range is invalid.");
  }

  let offset = centralDirectoryOffset;
  let totalCompressedBytes = 0;
  let totalUncompressedBytes = 0;

  for (let index = 0; index < entryCount; index += 1) {
    if (offset + CENTRAL_DIRECTORY_ENTRY_SIZE > centralDirectoryEnd) {
      return invalidArchive("A ZIP central-directory entry is truncated.");
    }
    if (view.getUint32(offset, true) !== CENTRAL_DIRECTORY_ENTRY_SIGNATURE) {
      return invalidArchive(
        "A ZIP central-directory entry has an invalid signature.",
      );
    }

    const flags = view.getUint16(offset + 8, true);
    const compressedSize = view.getUint32(offset + 20, true);
    const uncompressedSize = view.getUint32(offset + 24, true);
    const fileNameSize = view.getUint16(offset + 28, true);
    const extraFieldSize = view.getUint16(offset + 30, true);
    const fileCommentSize = view.getUint16(offset + 32, true);
    const localHeaderOffset = view.getUint32(offset + 42, true);

    if (
      compressedSize === ZIP64_UINT32_SENTINEL ||
      uncompressedSize === ZIP64_UINT32_SENTINEL ||
      localHeaderOffset === ZIP64_UINT32_SENTINEL
    ) {
      throw new XlsxError(
        "ZIP64_UNSUPPORTED",
        "ZIP64 XLSX entries are not supported.",
      );
    }
    if ((flags & 1) !== 0) {
      throw new XlsxError(
        "ENCRYPTED_UNSUPPORTED",
        "Encrypted XLSX archives are not supported.",
      );
    }

    const nextOffset =
      offset +
      CENTRAL_DIRECTORY_ENTRY_SIZE +
      fileNameSize +
      extraFieldSize +
      fileCommentSize;
    if (!Number.isSafeInteger(nextOffset) || nextOffset > centralDirectoryEnd) {
      return invalidArchive(
        "A ZIP central-directory entry exceeds its declared range.",
      );
    }

    totalCompressedBytes += compressedSize;
    totalUncompressedBytes += uncompressedSize;
    if (!Number.isSafeInteger(totalUncompressedBytes)) {
      resourceLimit(
        "The declared uncompressed XLSX size exceeds safe integer bounds.",
      );
    }
    if (totalUncompressedBytes > limits.maxUncompressedBytes) {
      resourceLimit(
        `XLSX archive declares ${totalUncompressedBytes} uncompressed bytes; the limit is ${limits.maxUncompressedBytes}.`,
      );
    }
    offset = nextOffset;
  }

  if (offset !== centralDirectoryEnd) {
    return invalidArchive(
      "The ZIP central-directory size does not match its entries.",
    );
  }

  return {
    entryCount,
    totalCompressedBytes,
    totalUncompressedBytes,
    centralDirectoryOffset,
    centralDirectorySize,
  };
}
