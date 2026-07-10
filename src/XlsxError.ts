export type XlsxErrorCode =
  | "INVALID_ARCHIVE"
  | "ZIP64_UNSUPPORTED"
  | "RESOURCE_LIMIT"
  | "ENCRYPTED_UNSUPPORTED"
  | "UNSUPPORTED_CONTENT";

export class XlsxError extends Error {
  readonly name = "XlsxError";

  constructor(
    readonly code: XlsxErrorCode,
    message: string,
  ) {
    super(message);
  }
}
