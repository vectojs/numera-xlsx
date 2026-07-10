const POINTS_PER_LOGICAL_PIXEL = 72 / 96;

export function logicalPixelsToRowHeight(size: number): number {
  return size * POINTS_PER_LOGICAL_PIXEL;
}

export function rowHeightToLogicalPixels(height: number): number {
  return height / POINTS_PER_LOGICAL_PIXEL;
}

// Excel column widths are character-based. This is the standard Calibri 11
// approximation used for interoperable UI sizing, not a pixel-perfect promise.
export function logicalPixelsToColumnWidth(size: number): number {
  return size <= 12 ? size / 12 : (size - 5) / 7;
}

export function columnWidthToLogicalPixels(width: number): number {
  return width < 1 ? width * 12 : width * 7 + 5;
}
