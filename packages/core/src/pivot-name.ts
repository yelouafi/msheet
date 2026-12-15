/** Case-insensitive PivotTable identity within a worksheet. */
export function pivotNameKey(name: string): string {
  return name.normalize("NFC").trim().toUpperCase();
}
