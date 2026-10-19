/** Raw file preview only: interpretation occurs when the import command runs. */
export function getWorkbookDelimitedTextImportPreview(rows: readonly (readonly string[])[], columnOffset = 0) {
  const pageSize = 8, sampleSize = 10, maxFieldCharacters = 160;
  let columnCount = 0;
  for (const row of rows) columnCount = Math.max(columnCount, row.length);
  const start = Math.max(0, Math.min(Math.floor(columnOffset / pageSize) * pageSize,
    Math.max(0, Math.floor((columnCount - 1) / pageSize) * pageSize)));
  const end = Math.min(columnCount, start + pageSize);
  return {columnCount, rowCount: rows.length, start, end, pageSize,
    columns: Array.from({length: end - start}, (_, index) => start + index),
    rows: rows.slice(0, sampleSize).map(row => Array.from({length: end - start}, (_, index) => {
      const field = row[start + index] ?? "";
      return field.length > maxFieldCharacters ? `${field.slice(0, maxFieldCharacters)}…` : field;
    }))};
}
