/** Sparse authored alignment index. Lookup only visits queried rows and bounded
 * column windows; unrelated formatting is paid for once when building the index. */
export function createPrintCenterAcrossIndex(
  coordinates: Iterable<{row: number; col: number}>,
  onVisit?: () => void,
) {
  const columnsByRow = new Map<number, number[]>();
  for (const {row, col} of coordinates) {
    let columns = columnsByRow.get(row);
    if (!columns) {columns = []; columnsByRow.set(row, columns);}
    columns.push(col);
  }
  const rows = [...columnsByRow.keys()].sort((a, b) => a - b);
  for (const columns of columnsByRow.values()) columns.sort((a, b) => a - b);
  const lowerBound = (values: readonly number[], target: number) => {
    let low = 0, high = values.length;
    while (low < high) {
      onVisit?.();
      const middle = (low + high) >>> 1;
      if (values[middle] < target) low = middle + 1;
      else high = middle;
    }
    return low;
  };
  return {
    *rowsBetween(start: number, end: number) {
      for (let i = lowerBound(rows, start); i < rows.length; i++) {
        onVisit?.();
        if (rows[i] > end) break;
        yield rows[i];
      }
    },
    hasColumn(row: number, col: number) {
      const columns = columnsByRow.get(row);
      return columns !== undefined && columns[lowerBound(columns, col)] === col;
    },
  };
}
