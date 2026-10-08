import { DISPLAY_FORMAT_PLAIN_TEXT } from "@msheet/formula/display-format";

/** Snapshot read port: provenance and formats must come from the same version. */
export interface ChartValueFormatSnapshot {
  chartData(objectId: string): {readonly series: readonly {
    readonly points: readonly {readonly y: {readonly cell: {
      readonly sheetId: string; readonly row: number; readonly col: number;
    } | null}}[];
  }[]} | null;
  format(sheetId: string, coord: {readonly row: number; readonly col: number}): {
    readonly format?: {readonly displayFormat?: string};
  };
}

/** Select the first visible value-cell number format in presentation order.
 * Missing semantic cells and plain-text formatting do not provide an axis format. */
export function getWorkbookChartValueDisplayFormat(snapshot: ChartValueFormatSnapshot, objectId: string): string | null {
  const data = snapshot.chartData(objectId);
  for (const series of data?.series ?? []) for (const point of series.points) {
    const cell = point.y.cell;
    if (!cell) continue;
    const format = snapshot.format(cell.sheetId, cell).format?.displayFormat;
    if (format && format !== DISPLAY_FORMAT_PLAIN_TEXT) return format;
  }
  return null;
}
