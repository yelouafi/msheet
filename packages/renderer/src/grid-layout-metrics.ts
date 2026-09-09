import { buildGridLayoutMetrics, type GridLayoutMetrics } from "@msheet/grid-layout";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { Immutable } from "@msheet/core/owned-data";
import type { Worksheet } from "@msheet/core/types";

export type GridRendererSessionLayoutSheet = Immutable<Pick<Worksheet,
  "columnWidths" | "rowHeights" | "hiddenColumns" | "hiddenRows" | "filteredRows" | "rowGroups" | "columnGroups">> | null | undefined;

export function createGridRendererLayoutMetrics(rows: number, cols: number, sheet: GridRendererSessionLayoutSheet, zoom = 1): GridLayoutMetrics {
  return buildGridLayoutMetrics({rows, cols,
    columnWidths: scaleDimensions(sheet?.columnWidths, zoom), rowHeights: scaleDimensions(sheet?.rowHeights, zoom),
    hiddenColumns: sheet?.hiddenColumns, hiddenRows: {...sheet?.hiddenRows, ...sheet?.filteredRows},
    hiddenRowRanges: sheet?.rowGroups?.filter(group => group.collapsed),
    hiddenColumnRanges: sheet?.columnGroups?.filter(group => group.collapsed),
    defaultColumnWidth: DEFAULT_COL_WIDTH * zoom, defaultRowHeight: DEFAULT_ROW_HEIGHT * zoom});
}

function scaleDimensions(values: Readonly<Record<number, number>> | undefined, zoom: number): Record<number, number> | undefined {
  if (!values || zoom === 1) return values;
  return Object.fromEntries(Object.entries(values).map(([index, value]) => [index, value * zoom]));
}
