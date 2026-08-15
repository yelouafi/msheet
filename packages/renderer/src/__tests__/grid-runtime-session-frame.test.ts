import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { Worksheet } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { describe, expect, it } from "vitest";
import {
  resolveGridRuntimeSessionGridSize,
  resolveGridRuntimeSessionLayout,
} from "../grid-runtime-session-frame";
import type { GridRendererSessionWithCells } from "../grid-renderer-session";
import type { CanvasCellSourceReadModel } from "../sheet-canvas-cell-model";

describe("grid runtime session frame", () => {
  it("resolves session grid size with caller overrides", () => {
    const session = createSession({ cols: 7, rows: 5 });

    expect(resolveGridRuntimeSessionGridSize({ session })).toEqual({
      cols: 7,
      rows: 5,
    });
    expect(resolveGridRuntimeSessionGridSize({
      cols: 3,
      rows: 2,
      session,
    })).toEqual({
      cols: 3,
      rows: 2,
    });
  });

  it("reuses derived session layout until the layout key changes", () => {
    const session = createSession({
      cols: 3,
      rows: 3,
      sheet: {
        columnWidths: { 1: 150 },
        filteredRows: {},
        hiddenColumns: {},
        hiddenRows: {},
        rowHeights: { 2: 40 },
      },
    });
    const first = resolveGridRuntimeSessionLayout({
      cache: null,
      session,
    });
    const second = resolveGridRuntimeSessionLayout({
      cache: first.cache,
      session,
    });

    expect(second.layout).toBe(first.layout);
    expect(second.layout.columnBoundaries).toEqual([
      0,
      DEFAULT_COL_WIDTH,
      DEFAULT_COL_WIDTH + 150,
      DEFAULT_COL_WIDTH + 150 + DEFAULT_COL_WIDTH,
    ]);
    expect(second.layout.rowBoundaries).toEqual([
      0,
      DEFAULT_ROW_HEIGHT,
      DEFAULT_ROW_HEIGHT * 2,
      (DEFAULT_ROW_HEIGHT * 2) + 40,
    ]);

    session.grid.getDocumentState = () => ({
      sheets: {
        "sheet-1": createWorksheet({
          columnWidths: { 1: 180 },
          filteredRows: {},
          hiddenColumns: {},
          hiddenRows: {},
          rowHeights: { 2: 40 },
        }),
      },
      tables: {},
    });
    const third = resolveGridRuntimeSessionLayout({
      cache: second.cache,
      session,
    });

    expect(third.layout).not.toBe(second.layout);
    expect(third.layout.columnBoundaries[2]).toBe(DEFAULT_COL_WIDTH + 180);
  });

  it("uses explicit layout without updating the session layout cache", () => {
    const session = createSession({ cols: 3, rows: 3 });
    const explicitLayout = buildGridLayoutMetrics({
      cols: 1,
      defaultColumnWidth: DEFAULT_COL_WIDTH,
      defaultRowHeight: DEFAULT_ROW_HEIGHT,
      rows: 1,
    });

    expect(resolveGridRuntimeSessionLayout({
      cache: {
        key: "stale",
        layout: buildGridLayoutMetrics({
          cols: 2,
          defaultColumnWidth: DEFAULT_COL_WIDTH,
          defaultRowHeight: DEFAULT_ROW_HEIGHT,
          rows: 2,
        }),
      },
      layout: explicitLayout,
      session,
    })).toEqual({
      cache: null,
      layout: explicitLayout,
    });
  });

  it("scales session layout metrics and invalidates the cache when zoom changes", () => {
    const session = createSession({
      cols: 2,
      rows: 2,
      sheet: {
        columnWidths: { 1: 150 },
        rowHeights: { 1: 40 },
      },
    });
    const zoomed = resolveGridRuntimeSessionLayout({
      cache: null,
      session,
      zoom: 1.5,
    });

    expect(zoomed.layout.columnBoundaries).toEqual([
      0,
      DEFAULT_COL_WIDTH * 1.5,
      (DEFAULT_COL_WIDTH + 150) * 1.5,
    ]);
    expect(zoomed.layout.rowBoundaries).toEqual([
      0,
      DEFAULT_ROW_HEIGHT * 1.5,
      (DEFAULT_ROW_HEIGHT + 40) * 1.5,
    ]);

    const reset = resolveGridRuntimeSessionLayout({
      cache: zoomed.cache,
      session,
      zoom: 1,
    });
    expect(reset.layout).not.toBe(zoomed.layout);
    expect(reset.layout.columnBoundaries[1]).toBe(DEFAULT_COL_WIDTH);
  });
});

function createSession({
  cols,
  rows,
  sheet = {},
}: {
  cols: number;
  rows: number;
  sheet?: {
    columnWidths?: Record<number, number>;
    filteredRows?: Record<number, boolean>;
    hiddenColumns?: Record<number, boolean>;
    hiddenRows?: Record<number, boolean>;
    rowHeights?: Record<number, number>;
  };
}): GridRendererSessionWithCells<CanvasCellSourceReadModel, unknown> {
  return {
    getState: () => ({
      activeSheetId: "sheet-1",
    }),
    grid: {
      getDocumentState: () => ({
        sheets: {
          "sheet-1": createWorksheet({
            columnWidths: sheet.columnWidths ?? {},
            filteredRows: sheet.filteredRows ?? {},
            hiddenColumns: sheet.hiddenColumns ?? {},
            hiddenRows: sheet.hiddenRows ?? {},
            rowHeights: sheet.rowHeights ?? {},
          }),
        },
        tables: {},
      }),
      getDocumentRevision: () => 0,
      getGridSize: () => ({ cols, rows }),
    },
  } as unknown as GridRendererSessionWithCells<CanvasCellSourceReadModel, unknown>;
}

function createWorksheet(
  overrides: Partial<Worksheet> = {},
): Worksheet {
  return {
    borderEdges: {},
    cells: {},
    columnWidths: {},
    filteredRows: {},
    hiddenColumns: {},
    hiddenRows: {},
    id: "sheet-1",
    merges: {},
    name: "Sheet 1",
    rowHeights: {},
    ...overrides,
  } as Worksheet;
}
