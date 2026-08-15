import type { CellData, Worksheet } from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import { describe, expect, it, vi } from "vitest";

import { createAutoExpandedRowKey } from "../grid-resize-model";
import { recomputeAutoExpandedRowHeightsFromSession } from "../grid-resize-measurement";
import type { GridRendererSessionWithCells } from "../grid-renderer-session";
import type { CanvasCellSourceReadModel } from "../sheet-canvas-cell-model";

const layout: GridLayoutMetrics = {
  columnBoundaries: Array.from({ length: 27 }, (_, index) => index * 100),
  rowBoundaries: [0, 24],
  height: 24,
  width: 2600,
};

describe("auto-expanded row height measurement", () => {
  it("reads only stored cells instead of every coordinate in an oversized grid", () => {
    const setRowHeight = vi.fn();
    const getCellReadModel = vi.fn((row: number, col: number) => ({
      anchor: { row, col },
      bounds: {
        topLeft: { row, col },
        bottomRight: { row, col },
      },
      cell: row === 999 && col === 3
        ? { input: "hello\nworld", value: "hello\nworld" }
        : undefined,
      isCovered: false,
    }));
    const session = createSession({
      cells: {
        "999,3": { input: "hello\nworld", value: "hello\nworld" },
      },
      getCellReadModel,
      setRowHeight,
    });

    expect(recomputeAutoExpandedRowHeightsFromSession({
      autoExpandedRowBaseHeights: new Map(),
      cols: 26,
      layout,
      measurementHost: {
        measureCellText: () => ({ height: 44, width: 100 }),
      },
      rows: 1_000,
      session,
    })).toBe(true);

    expect(getCellReadModel).toHaveBeenCalledTimes(1);
    expect(getCellReadModel).toHaveBeenCalledWith(999, 3, { context: null });
    expect(setRowHeight).toHaveBeenCalledWith(999, 44);
  });

  it("restores a cleared auto-expanded row without scanning empty columns", () => {
    const setRowHeight = vi.fn();
    const getCellReadModel = vi.fn();
    const autoExpandedRowBaseHeights = new Map([
      [createAutoExpandedRowKey("sheet-1", 500), 24],
    ]);
    const session = createSession({
      cells: {},
      getCellReadModel,
      rowHeights: { 500: 44 },
      setRowHeight,
    });

    expect(recomputeAutoExpandedRowHeightsFromSession({
      autoExpandedRowBaseHeights,
      cols: 26,
      layout,
      measurementHost: {
        measureCellText: () => ({ height: 44, width: 100 }),
      },
      rows: 1_000,
      session,
    })).toBe(true);

    expect(getCellReadModel).not.toHaveBeenCalled();
    expect(setRowHeight).toHaveBeenCalledWith(500, 24);
    expect(autoExpandedRowBaseHeights).toEqual(new Map());
  });

  it("ignores formatting-only stored cells that cannot affect row height", () => {
    const setRowHeight = vi.fn();
    const getCellReadModel = vi.fn();
    const session = createSession({
      cells: {
        "999,3": {
          input: "",
          value: null,
          format: { bgColor: "#ffffff" },
        },
      },
      getCellReadModel,
      setRowHeight,
    });

    expect(recomputeAutoExpandedRowHeightsFromSession({
      autoExpandedRowBaseHeights: new Map(),
      cols: 26,
      layout,
      measurementHost: {
        measureCellText: () => ({ height: 44, width: 100 }),
      },
      rows: 1_000,
      session,
    })).toBe(false);

    expect(getCellReadModel).not.toHaveBeenCalled();
    expect(setRowHeight).not.toHaveBeenCalled();
  });

  it("ignores ordinary single-line cells before resolving read models", () => {
    const setRowHeight = vi.fn();
    const getCellReadModel = vi.fn();
    const cells = Object.fromEntries(
      Array.from({ length: 10_000 }, (_, row) => [
        `${row},3`,
        {
          input: `A long but single-line value in row ${row}`,
          value: `A long but single-line value in row ${row}`,
        },
      ]),
    );
    const session = createSession({
      cells,
      getCellReadModel,
      setRowHeight,
    });

    expect(recomputeAutoExpandedRowHeightsFromSession({
      autoExpandedRowBaseHeights: new Map(),
      cols: 26,
      layout,
      measurementHost: {
        measureCellText: () => ({ height: 44, width: 100 }),
      },
      rows: 10_000,
      session,
    })).toBe(false);

    expect(getCellReadModel).not.toHaveBeenCalled();
    expect(setRowHeight).not.toHaveBeenCalled();
  });

  it("measures single-line cells whose font exceeds the default row height", () => {
    const setRowHeight = vi.fn();
    const getCellReadModel = vi.fn((row: number, col: number) => ({
      anchor: { row, col },
      bounds: {
        topLeft: { row, col },
        bottomRight: { row, col },
      },
      cell: {
        input: "large text",
        value: "large text",
        format: { fontSize: 24 },
      },
      isCovered: false,
    }));
    const session = createSession({
      cells: {
        "0,0": {
          input: "large text",
          value: "large text",
          format: { fontSize: 24 },
        },
      },
      getCellReadModel,
      setRowHeight,
    });

    expect(recomputeAutoExpandedRowHeightsFromSession({
      autoExpandedRowBaseHeights: new Map(),
      cols: 26,
      layout,
      measurementHost: {
        measureCellText: () => ({ height: 41, width: 100 }),
      },
      rows: 1_000,
      session,
    })).toBe(true);

    expect(getCellReadModel).toHaveBeenCalledTimes(1);
    expect(setRowHeight).toHaveBeenCalledWith(0, 41);
  });
});

function createSession({
  cells,
  getCellReadModel,
  rowHeights = {},
  setRowHeight,
}: {
  cells: Worksheet["cells"];
  getCellReadModel: ReturnType<typeof vi.fn>;
  rowHeights?: Record<number, number>;
  setRowHeight: ReturnType<typeof vi.fn>;
}): GridRendererSessionWithCells<CanvasCellSourceReadModel, null> {
  const sheet = {
    cells,
    rowHeights,
  } as Worksheet;

  return {
    getState: () => ({ activeSheetId: "sheet-1" }),
    grid: {
      createCellDisplayResolver: () => (cell: CellData | undefined) => ({
        text: cell?.input ?? "",
      }),
      createCellReadContext: () => null,
      getCellDisplayTextAlign: () => "left",
      getCellDisplayTextColor: () => "",
      getCellReadModel,
      getDocumentRevision: () => 0,
      getDocumentState: () => ({ sheets: { "sheet-1": sheet }, tables: {} }),
    },
    structural: { setRowHeight },
  } as unknown as GridRendererSessionWithCells<CanvasCellSourceReadModel, null>;
}
