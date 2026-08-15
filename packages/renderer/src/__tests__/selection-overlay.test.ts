import { describe, expect, it } from "vitest";
import type { RectBounds } from "@msheet/core/bounds";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { SelectionState } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createSelectionOverlayCommands,
  createSelectionOverlayHitModel,
} from "../selection-overlay";
import type { OverlayCanvasCommand } from "../overlay-canvas";
import type { PlacedOverlayCanvasCommand } from "../overlay-commands";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

type PlacedFillCommand = PlacedOverlayCanvasCommand & {
  command: Extract<OverlayCanvasCommand, { kind: "fillRect" }>;
};

type PlacedLineCommand = PlacedOverlayCanvasCommand & {
  command: Extract<OverlayCanvasCommand, { kind: "line" }>;
};

describe("selection overlay model", () => {
  it("creates preview, selection, spill, and fill-handle commands from one transaction", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({ layout });
    const selection = singleCellSelection(1, 1);
    const commands = createSelectionOverlayCommands({
      layout,
      previewBounds: createBounds(1, 1, 3, 1),
      renderTransaction,
      selection,
      spillAnchor: {
        coord: { col: 1, row: 1 },
        state: { height: 2, width: 2 },
      },
    });

    expect(getFillCommands(commands).map((item) => item.command.color)).toEqual([
      "rgba(26, 115, 232, 0.06)",
      "#ffffff",
      "#1a73e8",
    ]);
    expect(getLineCommands(commands).filter((item) =>
      item.command.color === "#2563eb" && item.command.lineStyle === "dashed"
    )).toHaveLength(4);
    expect(getLineCommands(commands).filter((item) =>
      item.command.color === "#2563eb" && item.command.lineStyle === "solid"
    )).toHaveLength(4);
    expect(getLineCommands(commands).filter((item) =>
      item.command.color === "#10b981" && item.command.lineStyle === "solid"
    )).toHaveLength(4);
  });

  it("keeps hit regions attached to the frozen pane placement", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      scrollLeft: DEFAULT_COL_WIDTH * 3,
      scrollTop: DEFAULT_ROW_HEIGHT * 2,
    });
    const hitModel = createSelectionOverlayHitModel({
      layout,
      renderTransaction,
      selection: singleCellSelection(0, 0),
    });

    expect(hitModel.primaryFrame).toMatchObject({
      stickyLeftOffset: DEFAULT_COL_WIDTH * 3,
      stickyTopOffset: DEFAULT_ROW_HEIGHT * 2,
      stickyX: true,
      stickyY: true,
    });
    expect(hitModel.fillHandleRect).toEqual({
      height: 6,
      left: (DEFAULT_COL_WIDTH * 4) - 3,
      top: (DEFAULT_ROW_HEIGHT * 3) - 3,
      width: 6,
    });
  });

  it("omits autofill preview and handle commands for multi-range selections", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({ layout });
    const commands = createSelectionOverlayCommands({
      layout,
      previewBounds: createBounds(0, 0, 3, 0),
      renderTransaction,
      selection: {
        activeCell: { col: 0, row: 0 },
        ranges: [
          { start: { col: 0, row: 0 }, end: { col: 0, row: 0 } },
          { start: { col: 2, row: 2 }, end: { col: 2, row: 2 } },
        ],
      },
    });

    expect(getFillCommands(commands)).toEqual([]);
    expect(getLineCommands(commands).every((item) => item.command.lineStyle === "solid")).toBe(true);
    expect(getLineCommands(commands)).toHaveLength(8);
  });
});

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 20,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
    rows: 100,
  });
}

function createTransaction({
  freeze = null,
  layout,
  scrollLeft = 0,
  scrollTop = 0,
}: {
  freeze?: { frozenColumns: number; frozenRows: number } | null;
  layout: ReturnType<typeof createLayout>;
  scrollLeft?: number;
  scrollTop?: number;
}) {
  return buildGridRenderTransaction({
    chrome,
    freeze,
    layout,
    viewport: {
      height: 200,
      scrollLeft,
      scrollTop,
      width: 400,
    },
  });
}

function singleCellSelection(row: number, col: number): SelectionState {
  return {
    activeCell: { col, row },
    ranges: [
      {
        end: { col, row },
        start: { col, row },
      },
    ],
  };
}

function createBounds(
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number,
): RectBounds {
  return {
    bottomRight: { col: endCol, row: endRow },
    topLeft: { col: startCol, row: startRow },
  };
}

function getFillCommands(commands: readonly PlacedOverlayCanvasCommand[]): PlacedFillCommand[] {
  return commands.filter((item): item is PlacedFillCommand => item.command.kind === "fillRect");
}

function getLineCommands(commands: readonly PlacedOverlayCanvasCommand[]): PlacedLineCommand[] {
  return commands.filter((item): item is PlacedLineCommand => item.command.kind === "line");
}
