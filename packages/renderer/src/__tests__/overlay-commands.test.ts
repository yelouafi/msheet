import { describe, expect, it } from "vitest";
import type { RectBounds } from "@msheet/core/bounds";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createBoundsCornerHandleCommands,
  createBoundsFrameCommands,
  createClipboardOverlayCommands,
  createFreezePaneDividerCommands,
  createReferenceHighlightOverlayCommands,
  createSheetOverlayButtonModel,
  createSheetOverlayDropdownModel,
  getOverlayPaneLocalPosition,
  getOverlayPaneLocalRect,
  getOverlayPaneStickyAxes,
  type PlacedOverlayCanvasCommand,
} from "../overlay-commands";
import type { OverlayCanvasCommand } from "../overlay-canvas";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

type PlacedLineCommand = PlacedOverlayCanvasCommand & {
  command: Extract<OverlayCanvasCommand, { kind: "line" }>;
};

describe("overlay command builders", () => {
  it("resolves pane-local overlay positions from sticky placement metadata", () => {
    const placement = {
      stickyLeftOffset: 120,
      stickyTopOffset: 80,
      stickyX: true,
      stickyY: true,
    };

    expect(getOverlayPaneStickyAxes(placement)).toEqual({
      stickyX: true,
      stickyY: true,
    });
    expect(getOverlayPaneLocalPosition({
      left: 140,
      placement,
      top: 104,
    })).toEqual({
      left: 20,
      top: 24,
    });
    expect(getOverlayPaneLocalRect({
      height: 12,
      left: 140,
      top: 104,
      width: 18,
    }, placement)).toEqual({
      height: 12,
      left: 20,
      top: 24,
      width: 18,
    });
  });

  it("leaves non-sticky overlay positions in grid-local coordinates", () => {
    expect(getOverlayPaneStickyAxes({})).toEqual({
      stickyX: false,
      stickyY: false,
    });
    expect(getOverlayPaneLocalPosition({
      left: 140,
      placement: {},
      top: 104,
    })).toEqual({
      left: 140,
      top: 104,
    });
  });

  it("creates clipboard commands only for the active sheet", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({ layout });
    const bounds = createBounds(1, 1, 1, 1);

    const commands = createClipboardOverlayCommands({
      activeSheetId: "sheet_1",
      clipboard: {
        bounds,
        sourceSheetId: "sheet_1",
      },
      clipboardMode: "copy",
      layout,
      renderTransaction,
      showClipboardOverlay: true,
    });

    expect(commands.map((item) => item.command.kind)).toEqual([
      "fillRect",
      "line",
      "line",
      "line",
      "line",
      "fillRect",
      "text",
    ]);
    expect(commands[0]).toMatchObject({
      command: {
        color: "rgba(26, 115, 232, 0.04)",
        kind: "fillRect",
        rect: {
          height: DEFAULT_ROW_HEIGHT,
          left: DEFAULT_COL_WIDTH,
          top: DEFAULT_ROW_HEIGHT,
          width: DEFAULT_COL_WIDTH,
        },
      },
      stickyX: false,
      stickyY: false,
    });
    expect(getLineCommands(commands)).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          command: expect.objectContaining({
            color: "#111827",
            kind: "line",
            lineStyle: "dashed",
            width: 2,
          }),
        }),
      ]),
    );
    expect(commands).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          command: expect.objectContaining({
            color: "#ffffff",
            kind: "text",
            text: "COPY",
          }),
        }),
      ]),
    );
    expect(createClipboardOverlayCommands({
      activeSheetId: "sheet_1",
      clipboard: {
        bounds,
        sourceSheetId: "sheet_2",
      },
      clipboardMode: "copy",
      layout,
      renderTransaction,
      showClipboardOverlay: true,
    })).toEqual([]);
  });

  it("builds reference highlight frames from formula cell refs on the active sheet", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({ layout });
    const commands = createReferenceHighlightOverlayCommands({
      activeSheetName: "Sheet1",
      editingSheetName: "Sheet1",
      formulaRefs: [
        {
          cells: [
            { col: 2, row: 2 },
            { col: 3, row: 3 },
          ],
          color: "#4285f4",
        },
        {
          cells: [{ col: 0, row: 0 }],
          color: "#db4437",
          sheet: "Other",
        },
      ],
      layout,
      renderTransaction,
    });

    const lines = getLineCommands(commands);
    expect(lines).toHaveLength(4);
    expect(lines.every((item) => item.command.color === "#4285f4")).toBe(true);
    expect(lines.every((item) => item.command.lineStyle === "dashed")).toBe(true);
    expect(commands.some((item) => item.command.color === "#db4437")).toBe(false);
  });

  it("keeps frame command placement attached to the owning frozen pane", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      scrollLeft: DEFAULT_COL_WIDTH * 3,
      scrollTop: DEFAULT_ROW_HEIGHT * 2,
    });

    const commands = createBoundsFrameCommands({
      bounds: createBounds(0, 0, 0, 0),
      color: "#107c41",
      layout,
      lineStyle: "dashed",
      renderTransaction,
      width: 2,
    });

    expect(commands).toHaveLength(4);
    expect(commands.every((item) => item.stickyX === true)).toBe(true);
    expect(commands.every((item) => item.stickyY === true)).toBe(true);
    expect(commands[0]).toMatchObject({
      stickyLeftOffset: DEFAULT_COL_WIDTH * 3,
      stickyTopOffset: DEFAULT_ROW_HEIGHT * 2,
      command: {
        color: "#107c41",
        kind: "line",
        lineStyle: "dashed",
        width: 2,
      },
    });
  });

  it("keeps corner handle command placement attached to the owning frozen pane", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      scrollLeft: DEFAULT_COL_WIDTH * 3,
      scrollTop: DEFAULT_ROW_HEIGHT * 2,
    });

    const commands = createBoundsCornerHandleCommands({
      borderColor: "#ffffff",
      bounds: createBounds(0, 0, 0, 0),
      fillColor: "#107c41",
      layout,
      renderTransaction,
      size: 9,
    });

    expect(commands).toHaveLength(2);
    expect(commands[0]).toMatchObject({
      stickyLeftOffset: DEFAULT_COL_WIDTH * 3,
      stickyTopOffset: DEFAULT_ROW_HEIGHT * 2,
      stickyX: true,
      stickyY: true,
      command: {
        color: "#ffffff",
        kind: "fillRect",
        rect: {
          height: 9,
          left: (DEFAULT_COL_WIDTH * 4) - 4.5,
          top: (DEFAULT_ROW_HEIGHT * 3) - 4.5,
          width: 9,
        },
      },
    });
    expect(commands[1]).toMatchObject({
      stickyX: true,
      stickyY: true,
      command: {
        color: "#107c41",
        kind: "fillRect",
        rect: {
          height: 7,
          left: (DEFAULT_COL_WIDTH * 4) - 3.5,
          top: (DEFAULT_ROW_HEIGHT * 3) - 3.5,
          width: 7,
        },
      },
    });
  });

  it("keeps sheet overlay button placement attached to the owning frozen pane", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      scrollLeft: DEFAULT_COL_WIDTH * 3,
      scrollTop: DEFAULT_ROW_HEIGHT * 2,
    });

    const model = createSheetOverlayButtonModel({
      anchorRect: {
        height: DEFAULT_ROW_HEIGHT,
        left: 0,
        top: 0,
        width: DEFAULT_COL_WIDTH,
      },
      buttonHeight: 18,
      buttonWidth: 18,
      renderTransaction,
    });

    expect(model).toMatchObject({
      stickyLeftOffset: DEFAULT_COL_WIDTH * 3,
      stickyTopOffset: DEFAULT_ROW_HEIGHT * 2,
      stickyX: true,
      stickyY: true,
      buttonRect: {
        height: 18,
        left: (DEFAULT_COL_WIDTH * 4) - 22,
        top: (DEFAULT_ROW_HEIGHT * 2) + 3,
        width: 18,
      },
    });
  });

  it("keeps sheet overlay dropdown placement attached to the owning frozen pane", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      scrollLeft: DEFAULT_COL_WIDTH * 3,
      scrollTop: DEFAULT_ROW_HEIGHT * 2,
    });

    const model = createSheetOverlayDropdownModel({
      anchorRect: {
        height: DEFAULT_ROW_HEIGHT,
        left: 0,
        top: 0,
        width: DEFAULT_COL_WIDTH,
      },
      buttonHeight: 22,
      buttonWidth: 22,
      menuMaxHeight: 256,
      menuWidth: 180,
      renderTransaction,
    });

    expect(model).toMatchObject({
      stickyLeftOffset: DEFAULT_COL_WIDTH * 3,
      stickyTopOffset: DEFAULT_ROW_HEIGHT * 2,
      stickyX: true,
      stickyY: true,
      buttonRect: {
        height: 22,
        left: (DEFAULT_COL_WIDTH * 4) - 24,
        top: (DEFAULT_ROW_HEIGHT * 2) + 1,
        width: 22,
      },
      menuRect: {
        height: 256,
        left: (DEFAULT_COL_WIDTH * 3) + 4,
        top: (DEFAULT_ROW_HEIGHT * 2) + 4,
        width: 180,
      },
    });
  });

  it("creates freeze-pane divider commands in sheet-surface coordinates", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({
      freeze: { frozenColumns: 1, frozenRows: 2 },
      layout,
    });

    expect(createFreezePaneDividerCommands(renderTransaction)).toEqual([
      {
        color: "rgba(148, 163, 184, 0.7)",
        kind: "fillRect",
        rect: {
          height: 176,
          left: DEFAULT_COL_WIDTH - 1,
          top: 0,
          width: 1,
        },
      },
      {
        color: "rgba(148, 163, 184, 0.7)",
        kind: "fillRect",
        rect: {
          height: 1,
          left: 0,
          top: (DEFAULT_ROW_HEIGHT * 2) - 1,
          width: 350,
        },
      },
    ]);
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

function getLineCommands(commands: readonly PlacedOverlayCanvasCommand[]): PlacedLineCommand[] {
  return commands.filter((item): item is PlacedLineCommand => item.command.kind === "line");
}
