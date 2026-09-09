import { describe, expect, it } from "vitest";
import {
  createBorderEdgeKey,
} from "@msheet/core/borders";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type {
  BorderEdge,
  BorderStyle,
} from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createBorderOverlayCommands,
  getVisibleBorderEdges,
  parseBorderOverlayState,
  type BorderOverlayState,
} from "../border-overlay";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

const redDashedBorder = {
  color: "#ff0000",
  lineStyle: "dashed",
  width: 1,
} as const satisfies BorderStyle;

describe("border overlay commands", () => {
  it("creates canvas line commands for visible border edges", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({ layout });
    const commands = createBorderOverlayCommands({
      layout,
      renderTransaction,
      state: createState({
        [createBorderEdgeKey("horizontal", 1, 0)]: borderEdge(redDashedBorder),
      }),
    });

    expect(commands).toHaveLength(1);
    expect(commands[0]).toMatchObject({
      command: {
        axis: "horizontal",
        color: "#ff0000",
        kind: "line",
        lineStyle: "dashed",
        width: 1,
      },
      stickyX: false,
      stickyY: false,
    });
  });

  it("keeps frozen border commands attached to their owning pane", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      scrollLeft: DEFAULT_COL_WIDTH * 3,
      scrollTop: DEFAULT_ROW_HEIGHT * 2,
    });
    const commands = createBorderOverlayCommands({
      layout,
      renderTransaction,
      state: createState({
        [createBorderEdgeKey("vertical", 0, 0)]: borderEdge(redDashedBorder, "end"),
      }),
    });

    expect(commands).toHaveLength(1);
    expect(commands[0]).toMatchObject({
      stickyLeftOffset: DEFAULT_COL_WIDTH * 3,
      stickyTopOffset: DEFAULT_ROW_HEIGHT * 2,
      stickyX: true,
      stickyY: true,
      command: {
        axis: "vertical",
        color: "#ff0000",
        lineStyle: "dashed",
      },
    });
  });

  it("projects hidden-column owner edges onto the next visible boundary", () => {
    const layout = createLayout({ hiddenColumns: { 1: true } });
    const visibleEdges = getVisibleBorderEdges(
      createState({
        [createBorderEdgeKey("vertical", 1, 0)]: borderEdge(redDashedBorder),
      }, {
        hiddenColumns: { 1: true },
      }),
      layout,
    );

    expect(Object.keys(visibleEdges)).toEqual([createBorderEdgeKey("vertical", 2, 0)]);
  });

  it("parses store snapshot keys and merges filtered rows with hidden rows", () => {
    const keys = {
      borderEdgesKey: JSON.stringify({}),
      filteredRowsKey: JSON.stringify({ 3: true }),
      hiddenColumnsKey: JSON.stringify({ 2: true }),
      hiddenRowsKey: JSON.stringify({ 1: true }),
      mergesKey: JSON.stringify({}),
    };
    const state = parseBorderOverlayState(keys);

    expect(state).toEqual({
      borderEdges: {},
      hiddenColumns: { 2: true },
      hiddenRows: { 1: true, 3: true },
      merges: {},
    });
    expect(parseBorderOverlayState(keys)).toBe(state);
  });
});

function createLayout(options: {
  hiddenColumns?: Record<number, boolean>;
  hiddenRows?: Record<number, boolean>;
} = {}) {
  return buildGridLayoutMetrics({
    cols: 20,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
    hiddenColumns: options.hiddenColumns,
    hiddenRows: options.hiddenRows,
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

function createState(
  borderEdges: Record<string, BorderEdge>,
  options: Partial<Pick<BorderOverlayState, "hiddenColumns" | "hiddenRows" | "merges">> = {},
): BorderOverlayState {
  return {
    borderEdges,
    hiddenColumns: options.hiddenColumns ?? {},
    hiddenRows: options.hiddenRows ?? {},
    merges: options.merges ?? {},
  };
}

function borderEdge(
  style: BorderStyle,
  owner: "start" | "end" = "start",
): BorderEdge {
  return {
    [owner]: {
      order: 0,
      style,
    },
  };
}

it("projects borders across collapsed ranges from layout without materializing hidden maps", () => {
  const layout = buildGridLayoutMetrics({rows: 100_000, cols: 5, defaultRowHeight: 24, defaultColumnWidth: 100,
    hiddenRowRanges: [{start: 1, end: 99_998}], hiddenColumnRanges: [{start: 1, end: 3}]});
  let reads = 0;
  layout.rowBoundaries = new Proxy(layout.rowBoundaries, {get(target, key, receiver) {reads++; return Reflect.get(target, key, receiver);}});
  const borders = getVisibleBorderEdges({...createState({
    [createBorderEdgeKey("horizontal", 1, 0)]: borderEdge(redDashedBorder),
    [createBorderEdgeKey("vertical", 1, 0)]: borderEdge(redDashedBorder),
    [createBorderEdgeKey("horizontal", 3, 0)]: borderEdge(redDashedBorder),
    [createBorderEdgeKey("vertical", 3, 0)]: borderEdge(redDashedBorder),
  }), visibilityFromLayout: true}, layout);
  expect(Object.keys(borders)).toEqual([createBorderEdgeKey("horizontal", 99_999, 0), createBorderEdgeKey("vertical", 4, 0)]);
  expect(reads).toBeLessThan(50);
});
