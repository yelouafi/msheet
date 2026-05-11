import { describe, expect, it } from "vitest";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  getCanvasOverflowTextClipRect,
  getCanvasOverflowTextClipRectForReader,
  type CanvasOverflowClipCellModel,
} from "../sheet-canvas-overflow-clip";

const layout: GridLayoutMetrics = {
  columnBoundaries: [0, 50, 100, 150, 200, 250],
  height: 24,
  rowBoundaries: [0, 24],
  width: 250,
};

const emptyCell: CanvasOverflowClipCellModel = {
  backgroundColor: null,
  displayText: "",
  isBlank: true,
  isMerged: false,
};

describe("sheet canvas overflow clipping", () => {
  it("keeps non-overflow cells clipped to their own rect", () => {
    expect(getCanvasOverflowTextClipRect({
      bounds: {
        topLeft: { row: 0, col: 2 },
        bottomRight: { row: 0, col: 2 },
      },
      layout,
      rect: { left: 100, width: 50 },
      resolveCell: () => emptyCell,
      textAlign: "left",
      wrapStyle: "clip",
    })).toEqual({ left: 100, width: 50 });
  });

  it("expands left-aligned overflow text through blank right neighbors", () => {
    expect(getCanvasOverflowTextClipRect({
      bounds: {
        topLeft: { row: 0, col: 2 },
        bottomRight: { row: 0, col: 2 },
      },
      layout,
      rect: { left: 100, width: 50 },
      resolveCell: (_row, col) => col === 4
        ? {
            ...emptyCell,
            displayText: "blocked",
            isBlank: false,
          }
        : emptyCell,
      textAlign: "left",
      wrapStyle: "overflow",
    })).toEqual({ left: 100, width: 100 });
  });

  it("expands right-aligned overflow text through blank left neighbors", () => {
    expect(getCanvasOverflowTextClipRect({
      bounds: {
        topLeft: { row: 0, col: 2 },
        bottomRight: { row: 0, col: 2 },
      },
      layout,
      rect: { left: 100, width: 50 },
      resolveCell: (_row, col) => col === 0
        ? {
            ...emptyCell,
            displayText: "blocked",
            isBlank: false,
          }
        : emptyCell,
      textAlign: "right",
      wrapStyle: "overflow",
    })).toEqual({ left: 50, width: 100 });
  });

  it("treats merged cells, backgrounds, and data bars as blockers", () => {
    const bounds = {
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 0, col: 1 },
    };
    const rect = { left: 50, width: 50 };

    for (const blocker of [
      { ...emptyCell, isMerged: true },
      { ...emptyCell, backgroundColor: "#fff" },
      {
        ...emptyCell,
        dataBar: {
          axisColor: "#000",
          axisRatio: 0,
          color: "#0f9d58",
          direction: "positive" as const,
          ratio: 0.5,
          showValue: true,
        },
      },
    ]) {
      expect(getCanvasOverflowTextClipRect({
        bounds,
        layout,
        rect,
        resolveCell: (_row, col) => col === 2 ? blocker : emptyCell,
        textAlign: "left",
        wrapStyle: "overflow",
      })).toEqual(rect);
    }
  });

  it("builds overflow clip neighbors from reader callbacks", () => {
    const models: Record<number, CanvasOverflowClipCellModel> = {
      0: emptyCell,
      1: emptyCell,
      2: emptyCell,
      3: emptyCell,
      4: {
        ...emptyCell,
        displayText: "blocked",
        isBlank: false,
      },
    };

    expect(getCanvasOverflowTextClipRectForReader<CanvasOverflowClipCellModel>({
      bounds: {
        topLeft: { row: 0, col: 2 },
        bottomRight: { row: 0, col: 2 },
      },
      layout,
      rect: { left: 100, width: 50 },
      resolveCellBackgroundColor: (model) => model.backgroundColor,
      resolveCellDataBar: (model) => model.dataBar,
      resolveCellDisplayText: (model) => model.displayText,
      resolveCellIsBlank: (model) => model.isBlank,
      resolveCellIsMerged: (model) => model.isMerged,
      resolveCellReadModel: (_row, col) => models[col] ?? emptyCell,
      textAlign: "left",
      wrapStyle: "overflow",
    })).toEqual({ left: 100, width: 100 });
  });
});
