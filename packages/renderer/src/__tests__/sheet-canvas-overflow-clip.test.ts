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
  hasContent: false,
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
            hasContent: true,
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
            hasContent: true,
          }
        : emptyCell,
      textAlign: "right",
      wrapStyle: "overflow",
    })).toEqual({ left: 50, width: 100 });
  });

  it("treats merged cells, empty-display content, and data bars as blockers", () => {
    const bounds = {
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 0, col: 1 },
    };
    const rect = { left: 50, width: 50 };

    for (const blocker of [
      { ...emptyCell, isMerged: true },
      { ...emptyCell, hasContent: true, displayText: "" },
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
        hasContent: true,
      },
    };

    expect(getCanvasOverflowTextClipRectForReader<CanvasOverflowClipCellModel>({
      bounds: {
        topLeft: { row: 0, col: 2 },
        bottomRight: { row: 0, col: 2 },
      },
      layout,
      rect: { left: 100, width: 50 },
      resolveCellDataBar: (model) => model.dataBar,
      resolveCellHasContent: (model) => model.hasContent,
      resolveCellIsMerged: (model) => model.isMerged,
      resolveCellReadModel: (_row, col) => models[col] ?? emptyCell,
      textAlign: "left",
      wrapStyle: "overflow",
    })).toEqual({ left: 100, width: 100 });
  });
});

// Excel 16.114.1 copy-picture probes, 2026-11-03 (rows 1–9).
const excelRows = [
  {name: "1 filled right neighbour", col: 0, align: "left", filled: [1], content: [], clip: {left: 0, width: 250}},
  {name: '2 formula =""', col: 0, align: "left", filled: [], content: [1], clip: {left: 0, width: 50}},
  {name: "3 zero formatted #", col: 0, align: "left", filled: [], content: [1], clip: {left: 0, width: 50}},
  {name: "4 zero formatted ;;;", col: 0, align: "left", filled: [], content: [1], clip: {left: 0, width: 50}},
  {name: "5 border only", col: 0, align: "left", filled: [], content: [], clip: {left: 0, width: 250}},
  {name: "6 filled left neighbour", col: 2, align: "right", filled: [1], content: [], clip: {left: 0, width: 150}},
  {name: "7 filled centred neighbours", col: 1, align: "center", filled: [0, 2], content: [], clip: {left: 0, width: 250}},
  {name: "8 multiple fills", col: 0, align: "left", filled: [1, 2], content: [], clip: {left: 0, width: 250}},
  {name: "9 filled source", col: 0, align: "left", filled: [0], content: [], clip: {left: 0, width: 250}},
] as const;

it.each(excelRows)("matches Excel row $name through direct and reader clips", row => {
  // Presentation is intentionally extra fixture data, absent from the clipping contract.
  const read = (_row: number, col: number) => ({...emptyCell,
    hasContent: row.content.some(value => value === col), displayText: "",
    backgroundColor: row.filled.some(value => value === col) ? "#ffff00" : null,
    borderRight: row.name === "5 border only" && col === 1,
  });
  const input = {bounds: {topLeft: {row: 0, col: row.col}, bottomRight: {row: 0, col: row.col}},
    layout, rect: {left: row.col * 50, width: 50}, textAlign: row.align, wrapStyle: "overflow" as const};
  expect(getCanvasOverflowTextClipRect({...input, resolveCell: read})).toEqual(row.clip);
  expect(getCanvasOverflowTextClipRectForReader({...input, resolveCellReadModel: read,
    resolveCellHasContent: model => model.hasContent, resolveCellIsMerged: model => model.isMerged,
  })).toEqual(row.clip);
});

it.each([
  {name: "data bar", cell: {...emptyCell, dataBar: {axisColor: "#000", axisRatio: 0, color: "#0f9d58", direction: "positive" as const, ratio: 0.5, showValue: true}}, width: 50},
  {name: "icon set", cell: {...emptyCell, iconSet: {iconSet: "3Arrows" as const, iconIndex: 1 as const, showValue: true}}, width: 50},
  {name: "checkbox", cell: {...emptyCell, hasCheckbox: true}, width: 50},
  {name: "hidden content", cell: {...emptyCell, hasContent: true, hidden: true}, width: 250},
  {name: "hidden checkbox", cell: {...emptyCell, hasCheckbox: true, hidden: true}, width: 250},
  {name: "hidden merge", cell: {...emptyCell, hasContent: true, isMerged: true, hidden: true}, width: 50},
])("respects $name in direct and reader clips", ({cell, width}) => {
  const read = (_row: number, col: number): CanvasOverflowClipCellModel => col === 1 ? cell : emptyCell;
  const input = {bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}},
    layout, rect: {left: 0, width: 50}, textAlign: "left" as const, wrapStyle: "overflow" as const};
  expect(getCanvasOverflowTextClipRect({...input, resolveCell: read})).toEqual({left: 0, width});
  expect(getCanvasOverflowTextClipRectForReader({...input, resolveCellReadModel: read,
    resolveCellHasContent: model => model.hasContent, resolveCellIsMerged: model => model.isMerged,
    resolveCellHidden: model => Boolean(model.hidden), resolveCellHasCheckbox: model => Boolean(model.hasCheckbox),
    resolveCellIconSet: model => model.iconSet,
    resolveCellDataBar: model => model.dataBar,
  })).toEqual({left: 0, width});
});
