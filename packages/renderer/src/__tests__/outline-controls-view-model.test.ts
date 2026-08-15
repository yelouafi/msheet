import { describe, expect, it } from "vitest";
import type { WorksheetOutlineGroup } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { buildGridRenderTransaction } from "../transaction";
import {
  createGridOutlineControlsViewModel,
  resolveGridOutlineChrome,
} from "../outline-controls-view-model";

const baseChrome = { rowHeaderWidth: 50, columnHeaderHeight: 24 };

function chromeFor(
  rowGroups: readonly WorksheetOutlineGroup[] = [],
  columnGroups: readonly WorksheetOutlineGroup[] = [],
) {
  return resolveGridOutlineChrome(baseChrome, rowGroups, columnGroups);
}

describe("outline controls view model", () => {
  it("omits outline gutters and controls when worksheet headings are hidden", () => {
    const rowGroups = [{ id: "rows", start: 1, end: 3, collapsed: false }];
    const columnGroups = [{ id: "columns", start: 1, end: 2, collapsed: false }];
    const layout = buildGridLayoutMetrics({
      rows: 10,
      cols: 8,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: { columnHeaderHeight: 0, rowHeaderWidth: 0 },
      layout,
      viewport: {
        width: 500,
        height: 300,
        scrollLeft: 0,
        scrollTop: 0,
      },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: { rowGroups, columnGroups },
    });

    expect(model).toEqual({
      brackets: [],
      controls: [],
      id: "outline-controls",
      kind: "outline-controls",
      levelControls: [],
    });
  });

  it("places row and column controls in dedicated renderer-owned tracks", () => {
    const rowGroups = [{ id: "rows", start: 1, end: 3, collapsed: false }];
    const columnGroups = [{ id: "columns", start: 1, end: 2, collapsed: true }];
    const layout = buildGridLayoutMetrics({
      rows: 10,
      cols: 8,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
      hiddenColumns: { 1: true, 2: true },
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: chromeFor(rowGroups, columnGroups),
      layout,
      viewport: {
        width: 500,
        height: 300,
        scrollLeft: 0,
        scrollTop: 0,
      },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: { rowGroups, columnGroups },
    });

    expect(model.controls).toMatchObject([
      {
        axis: "row",
        groupId: "rows",
        rect: { left: -84, top: 73, width: 14, height: 14 },
        command: {
          kind: "setOutlineGroupCollapsed",
          axis: "row",
          groupId: "rows",
          collapsed: true,
        },
      },
      {
        axis: "column",
        groupId: "columns",
        rect: { left: 73, top: -58, width: 14, height: 14 },
        command: {
          kind: "setOutlineGroupCollapsed",
          axis: "column",
          groupId: "columns",
          collapsed: false,
        },
      },
    ]);
    expect(model.brackets).toHaveLength(2);
    expect(model.brackets).toMatchObject([
      { axis: "row", groupId: "rows", segments: [{ width: 1 }, { height: 1 }] },
      { axis: "column", groupId: "columns", segments: [{ height: 1 }, { width: 1 }] },
    ]);
    expect(model.levelControls).toMatchObject([
      {
        axis: "row",
        level: 1,
        selected: false,
        command: { kind: "setOutlineLevel", axis: "row", level: 1 },
      },
      {
        axis: "row",
        level: 2,
        selected: true,
        command: { kind: "setOutlineLevel", axis: "row", level: 2 },
      },
      {
        axis: "column",
        level: 1,
        selected: true,
        command: { kind: "setOutlineLevel", axis: "column", level: 1 },
      },
      {
        axis: "column",
        level: 2,
        selected: false,
        command: { kind: "setOutlineLevel", axis: "column", level: 2 },
      },
    ]);
    expect("dispatchCommand" in model).toBe(false);
  });

  it("preserves adjacent collapsed controls at the top and trailing sheet edges", () => {
    const rowGroups = [
      { id: "row-first", start: 0, end: 2, collapsed: true },
      { id: "row-second", start: 3, end: 5, collapsed: true },
    ];
    const columnGroups = [
      { id: "column-first", start: 4, end: 6, collapsed: true },
      { id: "column-second", start: 7, end: 9, collapsed: true },
    ];
    const layout = buildGridLayoutMetrics({
      rows: 10,
      cols: 10,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
      hiddenRows: { 0: true, 1: true, 2: true, 3: true, 4: true, 5: true },
      hiddenColumns: {
        4: true,
        5: true,
        6: true,
        7: true,
        8: true,
        9: true,
      },
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: chromeFor(rowGroups, columnGroups),
      layout,
      viewport: { width: 900, height: 320, scrollLeft: 0, scrollTop: 0 },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: { rowGroups, columnGroups },
    });

    expect(model.controls.map((control) => control.groupId)).toEqual([
      "row-first",
      "row-second",
      "column-first",
      "column-second",
    ]);
    expect(model.controls[0]!.rect.top).not.toBe(model.controls[1]!.rect.top);
    expect(model.controls[2]!.rect.left).not.toBe(model.controls[3]!.rect.left);
  });

  it("hides nested controls covered by a collapsed ancestor", () => {
    const rowGroups = [
      { id: "outer", start: 1, end: 5, collapsed: true },
      { id: "inner", start: 2, end: 3, collapsed: false },
    ];
    const layout = buildGridLayoutMetrics({
      rows: 10,
      cols: 4,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
      hiddenRows: { 1: true, 2: true, 3: true, 4: true, 5: true },
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: chromeFor(rowGroups),
      layout,
      viewport: { width: 400, height: 300, scrollLeft: 0, scrollTop: 0 },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: { rowGroups },
    });
    expect(model.controls.map((control) => control.groupId)).toEqual(["outer"]);
  });

  it("assigns every nesting level a distinct outline track", () => {
    const columnGroups = [
      { id: "outer", start: 1, end: 6, collapsed: false },
      { id: "middle", start: 2, end: 5, collapsed: false },
      { id: "inner", start: 3, end: 4, collapsed: false },
    ];
    const layout = buildGridLayoutMetrics({
      rows: 5,
      cols: 8,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
    });
    const chrome = chromeFor([], columnGroups);
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: { width: 800, height: 260, scrollLeft: 0, scrollTop: 0 },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: { columnGroups },
    });

    expect(chrome).toMatchObject({
      columnHeaderHeight: 96,
      columnOutlineGutterHeight: 72,
    });
    expect(new Set(model.controls.map((control) => control.rect.top)).size).toBe(3);
    expect(model.levelControls.map((control) => control.level)).toEqual([1, 2, 3, 4]);
  });

  it("resolves controls across frozen and scrolled header panes", () => {
    const rowGroups = [
      { id: "frozen-row", start: 0, end: 0, collapsed: false },
      { id: "body-row", start: 7, end: 8, collapsed: false },
    ];
    const columnGroups = [
      { id: "body-column", start: 3, end: 4, collapsed: false },
    ];
    const layout = buildGridLayoutMetrics({
      rows: 20,
      cols: 12,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: chromeFor(rowGroups, columnGroups),
      freeze: { frozenRows: 2, frozenColumns: 1 },
      layout,
      viewport: { width: 480, height: 260, scrollLeft: 160, scrollTop: 120 },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: { rowGroups, columnGroups },
    });
    expect(model.controls.map((control) => control.groupId).sort()).toEqual([
      "body-column",
      "body-row",
      "frozen-row",
    ]);
  });

  it("retains controls when collapsed outlines consume the complete frozen prefix", () => {
    const rowGroups = [
      { id: "frozen-rows", start: 0, end: 2, collapsed: true },
    ];
    const columnGroups = [
      { id: "frozen-columns", start: 0, end: 1, collapsed: true },
    ];
    const layout = buildGridLayoutMetrics({
      rows: 12,
      cols: 10,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
      hiddenRows: { 0: true, 1: true, 2: true },
      hiddenColumns: { 0: true, 1: true },
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: chromeFor(rowGroups, columnGroups),
      freeze: { frozenRows: 3, frozenColumns: 2 },
      layout,
      viewport: { width: 600, height: 320, scrollLeft: 0, scrollTop: 0 },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: { rowGroups, columnGroups },
    });

    expect(renderTransaction.freeze).toMatchObject({ width: 0, height: 0 });
    expect(model.controls.map((control) => control.groupId)).toEqual([
      "frozen-rows",
      "frozen-columns",
    ]);
    expect(model.controls.every((control) => control.collapsed)).toBe(true);
  });

  it("clips brackets into the viewport independently of end controls", () => {
    const rowGroups = [
      { id: "long-row-group", start: 1, end: 40, collapsed: false },
    ];
    const layout = buildGridLayoutMetrics({
      rows: 60,
      cols: 5,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: chromeFor(rowGroups),
      layout,
      viewport: { width: 500, height: 340, scrollLeft: 0, scrollTop: 300 },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: { rowGroups },
    });

    expect(model.controls).toEqual([]);
    expect(model.brackets).toMatchObject([{
      groupId: "long-row-group",
      segments: [{ width: 1 }],
    }]);
  });

  it("splits crossing brackets across frozen and scrolling panes without a false cap", () => {
    const rowGroups = [
      { id: "crossing-row-group", start: 1, end: 6, collapsed: false },
    ];
    const layout = buildGridLayoutMetrics({
      rows: 20,
      cols: 5,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: chromeFor(rowGroups),
      freeze: { frozenRows: 3, frozenColumns: 0 },
      layout,
      viewport: { width: 500, height: 360, scrollLeft: 0, scrollTop: 0 },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: { rowGroups },
    });
    const segments = model.brackets[0]!.segments;

    expect(model.controls.map((control) => control.groupId)).toEqual([
      "crossing-row-group",
    ]);
    expect(segments.filter((segment) => segment.width === 1)).toHaveLength(2);
    expect(segments.filter((segment) => segment.height === 1)).toHaveLength(1);
  });
});
