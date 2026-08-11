import { describe, expect, it, vi } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { buildGridRenderTransaction } from "../transaction";
import { createGridOutlineControlsViewModel } from "../outline-controls-view-model";

describe("outline controls view model", () => {
  it("places row and column controls in renderer-owned header coordinates", () => {
    const layout = buildGridLayoutMetrics({
      rows: 10,
      cols: 8,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: { rowHeaderWidth: 50, columnHeaderHeight: 24 },
      layout,
      viewport: {
        width: 500,
        height: 300,
        scrollLeft: 0,
        scrollTop: 0,
      },
    });
    const dispatchCommand = vi.fn(() => true);
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: {
        rowGroups: [{ id: "rows", start: 1, end: 3, collapsed: false }],
        columnGroups: [{ id: "columns", start: 1, end: 2, collapsed: true }],
        dispatchCommand,
      },
    });

    expect(model.controls).toMatchObject([
      {
        axis: "row",
        groupId: "rows",
        rect: { left: -48, top: 83, width: 14, height: 14 },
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
        rect: { left: 273, top: -22, width: 14, height: 14 },
        command: {
          kind: "setOutlineGroupCollapsed",
          axis: "column",
          groupId: "columns",
          collapsed: false,
        },
      },
    ]);
    expect(model.dispatchCommand(model.controls[0]!.command)).toBe(true);
    expect(dispatchCommand).toHaveBeenCalledWith(model.controls[0]!.command);
  });

  it("hides nested controls whose anchors are collapsed by an outer group", () => {
    const layout = buildGridLayoutMetrics({
      rows: 10,
      cols: 4,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
      hiddenRows: { 1: true, 2: true, 3: true, 4: true, 5: true },
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: { rowHeaderWidth: 50, columnHeaderHeight: 24 },
      layout,
      viewport: { width: 400, height: 300, scrollLeft: 0, scrollTop: 0 },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: {
        rowGroups: [
          { id: "outer", start: 1, end: 5, collapsed: true },
          { id: "inner", start: 2, end: 3, collapsed: false },
        ],
        dispatchCommand: () => true,
      },
    });
    expect(model.controls.map((control) => control.groupId)).toEqual(["outer"]);
  });

  it("resolves controls across frozen and scrolled header panes", () => {
    const layout = buildGridLayoutMetrics({
      rows: 20,
      cols: 12,
      defaultRowHeight: 20,
      defaultColumnWidth: 80,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: { rowHeaderWidth: 50, columnHeaderHeight: 24 },
      freeze: { frozenRows: 2, frozenColumns: 1 },
      layout,
      viewport: { width: 480, height: 260, scrollLeft: 160, scrollTop: 120 },
    });
    const model = createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: {
        rowGroups: [
          { id: "frozen-row", start: 0, end: 0, collapsed: false },
          { id: "body-row", start: 7, end: 8, collapsed: false },
        ],
        columnGroups: [
          { id: "body-column", start: 3, end: 4, collapsed: false },
        ],
        dispatchCommand: () => true,
      },
    });
    expect(model.controls.map((control) => control.groupId).sort()).toEqual([
      "body-column",
      "body-row",
      "frozen-row",
    ]);
  });
});
