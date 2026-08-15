import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridFilterHeaderButtonViewModels,
  createGridFilterHeaderOverlayViewModel,
  type GridFilterHeaderModel,
} from "../filter-header-overlay-view-model";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

describe("filter header overlay view model", () => {
  it("projects filter header button geometry into the overlay host", () => {
    const layout = buildGridLayoutMetrics({
      cols: 6,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 6,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 100,
        scrollTop: 0,
        width: 260,
      },
    });
    const filterHeaders: GridFilterHeaderModel[] = [{
      bounds: {
        topLeft: { row: 0, col: 1 },
        bottomRight: { row: 5, col: 3 },
      },
      columns: [{
        col: 3,
        filtered: true,
        headerLabel: "Amount",
        sorted: false,
      }],
      target: {
        kind: "range",
        sheetId: "sheet-1",
      },
    }];

    expect(createGridFilterHeaderButtonViewModels({
      filterHeaders,
      layout,
      renderTransaction,
    })).toEqual([{
      col: 3,
      filtered: true,
      headerLabel: "Amount",
      id: "filter-header-button:range:sheet-1:3",
      kind: "filter-header-button",
      rect: {
        height: 18,
        left: 278,
        top: 6,
        width: 18,
      },
      sorted: false,
      target: {
        kind: "range",
        sheetId: "sheet-1",
      },
      targetKey: "range:sheet-1",
    }]);
  });

  it("bottom-aligns table filter header buttons", () => {
    const layout = buildGridLayoutMetrics({
      cols: 2,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 2,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    });
    const common = {
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 1, col: 1 },
      },
      columns: [{
        col: 0,
        filtered: false,
        headerLabel: "Product",
        sorted: false,
      }],
    };
    const rangeButton = createGridFilterHeaderButtonViewModels({
      filterHeaders: [{
        ...common,
        target: {
          kind: "range",
          sheetId: "sheet-1",
        },
      }],
      layout,
      renderTransaction,
    })[0];
    const tableButton = createGridFilterHeaderButtonViewModels({
      filterHeaders: [{
        ...common,
        target: {
          kind: "table",
          sheetId: "sheet-1",
          tableId: "table-1",
        },
      }],
      layout,
      renderTransaction,
    })[0];

    expect(tableButton?.rect.top).toBeGreaterThan(rangeButton?.rect.top ?? 0);
    expect(tableButton?.rect.left).toBeGreaterThan(rangeButton?.rect.left ?? 0);
  });

  it("groups filter header buttons, active menu anchor, commands, and menu data", () => {
    const layout = buildGridLayoutMetrics({
      cols: 6,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 6,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 100,
        scrollTop: 0,
        width: 260,
      },
    });
    const filterHeaders: GridFilterHeaderModel[] = [{
      bounds: {
        topLeft: { row: 0, col: 1 },
        bottomRight: { row: 5, col: 3 },
      },
      columns: [{
        col: 3,
        filtered: false,
        headerLabel: "Amount",
        sorted: true,
      }],
      target: {
        kind: "range",
        sheetId: "sheet-1",
      },
    }];
    const commands = {
      closeMenu: () => undefined,
      dispatchCommand: () => true,
      openMenuForButton: () => undefined,
      toggleMenuForButton: () => undefined,
    };
    const menu = {
      commands: {
        sortAscending: {
          kind: "sort" as const,
          order: "asc" as const,
        },
      },
      options: ["A"],
    };

    const model = createGridFilterHeaderOverlayViewModel({
      activeMenuSource: {
        col: 3,
        target: {
          kind: "range",
          sheetId: "sheet-1",
        },
      },
      commands,
      filterHeaders,
      layout,
      menu,
      renderTransaction,
    });

    expect(model).toMatchObject({
      id: "filter-header-overlay",
      kind: "filter-header-overlay",
    });
    expect(model.buttons).toHaveLength(1);
    expect(model.activeMenuAnchor?.button).toBe(model.buttons[0]);
    expect(model.commands).toBe(commands);
    expect(model.menu).toBe(menu);
  });
});
