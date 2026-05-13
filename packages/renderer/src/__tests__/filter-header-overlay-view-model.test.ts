import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridFilterHeaderButtonViewModels,
  type GridFilterHeaderButtonSource,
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
    const sources: GridFilterHeaderButtonSource<string, null>[] = [{
      col: 3,
      filtered: true,
      headerLabel: "Amount",
      headerRow: 0,
      sorted: false,
      target: "range-filter",
      targetKey: "range:sheet-1",
      targetKind: "range",
    }];

    expect(createGridFilterHeaderButtonViewModels({
      layout,
      renderTransaction,
      sources,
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
      target: "range-filter",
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
      col: 0,
      filtered: false,
      headerLabel: "Product",
      headerRow: 0,
      sorted: false,
      target: "filter",
      targetKey: "filter",
    };
    const rangeButton = createGridFilterHeaderButtonViewModels({
      layout,
      renderTransaction,
      sources: [{
        ...common,
        targetKind: "range",
      }],
    })[0];
    const tableButton = createGridFilterHeaderButtonViewModels({
      layout,
      renderTransaction,
      sources: [{
        ...common,
        targetKind: "table",
      }],
    })[0];

    expect(tableButton?.rect.top).toBeGreaterThan(rangeButton?.rect.top ?? 0);
    expect(tableButton?.rect.left).toBeGreaterThan(rangeButton?.rect.left ?? 0);
  });
});
