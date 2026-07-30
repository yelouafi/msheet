import { describe, expect, it } from "vitest";
import type {
  SpreadsheetPivotTableCellStyleReadModel,
} from "@msheet/session";
import { createCanvasCellModel } from "../sheet-canvas-cell-model";
import { getCanvasPivotTableCellStyle } from "../sheet-canvas-pivot-table-style";
import type { CanvasCellModelSource } from "../sheet-canvas-cell-model";

function makePivotStyle(
  overrides: Partial<SpreadsheetPivotTableCellStyleReadModel> = {},
): SpreadsheetPivotTableCellStyleReadModel {
  return {
    bandedColumns: false,
    bandedRows: true,
    bodyRowIndex: 0,
    dataColumnIndex: 0,
    role: "value",
    showColumnHeaders: true,
    showRowHeaders: true,
    styleId: "lightGreen",
    ...overrides,
  };
}

const baseSource: CanvasCellModelSource = {
  bounds: {
    topLeft: { row: 0, col: 0 },
    bottomRight: { row: 0, col: 0 },
  },
  displayText: "value",
  explicitBackgroundColor: null,
  font: "400 13px sans-serif",
  fontSize: 13,
  forcedBoldFont: "700 13px sans-serif",
  hiddenFont: "400 13px sans-serif",
  isActive: false,
  isEditing: false,
  isSelected: true,
  lineHeight: 20,
  rect: { left: 0, top: 0, width: 100, height: 24 },
  strikethrough: false,
  textAlign: "left",
  textClipRect: { left: 0, width: 100 },
  textColorOverride: null,
  underline: false,
  verticalAlign: "middle",
  wrapStyle: "overflow",
};

describe("sheet canvas PivotTable style", () => {
  it("keeps legacy and explicitly unstyled PivotTables plain", () => {
    expect(getCanvasPivotTableCellStyle(undefined)).toBeNull();
    expect(getCanvasPivotTableCellStyle(makePivotStyle({
      styleId: "none",
    }))).toBeNull();
  });

  it("styles headers, totals, and row/column bands from semantic roles", () => {
    expect(getCanvasPivotTableCellStyle(makePivotStyle({
      bodyRowIndex: -1,
      role: "measureHeader",
      styleId: "mediumGreen",
    }))).toEqual({
      backgroundColor: "#548235",
      bold: true,
      textColor: "#ffffff",
    });
    expect(getCanvasPivotTableCellStyle(makePivotStyle({
      role: "grandTotal",
    }))).toEqual({
      backgroundColor: "#e2f0d9",
      bold: true,
    });
    expect(getCanvasPivotTableCellStyle(makePivotStyle())).toEqual({
      backgroundColor: "#edf6e9",
    });
    expect(getCanvasPivotTableCellStyle(makePivotStyle({
      bandedColumns: true,
      bandedRows: false,
      bodyRowIndex: 1,
      dataColumnIndex: 0,
    }))).toEqual({
      backgroundColor: "#f6fbf3",
    });
  });

  it("lets PivotTable styling own selected-cell fill while preserving explicit formats", () => {
    expect(createCanvasCellModel({
      ...baseSource,
      pivotTableStyle: makePivotStyle(),
    })).toMatchObject({
      backgroundColor: "#edf6e9",
      backgroundPaintLayer: "under-grid",
    });
    expect(createCanvasCellModel({
      ...baseSource,
      explicitBackgroundColor: "#ffe599",
      pivotTableStyle: makePivotStyle(),
    })).toMatchObject({
      backgroundColor: "#ffe599",
      backgroundPaintLayer: "over-grid",
    });
  });
});
