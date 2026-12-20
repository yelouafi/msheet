import { describe, expect, it, vi } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import type { CanvasCellModelSource } from "../sheet-canvas-cell-model";
import {
  buildCanvasCellModels,
  buildCanvasCellModelsForWindow,
  createCanvasCellModel,
  createCanvasCellModelSource,
  createCanvasCellSourceProvider,
  type CanvasCellSourceReadModel,
} from "../sheet-canvas-cell-model";
import {
  TABLE_BANDED_ROW_FILL,
  TABLE_HEADER_FILL,
  TABLE_HEADER_TEXT,
} from "../sheet-canvas-types";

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
  isSelected: false,
  lineHeight: 20,
  rect: {
    left: 0,
    top: 0,
    width: 100,
    height: 24,
  },
  strikethrough: false,
  textAlign: "left",
  textClipRect: {
    left: 0,
    width: 100,
  },
  textColorOverride: null,
  underline: false,
  verticalAlign: "middle",
  wrapStyle: "overflow",
};

function makeTable(overrides: Partial<SpreadsheetTable> = {}): SpreadsheetTable {
  return {
    columns: [
      { id: "col-1", index: 0, name: "Product" },
      { id: "col-2", index: 1, name: "Qty" },
    ],
    hasHeaders: true,
    id: "table-1",
    name: "Table1",
    range: {
      end: { row: 2, col: 1 },
      start: { row: 0, col: 0 },
    },
    sheetId: "sheet-1",
    style: {
      bandedColumns: false,
      bandedRows: true,
      firstColumn: false,
      lastColumn: false,
      showFilterButtons: true,
      showHeaderRow: true,
    },
    ...overrides,
  };
}

describe("sheet canvas cell model", () => {
  it("applies table header styling as renderer-owned cell policy", () => {
    expect(createCanvasCellModel(baseSource, [makeTable()])).toMatchObject({
      backgroundColor: TABLE_HEADER_FILL,
      backgroundPaintLayer: "under-grid",
      displayValue: "value",
      font: "700 13px sans-serif",
      textColor: TABLE_HEADER_TEXT,
    });
  });

  it("hides cells covered by hidden table headers", () => {
    const cell = createCanvasCellModel(baseSource, [
      makeTable({
        style: {
          bandedColumns: false,
          bandedRows: true,
          firstColumn: false,
          lastColumn: false,
          showFilterButtons: true,
          showHeaderRow: false,
        },
      }),
    ]);

    expect(cell).toMatchObject({
      backgroundColor: null,
      displayValue: "",
      font: "400 13px sans-serif",
      textColor: "#000",
    });
    expect(cell).not.toHaveProperty("dataBar");
  });

  it("prioritizes explicit background and text color over table styling", () => {
    expect(createCanvasCellModel({
      ...baseSource,
      explicitBackgroundColor: "#ffe599",
      textColorOverride: "#123456",
    }, [makeTable()])).toMatchObject({
      backgroundColor: "#ffe599",
      backgroundPaintLayer: "over-grid",
      textColor: "#123456",
    });
  });

  it("keeps table banding in the document cell model without selection decoration", () => {
    const cell = createCanvasCellModel({
      ...baseSource,
      bounds: {
        topLeft: { row: 1, col: 0 },
        bottomRight: { row: 1, col: 0 },
      },
      isSelected: true,
    }, [makeTable()]);
    expect(cell).toMatchObject({
      backgroundColor: TABLE_BANDED_ROW_FILL,
    });
    expect(cell).not.toHaveProperty("selectionBackgroundColor");
    expect(cell).not.toHaveProperty("selectionBackgroundBlocked");
  });

  it("keeps cached document cell models independent of selection", () => {
    const selected = createCanvasCellModel({
      ...baseSource,
      isSelected: true,
    });
    expect(selected.backgroundColor).toBeNull();
    expect(selected).not.toHaveProperty("selectionBackgroundColor");
    expect(selected).toEqual(createCanvasCellModel(baseSource));
    expect(createCanvasCellModel({
      ...baseSource,
      isActive: true,
      isSelected: true,
    })).not.toHaveProperty("selectionBackgroundColor");
  });

  it("handles editing and hidden data bar values", () => {
    expect(createCanvasCellModel({
      ...baseSource,
      dataBar: {
        axisColor: "#000",
        axisRatio: 0,
        color: "#0f9d58",
        direction: "positive",
        ratio: 0.4,
        showValue: false,
      },
    })).toMatchObject({
      dataBar: expect.objectContaining({ ratio: 0.4 }),
      displayValue: "",
    });

    expect(createCanvasCellModel({
      ...baseSource,
      isEditing: true,
    })).toMatchObject({
      displayValue: "",
    });
  });

  it("keeps derived icon sets and hides icon-only values", () => {
    expect(createCanvasCellModel({
      ...baseSource,
      iconSet: {
        iconSet: "3Arrows",
        iconIndex: 2,
        showValue: false,
      },
    })).toMatchObject({
      iconSet: { iconSet: "3Arrows", iconIndex: 2, showValue: false },
      displayValue: "",
    });
  });

  it("filters cell sources by bounds", () => {
    expect(buildCanvasCellModels({
      includeBounds: (bounds) => bounds.topLeft.col > 0,
      sources: [
        baseSource,
        {
          ...baseSource,
          bounds: {
            topLeft: { row: 0, col: 1 },
            bottomRight: { row: 0, col: 1 },
          },
        },
      ],
    })).toHaveLength(1);
  });

  it("creates cell model sources from core cell formatting", () => {
    const source = createCanvasCellModelSource({
      bounds: baseSource.bounds,
      cell: {
        input: "10",
        value: "10",
        format: {
          bgColor: "#fce8e6",
          bold: true,
          dataBar: {
            axisColor: "#000",
            axisRatio: 0,
            color: "#0f9d58",
            direction: "positive",
            ratio: 0.4,
            showValue: true,
          },
          fontFamily: "Georgia, serif",
          fontSize: 18,
          indent: 2,
          italic: true,
          strikethrough: true,
          underline: true,
          verticalAlign: "bottom",
          wrapStyle: "wrap",
        },
      },
      displayText: "10",
      isActive: true,
      isEditing: false,
      isSelected: true,
      rect: baseSource.rect,
      textAlign: "right",
      textClipRect: baseSource.textClipRect,
      textColorOverride: "#123456",
    });

    expect(source).toMatchObject({
      dataBar: expect.objectContaining({ ratio: 0.4 }),
      displayText: "10",
      explicitBackgroundColor: "#fce8e6",
      font: "italic 700 18px Georgia, serif",
      fontSize: 18,
      forcedBoldFont: "italic 700 18px Georgia, serif",
      hiddenFont: "400 13px ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, \"Segoe UI\", sans-serif",
      indentLevel: 2,
      isActive: true,
      isSelected: true,
      lineHeight: 28,
      strikethrough: true,
      textAlign: "right",
      textColorOverride: "#123456",
      underline: true,
      verticalAlign: "bottom",
      wrapStyle: "wrap",
    });
    expect(createCanvasCellModel(source)).toMatchObject({ indentLevel: 2 });
  });

  it("skips overflow neighbor reads when a cell has no display text", () => {
    const model: CanvasCellSourceReadModel = {
      bounds: baseSource.bounds,
      cell: undefined,
      isActive: false,
      isEditing: false,
      isSelected: false,
    };
    const resolveTextClipRect = vi.fn(() => ({
      left: -100,
      width: 300,
    }));
    const provider = createCanvasCellSourceProvider({
      layout: {
        columnBoundaries: [0, 100],
        height: 24,
        rowBoundaries: [0, 24],
        width: 100,
      },
      reader: {
        createReadContext: () => null,
        getCellReadModel: () => model,
        getCellReadModels: () => [model],
      },
      resolveDisplay: () => ({text: ""}),
      resolveTextAlign: () => "left",
      resolveTextClipRect,
      resolveTextColorOverride: () => null,
    });

    expect(provider.createSource(model, baseSource.rect)?.textClipRect).toEqual({
      left: baseSource.rect.left,
      width: baseSource.rect.width,
    });
    expect(resolveTextClipRect).not.toHaveBeenCalled();
  });

  it("scales canvas cell typography without changing cell formatting", () => {
    const cell = {
      input: "Zoomed",
      value: "Zoomed",
      format: {
        fontSize: 16,
      },
    };
    const source = createCanvasCellModelSource({
      bounds: baseSource.bounds,
      cell,
      displayText: "Zoomed",
      isActive: false,
      isEditing: false,
      isSelected: false,
      rect: baseSource.rect,
      scale: 1.5,
      textAlign: "left",
      textClipRect: baseSource.textClipRect,
      textColorOverride: null,
    });

    expect(source.fontSize).toBe(24);
    expect(source.font).toContain("24px");
    expect(source.lineHeight).toBe(37.5);
    expect(cell.format.fontSize).toBe(16);
  });

  it("reads the visible window and filters invalid layout rects", () => {
    const requestedBounds: CanvasCellModelSource["bounds"][] = [];
    const cells = buildCanvasCellModelsForWindow({
      createSource: (
        model: { bounds: CanvasCellModelSource["bounds"]; displayText: string },
        rect,
      ) => ({
        ...baseSource,
        bounds: model.bounds,
        displayText: model.displayText,
        rect,
        textClipRect: {
          left: rect.left,
          width: rect.width,
        },
      }),
      getReadModels: (bounds) => {
        requestedBounds.push(bounds);
        return [
          {
            bounds: {
              topLeft: { row: 0, col: 0 },
              bottomRight: { row: 0, col: 0 },
            },
            displayText: "visible",
          },
          {
            bounds: {
              topLeft: { row: 0, col: 1 },
              bottomRight: { row: 0, col: 1 },
            },
            displayText: "zero-width",
          },
          {
            bounds: {
              topLeft: { row: 0, col: 2 },
              bottomRight: { row: 0, col: 2 },
            },
            displayText: "filtered",
          },
        ];
      },
      includeBounds: (bounds) => bounds.topLeft.col !== 2,
      layout: {
        columnBoundaries: [0, 100, 100, 220],
        height: 48,
        rowBoundaries: [0, 24, 48],
        width: 220,
      },
      window: {
        rowStart: 0,
        rowEnd: 1,
        colStart: 0,
        colEnd: 2,
      },
    });

    expect(requestedBounds).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 2 },
    }]);
    expect(cells).toHaveLength(1);
    expect(cells[0]).toMatchObject({
      displayValue: "visible",
      rect: {
        left: 0,
        top: 0,
        width: 100,
        height: 24,
      },
    });
  });
});

it("clears repeat fill whenever editing, table hiding or conditional graphics blank displayValue", () => {
  const source = {...baseSource, fill: {char: ".", index: 5}};
  expect(createCanvasCellModel(source).fill).toEqual({char: ".", index: 5});
  const blanked = [
    createCanvasCellModel({...source, isEditing: true}),
    createCanvasCellModel(source, [makeTable({style: {bandedRows: true, bandedColumns: false,
      firstColumn: false, lastColumn: false, showFilterButtons: true, showHeaderRow: false}})]),
    createCanvasCellModel({...source, dataBar: {axisColor: "#000", axisRatio: 0, color: "#0f9d58", direction: "positive", ratio: 0.4, showValue: false}}),
    createCanvasCellModel({...source, iconSet: {iconSet: "3Arrows", iconIndex: 0, showValue: false}}),
  ];
  expect(blanked.map(cell => ({text: cell.displayValue, fill: cell.fill}))).toEqual([
    {text: "", fill: undefined}, {text: "", fill: undefined}, {text: "", fill: undefined}, {text: "", fill: undefined},
  ]);
});
