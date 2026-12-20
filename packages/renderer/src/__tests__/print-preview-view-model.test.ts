import {getHiddenGridBoundaries} from "../cell-text-line-layout";
import * as renderer from "../index";
import { describe, expect, it } from "vitest";
import type { SpreadsheetPrintReadModel } from "@msheet/session";
import { createSpreadsheetPrintPreviewViewModel } from "../print-preview-view-model";

function createReadModel(
  settings: SpreadsheetPrintReadModel["sheets"][number]["settings"],
): SpreadsheetPrintReadModel {
  return {
    locale: "en-US",
    scope: "active-sheet",
    scopeOptions: [],
    activeSheetPrintArea: {
      ranges: [],
      rangeText: "",
      setFromSelection: {
        enabled: true,
        command: { kind: "setPrintAreaFromSelection" },
      },
      clear: {
        enabled: false,
        command: { kind: "clearPrintArea" },
      },
    },
    activeSheetPageBreaks: {
      rowLimit: 100,
      columnLimit: 26,
      rowBreaks: [],
      columnBreaks: [],
      insertRowAtActiveCell: {
        enabled: false,
        command: { kind: "addManualPageBreak", axis: "row", index: 0 },
      },
      insertColumnAtActiveCell: {
        enabled: false,
        command: { kind: "addManualPageBreak", axis: "column", index: 0 },
      },
      clearAll: {
        enabled: false,
        command: { kind: "clearManualPageBreaks" },
      },
    },
    activeSheetRepeatTitles: {
      rows: {
        rangeText: "",
        setFromSelection: {
          enabled: true,
          command: { kind: "setRepeatTitleRowsFromSelection" },
        },
        clear: { enabled: false, command: { kind: "clearRepeatTitleRows" } },
      },
      columns: {
        rangeText: "",
        setFromSelection: {
          enabled: true,
          command: { kind: "setRepeatTitleColumnsFromSelection" },
        },
        clear: { enabled: false, command: { kind: "clearRepeatTitleColumns" } },
      },
      clearAll: { enabled: false, command: { kind: "clearRepeatTitles" } },
    },
    activeSheetHeaderFooter: {
      header: Object.fromEntries((["left", "center", "right"] as const).map((alignment) => [
        alignment,
        {
          location: "header",
          alignment,
          clear: {
            enabled: false,
            command: { kind: "clearHeaderFooterField", location: "header", alignment },
          },
        },
      ])) as SpreadsheetPrintReadModel["activeSheetHeaderFooter"]["header"],
      footer: Object.fromEntries((["left", "center", "right"] as const).map((alignment) => [
        alignment,
        {
          location: "footer",
          alignment,
          clear: {
            enabled: false,
            command: { kind: "clearHeaderFooterField", location: "footer", alignment },
          },
        },
      ])) as SpreadsheetPrintReadModel["activeSheetHeaderFooter"]["footer"],
      clearAll: { enabled: false, command: { kind: "clearHeaderFooter" } },
    },
    sheets: [{
      sheetId: "sheet-1",
      sheetName: "Sheet1",
      defaultRowHeight: 24,
      settings,
      regions: [{ topLeft: { row: 0, col: 0 }, bottomRight: { row: 9, col: 3 } }],
      columnWidths: { 0: 240, 1: 240, 2: 240, 3: 240 },
      rowHeights: {},
      hiddenColumns: {},
      hiddenRows: {},
      filteredRows: {},
      rowLimit: 100,
      columnLimit: 26,
      borderEdges: {},
      merges: {},
      tables: [],
      sheetObjects: [],
      contextCells: [], fillRuns: [],
      cells: [
        { row: 0, col: 0, text: "Revenue", hasContent: true, textAlign: "left", format: { bold: true, bgColor: "#d1fae5" } },
        { row: 1, col: 1, text: "100", hasContent: true, textAlign: "right" },
      ],
    }],
  };
}

const baseSettings = {
  orientation: "portrait",
  paperSize: { kind: "preset", id: "a4" },
  margins: { kind: "preset", id: "normal" },
  scaling: { kind: "actual" },
  printGridlines: true,
  printHeadings: true,
} as const;

describe("print preview view model", () => {
  it("matches Excel overflow rows over fills and stops at empty-display content with literal mm geometry", () => {
    const model = createReadModel({...baseSettings, printHeadings: false});
    const sheet = model.sheets[0];
    sheet.columnWidths = {0: 96, 1: 96, 2: 96};
    sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 13, col: 2}}];
    sheet.cells = [
      ...Array.from({length: 14}, (_, row) => ({row, col: row === 5 ? 2 : row === 6 ? 1 : 0,
        text: "Long heading", hasContent: true, textAlign: row === 5 ? "right" as const : row === 6 ? "center" as const : "left" as const,
        ...(row === 8 ? {format: {bgColor: "#ffff00"}} : {})})),
      ...[0, 5, 6, 7].map(row => ({row, col: row === 6 ? 0 : 1, text: "", hasContent: false, textAlign: "left" as const, format: {bgColor: "#ffff00"}})),
      {row: 6, col: 2, text: "", hasContent: false, textAlign: "left", format: {bgColor: "#ffff00"}},
      {row: 7, col: 2, text: "", hasContent: false, textAlign: "left", format: {bgColor: "#ffff00"}},
      ...[1, 2, 3, 9].map(row => ({row, col: 1, text: "", hasContent: true, textAlign: "left" as const,
        ...(row === 2 ? {format: {displayFormat: "#"}} : row === 3 ? {format: {displayFormat: ";;;"}} : {})})),
      {row: 10, col: 1, text: "", hasContent: false, textAlign: "left", format: {displayFormat: "0.00"}},
      {row: 11, col: 1, text: "", hasContent: false, textAlign: "left", format: {displayFormat: "yyyy-mm-dd"}},
      {row: 13, col: 1, text: "Hidden header", hasContent: true, textAlign: "left"},
    ];
    // Row 5: only a right border. Row 13: table-style fill without a stored cell.
    sheet.borderEdges = {"v:2:4": {start: {order: 1, style: {color: "#ff0000", lineStyle: "solid", width: 1}}}};
    sheet.tables = [
      {id: "fill", name: "Fill", sheetId: "sheet-1", range: {start: {row: 11, col: 1}, end: {row: 12, col: 1}},
        columns: [{id: "fill-col", name: "Fill", index: 0}], hasHeaders: true, style: {showHeaderRow: true, showFilterButtons: false, bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false}},
      {id: "hidden", name: "Hidden", sheetId: "sheet-1", range: {start: {row: 13, col: 1}, end: {row: 14, col: 1}},
        columns: [{id: "hidden-col", name: "Hidden", index: 0}], hasHeaders: true, style: {showHeaderRow: false, showFilterButtons: false, bandedRows: false, bandedColumns: false, firstColumn: false, lastColumn: false}},
    ];
    const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(preview.pages).toHaveLength(1);
    const cells = preview.pages[0].cells;
    expect(cells).toHaveLength(28);
    expect(preview.pages[0].texts).toHaveLength(14);
    expect(preview.pages[0].texts.filter(cell => cell.text === "Long heading").map(cell =>
      ({left: cell.clipLeftMm, width: cell.clipWidthMm}))).toEqual([
      {left: 17.78, width: 76.19999999999999}, {left: 17.78, width: 25.4},
      {left: 17.78, width: 25.4}, {left: 17.78, width: 25.4}, {left: 17.78, width: 76.19999999999999},
      {left: 17.78, width: 76.19999999999999}, {left: 17.78, width: 76.19999999999999},
      {left: 17.78, width: 76.19999999999999}, {left: 17.78, width: 76.19999999999999},
      {left: 17.78, width: 25.4}, {left: 17.78, width: 76.19999999999999},
      {left: 17.78, width: 76.19999999999999}, {left: 17.78, width: 76.19999999999999}, {left: 17.78, width: 76.19999999999999},
    ]);
    expect(cells.find(cell => cell.row === 12 && cell.col === 1)).toMatchObject({text: "", backgroundColor: "#eef7fb", structuredStyleKind: "table"});
    expect(cells.find(cell => cell.row === 13 && cell.col === 1)).toMatchObject({text: "", backgroundColor: "transparent"});
  });

  it.each([
    { textAlign: "right" as const, clipWidth: 25.4 },
    { textAlign: "center" as const, clipWidth: 50.8 },
  ])("blocks $textAlign print overflow at left-side empty-display content", ({ textAlign, clipWidth }) => {
    const model = createReadModel({ ...baseSettings, printHeadings: false });
    const sheet = model.sheets[0];
    sheet.columnWidths = { 0: 96, 1: 96, 2: 96, 3: 96 };
    sheet.regions = [{ topLeft: { row: 0, col: 0 }, bottomRight: { row: 0, col: 3 } }];
    sheet.cells = [
      { row: 0, col: 2, text: "Long heading overflowing in both directions", hasContent: true, textAlign },
      { row: 0, col: 1, text: "", hasContent: true, textAlign: "left" },
    ];
    const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(preview.pages).toHaveLength(1);
    expect(preview.pages[0].cells).toHaveLength(2);
    expect(preview.pages[0].texts).toHaveLength(1);
    expect(preview.pages[0].texts.filter(cell => cell.col === 2).map(cell =>
      ({ left: Number(cell.clipLeftMm.toFixed(6)), width: Number(cell.clipWidthMm.toFixed(6)) }))).toEqual([
      { left: 68.58, width: clipWidth },
    ]);
  });

  it.each([
    { name: "data bar", format: { dataBar: { color: "#2563eb", ratio: 0.5, axisRatio: 0, axisColor: "#111827", direction: "positive" as const, showValue: true } } },
    { name: "icon set", format: { iconSet: { iconSet: "3Arrows" as const, iconIndex: 1 as const, showValue: true } } },
  ])("blocks print overflow at a content-free $name neighbour", ({ format }) => {
    const model = createReadModel({ ...baseSettings, printHeadings: false });
    const sheet = model.sheets[0];
    sheet.columnWidths = { 0: 96, 1: 96, 2: 96 };
    sheet.regions = [{ topLeft: { row: 0, col: 0 }, bottomRight: { row: 0, col: 2 } }];
    sheet.cells = [
      { row: 0, col: 0, text: "Long overflowing heading", hasContent: true, textAlign: "left" },
      { row: 0, col: 1, text: "", hasContent: false, textAlign: "left", format },
    ];
    const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(preview.pages).toHaveLength(1);
    expect(preview.pages[0].cells).toHaveLength(2);
    expect(preview.pages[0].texts).toHaveLength(1);
    expect(preview.pages[0].texts.filter(cell => cell.col === 0).map(cell =>
      ({ left: Number(cell.clipLeftMm.toFixed(6)), width: Number(cell.clipWidthMm.toFixed(6)) }))).toEqual([
      { left: 17.78, width: 25.4 },
    ]);
  });

  it.each([false, true])("honors an explicit hyperlink underline override of %s while preserving strikethrough", underline => {
    const readModel = createReadModel(baseSettings);
    readModel.sheets[0]!.cells[1] = {
      ...readModel.sheets[0]!.cells[1]!, hyperlink: true,
      format: {underline, strikethrough: true, textColor: "#112233"},
    };
    const texts = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt}).pages.flatMap(page => page.texts);
    expect(texts).toHaveLength(2);
    const cell = texts.find(candidate => candidate.row === 1 && candidate.col === 1);
    expect(cell).toMatchObject({text: "100", textColor: "#112233",
      textDecoration: underline ? "underline line-through" : "line-through"});
  });

  it("prints hyperlink text with conventional visual styling only", () => {
    const readModel = createReadModel(baseSettings);
    readModel.sheets[0]!.cells[1] = {
      ...readModel.sheets[0]!.cells[1]!,
      hyperlink: true,
    };
    const texts = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt}).pages
      .flatMap((page) => page.texts);
    expect(texts).toHaveLength(2);
    const cell = texts.find(candidate => candidate.row === 1 && candidate.col === 1);
    expect(cell).toMatchObject({
      text: "100",
      textColor: "#0563c1",
      textDecoration: "underline",
    });
    expect(cell).not.toHaveProperty("url");
  });

  it("paginates deterministic page boundaries and cell placement", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel(baseSettings), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(model.pageCount).toBe(2);
    expect(model.pages[0]).toMatchObject({
      pageNumber: 1,
      pageCount: 2,
      paperWidthMm: 210,
      paperHeightMm: 297,
      printGridlines: true,
      printHeadings: true,
      columns: [
        expect.objectContaining({ index: 0, label: "A" }),
        expect.objectContaining({ index: 1, label: "B" }),
      ],
    });
    expect(model.pages[0]?.cells).toContainEqual(
      expect.objectContaining({ text: "Revenue", backgroundColor: "#d1fae5" }),
    );
    expect(model.pages[1]?.columns.map((column) => column.index)).toEqual([2, 3]);
  });

  it("fits wide content to one landscape page", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      orientation: "landscape",
      scaling: { kind: "fit-page" },
    }), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(model.pageCount).toBe(1);
    expect(model.pages[0]?.paperWidthMm).toBe(297);
    expect(model.pages[0]?.paperHeightMm).toBe(210);
    expect(model.pages[0]!.scale).toBeLessThan(1);
  });

  it("honors manual row and column breaks and identifies their page boundaries", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [4],
      manualColumnBreaks: [1],
    }), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(model.pageCount).toBe(4);
    expect(model.pages.map((page) => ({
      rows: page.rows.map((row) => row.index),
      columns: page.columns.map((column) => column.index),
      rowBreak: page.manualRowBreakBefore,
      columnBreak: page.manualColumnBreakBefore,
    }))).toEqual([
      { rows: [0, 1, 2, 3], columns: [0], rowBreak: false, columnBreak: false },
      { rows: [0, 1, 2, 3], columns: [1, 2, 3], rowBreak: false, columnBreak: true },
      { rows: [4, 5, 6, 7, 8, 9], columns: [0], rowBreak: true, columnBreak: false },
      { rows: [4, 5, 6, 7, 8, 9], columns: [1, 2, 3], rowBreak: true, columnBreak: true },
    ]);
  });

  it("carries a manual break across a hidden boundary item", () => {
    const readModel = createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [4],
    });
    readModel.sheets[0]!.hiddenRows = { 4: true };
    const model = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(model.pageCount).toBe(2);
    expect(model.pages[1]?.manualRowBreakBefore).toBe(true);
    expect(model.pages[1]?.rows[0]?.index).toBe(5);
  });

  it("repeats title rows and columns on every page without duplicating content", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [4],
      manualColumnBreaks: [2],
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 0 },
    }), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(model.pageCount).toBe(4);
    expect(model.pages.map((page) => ({
      rows: page.rows.map((row) => row.index),
      columns: page.columns.map((column) => column.index),
      revenueCount: page.cells.filter((cell) => cell.text === "Revenue").length,
    }))).toEqual([
      { rows: [0, 1, 2, 3], columns: [0, 1], revenueCount: 1 },
      { rows: [0, 1, 2, 3], columns: [0, 2, 3], revenueCount: 1 },
      { rows: [0, 1, 4, 5, 6, 7, 8, 9], columns: [0, 1], revenueCount: 1 },
      { rows: [0, 1, 4, 5, 6, 7, 8, 9], columns: [0, 2, 3], revenueCount: 1 },
    ]);
    expect(new Set(model.pages.map((page) => page.key)).size).toBe(4);
  });

  it("preserves a manual break immediately after a repeating title band", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [1],
      manualColumnBreaks: [1],
      repeatRows: { start: 0, end: 0 },
      repeatColumns: { start: 0, end: 0 },
    }), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(model.pageCount).toBe(4);
    expect(model.pages.map((page) => ({
      rows: page.rows.map((row) => row.index),
      columns: page.columns.map((column) => column.index),
      rowBreak: page.manualRowBreakBefore,
      columnBreak: page.manualColumnBreakBefore,
    }))).toEqual([
      { rows: [0], columns: [0], rowBreak: false, columnBreak: false },
      { rows: [0], columns: [0, 1, 2, 3], rowBreak: false, columnBreak: true },
      { rows: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9], columns: [0], rowBreak: true, columnBreak: false },
      {
        rows: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9],
        columns: [0, 1, 2, 3],
        rowBreak: true,
        columnBreak: true,
      },
    ]);
  });

  it("fragments merged cells across manual page breaks without repeating anchor text", () => {
    const readModel = createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [4],
      manualColumnBreaks: [2],
    });
    readModel.sheets[0]!.merges = {
      "0,0": {
        start: { row: 0, col: 0 },
        end: { row: 4, col: 2 },
      },
    };
    readModel.sheets[0]!.cells = [readModel.sheets[0]!.cells[0]!];

    const model = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt});

    expect(model.pageCount).toBe(4);
    expect(model.pages.map((page) => page.cells.filter((cell) => cell.isMerged).map((cell) => ({
      text: cell.text,
      clipped: cell.mergeClipped,
    })))).toEqual([
      [{ text: "Revenue", clipped: true }],
      [{ text: "", clipped: true }],
      [{ text: "", clipped: true }],
      [{ text: "", clipped: true }],
    ]);
    expect(model.pages[0]!.cells[0]).toMatchObject({
      backgroundColor: "#d1fae5",
      isMerged: true,
    });
  });

  it("projects explicit workbook border edges into page geometry", () => {
    const readModel = createReadModel(baseSettings);
    readModel.sheets[0]!.borderEdges = {
      "h:0:0": {
        end: {
          style: { color: "#dc2626", width: 2, lineStyle: "dashed" },
          order: 1,
        },
      },
      "v:1:0": {
        start: {
          style: { color: "#2563eb", width: 2, lineStyle: "double" },
          order: 2,
        },
      },
    };

    const page = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt}).pages[0]!;

    expect(page.borders).toContainEqual(expect.objectContaining({
      key: "h:0:0",
      axis: "horizontal",
      color: "#dc2626",
      lineStyle: "dashed",
      thicknessPx: 2,
    }));
    expect(page.borders).toContainEqual(expect.objectContaining({
      key: "v:1:0",
      axis: "vertical",
      color: "#2563eb",
      lineStyle: "double",
      thicknessPx: 3,
    }));
  });

  it("derives printable data-bar geometry, hides configured values, and blocks overflow", () => {
    const readModel = createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
    });
    readModel.sheets[0]!.regions = [{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 2 },
    }];
    readModel.sheets[0]!.cells = [
      {
        row: 0,
        col: 0,
        text: "A long value that would normally overflow", hasContent: true,
        textAlign: "left",
      },
      {
        row: 0,
        col: 1,
        text: "50", hasContent: true,
        textAlign: "right",
        format: {
          dataBar: {
            color: "#2563eb",
            ratio: 0.5,
            axisRatio: 0.25,
            axisColor: "#111827",
            direction: "positive",
            showValue: false,
          },
        },
      },
      {
        row: 1,
        col: 1,
        text: "-25", hasContent: true,
        textAlign: "right",
        format: {
          dataBar: {
            color: "#dc2626",
            ratio: 1,
            axisRatio: 0.25,
            axisColor: "#111827",
            direction: "negative",
            showValue: true,
          },
        },
      },
    ];

    const page = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt}).pages[0]!;
    const overflow = page.cells.find((cell) => cell.row === 0 && cell.col === 0)!;
    const positive = page.cells.find((cell) => cell.row === 0 && cell.col === 1)!;
    const negative = page.cells.find((cell) => cell.row === 1 && cell.col === 1)!;

    expect(page.texts).toHaveLength(2);
    expect(page.texts.find(text => text.row === 0 && text.col === 0)?.clipWidthMm).toBeCloseTo(overflow.widthMm);
    expect(positive.text).toBe("");
    expect(positive.dataBar).toEqual(expect.objectContaining({
      direction: "positive",
      color: "#2563eb",
      axis: expect.objectContaining({ color: "#111827" }),
    }));
    expect(positive.dataBar!.offsetLeftMm).toBeCloseTo(
      positive.dataBar!.axis!.offsetLeftMm,
    );
    expect(positive.dataBar!.widthMm).toBeGreaterThan(0);
    expect(negative.text).toBe("-25");
    expect(negative.dataBar).toEqual(expect.objectContaining({
      direction: "negative",
      color: "#dc2626",
    }));
    expect(negative.dataBar!.offsetLeftMm + negative.dataBar!.widthMm).toBeCloseTo(
      negative.dataBar!.axis!.offsetLeftMm,
    );
  });

  it("derives printable icon-set geometry and icon-only text behavior", () => {
    const readModel = createReadModel(baseSettings);
    readModel.sheets[0]!.regions = [{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 0 },
    }];
    readModel.sheets[0]!.cells = [{
      row: 0,
      col: 0,
      text: "90", hasContent: true,
      textAlign: "right",
      format: {
        iconSet: {
          iconSet: "3TrafficLights2",
          iconIndex: 2,
          showValue: false,
        },
      },
    }];

    const cell = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt}).pages[0]!.cells[0]!;
    expect(cell.text).toBe("");
    expect(cell.iconSet?.offsetLeftMm).toBeCloseTo(0.79375, 6);
    expect(cell.iconSet?.sizeMm).toBeCloseTo(3.704167, 6);
    expect(cell.iconSet).toMatchObject({
      kind: "trafficLight",
      color: "#16a34a",
      variant: "rimmed",
    });
  });

  it("places chart view models and unsupported-object warnings on their anchor page", () => {
    const readModel = createReadModel(baseSettings);
    readModel.sheets[0]!.sheetObjects = [
      {
        object: {
          id: "chart-1",
          kind: "chart",
          name: "Monthly Sales",
          sheetId: "sheet-1",
          anchor: {
            cell: { row: 2, col: 0 },
            offsetX: 8,
            offsetY: 6,
            width: 320,
            height: 200,
          },
          zIndex: 1,
          chart: {
            type: "column",
            title: "Monthly Sales",
            source: {
              kind: "range",
              sheetId: "sheet-1",
              range: {
                start: { row: 0, col: 0 },
                end: { row: 2, col: 1 },
              },
              orientation: "columns",
            },
          },
        },
        chartData: {
          chartType: "column",
          categories: [{index: 0, text: "Jan"}, {index: 1, text: "Feb"}],
          series: [{name: "Sales", chartType: "column", points: [
            {index: 0, y: {numericValue: 10}}, {index: 1, y: {numericValue: 20}},
          ]}],
        },
      },
      {
        object: {
          id: "timeline-1",
          kind: "slicer",
          name: "Order Date",
          sheetId: "sheet-1",
          anchor: {
            cell: { row: 4, col: 1 },
            offsetX: 0,
            offsetY: 0,
            width: 180,
            height: 120,
          },
          zIndex: 2,
          slicer: {
            sourceId: "source-1",
            fieldId: "date-field",
            pivotTableIds: ["pivot-1"],
            presentation: "timeline",
          },
        },
      },
    ];

    const model = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    const chart = model.pages[0]!.sheetObjects.find((object) => object.id === "chart-1")!;
    const timeline = model.pages[0]!.sheetObjects.find(
      (object) => object.id === "timeline-1",
    )!;

    expect(chart).toEqual(expect.objectContaining({
      kind: "chart",
      clipped: false,
      chartViewModel: expect.objectContaining({
        kind: "column",
        status: "ready",
        title: "Monthly Sales",
      }),
    }));
    expect(chart.leftMm).toBeGreaterThan(model.pages[0]!.contentLeftMm);
    expect(timeline).toEqual(expect.objectContaining({
      kind: "unsupported",
      unsupportedKind: "timeline",
      clipped: false,
    }));
    expect(model.warnings).toEqual([
      expect.objectContaining({
        kind: "unsupported-sheet-object",
        objectId: "timeline-1",
        objectKind: "timeline",
      }),
    ]);
  });

  it("clips floating objects at printable page bounds and reports the limitation", () => {
    const readModel = createReadModel(baseSettings);
    readModel.sheets[0]!.sheetObjects = [{
      object: {
        id: "wide-chart",
        kind: "chart",
        name: "Wide chart",
        sheetId: "sheet-1",
        anchor: {
          cell: { row: 0, col: 0 },
          offsetX: 0,
          offsetY: 0,
          width: 1000,
          height: 200,
        },
        zIndex: 1,
        chart: { type: "column" },
      },
      chartData: null,
    }];

    const model = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    const chart = model.pages[0]!.sheetObjects[0]!;

    expect(chart.clipped).toBe(true);
    expect(chart.widthMm).toBeLessThan(chart.sourceWidthMm);
    expect(model.warnings).toContainEqual(expect.objectContaining({
      kind: "clipped-sheet-object",
      objectId: "wide-chart",
      objectKind: "chart",
    }));
  });

  it("applies table styling to stored and blank table cells", () => {
    const readModel = createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
    });
    readModel.sheets[0]!.tables = [{
      id: "table-1",
      name: "SalesTable",
      sheetId: "sheet-1",
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
      hasHeaders: true,
      columns: [
        { id: "column-1", name: "Product", index: 0 },
        { id: "column-2", name: "Qty", index: 1 },
        { id: "column-3", name: "Price", index: 2 },
      ],
      style: {
        showHeaderRow: true,
        showFilterButtons: true,
        bandedRows: true,
        bandedColumns: false,
        firstColumn: false,
        lastColumn: false,
      },
    }];

    readModel.sheets[0]!.cells.push({row: 0, col: 1, text: "Qty", hasContent: true, textAlign: "left"});

    const page = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt}).pages[0]!;

    const tableHeader = page.cells.find((cell) => cell.row === 0 && cell.col === 0)!;
    expect(tableHeader).toEqual(expect.objectContaining({
      row: 0,
      col: 0,
      text: "Revenue",
      backgroundColor: "#d1fae5",
      textColor: "#fff",
      fontWeight: "bold",
      structuredStyleKind: "table",
    }));
    expect(page.texts).toHaveLength(3);
    expect(page.texts.find(text => text.row === 0 && text.col === 0)?.clipWidthMm).toBeCloseTo(tableHeader.widthMm);
    expect(page.cells).toContainEqual(expect.objectContaining({
      row: 0,
      col: 2,
      text: "",
      backgroundColor: "#1f5f7a",
      structuredStyleKind: "table",
    }));
    expect(page.cells).toContainEqual(expect.objectContaining({
      row: 1,
      col: 1,
      text: "100",
      backgroundColor: "#eef7fb",
      structuredStyleKind: "table",
    }));
  });

  it("applies PivotTable palettes to generated print cells", () => {
    const readModel = createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
    });
    const header = readModel.sheets[0]!.cells[0]!;
    delete header.format;
    header.pivotTableStyle = {
      styleId: "mediumGreen",
      role: "measureHeader",
      bodyRowIndex: -1,
      dataColumnIndex: 0,
      showColumnHeaders: true,
      showRowHeaders: true,
      bandedRows: true,
      bandedColumns: false,
    };

    expect(createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt}).pages[0]!.cells)
      .toContainEqual(expect.objectContaining({
        row: 0,
        col: 0,
        backgroundColor: "#548235",
        textColor: "#ffffff",
        fontWeight: "bold",
        structuredStyleKind: "pivot-table",
      }));
  });

  it("defines overflow lanes while keeping clip and wrap text inside the source cell", () => {
    const readModel = createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
    });
    readModel.sheets[0]!.columnWidths = { 0: 80, 1: 80, 2: 80, 3: 80 };
    readModel.sheets[0]!.cells = [
      { row: 0, col: 0, text: "Long overflow value", hasContent: true, textAlign: "left" },
      { row: 0, col: 3, text: "Blocker", hasContent: true, textAlign: "left" },
      {
        row: 1,
        col: 0,
        text: "Long clipped value", hasContent: true,
        textAlign: "left",
        format: { wrapStyle: "clip" },
      },
      {
        row: 2,
        col: 0,
        text: "Long wrapped value", hasContent: true,
        textAlign: "left",
        format: { wrapStyle: "wrap" },
      },
    ];

    const page = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt}).pages[0]!;
    const cells = page.cells;
    const overflow = cells.find((cell) => cell.row === 0 && cell.col === 0)!;
    const clipped = cells.find((cell) => cell.row === 1 && cell.col === 0)!;
    const wrapped = cells.find((cell) => cell.row === 2 && cell.col === 0)!;

    expect(overflow.wrapStyle).toBe("overflow");
    expect(page.texts).toHaveLength(4);
    expect(page.texts.find(text => text.row === 0)?.clipWidthMm).toBeCloseTo(overflow.widthMm * 3);
    expect(page.texts.find(text => text.row === 1)).toMatchObject({
      wrapStyle: "clip", clipLeftMm: clipped.leftMm, clipWidthMm: clipped.widthMm,
    });
    expect(page.texts.find(text => text.row === 2)).toMatchObject({
      wrapStyle: "wrap", clipLeftMm: wrapped.leftMm, clipWidthMm: wrapped.widthMm,
    });
  });

  it("resolves header and footer fields for every page", () => {
    const now = new Date("2026-08-03T12:34:00.000Z");
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [4],
      manualColumnBreaks: [2],
      headerFooter: {
        header: {
          left: { kind: "text", text: "Quarterly report" },
          center: { kind: "workbook-name" },
          right: { kind: "sheet-name" },
        },
        footer: {
          left: { kind: "date" },
          center: { kind: "page-number" },
          right: { kind: "page-count" },
        },
      },
    }), {measureTextWidthPx: (text, font) => text.length * font.sizePt,
      workbookName: "Budget 2026",
      now,
      locale: "en-US",
      timeZone: "UTC",
    });
    expect(model.pageCount).toBe(4);
    const expectedDate = new Intl.DateTimeFormat("en-US", {
      dateStyle: "short",
      timeZone: "UTC",
    }).format(now);
    expect(model.pages.map((page) => Object.fromEntries(
      page.headerFooterItems.map((item) => [`${item.location}:${item.alignment}`, item.text]),
    ))).toEqual([
      {
        "header:left": "Quarterly report",
        "header:center": "Budget 2026",
        "header:right": "Sheet1",
        "footer:left": expectedDate,
        "footer:center": "1",
        "footer:right": "4",
      },
      expect.objectContaining({ "footer:center": "2", "footer:right": "4" }),
      expect.objectContaining({ "footer:center": "3", "footer:right": "4" }),
      expect.objectContaining({ "footer:center": "4", "footer:right": "4" }),
    ]);
  });

  it("resolves time fields and reserves header/footer space with zero custom margins", () => {
    const now = new Date("2026-08-03T12:34:00.000Z");
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      margins: {
        kind: "custom",
        topMm: 0,
        rightMm: 0,
        bottomMm: 0,
        leftMm: 0,
      },
      headerFooter: {
        header: { center: { kind: "time" } },
        footer: { center: { kind: "page-number" } },
      },
    }), {measureTextWidthPx: (text, font) => text.length * font.sizePt,  now, locale: "en-US", timeZone: "UTC" });
    const page = model.pages[0]!;
    expect(page.contentTopMm).toBe(14);
    expect(page.contentTopMm + page.contentHeightMm).toBe(283);
    expect(page.headerFooterItems).toContainEqual(expect.objectContaining({
      location: "header",
      text: new Intl.DateTimeFormat("en-US", {
        timeStyle: "short",
        timeZone: "UTC",
      }).format(now),
    }));
  });

  it("keeps extreme custom margins inside the physical page", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      paperSize: { kind: "custom", widthMm: 100, heightMm: 120 },
      margins: {
        kind: "custom",
        topMm: 100,
        rightMm: 100,
        bottomMm: 100,
        leftMm: 100,
      },
    }), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    const page = model.pages[0]!;
    expect(page.contentLeftMm + page.contentWidthMm).toBeLessThanOrEqual(page.paperWidthMm);
    expect(page.contentTopMm + page.contentHeightMm).toBeLessThanOrEqual(page.paperHeightMm);
  });
});
it("rejects preview page and axis limits before returning partial output", () => {
  const model = createReadModel({orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"}, scaling: {kind: "actual"}, printGridlines: false, printHeadings: false});
  model.sheets[0].regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 99, col: 25}}];
  expect(() => createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * font.sizePt, maxPages: 1})).toThrow(/page limit/);
  expect(() => createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * font.sizePt, maxAxisItems: 20})).toThrow(/row\/column limit/);
  expect(() => createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * font.sizePt, maxPages: NaN})).toThrow(RangeError);
  const result = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * font.sizePt, maxPages: 100, maxAxisItems: 126});
  expect(result.pageCount).toBeGreaterThan(1);
  // The page budget is shared across sheets, not reset for each worksheet.
  model.sheets.push({...model.sheets[0], sheetId: "second"});
  expect(() => createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * font.sizePt, maxPages: result.pageCount})).toThrow(/page limit/);
});


const measurePrintText = (text: string, font: {sizePt: number; weight: string}) =>
  text.length * font.sizePt * (font.weight === "bold" ? 1.25 : 1);
function overflowFixture() {
  const model = createReadModel({...baseSettings, printHeadings: false,
    margins: {kind: "custom", topMm: 0, leftMm: 0, rightMm: 0, bottomMm: 0}});
  Object.assign(model.sheets[0], {defaultRowHeight: 96, columnWidths: {0: 96, 1: 96, 2: 96, 3: 96},
    regions: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 3}}], cells: []});
  return model;
}
function printOverflow(model: SpreadsheetPrintReadModel) {
  return createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: measurePrintText});
}
function verticalSegments(page: ReturnType<typeof printOverflow>["pages"][number]) {
  return page.gridlines.vertical.map(segment => [segment.key, ...[segment.leftMm, segment.topMm, segment.heightMm].map(n => Number(n.toFixed(6)))]);
}
function textCell(row: number, col: number, textAlign: "left" | "center" | "right", text = "abcdefghijkl") {
  return {row, col, textAlign, text, hasContent: true, format: {fontSize: 16}};
}
describe("printed painted overflow gridlines", () => {
  it("accumulates both A2 and C2 overflow owners in the same row", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [textCell(1, 0, "left"), textCell(1, 2, "left")];
    const preview = printOverflow(model);
    expect(preview.pages).toHaveLength(1);
    expect(preview.pages[0].cells).toHaveLength(2);
    expect(verticalSegments(preview.pages[0])).toEqual([
      ["v:0:0", 0, 0, 76.2],
      ["v:1:0", 25.4, 0, 25.4], ["v:1:2", 25.4, 50.8, 25.4],
      ["v:2:0", 50.8, 0, 76.2],
      ["v:3:0", 76.2, 0, 25.4], ["v:3:2", 76.2, 50.8, 25.4],
      ["v:4:0", 101.6, 0, 76.2],
    ]);
  });

  it.each([
    {name: "Excel row 9 centred", col: 1, align: "center" as const, hidden: [1, 2]},
    {name: "Excel row 10 left", col: 0, align: "left" as const, hidden: [1]},
    {name: "Excel row 13 right", col: 2, align: "right" as const, hidden: [2]},
  ])("$name hides only painted boundaries in its row", ({col, align, hidden}) => {
    const model = overflowFixture(); model.sheets[0].cells = [textCell(1, col, align)];
    const preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
    const segments = verticalSegments(preview.pages[0]);
    expect(segments).toEqual([
      ["v:0:0", 0, 0, 76.2],
      ...(hidden.includes(1) ? [["v:1:0", 25.4, 0, 25.4], ["v:1:2", 25.4, 50.8, 25.4]] : [["v:1:0", 25.4, 0, 76.2]]),
      ...(hidden.includes(2) ? [["v:2:0", 50.8, 0, 25.4], ["v:2:2", 50.8, 50.8, 25.4]] : [["v:2:0", 50.8, 0, 76.2]]),
      ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2],
    ]);
  });
});

describe("printed overflow boundaries and placement", () => {
  it("cuts the painted span at a blocker and retains its border and fill", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.cells = [textCell(1, 1, "center", "abcdefghijklmnopqrstuvwxyzabcd"),
      {...textCell(1, 2, "left", ""), format: {bgColor: "#ffff00"}}];
    sheet.borderEdges = {"v:2:1": {start: {order: 1, style: {color: "#ff0000", width: 2, lineStyle: "solid"}}},
      "v:1:1": {start: {order: 2, style: {color: "#0000ff", width: 1, lineStyle: "solid"}}}};
    const page = printOverflow(model).pages[0];
    expect(verticalSegments(page)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 25.4],
      ["v:1:2", 25.4, 50.8, 25.4], ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2]]);
    expect(page.cells).toHaveLength(2);
    expect(page.cells[1]).toMatchObject({backgroundColor: "#ffff00"});
    expect(page.borders).toEqual([
      {key: "v:2:1", axis: "vertical", color: "#ff0000", lineStyle: "solid", thicknessPx: 2, leftMm: 50.8, topMm: 25.4, widthMm: 0, heightMm: 25.4},
      {key: "v:1:1", axis: "vertical", color: "#0000ff", lineStyle: "solid", thicknessPx: 1, leftMm: 25.4, topMm: 25.4, widthMm: 0, heightMm: 25.4},
    ]);
  });

  it.each(["abcd", "abcdefg"])("centred %s with a wide clip preserves strict span edges", text => {
    const model = overflowFixture(); model.sheets[0].cells = [textCell(1, 1, "center", text)];
    const page = printOverflow(model).pages[0];
    expect(page.cells).toHaveLength(1);
    expect(page.texts).toHaveLength(1);
    expect(page.texts[0]).toMatchObject({clipLeftMm: 0, clipWidthMm: 101.6, paintTextAlign: "center"});
    expect(verticalSegments(page)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 76.2],
      ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2]]);
  });

  it("right-aligned blocked-left text keeps its end and every boundary even with gridlines off", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.cells = [textCell(1, 1, "right"), textCell(1, 0, "left", "")];
    const on = printOverflow(model).pages[0];
    expect(on.cells).toHaveLength(2);
    expect(on.texts).toHaveLength(1);
    expect(on.texts[0]).toMatchObject({paintTextAlign: "right", textBoxLeftMm: 25.4, textBoxWidthMm: 25.4, textPaddingMm: 1.0583333333333333, clipLeftMm: 25.4, clipWidthMm: 25.4});
    expect(verticalSegments(on)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 76.2],
      ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2]]);
    sheet.settings = {...sheet.settings, printGridlines: false};
    const off = printOverflow(model).pages[0];
    expect(off.gridlines).toEqual({vertical: [], horizontal: []});
    expect(off.cells).toEqual(on.cells);
    expect(off.texts).toEqual(on.texts);
  });

  it.each(["wrap", "clip", "merged"])("leaves %s text gridlines unchanged", mode => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.cells = [textCell(1, 1, "center")];
    if (mode === "merged") sheet.merges = {"1,1": {start: {row: 1, col: 1}, end: {row: 1, col: 2}}};
    else sheet.cells[0].format = {fontSize: 16, wrapStyle: mode as "wrap" | "clip"};
    const page = printOverflow(model).pages[0];
    expect(page.cells).toHaveLength(1);
    expect(verticalSegments(page)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 76.2],
      ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2]]);
  });

  it("measures the exact printed font and bold changes the extent", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.cells = [{...textCell(0, 1, "center", "abcdefg"), format: {fontSize: 16, fontFamily: "Georgia", italic: true}},
      {...textCell(1, 1, "center", "abcdefg"), format: {fontSize: 16, fontFamily: "Georgia", italic: true, bold: true}}];
    const measured: unknown[] = [];
    const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => {
      measured.push({text, font}); return measurePrintText(text, font);
    }});
    expect(measured).toEqual([
      {text: "abcdefg", font: {family: "Georgia", sizePt: 12, weight: "normal", style: "italic"}},
      {text: "abcdefg", font: {family: "Georgia", sizePt: 12, weight: "bold", style: "italic"}},
    ]);
    expect(preview.pages).toHaveLength(1);
    expect(verticalSegments(preview.pages[0])).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 25.4],
      ["v:1:2", 25.4, 50.8, 25.4], ["v:2:0", 50.8, 0, 25.4], ["v:2:2", 50.8, 50.8, 25.4],
      ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2]]);
  });

  it("converts scaled-font pixels to mm exactly once at 50 percent", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings = {...sheet.settings, scaling: {kind: "percentage", percentage: 50}};
    sheet.cells = [textCell(1, 1, "center")];
    const page = printOverflow(model).pages[0];
    expect(page.cells).toHaveLength(1);
    expect(page.texts).toHaveLength(1);
    expect(page.texts[0]).toMatchObject({fontSizePt: 6, textPaddingMm: 0.5291666666666667, textBoxLeftMm: 12.7, textBoxWidthMm: 12.7});
    expect(verticalSegments(page)).toEqual([["v:0:0", 0, 0, 38.1], ["v:1:0", 12.7, 0, 12.7],
      ["v:1:2", 12.7, 25.4, 12.7], ["v:2:0", 25.4, 0, 12.7], ["v:2:2", 25.4, 25.4, 12.7],
      ["v:3:0", 38.1, 0, 38.1], ["v:4:0", 50.8, 0, 38.1]]);
  });

  it("continues centred text on the next page with sheet-space suppression", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings = {...sheet.settings, manualColumnBreaks: [2]};
    sheet.cells = [textCell(1, 1, "center", "abcdefghijklmnopqrstuvwxyzabcd")];
    const preview = printOverflow(model);
    expect(preview.pages).toHaveLength(2);
    expect(verticalSegments(preview.pages[0])).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 25.4],
      ["v:1:2", 25.4, 50.8, 25.4], ["v:2:0", 50.8, 0, 76.2]]);
    expect(verticalSegments(preview.pages[1])).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 25.4], ["v:1:2", 25.4, 50.8, 25.4], ["v:2:0", 50.8, 0, 76.2]]);
    expect(preview.pages.map(page => page.texts.map(text => [text.col, Number(text.textBoxLeftMm.toFixed(6)), text.clipLeftMm, Number(text.clipWidthMm.toFixed(6))]))).toEqual([[[1, 25.4, 0, 50.8]], [[1, -25.4, 0, 50.8]]]);
    expect(preview.pages[0].cells).toHaveLength(1); expect(preview.pages[1].cells).toHaveLength(0);
    expect(preview.pages[0].cells[0]).not.toHaveProperty("paintTextAlign");
    expect(preview.pages[0].cells[0]).not.toHaveProperty("textClipLeftMm");
    expect(preview.pages[0].cells[0]).not.toHaveProperty("textClipWidthMm");
    expect(preview.pages[0].cells[0]).not.toHaveProperty("textBoxLeftMm");
    expect(preview.pages[0].cells[0]).not.toHaveProperty("textBoxWidthMm");
    expect(preview.pages[0].cells[0]).not.toHaveProperty("mergedText");
    expect(preview.pages[0].texts).toHaveLength(1);
    expect(preview.pages[0].texts[0]).toMatchObject({clipLeftMm: 0, clipWidthMm: 50.8});
  });

  it("repeated column A is cut at the disjoint seam while its sheet boundary stays hidden", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings = {...sheet.settings, manualColumnBreaks: [2], repeatColumns: {start: 0, end: 0}};
    sheet.cells = [textCell(1, 0, "left")];
    const preview = printOverflow(model); expect(preview.pages).toHaveLength(2);
    expect(preview.pages.map(page => page.columns.map(column => column.index))).toEqual([[0, 1], [0, 2, 3]]);
    expect(preview.pages[1].texts.map(text => [text.col, text.clipLeftMm, text.clipWidthMm])).toEqual([[0, 0, 25.4]]);
    expect(verticalSegments(preview.pages[1])).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 25.4],
      ["v:1:2", 25.4, 50.8, 25.4], ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2]]);
  });

  it("repeats title-row suppression on every row page and coalesces adjacent rows", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings = {...sheet.settings, manualRowBreaks: [2], repeatRows: {start: 0, end: 0}};
    sheet.cells = [textCell(0, 0, "left")];
    const preview = printOverflow(model); expect(preview.pages).toHaveLength(2);
    expect(preview.pages.map(page => page.rows.map(row => row.index))).toEqual([[0, 1], [0, 2]]);
    for (const page of preview.pages) expect(verticalSegments(page)).toEqual([["v:0:0", 0, 0, 50.8],
      ["v:1:1", 25.4, 25.4, 25.4], ["v:2:0", 50.8, 0, 50.8], ["v:3:0", 76.2, 0, 50.8], ["v:4:0", 101.6, 0, 50.8]]);
  });

  it("unions explicit line spans and preserves horizontal and frame geometry", () => {
    const model = overflowFixture(); model.sheets[0].cells = [textCell(1, 1, "center", "abcd\nabcdefghijkl")];
    const page = printOverflow(model).pages[0];
    expect(page.gridlines.vertical).toHaveLength(7);
    expect(page.gridlines.horizontal.map(line => [line.key, line.leftMm, Number(line.topMm.toFixed(6)), line.widthMm])).toEqual([
      ["h:0", 0, 0, 101.6], ["h:1", 0, 25.4, 101.6], ["h:2", 0, 50.8, 101.6], ["h:3", 0, 76.2, 101.6],
    ]);
    model.sheets[0].cells = [];
    const empty = printOverflow(model).pages[0];
    expect(empty.gridlines.horizontal).toEqual(page.gridlines.horizontal);
    expect(verticalSegments(empty)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 76.2],
      ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2]]);
    expect([page.gridlines.vertical[0], page.gridlines.vertical.at(-1)]).toEqual([empty.gridlines.vertical[0], empty.gridlines.vertical.at(-1)]);
  });

  it("includes an earlier wide explicit line in the painted span union", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [textCell(1, 1, "center", "abcdefghijkl\nabcd")];
    const preview = printOverflow(model);
    expect(preview.pages).toHaveLength(1);
    expect(preview.pages[0].cells).toHaveLength(1);
    expect(preview.pages[0].texts).toHaveLength(1);
    expect(preview.pages[0].texts[0].paintTextAlign).toBe("center");
    expect(verticalSegments(preview.pages[0])).toEqual([
      ["v:0:0", 0, 0, 76.2],
      ["v:1:0", 25.4, 0, 25.4], ["v:1:2", 25.4, 50.8, 25.4],
      ["v:2:0", 50.8, 0, 25.4], ["v:2:2", 50.8, 50.8, 25.4],
      ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2],
    ]);
  });

  it("keeps all blocked-left multiline text right-aligned without hiding boundaries", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [textCell(1, 1, "right", "abcdefghijkl\nabcd"), textCell(1, 0, "left", "block")];
    const preview = printOverflow(model);
    expect(preview.pages).toHaveLength(1);
    expect(preview.pages[0].cells).toHaveLength(2);
    expect(preview.pages[0].texts).toHaveLength(2);
    expect(preview.pages[0].texts[1]).toMatchObject({
      text: "abcdefghijkl\nabcd", paintTextAlign: "right", textBoxLeftMm: 25.4, textBoxWidthMm: 25.4, clipLeftMm: 25.4, clipWidthMm: 25.4,
    });
    expect(verticalSegments(preview.pages[0])).toEqual([
      ["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 76.2],
      ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2],
    ]);
  });
});

it("strict painted span edges preserve both boundary segments", () => {
  const hidden = getHiddenGridBoundaries([0, 10, 20, 30, 40], new Map([
    [0, [{left: 10, right: 30}]], [1, [{left: 10, right: 20}]],
  ]));
  expect([...hidden].map(([row, indices]) => [row, [...indices]])).toEqual([[0, [2]]]);
});

describe("sheet-space print windows", () => {
  function fixture(start = 0, end = 7) {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.columnWidths = Object.fromEntries(Array.from({length: 8}, (_, col) => [col, 96]));
    sheet.regions = [{topLeft: {row: 0, col: start}, bottomRight: {row: 2, col: end}}];
    return model;
  }
  const geometry = (page: ReturnType<typeof printOverflow>["pages"][number]) => page.texts.map(text =>
    [text.row, text.col, text.paintTextAlign, ...[text.textBoxLeftMm, text.textBoxWidthMm, text.clipLeftMm, text.clipWidthMm].map(n => Number(n.toFixed(6)))]);

  it("probe 5 continues C1 across the break and paints E2 left into D2", () => {
    const model = fixture(0, 5), sheet = model.sheets[0];
    sheet.settings = {...sheet.settings, manualColumnBreaks: [3]};
    sheet.cells = [textCell(0, 2, "left", "abcdefghijklmnopqrstuvwxyzabcd"), textCell(1, 4, "right")];
    const preview = printOverflow(model);
    expect(preview.pages).toHaveLength(2);
    expect(preview.pages.map(geometry)).toEqual([
      [[0, 2, "left", 50.8, 25.4, 50.8, 25.4]],
      [[0, 2, "left", -25.4, 25.4, 0, 76.2], [1, 4, "right", 25.4, 25.4, 0, 50.8]],
    ]);
    expect(preview.pages[1].cells).toHaveLength(1);
    expect(verticalSegments(preview.pages[1])).toEqual([
      ["v:0:0", 0, 0, 76.2], ["v:1:2", 25.4, 50.8, 25.4],
      ["v:2:1", 50.8, 25.4, 50.8], ["v:3:0", 76.2, 0, 76.2],
    ]);
  });

  it("probe 6 clips outside C1 and E2 overflow to area D:H without context fills or borders", () => {
    const model = fixture(3), sheet = model.sheets[0];
    sheet.contextCells = [{...textCell(0, 2, "left", "abcdefghijklmnopqrstuvwxyzabcdefghij"), format: {fontSize: 16, bgColor: "#ff0000"}}];
    sheet.borderEdges = {"v:2:0": {start: {order: 1, style: {color: "#ff0000", width: 1, lineStyle: "solid"}}},
      "h:0:2": {start: {order: 2, style: {color: "#ff0000", width: 1, lineStyle: "solid"}}}};
    sheet.cells = [textCell(1, 4, "right", "abcdefghijklmnopqrstuvwx")];
    const preview = printOverflow(model);
    expect(preview.pages).toHaveLength(1);
    const page = preview.pages[0];
    expect(geometry(page)).toEqual([[0, 2, "left", -25.4, 25.4, 0, 127], [1, 4, "right", 25.4, 25.4, 0, 50.8]]);
    expect(page.cells.map(cell => [cell.row, cell.col, cell.backgroundColor])).toEqual([[1, 4, "transparent"]]);
    expect(page.borders).toEqual([]);
    expect(page.sheetObjects).toEqual([]);
    expect(verticalSegments(page)).toEqual([
      ["v:0:0", 0, 0, 76.2], ["v:1:2", 25.4, 50.8, 25.4],
      ["v:2:1", 50.8, 25.4, 50.8], ["v:3:1", 76.2, 25.4, 50.8],
      ["v:4:0", 101.6, 0, 76.2], ["v:5:0", 127, 0, 76.2],
    ]);
  });

  it("transfers hyperlink and strikethrough decoration from an outside owner to the text layer", () => {
    const model = fixture(3), sheet = model.sheets[0];
    sheet.contextCells = [{...textCell(0, 2, "left", "abcdefghijklmnopqrstuvwx"), hyperlink: true,
      format: {fontSize: 16, strikethrough: true}}];
    const page = printOverflow(model).pages[0];
    expect(page.cells).toEqual([]);
    expect(page.texts).toHaveLength(1);
    expect(page.texts[0]).toMatchObject({row: 0, col: 2, text: "abcdefghijklmnopqrstuvwx", textDecoration: "underline line-through", textColor: "#0563c1"});
  });

  it("Excel hidden-column content permits print overflow and hides only painted boundaries", () => {
    const model = fixture(0, 4), sheet = model.sheets[0];
    sheet.hiddenColumns = {1: true};
    sheet.cells = [textCell(0, 0, "left", "abcdefghijklmnopqrstuvwx"), textCell(0, 1, "left", "x")];
    const page = printOverflow(model).pages[0];
    expect(page.texts).toHaveLength(1);
    expect(geometry(page)).toEqual([[0, 0, "left", 0, 25.4, 0, 101.6]]);
    expect(verticalSegments(page)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:1", 25.4, 25.4, 50.8],
      ["v:2:1", 50.8, 25.4, 50.8], ["v:3:1", 76.2, 25.4, 50.8], ["v:4:0", 101.6, 0, 76.2]]);
  });

  it("right context D1 paints left into area A:C", () => {
    const model = fixture(0, 2), sheet = model.sheets[0];
    sheet.contextCells = [textCell(0, 3, "right", "abcdefghijklmnopqrstuvwxyzabcdefghij")];
    const page = printOverflow(model).pages[0];
    expect(geometry(page)).toEqual([[0, 3, "right", 76.2, 25.4, 0, 76.2]]);
    expect(page.cells).toEqual([]);
    expect(verticalSegments(page)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:1", 25.4, 25.4, 50.8],
      ["v:2:1", 50.8, 25.4, 50.8], ["v:3:0", 76.2, 0, 76.2]]);
  });

  it("the nearest left content C1 blocks B1 from area D:H", () => {
    const model = fixture(3), sheet = model.sheets[0];
    sheet.contextCells = [textCell(0, 1, "left", "abcdefghijklmnopqrstuvwxyzabcdefghij"), textCell(0, 2, "left", "x")];
    const page = printOverflow(model).pages[0];
    expect(page.texts).toEqual([]);
    expect(page.cells).toEqual([]);
    expect(page.gridlines.vertical).toHaveLength(6);
  });

  it.each(["abcdefghijklmnopqrstuvwx", "abcdefghijklmnopqrstuvwx\nabcd"])("blocked outside B1 never paints into C:H: %s", text => {
    const model = fixture(2), sheet = model.sheets[0];
    sheet.contextCells = [textCell(0, 0, "left", "x"), textCell(0, 1, "right", text)];
    const page = printOverflow(model).pages[0];
    expect(page.texts).toEqual([]);
    expect(page.cells).toEqual([]);
    expect(verticalSegments(page)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 76.2],
      ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2],
      ["v:4:0", 101.6, 0, 76.2], ["v:5:0", 127, 0, 76.2], ["v:6:0", 152.4, 0, 76.2]]);
  });

  it("only owners within 256 physical margin columns paint, with hidden columns taking zero width", () => {
    const model = fixture(257, 257), sheet = model.sheets[0];
    sheet.columnLimit = 520;
    sheet.columnWidths = Object.fromEntries(Array.from({length: 520}, (_, col) => [col, 96]));
    sheet.hiddenColumns = {3: true};
    sheet.contextCells = [textCell(0, 2, "left", "x".repeat(3000)), textCell(1, 0, "left", "x".repeat(3000)),
      textCell(2, 1, "left", "x".repeat(3000))];
    const page = printOverflow(model).pages[0];
    expect(geometry(page)).toEqual([[0, 2, "left", -6451.6, 25.4, 0, 25.4], [2, 1, "left", -6477, 25.4, 0, 25.4]]);
    expect(page.cells).toEqual([]);
    expect(verticalSegments(page)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 76.2]]);
  });

  it("adjacent repeat A and B:D share one window, including hidden intervening columns", () => {
    const model = fixture(1, 3), sheet = model.sheets[0];
    sheet.settings = {...sheet.settings, repeatColumns: {start: 0, end: 0}};
    sheet.cells = [textCell(0, 0, "left")];
    const page = printOverflow(model).pages[0];
    expect(geometry(page)).toEqual([[0, 0, "left", 0, 25.4, 0, 101.6]]);
    expect(verticalSegments(page)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:1", 25.4, 25.4, 50.8],
      ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2]]);
    sheet.regions[0].topLeft.col = 2;
    sheet.hiddenColumns = {1: true};
    expect(geometry(printOverflow(model).pages[0])).toEqual([[0, 0, "left", 0, 25.4, 0, 76.2]]);
  });

  it("probe 7 cuts A text at a disjoint seam but hides its sheet boundary only for overflowing rows", () => {
    const model = fixture(4, 6), sheet = model.sheets[0];
    sheet.settings = {...sheet.settings, repeatColumns: {start: 0, end: 0}};
    sheet.cells = [textCell(0, 0, "left"), textCell(1, 0, "left", "x")];
    const on = printOverflow(model).pages[0];
    expect(geometry(on)).toEqual([[0, 0, "left", 0, 25.4, 0, 25.4], [1, 0, "left", 0, 25.4, 0, 25.4]]);
    expect(verticalSegments(on)).toEqual([["v:0:0", 0, 0, 76.2], ["v:1:1", 25.4, 25.4, 50.8],
      ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2]]);
    sheet.settings = {...sheet.settings, printGridlines: false};
    const off = printOverflow(model).pages[0];
    expect(off.gridlines).toEqual({vertical: [], horizontal: []});
    expect(off.texts).toEqual(on.texts);
  });

  it("projects each disjoint window from its own sheet origin", () => {
    const model = fixture(4, 6), sheet = model.sheets[0];
    sheet.settings = {...sheet.settings, repeatColumns: {start: 0, end: 0}};
    sheet.cells = [textCell(0, 0, "left"), textCell(1, 5, "left", "x")];
    const page = printOverflow(model).pages[0];
    expect(geometry(page)).toEqual([[0, 0, "left", 0, 25.4, 0, 25.4], [1, 5, "left", 50.8, 25.4, 50.8, 50.8]]);
    expect(page.columns.map(column => column.index)).toEqual([0, 4, 5, 6]);
  });
});

// Excel print probes 1–4 and 7: 96px columns give literal 25.4mm sheet geometry.
function centerAcrossFixture(start = 0, end = 7) {
  const model = overflowFixture(), sheet = model.sheets[0];
  sheet.columnLimit = 10;
  sheet.columnWidths = Object.fromEntries(Array.from({length: 10}, (_, col) => [col, 96]));
  sheet.regions = [{topLeft: {row: 0, col: start}, bottomRight: {row: 2, col: end}}];
  const run = Array.from({length: 8}, (_, col) => ({...textCell(0, col, "center", col === 0 ? "TITLE" : ""),
    hasContent: col === 0, centerAcrossSelection: true as const}));
  sheet.cells = run.filter(cell => cell.col >= start && cell.col <= end);
  sheet.contextCells = run.filter(cell => cell.col < start || cell.col > end);
  return model;
}
function textBoxes(page: ReturnType<typeof printOverflow>["pages"][number]) {
  return page.texts.map(text => [text.col, ...[text.textBoxLeftMm, text.textBoxWidthMm, text.clipLeftMm, text.clipWidthMm].map(n => Number(n.toFixed(6)))]);
}
function rowVerticals(page: ReturnType<typeof printOverflow>["pages"][number], row = 0) {
  const y = page.rows.find(item => item.index === row)!.topMm;
  return page.gridlines.vertical.filter(line => line.topMm <= y && line.topMm + line.heightMm > y)
    .map(line => Number(line.leftMm.toFixed(6)));
}
describe("printed centre-across sheet runs", () => {
  it("probe full centres on A:H through page A:G and hides every inner run boundary even when text fits", () => {
    const model = centerAcrossFixture();
    model.sheets[0].settings = {...model.sheets[0].settings, manualColumnBreaks: [7]};
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(2);
    expect(pages[0].columns.map(col => col.index)).toEqual([0, 1, 2, 3, 4, 5, 6]);
    expect(textBoxes(pages[0])).toEqual([[0, 0, 203.2, 0, 177.8]]);
    expect(rowVerticals(pages[0])).toEqual([0, 177.8]);
    expect(pages[1].texts).toEqual([]);
  });
  it("probe break paints only on D:F without the owner and hides G|H while drawing the page frame", () => {
    const model = centerAcrossFixture();
    model.sheets[0].settings = {...model.sheets[0].settings, manualColumnBreaks: [3, 6]};
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(3);
    expect(pages[0].texts).toEqual([]);
    expect(rowVerticals(pages[0])).toEqual([0, 76.2]);
    expect(textBoxes(pages[1])).toEqual([[0, -76.2, 203.2, 0, 76.2]]);
    expect(pages[1].cells.map(cell => cell.col)).toEqual([3, 4, 5]);
    expect(rowVerticals(pages[1])).toEqual([0, 76.2]);
    expect(pages[2].texts).toEqual([]);
    expect(rowVerticals(pages[2])).toEqual([0, 50.8]);
  });
  it("probe areaAD clips at D without shortening the A:H run", () => {
    const pages = printOverflow(centerAcrossFixture(0, 3)).pages;
    expect(pages).toHaveLength(1);
    expect(textBoxes(pages[0])).toEqual([[0, 0, 203.2, 0, 101.6]]);
    expect(rowVerticals(pages[0])).toEqual([0, 101.6]);
  });
  it("probe areaCH paints the outside owner at the sheet midpoint", () => {
    const pages = printOverflow(centerAcrossFixture(2, 7)).pages;
    expect(pages).toHaveLength(1);
    expect(textBoxes(pages[0])).toEqual([[0, -50.8, 203.2, 0, 152.4]]);
    expect(pages[0].cells.map(cell => cell.col)).toEqual([2, 3, 4, 5, 6, 7]);
    expect(rowVerticals(pages[0])).toEqual([0, 152.4]);
  });
  it("probe repeat shows the right title half from D, hides A seams inside A:F, and draws F|G", () => {
    const model = centerAcrossFixture(), sheet = model.sheets[0];
    sheet.cells = sheet.cells.slice(0, 6).map(cell => ({...cell, row: 1}));
    sheet.settings = {...sheet.settings, repeatColumns: {start: 0, end: 0}, manualColumnBreaks: [3, 5, 7]};
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(4);
    expect(pages[1].columns.map(col => col.index)).toEqual([0, 3, 4]);
    expect(textBoxes(pages[1])).toEqual([[0, -50.8, 152.4, 25.4, 50.8]]);
    expect(rowVerticals(pages[1], 1)).toEqual([0, 76.2]);
    expect(pages[2].columns.map(col => col.index)).toEqual([0, 5, 6]);
    expect(pages[2].texts).toEqual([]);
    expect(rowVerticals(pages[2], 1)).toEqual([0, 50.8, 76.2]);
  });
});

describe("printed centre-across edge rules", () => {
  it("overflows wide text on both sides beyond the run and suppresses the painted neighbours", () => {
    const model = centerAcrossFixture(), sheet = model.sheets[0];
    sheet.cells = [1, 2].map(col => ({...textCell(0, col, "center", col === 1 ? "x".repeat(40) : ""), hasContent: col === 1, centerAcrossSelection: true}));
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(1);
    expect(textBoxes(pages[0])).toEqual([[1, 25.4, 50.8, 0, 203.2]]);
    expect(rowVerticals(pages[0])).toEqual([0, 127, 152.4, 177.8, 203.2]);
  });
  it.each(["Title", ""])("owned B:E followers block G overflow for owner display '%s'", text => {
    const model = centerAcrossFixture(), sheet = model.sheets[0];
    sheet.cells = [...sheet.cells.slice(0, 5).map(cell => ({...cell, text: cell.col === 0 ? text : ""})), textCell(0, 6, "right", "x".repeat(40))];
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(1);
    expect(textBoxes(pages[0])).toEqual(text ? [[0, 0, 127, 0, 152.4], [6, 152.4, 25.4, 127, 50.8]] : [[6, 152.4, 25.4, 127, 50.8]]);
    expect(rowVerticals(pages[0])).toEqual(text ? [0, 127, 177.8, 203.2] : [0, 25.4, 50.8, 76.2, 101.6, 127, 177.8, 203.2]);
  });
  it("wraps within the run width and hides the whole span even with vertically clipped explicit lines", () => {
    const model = centerAcrossFixture(), sheet = model.sheets[0];
    sheet.cells[0] = {...sheet.cells[0], text: "\n\n" + "x".repeat(100), format: {fontSize: 16, wrapStyle: "wrap"}};
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(1);
    expect(textBoxes(pages[0])).toEqual([[0, 0, 203.2, 0, 203.2]]);
    expect(pages[0].texts[0]).toMatchObject({wrapStyle: "wrap", paintTextAlign: "center"});
    expect(rowVerticals(pages[0])).toEqual([0, 203.2]);
  });
  it.each(["clip", "data bar", "icon set"])("keeps a %s owner plain-centred in its cell", kind => {
    const model = centerAcrossFixture(), sheet = model.sheets[0];
    sheet.cells[0].format = {fontSize: 16, ...(kind === "clip" ? {wrapStyle: "clip" as const} : kind === "data bar"
      ? {dataBar: {ratio: 0.5, axisRatio: 0, direction: "positive" as const, color: "#00ff00", axisColor: "#000000", showValue: true}}
      : {iconSet: {iconSet: "3Arrows" as const, iconIndex: 1, showValue: true}})};
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(1);
    expect(pages[0].texts).toHaveLength(1);
    expect([pages[0].texts[0].textBoxLeftMm, pages[0].texts[0].textBoxWidthMm].map(n => Number(n.toFixed(6))))
      .toEqual(kind === "icon set" ? [5.291667, 20.108333] : [0, 25.4]);
    expect(pages[0].texts[0].paintTextAlign).toBe("center");
    expect(rowVerticals(pages[0])).toEqual([0, 25.4, 50.8, 76.2, 101.6, 127, 152.4, 177.8, 203.2]);
  });
  it("keeps a merged owner plain-centred in its merged cell", () => {
    const model = centerAcrossFixture(), sheet = model.sheets[0];
    sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 1}}};
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(1);
    expect(pages[0].texts).toEqual([]);
    expect(pages[0].cells).toHaveLength(7);
    expect(pages[0].cells.find(cell => cell.isMerged)).toMatchObject({widthMm: 50.8, textAlign: "center", mergedText: {textBoxLeftMm: 0, textBoxWidthMm: 50.8}});
  });
  it("skips hidden C content and centres A:E over printed A,B,D,E", () => {
    const model = centerAcrossFixture(0, 4), sheet = model.sheets[0];
    sheet.contextCells = [];
    sheet.hiddenColumns = {2: true};
    sheet.cells[2] = {...sheet.cells[2], text: "x", hasContent: true};
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(1);
    expect(pages[0].columns.map(col => col.index)).toEqual([0, 1, 3, 4]);
    expect(textBoxes(pages[0])).toEqual([[0, 0, 101.6, 0, 101.6]]);
    expect(rowVerticals(pages[0])).toEqual([0, 101.6]);
  });
  it("leaves physical column 257 unowned after a 256-column run", () => {
    const model = centerAcrossFixture(255, 257), sheet = model.sheets[0];
    sheet.columnLimit = 260;
    sheet.columnWidths = Object.fromEntries(Array.from({length: 260}, (_, col) => [col, 96]));
    const run = Array.from({length: 257}, (_, col) => ({...textCell(0, col, "center", ""), hasContent: col === 0, centerAcrossSelection: true as const}));
    sheet.contextCells = run.slice(0, 255);
    sheet.cells = [...run.slice(255), textCell(0, 257, "right", "x".repeat(40))];
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(1);
    expect(textBoxes(pages[0])).toEqual([[257, 50.8, 25.4, 25.4, 50.8]]);
    expect(rowVerticals(pages[0])).toEqual([0, 25.4, 76.2]);
  });
  it("takes alignment only from the effective read-model fact", () => {
    const model = centerAcrossFixture(), sheet = model.sheets[0];
    sheet.cells = sheet.cells.map(cell => ({...cell, centerAcrossSelection: undefined, format: {fontSize: 16, align: "centerAcrossSelection"}}));
    const pages = printOverflow(model).pages;
    expect(pages).toHaveLength(1);
    expect(textBoxes(pages[0])).toEqual([[0, 0, 25.4, 0, 203.2]]);
    expect(rowVerticals(pages[0])).toEqual([0, 25.4, 50.8, 76.2, 101.6, 127, 152.4, 177.8, 203.2]);
  });
});

describe("axis fill run page windows", () => {
  function fixture() {
    const model = createReadModel({...baseSettings, printHeadings: false,
      margins: {kind: "custom", leftMm: 5, rightMm: 5, topMm: 10, bottomMm: 10}, manualColumnBreaks: [3]});
    const sheet = model.sheets[0];
    sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 5}}];
    sheet.columnWidths = {0: 96, 1: 96, 2: 96, 3: 96, 4: 96, 5: 96};
    sheet.cells = [];
    sheet.fillRuns = [{row: 0, startCol: 0, endCol: 5, backgroundColor: "#ffff00"}];
    return model;
  }
  const preview = (model: SpreadsheetPrintReadModel) => createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
  const mm = (value: number) => Number(value.toFixed(6));
  it("clips a spanning run at page one right edge and shifts page two to content left", () => {
    const pages = preview(fixture()).pages;
    expect(pages).toHaveLength(2);
    expect(pages.map(page => page.fills.length)).toEqual([1, 1]);
    expect(pages.map(page => page.fills.map(fill => [mm(fill.leftMm), mm(fill.topMm), mm(fill.widthMm), mm(fill.heightMm), fill.backgroundColor])))
      .toEqual([[[5, 10, 76.2, 6.35, "#ffff00"]], [[5, 10, 76.2, 6.35, "#ffff00"]]]);
    expect(mm(pages[0].fills[0].leftMm + pages[0].fills[0].widthMm)).toBe(81.2);
    expect(mm(pages[0].columns[2].leftMm + pages[0].columns[2].widthMm)).toBe(81.2);
    expect(pages[1].contentLeftMm).toBe(5);
  });
  it("places unequal nonfirst row fills across a vertical break and repeated title at fifty percent", () => {
    const model = fixture(), sheet = model.sheets[0];
    delete sheet.settings.manualColumnBreaks;
    sheet.settings.scaling = {kind: "percentage", percentage: 50};
    sheet.settings.manualRowBreaks = [4];
    sheet.settings.repeatRows = {start: 1, end: 1};
    sheet.regions = [{topLeft: {row: 2, col: 0}, bottomRight: {row: 5, col: 1}}];
    sheet.rowHeights = {1: 48, 2: 24, 3: 72, 4: 96, 5: 36};
    sheet.fillRuns = [1, 3, 4, 5].map(row => ({row, startCol: 0, endCol: 1, backgroundColor: "#ffff00"}));
    const pages = preview(model).pages;
    expect(pages).toHaveLength(2);
    expect(pages.map(page => page.rows.map(row => row.index))).toEqual([[1, 2, 3], [1, 4, 5]]);
    // 96 px = 25.4 mm; half scale makes the title 6.35 mm high.
    expect(pages.map(page => page.fills.map(fill => [mm(fill.leftMm), mm(fill.topMm), mm(fill.widthMm), mm(fill.heightMm)])))
      .toEqual([[[5, 10, 25.4, 6.35], [5, 19.525, 25.4, 9.525]],
        [[5, 10, 25.4, 6.35], [5, 16.35, 25.4, 12.7], [5, 29.05, 25.4, 4.7625]]]);
  });
  it("projects disjoint title A and body D to F into exactly two windows", () => {
    const model = fixture(), sheet = model.sheets[0];
    sheet.settings.repeatColumns = {start: 0, end: 0}; delete sheet.settings.manualColumnBreaks;
    sheet.regions = [{topLeft: {row: 0, col: 3}, bottomRight: {row: 0, col: 5}}];
    const pages = preview(model).pages;
    expect(pages).toHaveLength(1); expect(pages[0].columns.map(col => col.index)).toEqual([0, 3, 4, 5]);
    expect(pages[0].fills.map(fill => [mm(fill.leftMm), mm(fill.widthMm)] )).toEqual([[5, 25.4], [30.4, 76.2]]);
  });
  it("coalesces hidden and zero-width columns inside a run into one visible-width rectangle", () => {
    const model = fixture(), sheet = model.sheets[0]; delete sheet.settings.manualColumnBreaks;
    sheet.hiddenColumns = {1: true}; sheet.columnWidths[2] = 0;
    const pages = preview(model).pages;
    expect(pages).toHaveLength(1); expect(pages[0].columns.map(col => col.index)).toEqual([0, 2, 3, 4, 5]);
    expect(pages[0].fills.map(fill => [mm(fill.leftMm), mm(fill.widthMm)])).toEqual([[5, 101.6]]);
  });
  it("gives synthetic empty table cells the inherited yellow fill over table color", () => {
    const model = fixture(), sheet = model.sheets[0]; delete sheet.settings.manualColumnBreaks;
    sheet.fillRuns = [{row: 0, startCol: 2, endCol: 2, backgroundColor: "#ffff00"}];
    sheet.tables = [{id: "table-1", name: "Sales", sheetId: "sheet-1", range: {start: {row: 0, col: 2}, end: {row: 1, col: 2}},
      hasHeaders: true, columns: [{id: "column-1", name: "Price", index: 0}],
      style: {showHeaderRow: true, showFilterButtons: true, bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false}}];
    const pages = preview(model).pages;
    expect(pages).toHaveLength(1); expect(pages[0].cells).toHaveLength(1);
    expect(pages[0].cells[0]).toMatchObject({row: 0, col: 2, backgroundColor: "#ffff00", structuredStyleKind: "table"});
  });
  it("paints an unfilled B2 to D2 merge white above the yellow C axis run", () => {
    const model = fixture(), sheet = model.sheets[0]; delete sheet.settings.manualColumnBreaks;
    sheet.regions = [{topLeft: {row: 1, col: 1}, bottomRight: {row: 1, col: 3}}];
    sheet.merges = {"1,1": {start: {row: 1, col: 1}, end: {row: 1, col: 3}}};
    sheet.fillRuns = [{row: 1, startCol: 2, endCol: 2, backgroundColor: "#ffff00"}];
    sheet.cells = [{row: 1, col: 1, text: "", hasContent: false, textAlign: "left"}];
    const pages = preview(model).pages;
    expect(pages).toHaveLength(1); expect(pages[0].fills).toHaveLength(1); expect(pages[0].cells).toHaveLength(1);
    expect(pages[0].cells[0]).toMatchObject({row: 1, col: 1, isMerged: true, backgroundColor: "#ffffff"});
  });
  it("emits no fill rectangle for a hidden or filtered row", () => {
    for (const hidden of ["hiddenRows", "filteredRows"] as const) {
      const model = fixture(), sheet = model.sheets[0];
      sheet.regions[0].bottomRight.row = 1; sheet[hidden] = {0: true};
      const pages = preview(model).pages;
      expect(pages).toHaveLength(2); expect(pages.map(page => page.fills)).toEqual([[], []]);
      sheet.regions[0].bottomRight.row = 0;
      const hiddenOnly = preview(model).pages;
      expect(hiddenOnly).toHaveLength(2); expect(hiddenOnly.map(page => page.fills)).toEqual([[], []]);
    }
  });
});


describe("rich print text", () => {
  it.each([
    {percentage: 100, expected: [[8.25, 8.25], [8.25, 5.5], [8.25, 5.5]]},
    {percentage: 50, expected: [[4.125, 4.125], [4.125, 2.75], [4.125, 2.75]]},
  ])("publishes nominal and glyph run sizes scaled once at $percentage percent", ({percentage, expected}) => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings.scaling = {kind: "percentage", percentage};
    sheet.cells = [{...textCell(0, 0, "left", "x23"), format: {fontSize: 11}, runs: [
      {text: "x"}, {text: "2", font: {vertAlign: "superscript"}}, {text: "3", font: {vertAlign: "subscript"}},
    ]}];
    let preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
    let page = preview.pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.cells[0].segments).toHaveLength(3); expect(page.texts[0].segments).toHaveLength(3);
    expect(page.cells[0].segments!.map(segment => [segment.nominalSizePt, segment.font.sizePt])).toEqual(expected);
    expect(page.texts[0].segments!.map(segment => [segment.nominalSizePt, segment.font.sizePt])).toEqual(expected);
    sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 1}}};
    preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
    page = preview.pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(0);
    expect(page.cells[0].mergedText?.segments).toHaveLength(3);
    expect(page.cells[0].mergedText!.segments!.map(segment => [segment.nominalSizePt, segment.font.sizePt])).toEqual(expected);
  });

  it("projects scaled segment fonts, colours, decorations and script shifts into cells and texts", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings.scaling = {kind: "percentage", percentage: 50};
    sheet.cells = [{row: 0, col: 0, text: "BoldRed23", hasContent: true, textAlign: "left",
      format: {fontFamily: "Arial", fontSize: 16, textColor: "#123456", underline: true}, runs: [
        {text: "Bold", font: {bold: true}},
        {text: "Red", font: {fontFamily: "Georgia", fontSize: 20, textColor: "#ff0000", italic: true, underline: false, strikethrough: true}},
        {text: "2", font: {fontSize: 12, vertAlign: "superscript"}},
        {text: "3", font: {fontSize: 12, vertAlign: "subscript"}},
      ]}];
    const preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
    const page = preview.pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    const expected = [
      {text: "Bold", font: {family: "Arial", sizePt: 6, weight: "bold", style: "normal"}, textColor: "#123456", textDecoration: "underline", baselineShiftPt: 0, nominalSizePt: 6, lineHeightPt: 9.375},
      {text: "Red", font: {family: "Georgia", sizePt: 7.5, weight: "normal", style: "italic"}, textColor: "#ff0000", textDecoration: "line-through", baselineShiftPt: 0, nominalSizePt: 7.5, lineHeightPt: 11.625},
      {text: "2", font: {family: "Arial", sizePt: 3, weight: "normal", style: "normal"}, textColor: "#123456", textDecoration: "underline", baselineShiftPt: 1.5, nominalSizePt: 4.5, lineHeightPt: 6.75},
      {text: "3", font: {family: "Arial", sizePt: 3, weight: "normal", style: "normal"}, textColor: "#123456", textDecoration: "underline", baselineShiftPt: -0.75, nominalSizePt: 4.5, lineHeightPt: 6.75},
    ];
    expect(page.cells[0].segments).toEqual(expected); expect(page.texts[0].segments).toEqual(expected);
  });

  it("inherits display colour for fontless runs and preserves explicit run blue", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [Object.assign(textCell(0, 0, "left", "RedBlue"), {
      textColor: "#ff0000", format: {fontSize: 16, textColor: "#000000"},
      runs: [{text: "Red"}, {text: "Blue", font: {textColor: "#0000ff"}}],
    })];
    const page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.texts[0].segments).toHaveLength(2);
    expect(page.texts[0].segments!.map(segment => segment.textColor)).toEqual(["#ff0000", "#0000ff"]);
  });

  it("keeps plain line boxes for fontless runs and nominal line height for scripts", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [
      textCell(0, 0, "left", "A"),
      {...textCell(1, 0, "left", "A"), runs: [{text: "A"}]},
      {...textCell(2, 0, "left", "23"), runs: [
        {text: "2", font: {fontSize: 12, vertAlign: "superscript" as const}},
        {text: "3", font: {fontSize: 12, vertAlign: "subscript" as const}},
      ]},
    ];
    const page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(3); expect(page.texts).toHaveLength(3);
    expect(page.texts[0]).toMatchObject({fontSizePt: 12, heightMm: 25.4});
    expect(page.texts[1]).toMatchObject({fontSizePt: 12, heightMm: 25.4, segments: [
      {font: {sizePt: 12}, lineHeightPt: 18.75, baselineShiftPt: 0},
    ]});
    expect(page.texts[2].segments).toHaveLength(2);
    expect(page.texts[2].segments).toMatchObject([
      {font: {sizePt: 6}, lineHeightPt: 13.5, baselineShiftPt: 3},
      {font: {sizePt: 6}, lineHeightPt: 13.5, baselineShiftPt: -1.5},
    ]);
  });

  it("suppresses both neighbours for a wide second rich line after a fitting first line", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [{...textCell(1, 1, "center", "a\nab"), runs: [
      {text: "a\n"}, {text: "a", font: {fontSize: 72}}, {text: "b", font: {fontSize: 64}},
    ]}];
    const page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    // A 12px first line fits the 96px cell; the 102px second line crosses both sides.
    expect(verticalSegments(page)).toEqual([
      ["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 25.4], ["v:1:2", 25.4, 50.8, 25.4],
      ["v:2:0", 50.8, 0, 25.4], ["v:2:2", 50.8, 50.8, 25.4],
      ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2],
    ]);
  });

  it("measures overflow with each run's italic Georgia font", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [{...textCell(1, 1, "left", "ab"), format: {fontFamily: "Arial", fontSize: 16},
      runs: [{text: "a"}, {text: "b", font: {fontFamily: "Georgia", italic: true}}]}];
    const page = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) =>
      text.length * (font.family === "Georgia" && font.style === "italic" ? 90 : 12)}).pages[0];
    expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1); expect(page.texts[0].segments).toHaveLength(2);
    expect(verticalSegments(page)).toEqual([
      ["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 76.2],
      ["v:2:0", 50.8, 0, 25.4], ["v:2:2", 50.8, 50.8, 25.4],
      ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2],
    ]);
  });

  it.each(["page-break", "print-area"] as const)("carries C1 rich overflow into the D window for %s", kind => {
    const model = overflowFixture(), sheet = model.sheets[0];
    const owner = {...textCell(0, 2, "left", "OverflowBlue"), runs: [
      {text: "Overflow", font: {bold: true}}, {text: "Blue", font: {italic: true, textColor: "#0000ff"}},
    ]};
    if (kind === "page-break") {sheet.cells = [owner]; sheet.settings.manualColumnBreaks = [3];}
    else {
      sheet.cells = []; sheet.contextCells = [owner];
      sheet.regions = [{topLeft: {row: 0, col: 3}, bottomRight: {row: 2, col: 3}}];
    }
    const preview = printOverflow(model); expect(preview.pages).toHaveLength(kind === "page-break" ? 2 : 1);
    const page = preview.pages.at(-1)!; expect(page.cells).toHaveLength(0); expect(page.texts).toHaveLength(1);
    expect(page.columns.map(column => column.index)).toEqual([3]);
    expect(page.texts[0]).toMatchObject({row: 0, col: 2, text: "OverflowBlue", clipLeftMm: 0});
    expect([page.texts[0].textBoxLeftMm, page.texts[0].textBoxWidthMm, page.texts[0].clipWidthMm]
      .map(value => Number(value.toFixed(6)))).toEqual([-25.4, 25.4, 25.4]);
    expect(page.texts[0].segments).toHaveLength(2);
    expect(page.texts[0].segments).toMatchObject([
      {text: "Overflow", font: {weight: "bold", style: "normal"}, textColor: "#111827"},
      {text: "Blue", font: {weight: "normal", style: "italic"}, textColor: "#0000ff"},
    ]);
  });

  it("normalises the base print size exactly like a fontless rich segment", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [{...textCell(0, 0, "left", "A"), format: {fontSize: 11.5}, runs: [{text: "A"}]}];
    const page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.cells[0].fontSizePt).toBe(9); expect(page.texts[0].segments).toHaveLength(1);
    expect(page.texts[0].segments![0].font.sizePt).toBe(9);
  });

  it.each(["right", "center"] as const)("sums rich line pieces for %s placement, overflow clipping and gridline suppression", textAlign => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.cells = [{...textCell(1, 1, textAlign, "ab\r\ncd"), runs: [
      {text: "a", font: {fontSize: 72}}, {text: "b\r\nc", font: {fontSize: 64}}, {text: "d", font: {fontSize: 72}},
    ]}];
    const page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.texts[0]).toMatchObject({paintTextAlign: textAlign, textBoxLeftMm: 25.4, textBoxWidthMm: 25.4,
      clipLeftMm: 0, clipWidthMm: textAlign === "right" ? 50.8 : 101.6});
    // Each rich line is 102px (54 + 48), while the same plain line is 24px.
    expect(verticalSegments(page)).toEqual(textAlign === "right" ? [
      ["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 25.4], ["v:1:2", 25.4, 50.8, 25.4],
      ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2],
    ] : [
      ["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 25.4], ["v:1:2", 25.4, 50.8, 25.4],
      ["v:2:0", 50.8, 0, 25.4], ["v:2:2", 50.8, 50.8, 25.4], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2],
    ]);
    sheet.cells[0].runs = undefined;
    const plain = printOverflow(model).pages[0]; expect(plain.texts).toHaveLength(1);
    expect(plain.gridlines.vertical).toHaveLength(5);
  });

  it("measures explicit rich lines separately rather than adding widths across a newline", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [{...textCell(1, 1, "center", "a\r\nb"),
      runs: [{text: "a", font: {fontSize: 72}}, {text: "\r\nb", font: {fontSize: 64}}]}];
    const page = printOverflow(model).pages[0]; expect(page.texts).toHaveLength(1);
    // 54px and 48px both fit; their 102px sum would suppress both adjacent boundaries.
    expect(verticalSegments(page)).toEqual([
      ["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 76.2], ["v:2:0", 50.8, 0, 76.2],
      ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2],
    ]);
  });

  it("uses rich width for blocked numeric right alignment", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.cells = [{...textCell(1, 0, "right", "12"), isNumeric: true, runs: [{text: "1", font: {fontSize: 72}}, {text: "2", font: {fontSize: 64}}]}];
    const page = printOverflow(model).pages[0]; expect(page.texts).toHaveLength(1);
    expect(page.texts[0]).toMatchObject({paintTextAlign: "left", clipLeftMm: 0, clipWidthMm: 25.4});
    sheet.cells[0].runs = undefined;
    expect(printOverflow(model).pages[0].texts[0].paintTextAlign).toBe("right");
  });

  it("carries merged segments and drops them for hidden anchors, hidden text and fill", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    const runs = [{text: "Rich", font: {bold: true}}];
    sheet.cells = [{...textCell(0, 0, "left", "Rich"), runs}];
    sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 1}}};
    let page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(0);
    expect(page.cells[0].mergedText?.segments).toEqual([{text: "Rich", font: {family: "ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, \"Segoe UI\", sans-serif", sizePt: 12, weight: "bold", style: "normal"}, textColor: "#111827", textDecoration: "none", baselineShiftPt: 0, nominalSizePt: 12, lineHeightPt: 18.75}]);
    sheet.hiddenColumns = {0: true};
    page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(1);
    expect(page.cells[0].mergedText?.text).toBe("");
    expect(page.cells[0].mergedText?.segments).toBeUndefined();
    sheet.hiddenColumns = {}; sheet.merges = {};
    sheet.cells = [
      {...textCell(0, 0, "left", "Rich"), runs, format: {dataBar: {ratio: 0.5, axisRatio: 0, axisColor: "#000000", color: "#ff0000", direction: "positive", showValue: false}}},
      {...textCell(1, 0, "left", "Rich"), runs, hidden: true},
      {...textCell(2, 0, "left", "Rich"), runs, fill: {char: ".", index: 0}},
    ];
    page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(3); expect(page.texts).toHaveLength(1);
    expect(page.cells.map(cell => cell.segments)).toEqual([undefined, undefined, undefined]);
    expect(page.texts[0].segments).toBeUndefined(); expect(page.texts[0].fillLayout).toBeDefined();
    sheet.merges = {"2,0": {start: {row: 2, col: 0}, end: {row: 2, col: 1}}};
    page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(3);
    expect(page.texts).toHaveLength(0);
    const merged = page.cells.find(cell => cell.row === 2);
    expect(merged).toBeDefined(); expect(merged!.isMerged).toBe(true);
    expect(merged!.mergedText).toBeDefined();
    expect(merged!.fill).toEqual({char: ".", index: 0});
    expect(merged!.mergedText!.fill).toEqual({char: ".", index: 0});
    expect(merged!.mergedText!.fillLayout).toMatchObject({before: "", after: "Rich", repeatCount: 11, repeat: "..........."});
    expect(merged!.segments).toBeUndefined(); expect(merged!.mergedText!.segments).toBeUndefined();
  });

  it("lets explicit run false override pivot total bold and hyperlink underline", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.cells = [{...textCell(0, 0, "left", "BoldNormal"), hyperlink: true,
      pivotTableStyle: {styleId: "mediumGreen", role: "grandTotal", bodyRowIndex: 1, dataColumnIndex: 0,
        showColumnHeaders: true, showRowHeaders: true, bandedRows: false, bandedColumns: false},
      runs: [{text: "Bold"}, {text: "Normal", font: {bold: false, underline: false}}]}];
    const page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.cells[0].fontWeight).toBe("bold");
    expect(page.texts[0].segments).toHaveLength(2);
    expect(page.texts[0].segments!.map(segment => [segment.text, segment.font.weight])).toEqual([["Bold", "bold"], ["Normal", "normal"]]);
    expect(page.texts[0].segments![1]).toEqual({text: "Normal", font: {family: "ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, \"Segoe UI\", sans-serif", sizePt: 12, weight: "normal", style: "normal"}, textColor: "#0563c1", textDecoration: "none", baselineShiftPt: 0, nominalSizePt: 12, lineHeightPt: 18.75});
  });
});


describe("print grid line height and padding", () => {
  it.each([
    {size: 13, percentage: 100, fontSizePt: 9.75, lineHeightPt: 15, padding: 1.0583333333333333},
    {size: 18, percentage: 100, fontSizePt: 13.5, lineHeightPt: 21, padding: 1.0583333333333333},
    {size: 11, percentage: 50, fontSizePt: 4.125, lineHeightPt: 6.375, padding: 0.5291666666666667},
  ])("publishes nominal $size px at $percentage percent in cells, page windows and merged text", ({size, percentage, fontSizePt, lineHeightPt, padding}) => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings.scaling = {kind: "percentage", percentage};
    sheet.cells = [{...textCell(0, 0, "left", "A"), format: {fontSize: size}}];
    let preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
    let page = preview.pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.cells[0]).toMatchObject({fontSizePt, lineHeightPt});
    expect(page.texts[0]).toMatchObject({fontSizePt, lineHeightPt, textPaddingMm: padding});
    sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 1}}};
    preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
    page = preview.pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(0);
    expect(page.cells[0].mergedText).toMatchObject({fontSizePt, lineHeightPt, textPaddingMm: padding});
  });

  it.each([
    {percentage: 100, expected: [21, 12.75]},
    {percentage: 50, expected: [10.5, 6.375]},
  ])("uses nominal run grid line heights at $percentage percent including superscripts", ({percentage, expected}) => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings.scaling = {kind: "percentage", percentage};
    sheet.cells = [{...textCell(0, 0, "left", "A2"), format: {fontSize: 30}, runs: [
      {text: "A", font: {fontSize: 18}}, {text: "2", font: {fontSize: 11, vertAlign: "superscript"}},
    ]}];
    const preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
    const page = preview.pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.texts[0].segments).toHaveLength(2);
    expect(page.texts[0].segments!.map(segment => segment.lineHeightPt)).toEqual(expected);
    expect(page.cells[0].segments).toEqual(page.texts[0].segments);
  });

  it("carries line height through an overflow page window", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings.manualColumnBreaks = [1];
    sheet.cells = [{...textCell(0, 0, "left", "abcdefghijklmnopqrstuvwxyz"), format: {fontSize: 13}}];
    const preview = printOverflow(model); expect(preview.pages).toHaveLength(2);
    expect(preview.pages.map(page => page.texts.length)).toEqual([1, 1]);
    expect(preview.pages.map(page => page.texts[0].lineHeightPt)).toEqual([15, 15]);
    expect(preview.pages[1].cells).toHaveLength(0);
  });

  it("keeps 45px mixed-run text before the next page at fifty percent with a visible unbroken boundary", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings.scaling = {kind: "percentage", percentage: 50};
    sheet.settings.manualColumnBreaks = [1];
    sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 1}}];
    // At 50%, the two measured runs are 27px + 18px = 45px. Grid padding
    // starts them at 2px inside a 48px column, before its right boundary.
    sheet.cells = [{...textCell(0, 0, "left", "ab"), runs: [
      {text: "a", font: {fontSize: 72}}, {text: "b", font: {fontSize: 48}},
    ]}];
    let preview = printOverflow(model); expect(preview.pages).toHaveLength(2);
    expect(preview.pages.map(page => page.cells.length)).toEqual([1, 0]);
    expect(preview.pages.map(page => page.texts.length)).toEqual([1, 0]);
    expect(preview.pages[0].texts[0].segments).toHaveLength(2);
    expect(preview.pages[0].texts[0].text).toBe("ab");
    delete sheet.settings.manualColumnBreaks;
    preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
    expect(preview.pages[0].texts).toHaveLength(1);
    expect(verticalSegments(preview.pages[0])).toEqual([
      ["v:0:0", 0, 0, 12.7], ["v:1:0", 12.7, 0, 12.7], ["v:2:0", 25.4, 0, 12.7],
    ]);
  });

  it("keeps mixed-font overflow spilling and suppresses only painted gridline boundaries with grid padding", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [{...textCell(1, 1, "left", "ab"), runs: [
      {text: "a", font: {fontSize: 72}}, {text: "b", font: {fontSize: 64}},
    ]}];
    const preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
    const page = preview.pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.texts[0]).toMatchObject({textPaddingMm: 1.0583333333333333, clipLeftMm: 25.4});
    expect(page.texts[0].clipWidthMm).toBeCloseTo(76.2);
    expect(page.texts[0].segments).toHaveLength(2);
    expect(verticalSegments(page)).toEqual([
      ["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 76.2],
      ["v:2:0", 50.8, 0, 25.4], ["v:2:2", 50.8, 50.8, 25.4],
      ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2],
    ]);
  });
});

describe("print wrap width parity", () => {
  const iconSet = {iconSet: "3Arrows" as const, iconIndex: 1 as const, showValue: true};
  it.each([
    {percentage: 100, left: 5.291667, width: 24.870833, boundaries: [0, 30.1625, 55.5625]},
    {percentage: 50, left: 2.645833, width: 12.435417, boundaries: [0, 15.08125, 27.78125]},
  ])("hides the crossed icon overflow boundary but keeps the blocker at $percentage percent", ({percentage, left, width, boundaries}) => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings.scaling = {kind: "percentage", percentage};
    sheet.rowHeights = {0: 24};
    sheet.columnWidths = {0: 96, 1: 18, 2: 96};
    sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 2}}];
    // Grid ink starts at 24px, reaches the 114px blocker, and crosses x=96.
    // The effective icon clip is only 94px wide, less than the 96px owner.
    sheet.cells = [{...textCell(0, 0, "left"), format: {fontSize: 16, iconSet}}, textCell(0, 2, "left", "x")];
    const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * 8 * font.sizePt / 12});
    expect(preview.pages).toHaveLength(1); const page = preview.pages[0];
    expect(page.cells).toHaveLength(2); expect(page.texts).toHaveLength(2);
    expect(page.texts[0].clipLeftMm).toBeCloseTo(left, 6);
    expect(page.texts[0].clipWidthMm).toBeCloseTo(width, 6);
    expect(page.gridlines.vertical.map(line => line.key)).toEqual(["v:0:0", "v:2:0", "v:3:0"]);
    expect(page.gridlines.vertical.map(line => Number(line.leftMm.toFixed(6)))).toEqual(boundaries);
  });

  it.each([false, true])("keeps the A/B gridline and clips leftward icon overflow at x=116 for numeric=%s", isNumeric => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.rowHeights = {0: 24};
    sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 1}}];
    sheet.cells = [{...textCell(0, 1, "right", "123456789012345"), isNumeric, format: {fontSize: 16, iconSet}}];
    const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: text => text.length * 8});
    expect(preview.pages).toHaveLength(1); const page = preview.pages[0];
    expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.texts[0].paintTextAlign).toBe("right");
    expect(page.texts[0].clipLeftMm).toBeCloseTo(30.691667, 6);
    expect(page.texts[0].clipWidthMm).toBeCloseTo(20.108333, 6);
    expect(page.gridlines.vertical.map(line => Number(line.leftMm.toFixed(6)))).toEqual([0, 25.4, 50.8]);
  });

  it("reserves the full merged icon height across a break before row 2 while clipping each fragment", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.settings.manualRowBreaks = [1];
    sheet.rowHeights = {0: 16, 1: 16};
    sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}}];
    sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 1, col: 0}}};
    sheet.cells = [{...textCell(0, 0, "right", "9xxxxxxxxxxxxxxxxx"), isNumeric: true,
      format: {fontSize: 16, iconSet, wrapStyle: "wrap"}}];
    const preview = printOverflow(model); expect(preview.pages).toHaveLength(2);
    for (const page of preview.pages) {
      expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(0);
      const cell = page.cells[0], text = cell.mergedText!;
      expect(cell.mergeClipped).toBe(true);
      expect(cell.heightMm).toBeCloseTo(4.233333, 6);
      expect(text.heightMm).toBeCloseTo(4.233333, 6);
      expect(text.textBoxLeftMm).toBeCloseTo(5.291667, 6);
      expect(text.textBoxWidthMm).toBeCloseTo(20.108333, 6);
      expect(text.clipLeftMm).toBeCloseTo(5.291667, 6);
      expect(text.clipWidthMm).toBeCloseTo(20.108333, 6);
    }
    expect(preview.pages.map(page => page.cells[0].mergedText!.text)).toEqual(["9xxxxxxxxxxxxxxxxx", ""]);
  });

  it.each([
    {height: 24, percentage: 100, inset: 5.291667, width: 20.108333, hasGlyph: true},
    {height: 16, percentage: 100, inset: 3.704167, width: 21.695833, hasGlyph: true},
    {height: 24, percentage: 50, inset: 2.645833, width: 10.054167, hasGlyph: true},
    {height: 16, percentage: 50, inset: 1.852083, width: 10.847917, hasGlyph: true},
    {height: 6, percentage: 100, inset: 3.704167, width: 21.695833, hasGlyph: false},
    {height: 4, percentage: 50, inset: 1.852083, width: 10.847917, hasGlyph: false},
  ])("reserves the grid icon slot in a $height px row at $percentage percent even without a glyph", ({height, percentage, inset, width, hasGlyph}) => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.rowHeights = {0: height};
    sheet.settings.scaling = {kind: "percentage", percentage};
    sheet.cells = [{...textCell(0, 0, "left", "90 suffix"), isNumeric: true, format: {wrapStyle: "wrap", iconSet}}];
    const preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
    const page = preview.pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.texts[0].textBoxLeftMm).toBeCloseTo(inset, 6);
    expect(page.texts[0].textBoxWidthMm).toBeCloseTo(width, 6);
    expect(page.texts[0].clipLeftMm).toBeCloseTo(inset, 6);
    expect(page.texts[0].clipWidthMm).toBeCloseTo(width, 6);
    expect(page.cells[0].iconSet !== undefined).toBe(hasGlyph);
  });

  for (const rich of [false, true]) for (const wrapStyle of ["wrap", "clip", "overflow"] as const) {
    it.each([
      {align: "left" as const, percentage: 100, left: 11.641667, width: 13.758333, clip: 5.291667, clipWidth: 20.108333},
      {align: "left" as const, percentage: 50, left: 5.820833, width: 6.879167, clip: 2.645833, clipWidth: 10.054167},
      {align: "right" as const, percentage: 100, left: 5.291667, width: 13.758333, clip: 5.291667, clipWidth: 20.108333},
      {align: "center" as const, percentage: 100, left: 5.291667, width: 20.108333, clip: 5.291667, clipWidth: 20.108333},
    ])(`keeps indent separate from the icon clip for ${rich ? "rich" : "plain"} ${wrapStyle} $align at $percentage percent`, ({align, percentage, left, width, clip, clipWidth}) => {
      const model = overflowFixture(), sheet = model.sheets[0];
      sheet.settings.scaling = {kind: "percentage", percentage};
      sheet.cells = [{...textCell(0, 0, align, "90"), format: {align, indent: 2, wrapStyle, iconSet},
        ...(rich ? {runs: [{text: "90", font: {bold: true}}]} : {})}];
      const preview = printOverflow(model); expect(preview.pages).toHaveLength(1);
      const page = preview.pages[0]; expect(page.texts).toHaveLength(1); expect(page.cells).toHaveLength(1);
      const text = page.texts[0];
      expect(text.textBoxLeftMm).toBeCloseTo(left, 6); expect(text.textBoxWidthMm).toBeCloseTo(width, 6);
      expect(text.clipLeftMm).toBeCloseTo(clip, 6);
      // Overflow owns the remaining empty columns; wrap/clip stop at their source cell.
      expect(text.clipWidthMm).toBeCloseTo(wrapStyle === "overflow" && align !== "right" ? (percentage === 50 ? 48.154167 : 96.308333) : clipWidth, 6);
      expect(text.segments?.length ?? 0).toBe(rich ? 1 : 0);
      expect(page.cells[0]).not.toHaveProperty("textIndentMm");
    });
  }

  it("counts indent in overflow spans and in the gridline threshold when the unindented text fits", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    // 80px fits in 96-8=88px, but not in 96-8-24=64px. Painted span is [28,108].
    sheet.cells = [{...textCell(1, 0, "left", "abcdefghij"), format: {indent: 2}}];
    const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: text => text.length * 8});
    expect(preview.pages).toHaveLength(1); const page = preview.pages[0];
    expect(page.texts).toHaveLength(1);
    expect(page.texts[0].textBoxLeftMm).toBeCloseTo(6.35, 6);
    expect(page.texts[0].textPaddingMm).toBeCloseTo(1.058333, 6);
    expect(verticalSegments(page)).toEqual([
      ["v:0:0", 0, 0, 76.2], ["v:1:0", 25.4, 0, 25.4], ["v:1:2", 25.4, 50.8, 25.4],
      ["v:2:0", 50.8, 0, 76.2], ["v:3:0", 76.2, 0, 76.2], ["v:4:0", 101.6, 0, 76.2],
    ]);
    sheet.settings.manualColumnBreaks = [1];
    const paged = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: text => text.length * 8});
    expect(paged.pages).toHaveLength(2);
    expect(paged.pages[1].texts).toHaveLength(1); // Only the indented painted span reaches page 2.
    expect(paged.pages[1].texts[0].textBoxLeftMm).toBeCloseTo(-19.05, 6);
  });

  it("does not indent a numeric right-aligned cell that flips to left paint", () => {
    const model = overflowFixture();
    model.sheets[0].cells = [{...textCell(1, 0, "right", "123456789012"), isNumeric: true, format: {align: "right", indent: 2}}];
    const page = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: text => text.length * 8}).pages[0];
    expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(1);
    expect(page.texts[0]).toMatchObject({paintTextAlign: "left", textBoxLeftMm: 0, textBoxWidthMm: 25.4, clipLeftMm: 0, clipWidthMm: 25.4});
  });

  it("keeps merged indent out of the merged clip", () => {
    const model = overflowFixture(), sheet = model.sheets[0];
    sheet.cells = [{...textCell(0, 0, "left", "Rich"), format: {indent: 2, wrapStyle: "wrap"}, runs: [{text: "Rich", font: {bold: true}}]}];
    sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 1}}};
    const page = printOverflow(model).pages[0]; expect(page.cells).toHaveLength(1); expect(page.texts).toHaveLength(0);
    expect(page.cells[0].mergedText).toMatchObject({textBoxLeftMm: 6.35, clipLeftMm: 0, clipWidthMm: 50.8});
    expect(page.cells[0].mergedText!.textBoxWidthMm).toBeCloseTo(44.45, 6);
    expect(page.cells[0]).not.toHaveProperty("textIndentMm");
  });

  for (const indent of [2, 2.4]) for (const align of ["left", "center", "right"] as const) it.each([
    {percentage: 100, before: 12.7, fill: 13.758333, after: 15.875, right: 24.341667, left: 11.641667, width: 13.758333},
    {percentage: 50, before: 6.35, fill: 6.879167, after: 7.9375, right: 12.170833, left: 5.820833, width: 6.879167},
  ])(`preserves repeat fill numbers with indent ${indent} and icon for ${align} alignment at $percentage percent`, ({percentage, before, fill, after, right, left, width}) => {
    const model = overflowFixture();
    model.sheets[0].settings.scaling = {kind: "percentage", percentage};
    model.sheets[0].cells = [{...textCell(0, 0, align, "1235"), format: {indent, iconSet}, fill: {char: ".", index: 0}}];
    const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: (text, font) => text.length * 8 * font.sizePt / 9.75});
    expect(preview.pages).toHaveLength(1); const page = preview.pages[0]; expect(page.cells).toHaveLength(1);
    expect(page.texts).toHaveLength(1); const text = page.texts[0];
    expect(text.fillLayout).toMatchObject({before: "", after: "1235", repeat: ".", repeatCount: 1});
    expect(text.fillLayout!.beforeLeft).toBeCloseTo(before, 6);
    expect(text.fillLayout!.fillLeft).toBeCloseTo(fill, 6);
    expect(text.fillLayout!.afterLeft).toBeCloseTo(after, 6);
    expect(text.fillLayout!.right).toBeCloseTo(right, 6);
    expect(text.textBoxLeftMm).toBeCloseTo(left, 6);
    expect(text.textBoxWidthMm).toBeCloseTo(width, 6);
  });
});


it("keeps indent-side resolution internal to renderer", () => {
  expect(renderer).not.toHaveProperty("getCellTextIndentSide");
  expect(renderer.getCellTextIndentWidth("right", 1)).toBe(12);
});

it.each([
  {name: "General text", textAlign: "left" as const, align: undefined, boxLeft: 12, boxWidth: 88},
  {name: "General number", textAlign: "right" as const, align: undefined, boxLeft: 0, boxWidth: 100},
  {name: "authored right", textAlign: "right" as const, align: "right" as const, boxLeft: 0, boxWidth: 88},
  {name: "center", textAlign: "center" as const, align: "center" as const, boxLeft: 0, boxWidth: 100},
])("preserves the shared indent side for unmerged $name print text", ({textAlign, align, boxLeft, boxWidth}) => {
  const model = overflowFixture(), sheet = model.sheets[0];
  sheet.columnWidths = {0: 100};
  sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}}];
  sheet.cells = [{...textCell(0, 0, textAlign, "42"), isNumeric: true, format: {align, indent: 1, wrapStyle: "clip"}}];
  const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: text => text.length * 8});
  expect(preview.pages).toHaveLength(1);
  expect(preview.pages[0].cells).toHaveLength(1);
  expect(preview.pages[0].texts).toHaveLength(1);
  const text = preview.pages[0].texts[0], px = 96 / 25.4;
  expect(text).toMatchObject({text: "42", paintTextAlign: textAlign});
  expect([Math.round(text.textBoxLeftMm * px), Math.round(text.textBoxWidthMm * px)])
    .toEqual([boxLeft, boxWidth]);
  expect([Math.round(text.clipLeftMm * px), Math.round(text.clipWidthMm * px)]).toEqual([0, 100]);
});

it.each([
  {name: "authored right", format: {align: "right" as const, wrapStyle: "overflow" as const}},
  {name: "General", format: {wrapStyle: "overflow" as const}},
])("prints fitting $name numeric overflow on the anchor page of a split merge", ({format}) => {
  const model = overflowFixture(), sheet = model.sheets[0];
  sheet.columnWidths = {0: 100, 1: 100};
  sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 1}}];
  sheet.cells = [{...textCell(0, 0, "right", "42"), isNumeric: true, format}];
  sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 1}}};
  sheet.settings.manualColumnBreaks = [1];
  const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: text => text.length * 8});
  expect(preview.pages).toHaveLength(2);
  expect(preview.pages.map(page => page.cells.length)).toEqual([1, 1]);
  expect(preview.pages.map(page => page.texts.length)).toEqual([0, 0]);
  const texts = preview.pages.map(page => page.cells[0].mergedText!);
  expect(texts.map(text => text.text)).toEqual(["42", ""]);
  expect(texts.map(text => text.paintTextAlign)).toEqual(["right", "right"]);
  const px = 96 / 25.4;
  expect(texts.map(text => Math.round((text.textBoxLeftMm + text.textBoxWidthMm - text.textPaddingMm) * px)))
    .toEqual([96, 96]);
  expect(texts.map(text => [Math.round(text.clipLeftMm * px), Math.round(text.clipWidthMm * px)]))
    .toEqual([[0, 100], [0, 100]]);
  expect(texts.map(text => {
    if (!text.text) return 0;
    const right = (text.textBoxLeftMm + text.textBoxWidthMm - text.textPaddingMm) * px;
    const clipLeft = text.clipLeftMm * px, clipRight = clipLeft + text.clipWidthMm * px;
    return Math.round(Math.max(0, Math.min(right, clipRight) - Math.max(right - 16, clipLeft)));
  })).toEqual([16, 0]);
});

it("prints hidden-anchor right-indented merge ink exactly once across a column break", () => {
  const model = overflowFixture(), sheet = model.sheets[0];
  sheet.columnWidths = {0: 100, 1: 100, 2: 100};
  sheet.hiddenColumns = {0: true};
  sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 2}}];
  sheet.cells = [{...textCell(0, 0, "right", "abc"), format: {align: "right", indent: 1}}];
  sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 2}}};
  sheet.settings.manualColumnBreaks = [2];
  const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: text => text.length * 8});
  expect(preview.pages).toHaveLength(2);
  expect(preview.pages.map(page => page.columns.map(column => column.index))).toEqual([[1], [2]]);
  expect(preview.pages.map(page => page.cells.length)).toEqual([1, 1]);
  expect(preview.pages.map(page => page.texts.length)).toEqual([0, 0]);
  const texts = preview.pages.map(page => page.cells[0].mergedText!);
  expect(texts.map(text => text.text)).toEqual(["abc", "abc"]);
  const px = 96 / 25.4;
  expect(texts.map(text => Math.round((text.textBoxLeftMm + text.textBoxWidthMm - text.textPaddingMm) * px)))
    .toEqual([184, 84]);
  expect(texts.map(text => [Math.round(text.clipLeftMm * px), Math.round(text.clipWidthMm * px)]))
    .toEqual([[0, 100], [0, 100]]);
  // A fixed 24px word intersects only the second page's clip.
  expect(texts.map(text => {
    const right = (text.textBoxLeftMm + text.textBoxWidthMm - text.textPaddingMm) * px;
    const clipLeft = text.clipLeftMm * px, clipRight = clipLeft + text.clipWidthMm * px;
    return Math.round(Math.max(0, Math.min(right, clipRight) - Math.max(right - 24, clipLeft)));
  })).toEqual([0, 24]);
});

it("preserves split merge fragments and anchors for left indent-1 and unindented right", () => {
  const model = overflowFixture(), sheet = model.sheets[0];
  sheet.columnWidths = {0: 100, 1: 100};
  sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 1}}];
  sheet.cells = [
    {...textCell(0, 0, "left", "abc"), format: {align: "left", indent: 1}},
    {...textCell(1, 0, "right", "abc"), format: {align: "right"}},
  ];
  sheet.merges = {
    "0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 1}},
    "1,0": {start: {row: 1, col: 0}, end: {row: 1, col: 1}},
  };
  sheet.settings.manualColumnBreaks = [1];
  const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: text => text.length * 8});
  expect(preview.pages).toHaveLength(2);
  expect(preview.pages.map(page => page.cells.length)).toEqual([2, 2]);
  expect(preview.pages.map(page => page.texts.length)).toEqual([0, 0]);
  const px = 96 / 25.4;
  expect(preview.pages.map(page => page.cells.map(cell => {
    const text = cell.mergedText!;
    const anchor = text.paintTextAlign === "left" ? text.textBoxLeftMm + text.textPaddingMm
      : text.textBoxLeftMm + text.textBoxWidthMm - text.textPaddingMm;
    return {key: cell.key, row: cell.row, col: cell.col, text: text.text, clipped: cell.mergeClipped,
      left: Math.round(cell.leftMm * px), width: Math.round(cell.widthMm * px),
      boxLeft: Math.round(text.textBoxLeftMm * px), boxWidth: Math.round(text.textBoxWidthMm * px),
      clipLeft: Math.round(text.clipLeftMm * px), clipWidth: Math.round(text.clipWidthMm * px),
      align: text.paintTextAlign, anchor: Math.round(anchor * px)};
  }))).toEqual([
    [
      {key: "0,0:merge", row: 0, col: 0, text: "abc", clipped: true, left: 0, width: 100,
        boxLeft: 12, boxWidth: 88, clipLeft: 0, clipWidth: 100, align: "left", anchor: 16},
      {key: "1,0:merge", row: 1, col: 0, text: "abc", clipped: true, left: 0, width: 100,
        boxLeft: 0, boxWidth: 100, clipLeft: 0, clipWidth: 100, align: "right", anchor: 96},
    ],
    [
      {key: "0,0:merge", row: 0, col: 0, text: "", clipped: true, left: 0, width: 100,
        boxLeft: 12, boxWidth: 88, clipLeft: 0, clipWidth: 100, align: "left", anchor: 16},
      {key: "1,0:merge", row: 1, col: 0, text: "", clipped: true, left: 0, width: 100,
        boxLeft: 0, boxWidth: 100, clipLeft: 0, clipWidth: 100, align: "right", anchor: 96},
    ],
  ]);
});

it("anchors split merged right indent at the full merge right edge", () => {
  const model = overflowFixture(), sheet = model.sheets[0];
  sheet.cells = [{...textCell(0, 0, "right", "Rich"), format: {align: "right", indent: 2, wrapStyle: "wrap"}}];
  sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 1}}};
  sheet.settings.manualColumnBreaks = [1];
  const preview = printOverflow(model);
  expect(preview.pages).toHaveLength(2);
  expect(preview.pages.map(page => page.cells.length)).toEqual([1, 1]);
  const texts = preview.pages.map(page => page.cells[0].mergedText!);
  expect(texts.map(text => text.text)).toEqual(["Rich", "Rich"]);
  expect(texts.map(text => Number(text.textBoxLeftMm.toFixed(6)))).toEqual([0, -25.4]);
  expect(texts.map(text => Number(text.textBoxWidthMm.toFixed(6)))).toEqual([44.45, 44.45]);
  expect(texts.map(text => Number((text.textBoxLeftMm + text.textBoxWidthMm - text.textPaddingMm).toFixed(6))))
    .toEqual([43.391667, 17.991667]);
});


it("projects right-indented merge ink separately into repeated A and disjoint D", () => {
  const model = overflowFixture(), sheet = model.sheets[0];
  sheet.columnWidths = {0: 100, 1: 100, 2: 100, 3: 100};
  sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 3}}];
  sheet.cells = [{...textCell(0, 0, "right", "Rich"), format: {align: "right", indent: 2, wrapStyle: "wrap"}}];
  sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 3}}};
  sheet.settings = {...sheet.settings, repeatColumns: {start: 0, end: 0}, manualColumnBreaks: [3]};
  const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: text => text.length * 8});
  expect(preview.pages).toHaveLength(2);
  expect(preview.pages.map(page => page.columns.map(column => column.index))).toEqual([[0, 1, 2], [0, 3]]);
  expect(preview.pages.map(page => page.cells.length)).toEqual([1, 2]);
  expect(preview.pages.map(page => page.texts.length)).toEqual([0, 0]);
  const fragments = preview.pages.flatMap(page => page.cells);
  expect(new Set(preview.pages[1].cells.map(cell => cell.key)).size).toBe(2);
  expect(fragments.map(cell => cell.mergedText!.text)).toEqual(["Rich", "Rich", "Rich"]);
  const px = 96 / 25.4;
  expect(fragments.map(cell => Math.round((cell.leftMm + cell.mergedText!.textBoxLeftMm
    + cell.mergedText!.textBoxWidthMm - cell.mergedText!.textPaddingMm) * px))).toEqual([372, 372, 172]);
  expect(fragments.map(cell => [Math.round((cell.leftMm + cell.mergedText!.clipLeftMm) * px),
    Math.round(cell.mergedText!.clipWidthMm * px)])).toEqual([[0, 300], [0, 100], [100, 100]]);
  // The measured 32px word paints only [140,172] in D; neither A fragment receives ink.
  expect(fragments.map(cell => {
    const text = cell.mergedText!, right = cell.leftMm + text.textBoxLeftMm + text.textBoxWidthMm - text.textPaddingMm;
    const clipLeft = cell.leftMm + text.clipLeftMm;
    return Math.round(Math.max(0, Math.min(right, clipLeft + text.clipWidthMm) - Math.max(right - 32 / px, clipLeft)) * px);
  })).toEqual([0, 0, 32]);
});

it("reserves a split merge icon slot only at the full merge left edge", () => {
  const model = overflowFixture(), sheet = model.sheets[0];
  sheet.columnWidths = {0: 100, 1: 100}; sheet.rowHeights = {0: 24};
  sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 1}}];
  sheet.cells = [{...textCell(0, 0, "right", "iiiiiiii"), format: {align: "right", indent: 2, wrapStyle: "wrap",
    iconSet: {iconSet: "3Arrows", iconIndex: 1, showValue: true}}}];
  sheet.merges = {"0,0": {start: {row: 0, col: 0}, end: {row: 0, col: 1}}};
  sheet.settings.manualColumnBreaks = [1];
  const preview = createSpreadsheetPrintPreviewViewModel(model, {measureTextWidthPx: text => text.length * 8});
  expect(preview.pages).toHaveLength(2);
  expect(preview.pages.map(page => page.cells.length)).toEqual([1, 1]);
  expect(preview.pages.map(page => page.texts.length)).toEqual([0, 0]);
  const cells = preview.pages.map(page => page.cells[0]);
  expect(cells.map(cell => cell.iconSet !== undefined)).toEqual([true, false]);
  expect(cells.map(cell => cell.mergedText!.text)).toEqual(["iiiiiiii", "iiiiiiii"]);
  const text = cells[1].mergedText!;
  expect(text.textBoxLeftMm).toBeCloseTo(-21.166667, 6);
  expect(text.textBoxWidthMm).toBeCloseTo(41.275, 6);
  expect(text.clipLeftMm).toBe(0);
  expect(text.clipWidthMm).toBeCloseTo(26.458333, 6);
  expect((text.textBoxLeftMm + text.textBoxWidthMm - text.textPaddingMm) * 96 / 25.4).toBeCloseTo(72, 6);
});

it("prints indent-2 right overflow across A|B and carries its fragment onto A's page", () => {
  const model = overflowFixture(), sheet = model.sheets[0];
  sheet.columnWidths = {0: 100, 1: 100}; sheet.rowHeights = {0: 24};
  sheet.regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 1}}];
  sheet.cells = [{...textCell(0, 1, "right", "iiiiiiiiii"), format: {align: "right", indent: 2}}];
  const context = {measureTextWidthPx: (text: string) => text.length * 8};
  const preview = createSpreadsheetPrintPreviewViewModel(model, context);
  expect(preview.pages).toHaveLength(1);
  expect(preview.pages[0].texts).toHaveLength(1);
  const text = preview.pages[0].texts[0];
  expect((text.textBoxLeftMm + text.textBoxWidthMm - text.textPaddingMm) * 96 / 25.4).toBeCloseTo(172, 6);
  expect(preview.pages[0].gridlines.vertical.map(line => line.key)).toEqual(["v:0:0", "v:2:0"]);
  sheet.settings.manualColumnBreaks = [1];
  const split = createSpreadsheetPrintPreviewViewModel(model, context);
  expect(split.pages).toHaveLength(2);
  expect(split.pages.map(page => page.cells.length)).toEqual([0, 1]);
  expect(split.pages.map(page => page.texts.length)).toEqual([1, 1]);
  expect(split.pages[0].texts[0]).toMatchObject({text: "iiiiiiiiii", row: 0, col: 1});
  expect(split.pages[0].texts[0].clipLeftMm).toBe(0);
  expect(split.pages[0].texts[0].clipWidthMm).toBeCloseTo(26.458333, 6);
  const fragment = split.pages[0].texts[0];
  const right = (fragment.textBoxLeftMm + fragment.textBoxWidthMm - fragment.textPaddingMm) * 96 / 25.4;
  expect(right).toBeCloseTo(172, 6);
  expect(Math.max(0, Math.min(right, 100) - Math.max(right - 80, 0))).toBeCloseTo(8, 6);
});
