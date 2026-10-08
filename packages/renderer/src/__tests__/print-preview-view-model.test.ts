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
      cells: [
        { row: 0, col: 0, text: "Revenue", textAlign: "left", format: { bold: true, bgColor: "#d1fae5" } },
        { row: 1, col: 1, text: "100", textAlign: "right" },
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
  it.each([false, true])("honors an explicit hyperlink underline override of %s while preserving strikethrough", underline => {
    const readModel = createReadModel(baseSettings);
    readModel.sheets[0]!.cells[1] = {
      ...readModel.sheets[0]!.cells[1]!, hyperlink: true,
      format: {underline, strikethrough: true, textColor: "#112233"},
    };
    const cell = createSpreadsheetPrintPreviewViewModel(readModel).pages.flatMap(page => page.cells)
      .find(candidate => candidate.row === 1 && candidate.col === 1);
    expect(cell).toMatchObject({text: "100", textColor: "#112233",
      textDecoration: underline ? "underline line-through" : "line-through"});
  });

  it("prints hyperlink text with conventional visual styling only", () => {
    const readModel = createReadModel(baseSettings);
    readModel.sheets[0]!.cells[1] = {
      ...readModel.sheets[0]!.cells[1]!,
      hyperlink: true,
    };
    const cell = createSpreadsheetPrintPreviewViewModel(readModel).pages
      .flatMap((page) => page.cells)
      .find((candidate) => candidate.row === 1 && candidate.col === 1);
    expect(cell).toMatchObject({
      text: "100",
      textColor: "#0563c1",
      textDecoration: "underline",
    });
    expect(cell).not.toHaveProperty("url");
  });

  it("paginates deterministic page boundaries and cell placement", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel(baseSettings));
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
    }));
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
    }));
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
    const model = createSpreadsheetPrintPreviewViewModel(readModel);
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
    }));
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
    }));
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

    const model = createSpreadsheetPrintPreviewViewModel(readModel);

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

    const page = createSpreadsheetPrintPreviewViewModel(readModel).pages[0]!;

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
        text: "A long value that would normally overflow",
        textAlign: "left",
      },
      {
        row: 0,
        col: 1,
        text: "50",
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
        text: "-25",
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

    const page = createSpreadsheetPrintPreviewViewModel(readModel).pages[0]!;
    const overflow = page.cells.find((cell) => cell.row === 0 && cell.col === 0)!;
    const positive = page.cells.find((cell) => cell.row === 0 && cell.col === 1)!;
    const negative = page.cells.find((cell) => cell.row === 1 && cell.col === 1)!;

    expect(overflow.textClipWidthMm).toBeCloseTo(overflow.widthMm);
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
      text: "90",
      textAlign: "right",
      format: {
        iconSet: {
          iconSet: "3TrafficLights2",
          iconIndex: 2,
          showValue: false,
        },
      },
    }];

    const cell = createSpreadsheetPrintPreviewViewModel(readModel).pages[0]!.cells[0]!;
    expect(cell.text).toBe("");
    expect(cell.textInsetLeftMm).toBeGreaterThan(0);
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

    const model = createSpreadsheetPrintPreviewViewModel(readModel);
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

    const model = createSpreadsheetPrintPreviewViewModel(readModel);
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

    const page = createSpreadsheetPrintPreviewViewModel(readModel).pages[0]!;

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
    expect(tableHeader.textClipWidthMm).toBeCloseTo(tableHeader.widthMm);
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

    expect(createSpreadsheetPrintPreviewViewModel(readModel).pages[0]!.cells)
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
      { row: 0, col: 0, text: "Long overflow value", textAlign: "left" },
      { row: 0, col: 3, text: "Blocker", textAlign: "left" },
      {
        row: 1,
        col: 0,
        text: "Long clipped value",
        textAlign: "left",
        format: { wrapStyle: "clip" },
      },
      {
        row: 2,
        col: 0,
        text: "Long wrapped value",
        textAlign: "left",
        format: { wrapStyle: "wrap" },
      },
    ];

    const cells = createSpreadsheetPrintPreviewViewModel(readModel).pages[0]!.cells;
    const overflow = cells.find((cell) => cell.row === 0 && cell.col === 0)!;
    const clipped = cells.find((cell) => cell.row === 1 && cell.col === 0)!;
    const wrapped = cells.find((cell) => cell.row === 2 && cell.col === 0)!;

    expect(overflow.wrapStyle).toBe("overflow");
    expect(overflow.textClipWidthMm).toBeCloseTo(overflow.widthMm * 3);
    expect(clipped).toMatchObject({
      wrapStyle: "clip",
      textClipLeftMm: clipped.leftMm,
      textClipWidthMm: clipped.widthMm,
    });
    expect(wrapped).toMatchObject({
      wrapStyle: "wrap",
      textClipLeftMm: wrapped.leftMm,
      textClipWidthMm: wrapped.widthMm,
    });
  });

  it("clips overflow at a printed page boundary", () => {
    const readModel = createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualColumnBreaks: [2],
    });
    readModel.sheets[0]!.cells = [
      { row: 0, col: 0, text: "Long overflow value", textAlign: "left" },
    ];

    const firstPageCell = createSpreadsheetPrintPreviewViewModel(readModel)
      .pages[0]!.cells[0]!;
    expect(firstPageCell.textClipWidthMm).toBeCloseTo(firstPageCell.widthMm * 2);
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
    }), {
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
    }), { now, locale: "en-US", timeZone: "UTC" });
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
    }));
    const page = model.pages[0]!;
    expect(page.contentLeftMm + page.contentWidthMm).toBeLessThanOrEqual(page.paperWidthMm);
    expect(page.contentTopMm + page.contentHeightMm).toBeLessThanOrEqual(page.paperHeightMm);
  });
});
it("rejects preview page and axis limits before returning partial output", () => {
  const model = createReadModel({orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"}, scaling: {kind: "actual"}, printGridlines: false, printHeadings: false});
  model.sheets[0].regions = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 99, col: 25}}];
  expect(() => createSpreadsheetPrintPreviewViewModel(model, {maxPages: 1})).toThrow(/page limit/);
  expect(() => createSpreadsheetPrintPreviewViewModel(model, {maxAxisItems: 20})).toThrow(/row\/column limit/);
  expect(() => createSpreadsheetPrintPreviewViewModel(model, {maxPages: NaN})).toThrow(RangeError);
  const result = createSpreadsheetPrintPreviewViewModel(model, {maxPages: 100, maxAxisItems: 126});
  expect(result.pageCount).toBeGreaterThan(1);
  // The page budget is shared across sheets, not reset for each worksheet.
  model.sheets.push({...model.sheets[0], sheetId: "second"});
  expect(() => createSpreadsheetPrintPreviewViewModel(model, {maxPages: result.pageCount})).toThrow(/page limit/);
});
