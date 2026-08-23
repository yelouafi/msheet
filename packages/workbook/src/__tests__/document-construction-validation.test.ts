import { describe, expect, it } from "vitest";
import { cellKey } from "@msheet/core/cell-address";
import type {
  SheetObject,
  SpreadsheetTableTotalFunction,
} from "@msheet/core/types";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type WorkbookDocument,
} from "../index";

const ROWS = 60;
const COLS = 16;
const UNSAFE_SUFFIX = String(Number.MAX_SAFE_INTEGER);
const LAST_GENERATED_SUFFIX = String(Number.MAX_SAFE_INTEGER - 1);
const PENULTIMATE_GENERATED_SUFFIX = String(Number.MAX_SAFE_INTEGER - 2);

function createEngine(): SpreadsheetEngine {
  return new SpreadsheetEngine({ rows: ROWS, cols: COLS, persistence: null });
}

function firstSheetId(engine: SpreadsheetEngine): string {
  return engine.getState().sheetOrder[0]!;
}

function cloneDocument(document: WorkbookDocument): WorkbookDocument {
  return structuredClone(document);
}

function expectConstructionRejected(document: WorkbookDocument): void {
  expect(() => SpreadsheetEngine.fromDocument(document, { persistence: null }))
    .toThrow(TypeError);
}

function createNamedRangeDocument(): WorkbookDocument {
  const engine = createEngine();
  const sheetId = firstSheetId(engine);
  expect(engine.defineNamedRange("SalesLimit", {
    sheetId,
    start: { row: 8, col: 0 },
  })).toBe(true);
  return engine.createWorkbookDocument();
}

function createTableDocument(): WorkbookDocument {
  const engine = createEngine();
  const sheetId = firstSheetId(engine);
  [
    ["Product", "Amount"],
    ["Tea", "10"],
    ["Coffee", "20"],
    ["Archived product", "Archived amount"],
    ["Mint", "30"],
    ["Lemon", "40"],
  ].forEach((values, row) => {
    values.forEach((value, col) => engine.setCellInput(sheetId, row, col, value));
  });
  expect(engine.createTableFromRange(sheetId, {
    topLeft: { row: 0, col: 0 },
    bottomRight: { row: 2, col: 1 },
  }, { name: "Orders" })).not.toBeNull();
  expect(engine.createTableFromRange(sheetId, {
    topLeft: { row: 3, col: 0 },
    bottomRight: { row: 5, col: 1 },
  }, { name: "Archive" })).not.toBeNull();
  return engine.createWorkbookDocument();
}

function createRuleDocument(): WorkbookDocument {
  const engine = createEngine();
  const sheetId = firstSheetId(engine);
  for (const row of [0, 2]) {
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row, col: 0 }, end: { row, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { bold: true },
    })).not.toBeNull();
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row, col: 1 }, end: { row, col: 1 } }],
      values: ["yes", "no"],
    })).not.toBeNull();
  }
  return engine.createWorkbookDocument();
}

interface PivotFixture {
  document: WorkbookDocument;
  pivotTableIds: [string, string];
  sheetId: string;
  sourceId: string;
}

function createPivotFixture(options: { objects?: boolean } = {}): PivotFixture {
  const engine = createEngine();
  const sheetId = firstSheetId(engine);
  const sourceId = "sales-source";
  [
    ["Region", "Product", "Sales"],
    ["East", "Tea", "10"],
    ["West", "Coffee", "20"],
  ].forEach((values, row) => {
    values.forEach((value, col) => engine.setCellInput(sheetId, row, col, value));
  });
  expect(engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId,
    range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
  }))).not.toBeNull();

  const createPivot = (row: number, name: string) => engine.createPivotTable({
    sourceId,
    sheetId,
    anchor: { row, col: 0 },
    name,
    definition: {
      rowFieldIds: [`${sourceId}:field:1`],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: `sales-${row}`,
        sourceFieldId: `${sourceId}:field:3`,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    },
  });
  const first = createPivot(10, "Sales report");
  const second = createPivot(20, "Archived sales report");
  if (!first.ok || !second.ok) throw new Error("Expected PivotTable fixture creation.");

  if (options.objects) {
    expect(engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 10, col: 6 }, width: 220, height: 280 },
      fieldId: `${sourceId}:field:1`,
      pivotTableId: first.pivotTable.id,
    })).not.toBeNull();
    expect(engine.createPivotChartSheetObject(sheetId, {
      anchor: { cell: { row: 24, col: 6 }, width: 420, height: 260 },
      pivotTableId: first.pivotTable.id,
    })).not.toBeNull();
  }

  return {
    document: engine.createWorkbookDocument(),
    pivotTableIds: [first.pivotTable.id, second.pivotTable.id],
    sheetId,
    sourceId,
  };
}

function createSheetObjectDocument(): WorkbookDocument {
  const engine = createEngine();
  const sheetId = firstSheetId(engine);
  expect(engine.createChartSheetObject(sheetId, {
    anchor: { cell: { row: 4, col: 4 }, width: 320, height: 180 },
    chart: { title: "Sales", type: "column" },
  })).not.toBeNull();
  return engine.createWorkbookDocument();
}

function onlyObject(document: WorkbookDocument): SheetObject {
  const object = Object.values(document.sheetObjects ?? {})[0];
  if (!object) throw new Error("Expected one sheet object in fixture.");
  return object;
}

function onlyChart(
  document: WorkbookDocument,
): Extract<SheetObject, { kind: "chart" }> {
  const object = onlyObject(document);
  if (object.kind !== "chart") throw new Error("Expected chart fixture.");
  return object;
}

function onlySlicer(
  document: WorkbookDocument,
): Extract<SheetObject, { kind: "slicer" }> {
  const object = Object.values(document.sheetObjects ?? {})
    .find((candidate) => candidate.kind === "slicer");
  if (!object || object.kind !== "slicer") throw new Error("Expected slicer fixture.");
  return object;
}

function attachChart(
  document: WorkbookDocument,
): Extract<SheetObject, { kind: "chart" }> {
  const object = onlyChart(createSheetObjectDocument());
  object.sheetId = document.sheetOrder[0]!;
  document.sheetObjects = { [object.id]: object };
  return object;
}

describe("SpreadsheetEngine.fromDocument construction validation", () => {
  it("rejects a non-canonical named-range storage key", () => {
    const document = createNamedRangeDocument();
    const namedRange = document.namedRanges!.SALESLIMIT!;
    delete document.namedRanges!.SALESLIMIT;
    document.namedRanges!.saleslimit = namedRange;

    expectConstructionRejected(document);
  });

  it("rejects a non-REF named-range error instead of treating it as broken", () => {
    const document = createNamedRangeDocument();
    const namedRange = document.namedRanges!.SALESLIMIT!;
    namedRange.referenceError = "#BAD!" as never;
    namedRange.sheetId = "missing-sheet";

    expectConstructionRejected(document);
  });

  it("retains the exact REF named-range sentinel without a live target sheet", () => {
    const document = createNamedRangeDocument();
    const namedRange = document.namedRanges!.SALESLIMIT!;
    namedRange.referenceError = "#REF!";
    namedRange.sheetId = "deleted-sheet";

    const restored = SpreadsheetEngine.fromDocument(document, { persistence: null });
    expect(restored.createWorkbookDocument().namedRanges!.SALESLIMIT)
      .toMatchObject({ referenceError: "#REF!", sheetId: "deleted-sheet" });
  });

  it("retains an exact REF named range with a stale former PivotTable owner", () => {
    const document = createNamedRangeDocument();
    const namedRange = document.namedRanges!.SALESLIMIT!;
    namedRange.referenceError = "#REF!";
    namedRange.sheetId = "deleted-sheet";
    namedRange.source = {
      kind: "pivotTableResult",
      pivotTableId: "deleted-pivot-table",
    };

    const restored = SpreadsheetEngine.fromDocument(document, { persistence: null });
    expect(restored.createWorkbookDocument().namedRanges!.SALESLIMIT)
      .toMatchObject({
        referenceError: "#REF!",
        sheetId: "deleted-sheet",
        source: { pivotTableId: "deleted-pivot-table" },
      });
  });

  it("rejects a live named range with a stale PivotTable owner", () => {
    const document = createNamedRangeDocument();
    document.namedRanges!.SALESLIMIT!.source = {
      kind: "pivotTableResult",
      pivotTableId: "deleted-pivot-table",
    };

    expectConstructionRejected(document);
  });

  it.each([
    ["unknown discriminant", { kind: "organization" }],
    ["extra workbook field", { kind: "workbook", sheetId: "sheet_1" }],
    ["blank worksheet id", { kind: "worksheet", sheetId: " " }],
    ["non-string worksheet id", { kind: "worksheet", sheetId: ["sheet_1"] }],
  ] as const)("rejects raw named-range scope with %s", (_label, scope) => {
    const document = createNamedRangeDocument();
    document.namedRanges!.SALESLIMIT!.scope = scope as never;

    expectConstructionRejected(document);
  });

  it("retains exact workbook and worksheet named-range scope fixtures", () => {
    const workbookDocument = createNamedRangeDocument();
    workbookDocument.namedRanges!.SALESLIMIT!.scope = { kind: "workbook" };

    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    expect(engine.defineNamedRange("LocalLimit", {
      sheetId,
      start: { row: 4, col: 1 },
      scope: { kind: "worksheet", sheetId },
    })).toBe(true);
    const worksheetDocument = engine.createWorkbookDocument();

    expect(() => SpreadsheetEngine.fromDocument(
      workbookDocument,
      { persistence: null },
    )).not.toThrow();
    expect(() => SpreadsheetEngine.fromDocument(
      worksheetDocument,
      { persistence: null },
    )).not.toThrow();
  });

  it.each([
    ["range width", (document: WorkbookDocument) => {
      document.tables!.table_1!.columns.pop();
    }],
    ["column identity", (document: WorkbookDocument) => {
      document.tables!.table_1!.columns[1]!.id = document.tables!.table_1!.columns[0]!.id;
    }],
    ["column index", (document: WorkbookDocument) => {
      document.tables!.table_1!.columns[1]!.index = 0;
    }],
    ["case-insensitive name uniqueness", (document: WorkbookDocument) => {
      document.tables!.table_2!.name = "orders";
    }],
    ["range overlap", (document: WorkbookDocument) => {
      document.tables!.table_2!.range = {
        start: { row: 2, col: 1 },
        end: { row: 4, col: 2 },
      };
    }],
  ] as const)("rejects invalid table %s", (_label, mutate) => {
    const document = createTableDocument();
    mutate(document);
    expectConstructionRejected(document);
  });

  it.each([
    ["header flag", (document: WorkbookDocument) => {
      document.tables!.table_1!.hasHeaders = "yes" as never;
    }],
    ["totals-row flag", (document: WorkbookDocument) => {
      document.tables!.table_1!.showTotals = "yes" as never;
    }],
    ["style payload", (document: WorkbookDocument) => {
      document.tables!.table_1!.style = false as never;
    }],
    ["style boolean", (document: WorkbookDocument) => {
      document.tables!.table_1!.style!.showHeaderRow = "yes" as never;
    }],
    ["column total function", (document: WorkbookDocument) => {
      document.tables!.table_1!.columns[0]!.total = { function: "median" as never };
    }],
  ] as const)("rejects malformed typed table %s before cloning", (_label, mutate) => {
    const document = createTableDocument();
    mutate(document);
    expectConstructionRejected(document);
  });

  it.each([
    "none",
    "sum",
    "average",
    "count",
    "countNums",
    "min",
    "max",
    "stdDev",
    "var",
  ] satisfies SpreadsheetTableTotalFunction[])(
    "retains the legal %s table total function and style options",
    (totalFunction) => {
      const document = createTableDocument();
      const table = document.tables!.table_1!;
      table.showTotals = true;
      table.style = {
        showHeaderRow: true,
        showFilterButtons: false,
        bandedRows: false,
        bandedColumns: true,
        firstColumn: true,
        lastColumn: false,
      };
      table.columns[0]!.total = {
        function: totalFunction,
        ...(totalFunction === "none" ? { customFormula: "=COUNTA(Orders[Product])" } : {}),
      };

      const restored = SpreadsheetEngine.fromDocument(document, { persistence: null });
      const restoredTable = restored.getTable(table.id);
      expect(restoredTable).toMatchObject({
        showTotals: true,
        style: table.style,
      });
      expect(restoredTable?.columns[0]!.total).toEqual(table.columns[0]!.total);
    },
  );

  it("retains a prior partial table-style document with boolean values", () => {
    const document = createTableDocument();
    document.tables!.table_1!.style = {
      bandedRows: false,
      showFilterButtons: true,
    } as never;
    document.tables!.table_1!.showTotals = false;

    expect(() => SpreadsheetEngine.fromDocument(document, { persistence: null }))
      .not.toThrow();
  });

  it.each([
    ["single-cell region", (document: WorkbookDocument, sheetId: string) => {
      document.sheets[sheetId]!.merges[cellKey(7, 7)] = {
        start: { row: 7, col: 7 },
        end: { row: 7, col: 7 },
      };
    }],
    ["overlapping regions", (document: WorkbookDocument, sheetId: string) => {
      document.sheets[sheetId]!.merges[cellKey(7, 7)] = {
        start: { row: 7, col: 7 },
        end: { row: 7, col: 8 },
      };
      document.sheets[sheetId]!.merges[cellKey(7, 8)] = {
        start: { row: 7, col: 8 },
        end: { row: 8, col: 8 },
      };
    }],
  ] as const)("rejects merge %s", (_label, mutate) => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    const document = engine.createWorkbookDocument();
    mutate(document, sheetId);
    expectConstructionRejected(document);
  });

  it("validates a large disjoint merge set without quadratic construction work", () => {
    const mergeCount = 30_000;
    const engine = new SpreadsheetEngine({ rows: mergeCount, cols: 2, persistence: null });
    const sheetId = firstSheetId(engine);
    const document = engine.createWorkbookDocument();
    const sheet = document.sheets[sheetId]!;
    for (let row = 0; row < mergeCount; row += 1) {
      sheet.merges[cellKey(row, 0)] = {
        start: { row, col: 0 },
        end: { row, col: 1 },
      };
    }

    expect(() => SpreadsheetEngine.fromDocument(document, { persistence: null }))
      .not.toThrow();
  }, 5_000);

  it.each([
    ["non-canonical key", (document: WorkbookDocument, sheetId: string) => {
      document.sheets[sheetId]!.borderEdges["h:01:0"] = {
        end: { style: { color: "#111827", width: 1, lineStyle: "solid" }, order: 1 },
      };
    }],
    ["owner outside the grid", (document: WorkbookDocument, sheetId: string) => {
      document.sheets[sheetId]!.borderEdges["h:0:0"] = {
        start: { style: { color: "#111827", width: 1, lineStyle: "solid" }, order: 1 },
      };
    }],
  ] as const)("rejects a border edge with %s", (_label, mutate) => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    const document = engine.createWorkbookDocument();
    mutate(document, sheetId);
    expectConstructionRejected(document);
  });

  it.each([
    ["conditional format", "conditionalFormats"],
    ["data validation", "dataValidationRules"],
  ] as const)("rejects an out-of-grid %s target", (_label, field) => {
    const document = createRuleDocument();
    const sheet = document.sheets[document.sheetOrder[0]!]!;
    sheet[field]![0]!.ranges[0]!.end.row = ROWS;
    expectConstructionRejected(document);
  });

  it.each([
    ["blank", (rule: { id?: string }) => { rule.id = ""; }],
    ["missing", (rule: { id?: string }) => { delete rule.id; }],
  ] as const)("rejects a %s conditional-format id before normalization", (_label, mutate) => {
    const document = createRuleDocument();
    mutate(document.sheets[document.sheetOrder[0]!]!.conditionalFormats![0]!);
    expectConstructionRejected(document);
  });

  it.each([
    ["blank", (rule: { id?: string }) => { rule.id = ""; }],
    ["missing", (rule: { id?: string }) => { delete rule.id; }],
  ] as const)("rejects a %s data-validation id before normalization", (_label, mutate) => {
    const document = createRuleDocument();
    mutate(document.sheets[document.sheetOrder[0]!]!.dataValidationRules![0]!);
    expectConstructionRejected(document);
  });

  it.each([
    ["table", () => {
      const document = createTableDocument();
      const table = document.tables!.table_1!;
      delete document.tables!.table_1;
      table.id = "";
      document.tables![""] = table;
      return document;
    }],
    ["PivotTable", () => {
      const fixture = createPivotFixture();
      const pivotTable = fixture.document.pivotTables![fixture.pivotTableIds[0]]!;
      delete fixture.document.pivotTables![fixture.pivotTableIds[0]];
      pivotTable.id = "";
      fixture.document.pivotTables![""] = pivotTable;
      return fixture.document;
    }],
    ["sheet object", () => {
      const document = createSheetObjectDocument();
      const [objectId, object] = Object.entries(document.sheetObjects!)[0]!;
      delete document.sheetObjects![objectId];
      object.id = "";
      document.sheetObjects![""] = object;
      return document;
    }],
  ] as const)("rejects a blank custom %s identity", (_label, makeDocument) => {
    expectConstructionRejected(makeDocument());
  });

  it.each([
    ["conditional format", "conditionalFormats"],
    ["data validation", "dataValidationRules"],
  ] as const)("rejects duplicate %s ids", (_label, field) => {
    const document = createRuleDocument();
    const rules = document.sheets[document.sheetOrder[0]!]![field]!;
    rules[1]!.id = rules[0]!.id;
    expectConstructionRejected(document);
  });

  it.each([
    ["revision", (document: WorkbookDocument, sourceId: string) => {
      document.pivotSources![sourceId]!.revision = 0;
    }],
    ["refresh policy", (document: WorkbookDocument, sourceId: string) => {
      document.pivotSources![sourceId]!.refreshPolicy = "bogus" as never;
    }],
    ["field count", (document: WorkbookDocument, sourceId: string) => {
      const source = document.pivotSources![sourceId]!;
      if (source.kind !== "range") throw new Error("Expected range source fixture.");
      source.fieldIds = source.fieldIds.slice(0, 2);
    }],
    ["field identity", (document: WorkbookDocument, sourceId: string) => {
      const source = document.pivotSources![sourceId]!;
      if (source.kind !== "range") throw new Error("Expected range source fixture.");
      source.fieldIds = [source.fieldIds[0]!, source.fieldIds[0]!, source.fieldIds[2]!];
    }],
  ] as const)("rejects invalid Pivot range-source %s", (_label, mutate) => {
    const fixture = createPivotFixture();
    mutate(fixture.document, fixture.sourceId);
    expectConstructionRejected(fixture.document);
  });

  it.each([
    ["duplicate name", (fixture: PivotFixture) => {
      fixture.document.pivotTables![fixture.pivotTableIds[1]]!.name = "sales REPORT";
    }],
    ["invalid result revision", (fixture: PivotFixture) => {
      fixture.document.pivotTables![fixture.pivotTableIds[0]]!.resultRevision = -1;
    }],
    ["lossy definition metadata", (fixture: PivotFixture) => {
      fixture.document.pivotTables![fixture.pivotTableIds[0]]!
        .definition.reportLayout = "bogus" as never;
    }],
    ["invalid typed definition metadata", (fixture: PivotFixture) => {
      fixture.document.pivotTables![fixture.pivotTableIds[0]]!
        .definition.measures[0]!.summarizeBy = "bogus" as never;
    }],
  ] as const)("rejects a PivotTable with %s", (_label, mutate) => {
    const fixture = createPivotFixture();
    mutate(fixture);
    expectConstructionRejected(fixture.document);
  });

  it.each([
    ["zero width", (object: SheetObject) => { object.anchor.width = 0; }],
    ["non-finite offset", (object: SheetObject) => { object.anchor.offsetX = Number.POSITIVE_INFINITY; }],
    ["non-integer z-index", (object: SheetObject) => { object.zIndex = 1.5; }],
  ] as const)("rejects sheet-object geometry with %s", (_label, mutate) => {
    const document = createSheetObjectDocument();
    mutate(onlyObject(document));
    expectConstructionRejected(document);
  });

  it("rejects a slicer whose required PivotTable owner is missing", () => {
    const fixture = createPivotFixture({ objects: true });
    const slicer = onlySlicer(fixture.document);
    slicer.slicer.pivotTableIds = ["missing-pivot-table"];
    expectConstructionRejected(fixture.document);
  });

  it.each([
    ["blank source id", (object: ReturnType<typeof onlySlicer>) => {
      object.slicer.sourceId = " ";
    }],
    ["non-string field id", (object: ReturnType<typeof onlySlicer>) => {
      object.slicer.fieldId = { id: "field" } as never;
    }],
    ["string PivotTable ids", (object: ReturnType<typeof onlySlicer>) => {
      object.slicer.pivotTableIds = "pivot-table-1" as never;
    }],
    ["blank PivotTable id", (object: ReturnType<typeof onlySlicer>) => {
      object.slicer.pivotTableIds = [""];
    }],
    ["string member selection", (object: ReturnType<typeof onlySlicer>) => {
      object.slicer.selectedMemberKeys = "E" as never;
    }],
    ["non-string member selection", (object: ReturnType<typeof onlySlicer>) => {
      object.slicer.selectedMemberKeys = ["E", { key: "W" }] as never;
    }],
    ["unknown presentation", (object: ReturnType<typeof onlySlicer>) => {
      object.slicer.presentation = "cards" as never;
    }],
    ["unknown timeline level", (object: ReturnType<typeof onlySlicer>) => {
      object.slicer.presentation = "timeline";
      object.slicer.timelineLevel = "week" as never;
    }],
  ] as const)("rejects raw slicer payload with %s", (_label, mutate) => {
    const fixture = createPivotFixture({ objects: true });
    mutate(onlySlicer(fixture.document));

    expectConstructionRejected(fixture.document);
  });

  it.each([
    ["list", { presentation: "list", selectedMemberKeys: ["string:4:East"] }],
    ["timeline", {
      presentation: "timeline",
      selectedMemberKeys: ["string:4:East"],
      timelineLevel: "month",
    }],
  ] as const)("retains a typed %s slicer payload", (_label, slicerMetadata) => {
    const fixture = createPivotFixture({ objects: true });
    Object.assign(onlySlicer(fixture.document).slicer, slicerMetadata);

    const restored = SpreadsheetEngine.fromDocument(
      fixture.document,
      { persistence: null },
    );
    expect(onlySlicer(restored.createWorkbookDocument()).slicer)
      .toMatchObject(slicerMetadata);
  });

  it("rejects a PivotChart whose required PivotTable owner is missing", () => {
    const fixture = createPivotFixture({ objects: true });
    const pivotChart = Object.values(fixture.document.sheetObjects ?? {})
      .find((object) => object.kind === "chart" && object.chart?.pivotChart);
    if (!pivotChart || pivotChart.kind !== "chart") throw new Error("Expected PivotChart fixture.");
    pivotChart.chart!.source = {
      kind: "pivotTableResult",
      pivotTableId: "missing-pivot-table",
      orientation: "columns",
    };
    expectConstructionRejected(fixture.document);
  });

  it.each([
    ["invalid chart type", (object: SheetObject, _sheetId: string) => {
      if (object.kind !== "chart") throw new Error("Expected chart fixture.");
      object.chart = { ...object.chart, type: "bogus" as never };
    }],
    ["PivotChart claim on a non-Pivot source", (object: SheetObject, sheetId: string) => {
      if (object.kind !== "chart") throw new Error("Expected chart fixture.");
      object.chart = {
        ...object.chart,
        pivotChart: true,
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
          orientation: "columns",
        },
      };
    }],
  ] as const)("rejects a chart with %s before normalization", (_label, mutate) => {
    const document = createSheetObjectDocument();
    mutate(onlyObject(document), document.sheetOrder[0]!);
    expectConstructionRejected(document);
  });

  it("rejects an enum-like false chart field that normalization would omit", () => {
    const document = createSheetObjectDocument();
    onlyChart(document).chart = {
      type: "column",
      dataOptions: {
        blankCellMode: false as never,
        includeHiddenRows: true,
      },
    };

    expectConstructionRejected(document);
  });

  it.each([
    ["missing worksheet", (document: WorkbookDocument) => {
      onlyChart(document).chart = {
        type: "column",
        source: {
          kind: "range",
          sheetId: "missing-sheet",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          orientation: "columns",
        },
      };
    }],
    ["out-of-grid range", (document: WorkbookDocument) => {
      const sheetId = document.sheetOrder[0]!;
      onlyChart(document).chart = {
        type: "column",
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: ROWS, col: 1 } },
          orientation: "columns",
        },
      };
    }],
  ] as const)("rejects an ordinary chart source with a %s", (_label, mutate) => {
    const document = createSheetObjectDocument();
    mutate(document);
    expectConstructionRejected(document);
  });

  it.each([
    ["missing table", () => {
      const document = createSheetObjectDocument();
      onlyChart(document).chart = {
        source: { kind: "table", tableId: "missing-table", orientation: "columns" },
      };
      return document;
    }],
    ["missing table column", () => {
      const document = createTableDocument();
      const chart = attachChart(document);
      chart.chart = {
        source: {
          kind: "table",
          tableId: "table_1",
          columnIds: ["missing-column"],
          orientation: "columns",
        },
      };
      return document;
    }],
    ["missing named range", () => {
      const document = createSheetObjectDocument();
      onlyChart(document).chart = {
        source: { kind: "namedRange", name: "MissingName", orientation: "columns" },
      };
      return document;
    }],
  ] as const)("rejects an ordinary chart source with a %s", (_label, createDocument) => {
    expectConstructionRejected(createDocument());
  });

  it.each([
    ["category range", (chart: Extract<SheetObject, { kind: "chart" }>, _sheetId: string) => {
      chart.chart = {
        categorySource: {
          sheetId: "missing-sheet",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
        },
      };
    }],
    ["series values range", (chart: Extract<SheetObject, { kind: "chart" }>, sheetId: string) => {
      chart.chart = {
        series: [{
          valuesSource: {
            sheetId,
            range: { start: { row: ROWS, col: 0 }, end: { row: ROWS, col: 0 } },
          },
        }],
      };
    }],
    ["series name cell", (chart: Extract<SheetObject, { kind: "chart" }>, sheetId: string) => {
      chart.chart = {
        series: [{
          nameSource: { sheetId: "missing-sheet", cell: { row: 0, col: 0 } },
          valuesSource: {
            sheetId,
            range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
          },
        }],
      };
    }],
    ["title cell", (chart: Extract<SheetObject, { kind: "chart" }>, sheetId: string) => {
      chart.chart = {
        titleOptions: { source: { sheetId, cell: { row: ROWS, col: 0 } } },
      };
    }],
    ["axis-title cell", (chart: Extract<SheetObject, { kind: "chart" }>, sheetId: string) => {
      chart.chart = {
        axes: {
          primaryValue: {
            title: { source: { sheetId, cell: { row: 0, col: COLS } } },
          },
        },
      };
    }],
  ] as const)("rejects an ordinary chart with an invalid nested %s reference", (
    _label,
    mutate,
  ) => {
    const document = createSheetObjectDocument();
    mutate(onlyChart(document), document.sheetOrder[0]!);
    expectConstructionRejected(document);
  });

  it("accepts valid table and worksheet-scoped named-range chart references", () => {
    const tableDocument = createTableDocument();
    const table = tableDocument.tables!.table_1!;
    const tableChart = attachChart(tableDocument);
    tableChart.chart = {
      pivotChart: false,
      source: {
        kind: "table",
        tableId: table.id,
        columnIds: [table.columns[0]!.id, table.columns[1]!.id],
        includeTotals: false,
        orientation: "columns",
      },
    };
    expect(() => SpreadsheetEngine.fromDocument(tableDocument, { persistence: null }))
      .not.toThrow();

    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    expect(engine.defineNamedRange("LocalSales", {
      sheetId,
      start: { row: 1, col: 1 },
      end: { row: 3, col: 1 },
      scope: { kind: "worksheet", sheetId },
    })).toBe(true);
    expect(engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 5, col: 4 }, width: 320, height: 180 },
      chart: {
        type: "line",
        source: { kind: "namedRange", name: "LocalSales", orientation: "columns" },
        categorySource: {
          sheetId,
          range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
        },
        series: [{
          nameSource: { sheetId, cell: { row: 0, col: 1 } },
          valuesSource: {
            sheetId,
            range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
          },
        }],
        titleOptions: { source: { sheetId, cell: { row: 0, col: 0 } } },
      },
    })).not.toBeNull();
    expect(() => SpreadsheetEngine.fromDocument(
      engine.createWorkbookDocument(),
      { persistence: null },
    )).not.toThrow();
  });

  it("rejects a worksheet-scoped named range from another chart worksheet", () => {
    const engine = createEngine();
    const ownerSheetId = firstSheetId(engine);
    const chartSheetId = engine.addSheet();
    expect(engine.defineNamedRange("LocalSales", {
      sheetId: ownerSheetId,
      start: { row: 1, col: 1 },
      scope: { kind: "worksheet", sheetId: ownerSheetId },
    })).toBe(true);
    const document = engine.createWorkbookDocument();
    const chart = attachChart(document);
    chart.sheetId = chartSheetId;
    chart.chart = {
      source: { kind: "namedRange", name: "LocalSales", orientation: "columns" },
    };

    expectConstructionRejected(document);
  });

  it.each([
    ["sheet", () => {
      const engine = createEngine();
      const document = engine.createWorkbookDocument();
      const previousId = document.sheetOrder[0]!;
      const unsafeId = `sheet_${UNSAFE_SUFFIX}`;
      const sheet = document.sheets[previousId]!;
      delete document.sheets[previousId];
      sheet.id = unsafeId;
      document.sheets[unsafeId] = sheet;
      document.sheetOrder[0] = unsafeId;
      return document;
    }],
    ["table", () => {
      const document = createTableDocument();
      const unsafeId = `table_${UNSAFE_SUFFIX}`;
      const table = document.tables!.table_1!;
      delete document.tables!.table_1;
      table.id = unsafeId;
      document.tables![unsafeId] = table;
      return document;
    }],
    ["conditional-format", () => {
      const document = createRuleDocument();
      document.sheets[document.sheetOrder[0]!]!.conditionalFormats![0]!.id = `cf-${UNSAFE_SUFFIX}`;
      return document;
    }],
    ["data-validation", () => {
      const document = createRuleDocument();
      document.sheets[document.sheetOrder[0]!]!.dataValidationRules![0]!.id = `dv-${UNSAFE_SUFFIX}`;
      return document;
    }],
    ["PivotTable", () => {
      const fixture = createPivotFixture();
      const previousId = fixture.pivotTableIds[1];
      const unsafeId = `pivot-table-${UNSAFE_SUFFIX}`;
      const pivotTable = fixture.document.pivotTables![previousId]!;
      delete fixture.document.pivotTables![previousId];
      pivotTable.id = unsafeId;
      fixture.document.pivotTables![unsafeId] = pivotTable;
      return fixture.document;
    }],
    ["sheet-object", () => {
      const document = createSheetObjectDocument();
      const [previousId, object] = Object.entries(document.sheetObjects!)[0]!;
      const unsafeId = `sheet-object-${UNSAFE_SUFFIX}`;
      delete document.sheetObjects![previousId];
      object.id = unsafeId;
      document.sheetObjects![unsafeId] = object;
      return document;
    }],
  ] as const)("rejects a reserved %s id with an unsafe numeric suffix", (_label, makeDocument) => {
    expectConstructionRejected(makeDocument());
  });

  it("rejects mutations that would create out-of-grid merges or range rules", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const before = cloneDocument(engine.createWorkbookDocument());

    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 3, col: 0 },
      bottomRight: { row: 4, col: 0 },
    })).toEqual({ ok: false, reason: "out-of-grid" });
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 4, col: 0 }, end: { row: 4, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { bold: true },
    })).toBeNull();
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 4, col: 1 }, end: { row: 4, col: 1 } },
      },
    })).toBeNull();

    expect(engine.createWorkbookDocument()).toEqual(before);
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { bold: true },
    })).toBe("cf-1");
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      values: ["yes", "no"],
    })).toBe("dv-1");
  });

  it("rejects duplicate or unsafe caller-supplied conditional-format ids", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const input = {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "cellValue" as const, operator: "greaterThan" as const, value: 0 },
      format: { bold: true },
    };
    expect(engine.addConditionalFormatRule(sheetId, { ...input, id: "custom-rule" }))
      .toBe("custom-rule");
    const before = cloneDocument(engine.createWorkbookDocument());

    expect(engine.addConditionalFormatRule(sheetId, { ...input, id: "custom-rule" }))
      .toBeNull();
    expect(engine.addConditionalFormatRule(sheetId, { ...input, id: `cf-${UNSAFE_SUFFIX}` }))
      .toBeNull();
    expect(engine.createWorkbookDocument()).toEqual(before);
  });

  it("continues after a caller-supplied generated conditional-format id", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const input = {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "cellValue" as const, operator: "greaterThan" as const, value: 0 },
      format: { bold: true },
    };

    expect(engine.addConditionalFormatRule(sheetId, { ...input, id: "cf-8" }))
      .toBe("cf-8");
    expect(engine.addConditionalFormatRule(sheetId, {
      ...input,
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
    })).toBe("cf-9");
  });

  it("does not consume the final conditional-format id for a rejected add", () => {
    const source = new SpreadsheetEngine({ rows: 8, cols: 4, persistence: null });
    const sheetId = firstSheetId(source);
    expect(source.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { bold: true },
    })).toBe("cf-1");
    const document = source.createWorkbookDocument();
    document.sheets[sheetId]!.conditionalFormats![0]!.id = `cf-${PENULTIMATE_GENERATED_SUFFIX}`;
    const engine = SpreadsheetEngine.fromDocument(document, { persistence: null });

    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: {},
    })).toBeNull();
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { italic: true },
    })).toBe(`cf-${LAST_GENERATED_SUFFIX}`);
  });

  it("does not consume the final data-validation id for a rejected add", () => {
    const source = new SpreadsheetEngine({ rows: 8, cols: 4, persistence: null });
    const sheetId = firstSheetId(source);
    expect(source.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["yes"],
    })).toBe("dv-1");
    const document = source.createWorkbookDocument();
    document.sheets[sheetId]!.dataValidationRules![0]!.id = `dv-${PENULTIMATE_GENERATED_SUFFIX}`;
    const engine = SpreadsheetEngine.fromDocument(document, { persistence: null });

    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      values: [],
    })).toBeNull();
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
      values: ["no"],
    })).toBe(`dv-${LAST_GENERATED_SUFFIX}`);
  });

  it("rolls back range-fill ID planning when the full reservation is exhausted", () => {
    const source = new SpreadsheetEngine({ rows: 8, cols: 4, persistence: null });
    const sheetId = firstSheetId(source);
    expect(source.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { bold: true },
    })).toBe("cf-1");
    const document = source.createWorkbookDocument();
    const sourceRule = document.sheets[sheetId]!.conditionalFormats![0]!;
    sourceRule.id = `cf-${PENULTIMATE_GENERATED_SUFFIX}`;
    const engine = SpreadsheetEngine.fromDocument(document, { persistence: null });
    const before = cloneDocument(engine.createWorkbookDocument());
    const firstTarget = { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } };
    const secondTarget = { start: { row: 2, col: 0 }, end: { row: 2, col: 0 } };

    expect(() => engine.writeRangeFill(sheetId, [], {
      borderPatches: [],
      conditionalFormats: [
        { ...sourceRule, ranges: [firstTarget] },
        { ...sourceRule, ranges: [secondTarget] },
      ],
      dataValidationRules: [],
      targetCoords: [],
      targetRanges: [firstTarget, secondTarget],
    })).toThrow(RangeError);
    expect(engine.createWorkbookDocument()).toEqual(before);
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 3, col: 0 }, end: { row: 3, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { italic: true },
    })).toBe(`cf-${LAST_GENERATED_SUFFIX}`);
  });

  it("keeps sheet-object z-index mutations and exhausted creation round-trippable", () => {
    const document = createSheetObjectDocument();
    const object = onlyObject(document);
    object.zIndex = Number.MAX_SAFE_INTEGER;
    const engine = SpreadsheetEngine.fromDocument(document, { persistence: null });
    const before = cloneDocument(engine.createWorkbookDocument());

    expect(engine.updateSheetObjectZIndex(object.id, Number.MAX_SAFE_INTEGER + 1)).toBeNull();
    expect(() => engine.duplicateSheetObject(object.id)).toThrow(RangeError);
    expect(() => engine.createChartSheetObject(object.sheetId, {
      anchor: { cell: { row: 8, col: 4 }, width: 320, height: 180 },
    })).toThrow(RangeError);
    expect(engine.createWorkbookDocument()).toEqual(before);

    expect(engine.removeSheetObject(object.id)).toBe(true);
    expect(engine.createChartSheetObject(object.sheetId, {
      anchor: { cell: { row: 8, col: 4 }, width: 320, height: 180 },
    })?.id).toBe("sheet-object-2");
    expect(() => SpreadsheetEngine.fromDocument(
      engine.createWorkbookDocument(),
      { persistence: null },
    )).not.toThrow();
  });

  it("uses each worksheet's effective grid for table mutations", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const expandedSheetId = engine.addSheet();
    expect(engine.ensureSheetGridSize(expandedSheetId, 8, 8)).toBe(true);
    expect(engine.getSheetGridSize(sheetId)).toEqual({ rows: 4, cols: 4 });

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "SmallGridTable" });
    expect(table).not.toBeNull();
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 4, col: 0 },
      bottomRight: { row: 5, col: 1 },
    }, { name: "OutsideSmallGrid" })).toBeNull();
    expect(engine.resizeTable(table!.id, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 4, col: 1 },
    })).toBeNull();
    expect(() => SpreadsheetEngine.fromDocument(
      cloneDocument(engine.createWorkbookDocument()),
      { persistence: null },
    )).not.toThrow();
  });

  it("rejects invalid border ownership before publishing any mutation", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const before = cloneDocument(engine.createWorkbookDocument());

    expect(() => engine.patchBorderEdges(sheetId, [{
      key: "h:0:0",
      owner: "start",
      style: { color: "#111827", lineStyle: "solid", width: 1 },
    }])).toThrow(TypeError);
    expect(engine.createWorkbookDocument()).toEqual(before);
  });

  it("publishes range-fill grid growth and copied range stores atomically", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const sourceRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
    const targetRange = { start: { row: 6, col: 1 }, end: { row: 6, col: 1 } };
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [sourceRange],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { bold: true },
    })).toBe("cf-1");
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [sourceRange],
      values: ["yes", "no"],
    })).toBe("dv-1");
    const conditionalFormat = cloneDocument(engine.createWorkbookDocument())
      .sheets[sheetId]!.conditionalFormats![0]!;
    const dataValidationRule = engine.getDataValidationRules(sheetId)[0]!;
    const revision = engine.getRuntimeRevision();

    expect(engine.writeRangeFill(sheetId, [{
      kind: "input",
      sheetId,
      row: 6,
      col: 1,
      input: "yes",
    }], {
      borderPatches: [],
      conditionalFormats: [{ ...conditionalFormat, ranges: [targetRange] }],
      dataValidationRules: [{ ...dataValidationRule, ranges: [targetRange] }],
      targetCoords: [{ row: 6, col: 1 }],
      targetRanges: [targetRange],
    })).toMatchObject({ ok: true, changed: true });

    expect(engine.getRuntimeRevision()).toBe(revision + 1);
    expect(engine.getSheetGridSize(sheetId)).toEqual({ rows: 7, cols: 4 });
    const document = cloneDocument(engine.createWorkbookDocument());
    expect(() => SpreadsheetEngine.fromDocument(document, { persistence: null }))
      .not.toThrow();
  });

  it("round-trips a valid native document and continues every generated-id counter", () => {
    const fixture = createPivotFixture({ objects: true });
    const original = SpreadsheetEngine.fromDocument(
      cloneDocument(fixture.document),
      { persistence: null },
    );
    const sheetId = fixture.sheetId;
    expect(original.createTableFromRange(sheetId, {
      topLeft: { row: 30, col: 0 },
      bottomRight: { row: 32, col: 1 },
    }, { name: "CounterTable" })?.id).toBe("table_1");
    expect(original.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 33, col: 0 }, end: { row: 33, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { bold: true },
    })).toBe("cf-1");
    expect(original.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 33, col: 1 }, end: { row: 33, col: 1 } }],
      values: ["yes", "no"],
    })).toBe("dv-1");

    const nativeDocument = cloneDocument(original.createWorkbookDocument());
    const restored = SpreadsheetEngine.fromDocument(nativeDocument, { persistence: null });
    expect(restored.createWorkbookDocument()).toEqual(nativeDocument);
    expect(restored.addSheet()).toBe("sheet_2");
    expect(restored.createTableFromRange(sheetId, {
      topLeft: { row: 36, col: 0 },
      bottomRight: { row: 38, col: 1 },
    }, { name: "NextCounterTable" })?.id).toBe("table_2");
    expect(restored.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 39, col: 0 }, end: { row: 39, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { italic: true },
    })).toBe("cf-2");
    expect(restored.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 39, col: 1 }, end: { row: 39, col: 1 } }],
      values: ["open", "closed"],
    })).toBe("dv-2");
    expect(restored.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 40, col: 6 }, width: 320, height: 180 },
      chart: { title: "Next chart", type: "column" },
    })?.id).toBe("sheet-object-3");
    const nextPivot = restored.createPivotTable({
      sourceId: fixture.sourceId,
      sheetId,
      anchor: { row: 45, col: 0 },
      name: "Next sales report",
      definition: {
        rowFieldIds: [`${fixture.sourceId}:field:1`],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "next-sales",
          sourceFieldId: `${fixture.sourceId}:field:3`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    expect(nextPivot).toMatchObject({ ok: true, pivotTable: { id: "pivot-table-3" } });
  });

  it.each([
    ["malformed conditional-format condition", (document: WorkbookDocument) => {
      document.sheets[document.sheetOrder[0]!]!.conditionalFormats![0]!.condition = {
        type: "unsupported",
      } as never;
    }],
    ["rewritten conditional-format priority", (document: WorkbookDocument) => {
      document.sheets[document.sheetOrder[0]!]!.conditionalFormats![0]!.priority = 42;
    }],
    ["coerced conditional-format stop flag", (document: WorkbookDocument) => {
      document.sheets[document.sheetOrder[0]!]!.conditionalFormats![0]!
        .stopIfTrue = "yes" as never;
    }],
    ["malformed data-validation condition", (document: WorkbookDocument) => {
      document.sheets[document.sheetOrder[0]!]!.dataValidationRules![0]!.condition = {
        kind: "unknown",
      } as never;
    }],
    ["dropped data-validation range", (document: WorkbookDocument) => {
      document.sheets[document.sheetOrder[0]!]!.dataValidationRules![0]!.ranges.push({
        start: { row: Number.NaN, col: 0 },
        end: { row: 1, col: 0 },
      });
    }],
    ["filtered and deduplicated data-validation literal values", (document: WorkbookDocument) => {
      const condition = document.sheets[document.sheetOrder[0]!]!
        .dataValidationRules![0]!.condition;
      if (condition.kind !== "list") throw new Error("Expected list validation.");
      condition.source = {
        kind: "literal",
        values: ["yes", 42, "", "YES"] as never,
      };
      condition.values = ["yes", 42, "", "YES"] as never;
    }],
  ] as const)("rejects raw %s before lossy rule normalization", (_label, mutate) => {
    const document = createRuleDocument();
    mutate(document);
    expectConstructionRejected(document);
  });

  it("rejects an invalid raw border contribution order before it normalizes to zero", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    const document = engine.createWorkbookDocument();
    document.sheets[sheetId]!.borderEdges["h:1:0"] = {
      end: {
        style: { color: "#111827", width: 1, lineStyle: "solid" },
        order: Number.NaN,
      },
    };

    expectConstructionRejected(document);
  });

  it.each([
    ["invalid legacy width", {
      color: "#111827",
      width: 0,
      lineStyle: "solid",
    }],
    ["invalid legacy line style", {
      color: "#111827",
      width: 1,
      lineStyle: "ridge",
    }],
  ] as const)("rejects a perimeter border with %s", (_label, style) => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    const document = engine.createWorkbookDocument();
    document.sheets[sheetId]!.borderEdges["h:0:0"] = style as never;

    expectConstructionRejected(document);
  });

  it("canonicalizes all four legacy perimeter edges using sheet grid overrides", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    const document = engine.createWorkbookDocument();
    const sheet = document.sheets[sheetId]!;
    document.config = { rows: 9, cols: 8 };
    sheet.gridRows = 4;
    sheet.gridCols = 5;
    const style = { color: "#2563eb", width: 2, lineStyle: "dashed" as const };
    sheet.borderEdges = {
      "h:0:0": { ...style } as never,
      "h:4:1": { ...style } as never,
      "v:0:2": { ...style } as never,
      "v:5:3": { ...style } as never,
    };
    const original = cloneDocument(document);

    const restored = SpreadsheetEngine.fromDocument(document, { persistence: null })
      .createWorkbookDocument();
    const edges = restored.sheets[sheetId]!.borderEdges;
    const contribution = { style, order: 0 };
    expect(edges["h:0:0"]).toEqual({ end: contribution });
    expect(edges["h:4:1"]).toEqual({ start: contribution });
    expect(edges["v:0:2"]).toEqual({ end: contribution });
    expect(edges["v:5:3"]).toEqual({ start: contribution });
    expect(document).toEqual(original);

    const roundTripped = SpreadsheetEngine.fromDocument(
      restored,
      { persistence: null },
    ).createWorkbookDocument();
    expect(roundTripped.sheets[sheetId]!.borderEdges).toEqual(edges);
  });

  it("canonicalizes internal legacy edges to both owners", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    const document = engine.createWorkbookDocument();
    const style = { color: "#dc2626", width: 1, lineStyle: "double" as const };
    document.sheets[sheetId]!.borderEdges["h:1:0"] = style as never;

    const edges = SpreadsheetEngine.fromDocument(document, { persistence: null })
      .createWorkbookDocument().sheets[sheetId]!.borderEdges;
    const contribution = { style, order: 0 };
    expect(edges["h:1:0"]).toEqual({
      start: contribution,
      end: contribution,
    });
  });

  it("uses workbook grid defaults for legacy perimeter ownership", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    const document = engine.createWorkbookDocument();
    const sheet = document.sheets[sheetId]!;
    document.config = { rows: 5, cols: 6 };
    delete sheet.gridRows;
    delete sheet.gridCols;
    const style = { color: "#111827", width: 1, lineStyle: "solid" as const };
    sheet.borderEdges["h:5:0"] = style as never;
    sheet.borderEdges["v:6:0"] = style as never;

    const edges = SpreadsheetEngine.fromDocument(document, { persistence: null })
      .createWorkbookDocument().sheets[sheetId]!.borderEdges;
    expect(edges["h:5:0"]).toEqual({ start: { style, order: 0 } });
    expect(edges["v:6:0"]).toEqual({ start: { style, order: 0 } });
  });

  it("retains supported legacy DV operands/defaults, directional ranges, and border styles", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 1 }, end: { row: 1, col: 1 } }],
      mode: "decimal",
      operator: "greaterThan",
      operand: 1,
    })).toBe("dv-1");
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 3, col: 2 }, end: { row: 2, col: 2 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { bold: true },
    })).toBe("cf-1");
    const document = engine.createWorkbookDocument();
    const validation = document.sheets[sheetId]!.dataValidationRules![0]!;
    if (validation.condition.kind !== "number") throw new Error("Expected numeric validation.");
    validation.condition.operand = 1 as never;
    delete (validation as { invalidBehavior?: unknown }).invalidBehavior;
    delete (validation as { allowBlank?: unknown }).allowBlank;
    validation.ranges[0] = {
      start: { row: 2, col: 1 },
      end: { row: 1, col: 1 },
    };
    document.sheets[sheetId]!.conditionalFormats![0]!.ranges[0] = {
      start: { row: 3, col: 2 },
      end: { row: 2, col: 2 },
    };
    document.sheets[sheetId]!.borderEdges["h:1:0"] = {
      color: "#111827",
      width: 1,
      lineStyle: "solid",
    } as never;

    expect(() => SpreadsheetEngine.fromDocument(document, { persistence: null }))
      .not.toThrow();
  });

  it("retains the documented Pivot refresh default and sparse chart defaults", () => {
    const fixture = createPivotFixture();
    delete fixture.document.pivotSources![fixture.sourceId]!.refreshPolicy;
    const chartDocument = createSheetObjectDocument();
    const chart = onlyObject(chartDocument);
    if (chart.kind !== "chart") throw new Error("Expected chart fixture.");
    chart.chart = {
      type: "bubble",
      source: {
        kind: "pivotTableResult",
        pivotTableId: "unresolved-ordinary-source",
        orientation: "columns",
      },
    };
    fixture.document.sheetObjects = chartDocument.sheetObjects;
    for (const object of Object.values(fixture.document.sheetObjects ?? {})) {
      object.sheetId = fixture.sheetId;
    }

    expect(() => SpreadsheetEngine.fromDocument(fixture.document, { persistence: null }))
      .not.toThrow();
  });

  it("retains the documented PivotChart range-override discard", () => {
    const fixture = createPivotFixture({ objects: true });
    const pivotChart = Object.values(fixture.document.sheetObjects ?? {})
      .find((object) => object.kind === "chart" && object.chart?.pivotChart);
    if (!pivotChart || pivotChart.kind !== "chart") throw new Error("Expected PivotChart.");
    pivotChart.chart!.categorySource = {
      sheetId: "discarded-missing-sheet",
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
    };
    pivotChart.chart!.series = [{
      sourceIndex: 0,
      valuesSource: {
        sheetId: "discarded-missing-sheet",
        range: { start: { row: 0, col: 1 }, end: { row: 2, col: 1 } },
      },
    }];

    expect(() => SpreadsheetEngine.fromDocument(fixture.document, { persistence: null }))
      .not.toThrow();
  });

  it("preflights named targets and sheet-object anchors against the effective grid", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const before = cloneDocument(engine.createWorkbookDocument());

    expect(engine.defineNamedRange("OutsideRange", {
      sheetId,
      start: { row: 4, col: 0 },
    })).toBe(false);
    expect(engine.defineNamedFormula("OutsideFormula", {
      baseSheetId: sheetId,
      baseCell: { row: 0, col: 4 },
      refersTo: "=1",
    })).toBe(false);
    expect(engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 4, col: 0 }, width: 200, height: 120 },
    })).toBeNull();
    expect(engine.createWorkbookDocument()).toEqual(before);

    const chart = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 1, col: 1 }, width: 200, height: 120 },
    });
    expect(chart?.id).toBe("sheet-object-1");
    expect(engine.updateSheetObjectAnchor(chart!.id, {
      cell: { row: 0, col: 4 },
      width: 200,
      height: 120,
    })).toBeNull();
    expect(engine.getSheetObject(chart!.id)?.anchor.cell).toEqual({ row: 1, col: 1 });
  });

  it("preflights slicer anchors before consuming a sheet-object id", () => {
    const fixture = createPivotFixture();
    const engine = SpreadsheetEngine.fromDocument(fixture.document, { persistence: null });
    const fieldId = `${fixture.sourceId}:field:1`;

    expect(engine.createPivotSlicerSheetObject(fixture.sheetId, {
      anchor: { cell: { row: ROWS, col: 4 }, width: 200, height: 120 },
      fieldId,
      pivotTableId: fixture.pivotTableIds[0],
    })).toBeNull();
    expect(engine.createPivotSlicerSheetObject(fixture.sheetId, {
      anchor: { cell: { row: 4, col: 4 }, width: 200, height: 120 },
      fieldId,
      pivotTableId: fixture.pivotTableIds[0],
    })?.id).toBe("sheet-object-1");
  });

  it("rejects a missing-sheet DV range source unless it is explicitly broken", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const target = [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }];
    const missingSource = {
      kind: "range" as const,
      sheetId: "missing-sheet",
      range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    };

    expect(engine.addListDataValidationRule(sheetId, {
      ranges: target,
      source: missingSource,
    })).toBeNull();
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: target,
      source: { ...missingSource, broken: { code: "deletedRange" } },
    })).toBe("dv-1");
    expect(() => SpreadsheetEngine.fromDocument(
      engine.createWorkbookDocument(),
      { persistence: null },
    )).not.toThrow();

    for (const broken of [
      { code: "bogus" },
      "deletedRange",
      { code: "deletedRange", extra: true },
    ]) {
      const malformed = cloneDocument(engine.createWorkbookDocument());
      const malformedRule = malformed.sheets[sheetId]!.dataValidationRules![0]!;
      if (
        malformedRule.condition.kind !== "list"
        || malformedRule.condition.source.kind !== "range"
      ) throw new Error("Expected range-list validation.");
      malformedRule.condition.source.broken = broken as never;
      expectConstructionRejected(malformed);
    }

    const nonBroken = cloneDocument(engine.createWorkbookDocument());
    const rule = nonBroken.sheets[sheetId]!.dataValidationRules![0]!;
    if (rule.condition.kind !== "list" || rule.condition.source.kind !== "range") {
      throw new Error("Expected range-list validation.");
    }
    delete rule.condition.source.broken;
    expectConstructionRejected(nonBroken);
  });

  it("keeps duplicated PivotTable ids synchronized with later creation", () => {
    const fixture = createPivotFixture();
    const engine = SpreadsheetEngine.fromDocument(fixture.document, { persistence: null });
    const copiedSheetId = engine.duplicateSheet(fixture.sheetId);
    expect(copiedSheetId).not.toBeNull();
    expect(Object.keys(engine.getPivotTables()).sort()).toEqual([
      "pivot-table-1",
      "pivot-table-2",
      "pivot-table-3",
      "pivot-table-4",
    ]);

    const next = engine.createPivotTable({
      sourceId: fixture.sourceId,
      sheetId: fixture.sheetId,
      anchor: { row: 35, col: 0 },
      name: "Later report",
      definition: {
        rowFieldIds: [`${fixture.sourceId}:field:1`],
        columnFieldIds: [],
        filters: [],
        measures: [],
      },
    });
    expect(next).toMatchObject({ ok: true, pivotTable: { id: "pivot-table-5" } });
    expect(Object.keys(engine.getPivotTables())).toHaveLength(5);
  });

  it("fails duplicateSheet atomically when its PivotTable id batch is exhausted", () => {
    const fixture = createPivotFixture();
    const remappedIds = [
      `pivot-table-${Number.MAX_SAFE_INTEGER - 3}`,
      `pivot-table-${Number.MAX_SAFE_INTEGER - 2}`,
    ];
    const pivotTables = fixture.document.pivotTables!;
    for (let index = 0; index < fixture.pivotTableIds.length; index += 1) {
      const previousId = fixture.pivotTableIds[index]!;
      const nextId = remappedIds[index]!;
      const pivotTable = pivotTables[previousId]!;
      delete pivotTables[previousId];
      pivotTable.id = nextId;
      pivotTables[nextId] = pivotTable;
    }
    const engine = SpreadsheetEngine.fromDocument(fixture.document, { persistence: null });
    const before = cloneDocument(engine.createWorkbookDocument());

    expect(() => engine.duplicateSheet(fixture.sheetId)).toThrow(RangeError);
    expect(engine.createWorkbookDocument()).toEqual(before);
    const next = engine.createPivotTable({
      sourceId: fixture.sourceId,
      sheetId: fixture.sheetId,
      anchor: { row: 35, col: 0 },
      name: "Final safe report",
      definition: {
        rowFieldIds: [`${fixture.sourceId}:field:1`],
        columnFieldIds: [],
        filters: [],
        measures: [],
      },
    });
    expect(next).toMatchObject({
      ok: true,
      pivotTable: { id: `pivot-table-${Number.MAX_SAFE_INTEGER - 1}` },
    });
    expect(engine.addSheet()).toBe("sheet_2");
  });
});
