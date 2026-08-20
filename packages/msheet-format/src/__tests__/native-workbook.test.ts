import { describe, expect, it } from "vitest";
import everydayWorkbookFixture from "../../test-data/golden/everyday-workbook.msheet?raw";
import {
  NativeWorkbookFormatError,
  NATIVE_WORKBOOK_FORMAT,
  NATIVE_WORKBOOK_VERSION,
  parseNativeWorkbook,
  serializeNativeWorkbook,
} from "../index";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type WorkbookDocument,
} from "@msheet/workbook";

function createRichWorkbook(): SpreadsheetEngine {
  const engine = new SpreadsheetEngine({
    cols: 16,
    currencySymbol: "€",
    dateOrderPreference: "dmy",
    decimalSeparator: ",",
    functionLanguage: "en",
    locale: "fr-FR",
    persistence: null,
    rows: 40,
    thousandsSeparator: " ",
  });
  const dataSheetId = engine.getState().sheetOrder[0]!;
  const reportSheetId = engine.addSheet();
  [
    ["Region", "Product", "Sales"],
    ["East", "Apples", "10"],
    ["East", "Pears", "20"],
    ["West", "Apples", "5"],
  ].forEach((values, row) => {
    values.forEach((value, col) => engine.setCellInput(dataSheetId, row, col, value));
  });
  engine.setCellInput(dataSheetId, 0, 4, "=C2+C3+C4");
  engine.defineNamedRange("SalesData", {
    sheetId: dataSheetId,
    start: { row: 0, col: 0 },
    end: { row: 3, col: 2 },
  });
  const table = engine.createTableFromRange(dataSheetId, {
    topLeft: { row: 0, col: 0 },
    bottomRight: { row: 3, col: 2 },
  }, { name: "Orders" });
  if (!table) throw new Error("Expected table creation.");
  engine.setFilterTargetColumnCriterion(
    { kind: "table", sheetId: dataSheetId, tableId: table.id },
    0,
    { type: "equals", value: "East" },
  );
  engine.addConditionalFormatRule(dataSheetId, {
    ranges: [{ start: { row: 1, col: 2 }, end: { row: 3, col: 2 } }],
    condition: { type: "cellValue", operator: "greaterThan", value: 9 },
    format: { bgColor: "#dcfce7" },
  });
  engine.setWorksheetPrintSettings(dataSheetId, {
    orientation: "landscape",
    paperSize: { kind: "preset", id: "a4" },
    printGridlines: true,
    scaling: { kind: "fit-width" },
    printArea: [{ start: { row: 0, col: 0 }, end: { row: 8, col: 3 } }],
    manualRowBreaks: [4, 8],
    manualColumnBreaks: [2],
    repeatRows: { start: 0, end: 1 },
    repeatColumns: { start: 0, end: 0 },
    headerFooter: {
      header: { left: { kind: "sheet-name" }, right: { kind: "date" } },
      footer: { center: { kind: "page-number" } },
    },
  });
  engine.createChartSheetObject(dataSheetId, {
    anchor: { cell: { row: 6, col: 1 }, width: 420, height: 240 },
    chart: {
      source: {
        kind: "range",
        orientation: "columns",
        sheetId: dataSheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
      },
      type: "column",
    },
    title: "Sales by region",
  });

  const sourceId = "native-pivot-source";
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
    sheetId: dataSheetId,
  }));
  const pivot = engine.createPivotTable({
    anchor: { row: 2, col: 0 },
    definition: {
      columnFieldIds: [`${sourceId}:field:2`],
      filters: [],
      measures: [{
        caption: "Sum of Sales",
        id: "sales-sum",
        sourceFieldId: `${sourceId}:field:3`,
        summarizeBy: "sum",
      }],
      rowFieldIds: [`${sourceId}:field:1`],
    },
    sheetId: reportSheetId,
    sourceId,
  });
  if (!pivot.ok) throw new Error("Expected PivotTable creation.");
  engine.rememberCustomColor("#123456");
  return engine;
}

describe("native workbook format", () => {
  it("keeps the everyday-workbook golden fixture readable and canonically serializable", () => {
    const parsed = parseNativeWorkbook(everydayWorkbookFixture);
    const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(parsed.envelope).toMatchObject({
      format: NATIVE_WORKBOOK_FORMAT,
      version: NATIVE_WORKBOOK_VERSION,
    });
    expect(sheet.cells["2,1"]).toMatchObject({
      input: "=B2*2",
      source: { kind: "formula" },
    });
    expect(sheet.dataValidationRules).toEqual([
      expect.objectContaining({
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
        condition: expect.objectContaining({
          kind: "list",
          source: { kind: "literal", values: ["North", "South"] },
        }),
      }),
    ]);
    expect(sheet.printSettings).toMatchObject({
      orientation: "landscape",
      paperSize: { kind: "preset", id: "a4" },
      printArea: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 1 } }],
      printGridlines: true,
    });

    const reparsed = parseNativeWorkbook(serializeNativeWorkbook(parsed.state));
    expect(reparsed.state).toEqual(parsed.state);
  });

  it("round-trips durable embedded image objects", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const state = engine.createPersistedState();
    const sheetId = state.sheetOrder[0]!;
    state.sheetObjects = {
      "image-1": {
        id: "image-1",
        kind: "image",
        name: "Logo",
        sheetId,
        anchor: {
          cell: { row: 1, col: 2 },
          offsetX: 3,
          offsetY: 4,
          width: 120,
          height: 80,
        },
        zIndex: 1,
        image: {
          contentType: "image/png",
          data: "iVBORw0KGgo=",
          description: "Company logo",
        },
      },
    };

    const parsed = parseNativeWorkbook(serializeNativeWorkbook(state));

    expect(parsed.state.sheetObjects).toEqual(state.sheetObjects);
  });

  it("round-trips bubble chart references without loss", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const state = engine.createPersistedState();
    const sheetId = state.sheetOrder[0]!;
    state.sheetObjects = {
      "bubble-1": {
        id: "bubble-1",
        kind: "chart",
        name: "Bubble chart",
        sheetId,
        anchor: {
          cell: { row: 1, col: 4 },
          offsetX: 0,
          offsetY: 0,
          width: 420,
          height: 260,
        },
        zIndex: 1,
        chart: {
          type: "bubble",
          source: {
            kind: "range",
            sheetId,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
            orientation: "columns",
          },
          series: [{
            sourceIndex: 0,
            valuesSource: {
              sheetId,
              range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
            },
            xValuesSource: {
              sheetId,
              range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
            },
            bubbleSizeSource: {
              sheetId,
              range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
            },
          }],
        },
      },
    };

    const parsed = parseNativeWorkbook(serializeNativeWorkbook(state));

    expect(parsed.state.sheetObjects).toEqual(state.sheetObjects);
  });

  it("round-trips conditional-format icon sets without loss", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const state = engine.createPersistedState();
    const sheet = state.sheets[state.sheetOrder[0]!]!;
    sheet.conditionalFormats = [{
      id: "icon-set",
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 9, col: 0 } }],
      priority: 0,
      condition: {
        type: "iconSet",
        iconSet: "3TrafficLights1",
        thresholds: [
          { type: "percent", value: 33 },
          {
            type: "formula",
            value: { kind: "formula", formula: "=PERCENTILE(A1:A10,0.67)" },
            inclusive: false,
          },
        ],
        reverse: true,
        showValue: false,
      },
      format: {},
    }];

    expect(parseNativeWorkbook(serializeNativeWorkbook(state)).state).toEqual(state);
  });

  it("round-trips the complete persistence document through a versioned envelope", () => {
    const engine = createRichWorkbook();
    const text = serializeNativeWorkbook(engine.createPersistedState());
    const parsed = parseNativeWorkbook(text);
    const restored = new SpreadsheetEngine({
      persistence: {
        load: () => parsed.state,
        save: () => {},
      },
    });

    expect(parsed.envelope).toMatchObject({
      format: NATIVE_WORKBOOK_FORMAT,
      version: NATIVE_WORKBOOK_VERSION,
    });
    expect(parsed.migratedFromVersion).toBeNull();
    expect(Object.keys(parsed.state.namedRanges ?? {})).toContain("SALESDATA");
    expect(Object.values(parsed.state.tables ?? {})).toHaveLength(1);
    expect(Object.values(parsed.state.pivotSources ?? {})).toHaveLength(1);
    expect(Object.values(parsed.state.pivotTables ?? {})).toHaveLength(1);
    expect(Object.values(parsed.state.sheetObjects ?? {})).toHaveLength(1);
    expect(parsed.state.sheets[parsed.state.sheetOrder[0]!]!.conditionalFormats).toHaveLength(1);
    expect(parsed.state.sheets[parsed.state.sheetOrder[0]!]!.printSettings).toMatchObject({
      orientation: "landscape",
      printGridlines: true,
      scaling: { kind: "fit-width" },
      printArea: [{ start: { row: 0, col: 0 }, end: { row: 8, col: 3 } }],
      manualRowBreaks: [4, 8],
      manualColumnBreaks: [2],
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 0 },
      headerFooter: {
        header: { left: { kind: "sheet-name" }, right: { kind: "date" } },
        footer: { center: { kind: "page-number" } },
      },
    });
    expect(restored.getSettings()).toMatchObject({
      currencySymbol: "€",
      locale: "fr-FR",
    });
    expect(restored.getCustomColors()).toEqual(["#123456"]);
    expect(serializeNativeWorkbook(restored.createPersistedState())).toBe(text);
  });

  it("returns a detached persistence snapshot", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Original");

    const state = engine.createPersistedState();
    state.sheets[sheetId]!.cells["0,0"]!.input = "Changed outside";
    state.sheetOrder.push("not-a-sheet");

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("Original");
    expect(engine.getState().sheetOrder).toEqual([sheetId]);
  });

  it("migrates the legacy version-zero envelope", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const state = engine.createPersistedState();
    const parsed = parseNativeWorkbook(JSON.stringify({
      format: NATIVE_WORKBOOK_FORMAT,
      version: 0,
      workbook: state,
    }));

    expect(parsed.migratedFromVersion).toBe(0);
    expect(parsed.envelope.version).toBe(NATIVE_WORKBOOK_VERSION);
    expect(parsed.state).toEqual(state);
  });

  it.each([
    ["invalid-json", "{"],
    ["invalid-envelope", JSON.stringify({ version: 1, document: {} })],
    ["unsupported-version", JSON.stringify({ format: "msheet", version: 99, document: {} })],
    ["invalid-document", JSON.stringify({ format: "msheet", version: 1, document: {} })],
  ] as const)("rejects %s files with a typed error", (code, text) => {
    expect(() => parseNativeWorkbook(text)).toThrowError(NativeWorkbookFormatError);
    try {
      parseNativeWorkbook(text);
    } catch (error) {
      expect(error).toMatchObject({ code });
    }
  });

  it("rejects mismatched sheet metadata before returning a document", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const state = engine.createPersistedState() as WorkbookDocument;
    state.sheetOrder.push("missing-sheet");

    expect(() => serializeNativeWorkbook(state)).toThrowError(
      /sheets and sheetOrder must contain the same sheet ids/i,
    );
  });

  it("accepts legacy visible sheets and rejects invalid visibility documents", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const firstSheetId = engine.getState().sheetOrder[0]!;
    const secondSheetId = engine.addSheet();
    const legacyState = engine.createPersistedState();
    delete legacyState.sheets[firstSheetId]!.visibility;
    delete legacyState.sheets[secondSheetId]!.visibility;

    expect(() => serializeNativeWorkbook(legacyState)).not.toThrow();
    const restoredLegacy = new SpreadsheetEngine({
      persistence: {
        load: () => legacyState,
        save: () => {},
      },
    });
    expect(restoredLegacy.getSheetVisibility(firstSheetId)).toBe("visible");
    expect(restoredLegacy.createPersistedState().sheets[firstSheetId]?.visibility)
      .toBe("visible");

    const invalidVisibility = engine.createPersistedState();
    (invalidVisibility.sheets[firstSheetId] as { visibility?: string }).visibility = "very-hidden";
    expect(() => serializeNativeWorkbook(invalidVisibility)).toThrowError(
      /invalid visibility metadata/i,
    );

    const allHidden = engine.createPersistedState();
    allHidden.sheets[firstSheetId]!.visibility = "hidden";
    allHidden.sheets[secondSheetId]!.visibility = "hidden";
    expect(() => serializeNativeWorkbook(allHidden)).toThrowError(
      /at least one visible worksheet/i,
    );
  });

  it("defaults legacy gridline visibility and validates native worksheet metadata", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const legacyState = engine.createPersistedState();
    delete legacyState.sheets[sheetId]!.showGridlines;

    const restoredLegacy = new SpreadsheetEngine({
      persistence: {
        load: () => parseNativeWorkbook(serializeNativeWorkbook(legacyState)).state,
        save: () => {},
      },
    });
    expect(restoredLegacy.getSheetGridlinesVisibility(sheetId)).toBe(true);
    expect(restoredLegacy.createPersistedState().sheets[sheetId]?.showGridlines).toBe(true);

    expect(engine.setSheetGridlinesVisibility(sheetId, false)).toBe(true);
    const parsed = parseNativeWorkbook(serializeNativeWorkbook(engine.createPersistedState()));
    expect(parsed.state.sheets[sheetId]?.showGridlines).toBe(false);

    const invalidState = engine.createPersistedState();
    (invalidState.sheets[sheetId] as { showGridlines?: unknown }).showGridlines = "no";
    expect(() => serializeNativeWorkbook(invalidState)).toThrowError(
      /invalid gridline visibility metadata/i,
    );
  });

  it("accepts legacy missing tab colors and rejects invalid tab color metadata", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const legacyState = engine.createPersistedState();
    delete legacyState.sheets[sheetId]!.tabColor;
    expect(() => serializeNativeWorkbook(legacyState)).not.toThrow();

    const shorthandState = engine.createPersistedState();
    shorthandState.sheets[sheetId]!.tabColor = "#AbC";
    const restored = new SpreadsheetEngine({
      persistence: {
        load: () => parseNativeWorkbook(serializeNativeWorkbook(shorthandState)).state,
        save: () => {},
      },
    });
    expect(restored.getSheetTabColor(sheetId)).toBe("#aabbcc");
    expect(restored.createPersistedState().sheets[sheetId]?.tabColor).toBe("#aabbcc");

    const invalidState = engine.createPersistedState();
    invalidState.sheets[sheetId]!.tabColor = "cornflowerblue";
    expect(() => serializeNativeWorkbook(invalidState)).toThrowError(
      /invalid tab color metadata/i,
    );
  });

  it("accepts legacy missing outlines and rejects malformed outline metadata", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 20, cols: 10 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const legacyState = engine.createPersistedState();
    delete legacyState.sheets[sheetId]!.rowGroups;
    delete legacyState.sheets[sheetId]!.columnGroups;
    expect(() => serializeNativeWorkbook(legacyState)).not.toThrow();

    const crossing = engine.createPersistedState();
    crossing.sheets[sheetId]!.rowGroups = [
      { id: "row-1", start: 1, end: 4, collapsed: false },
      { id: "row-2", start: 3, end: 6, collapsed: false },
    ];
    expect(() => serializeNativeWorkbook(crossing)).toThrowError(
      /invalid row outline metadata/i,
    );

    const invalidCollapse = engine.createPersistedState();
    (invalidCollapse.sheets[sheetId] as unknown as {
      rowGroups: unknown[];
    }).rowGroups = [{ id: "row-1", start: 1, end: 3, collapsed: "yes" }];
    expect(() => serializeNativeWorkbook(invalidCollapse)).toThrowError(
      /invalid row outline metadata/i,
    );
  });

  it("rejects invalid protection and threaded-comment metadata", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Target");
    engine.setCellProtection(sheetId, [{ row: 0, col: 0 }], {
      locked: false,
      hiddenFormula: true,
    });
    engine.setWorksheetProtection(sheetId, {
      permissions: { formatCells: true },
    });

    const invalidPermission = engine.createWorkbookDocument();
    (invalidPermission.sheets[sheetId]!.protection!.permissions as unknown as Record<string, unknown>)
      .formatCells = "yes";
    expect(() => serializeNativeWorkbook(invalidPermission)).toThrowError(
      /permissions must be booleans/i,
    );

    const invalidCell = engine.createWorkbookDocument();
    (invalidCell.sheets[sheetId]!.cells["0,0"]!.format as unknown as Record<string, unknown>)
      .locked = "yes";
    expect(() => serializeNativeWorkbook(invalidCell)).toThrowError(
      /invalid protection formatting/i,
    );

    const invalidThread = engine.createWorkbookDocument();
    invalidThread.sheets[sheetId]!.cells["0,0"]!.commentThread = {
      persons: [{
        id: "11111111-1111-4111-8111-111111111111",
        displayName: "Ada",
      }],
      comments: [{
        id: "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb",
        parentId: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
        personId: "11111111-1111-4111-8111-111111111111",
        createdAt: "2026-08-19T10:00:00.000Z",
        text: "Orphan reply",
      }],
    };
    expect(() => serializeNativeWorkbook(invalidThread)).toThrowError(/comment thread/i);
  });
});
