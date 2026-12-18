import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createCodecTableSeed, createCodecFilterSeed} from "./fixtures/codec-table-seeds";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import { getCellBorderStyle } from "@msheet/core/borders";
import {
  createOoxmlPackage,
  readOoxmlArchive,
  readOoxmlPackageGraph,
  writeOoxmlArchive,
} from "@msheet/ooxml";
import { afterEach, describe, expect, it} from "vitest";
import {
  parseXlsxWorkbook,
  serializeXlsxWorkbook,
} from "../index";
import {
  decodeXlsxCoreWorkbook,
  encodeXlsxCoreWorkbook,
  XlsxWorkbookFormatError,
  type XlsxCoreWorkbookRecord,
} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter, serializeRuntimeXlsxWorkbook, parseRuntimeXlsxWorkbook} from "../runtime";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {createEmptyCodecDocument} from "./fixtures/codec-empty-document";
import {expectRuntimeAdapterParity, expectedOfficePalette} from "./fixtures/runtime-adapter-parity";
const runtimes: ReturnType<typeof createWorkbookRuntime>[] = [];
function createRuntime(options: Parameters<typeof createWorkbookRuntime>[0] = {}) {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  runtimes.push(runtime); return runtime;
}
async function commit(runtime: ReturnType<typeof createRuntime>, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result, JSON.stringify({command, result})).toMatchObject({status: "committed"});
}
async function loadRuntime(bytes: Uint8Array) {
  const imported = await parseRuntimeXlsxWorkbook(bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime); return loaded.runtime;
}
afterEach(() => {for (const runtime of runtimes.splice(0)) runtime.dispose();});

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

describe("XLSX workbook mapping", () => {
  it("does not silently retarget a legacy explicitly scoped named hyperlink on export", async () => {
    const state = createEmptyCodecDocument(), sheetId = state.sheetOrder[0]!;
    state.namedRanges = {
      PLACE: {name: "Place", sheetId, start: {row: 1, col: 2}, end: {row: 1, col: 2}, scope: {kind: "workbook"}},
      [`worksheet:${sheetId}:PLACE`]: {name: "Place", sheetId, start: {row: 3, col: 4}, end: {row: 3, col: 4}, scope: {kind: "worksheet", sheetId}},
    };
    state.sheets[sheetId]!.cells["0,0"] = {input: "", value: null, hyperlink: {kind: "namedRange", name: "Place", scope: {kind: "workbook"}}};
    const exported = await serializeXlsxWorkbook(state);
    expect(exported.warnings).toContainEqual(expect.objectContaining({code: "hyperlinks", message: expect.stringContaining("defined-name binding was not preserved")}));
    const imported = await parseXlsxWorkbook(exported.bytes);
    expect(imported.state.sheets[imported.state.sheetOrder[0]!]!.cells["0,0"]?.hyperlink).toMatchObject({kind: "range", range: {start: {row: 1, col: 2}}});
  });
  it("round-trips durable worksheet image objects through the XLSX boundary", async () => {
    const state = createEmptyCodecDocument();
    const sheetId = state.sheetOrder[0]!;
    state.sheetObjects = {
      "image-1": {
        id: "image-1",
        kind: "image",
        name: "Imported logo",
        sheetId,
        anchor: {
          cell: { row: 2, col: 3 },
          offsetX: 7,
          offsetY: 9,
          width: 144,
          height: 96,
        },
        zIndex: 4,
        image: {
          contentType: "image/png",
          data: "iVBORw0KGgo=",
          description: "Accessible logo description",
          title: "Logo",
        },
      },
    };

    const serialized = await serializeXlsxWorkbook(state);
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:67", serialized.bytes);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];
    const sourceImage = state.sheetObjects["image-1"]!;
    if (sourceImage.kind !== "image") throw new Error("Expected an image fixture.");

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored).toMatchObject({
      kind: "image",
      name: "Imported logo",
      anchor: sourceImage.anchor,
      zIndex: 1,
      image: sourceImage.image,
    });
  });

  it("rejects malformed durable worksheet image payloads", async () => {
    const state = createEmptyCodecDocument();
    const sheetId = state.sheetOrder[0]!;
    state.sheetObjects = {
      "image-1": {
        id: "image-1",
        kind: "image",
        name: "Broken image",
        sheetId,
        anchor: {
          cell: { row: 0, col: 0 },
          offsetX: 0,
          offsetY: 0,
          width: 100,
          height: 100,
        },
        zIndex: 1,
        image: {
          contentType: "image/png",
          data: "not base64",
        },
      },
    };

    await expect(serializeXlsxWorkbook(state)).rejects.toMatchObject({
      code: "invalid-file",
      message: expect.stringContaining("invalid base64 payload"),
    });
  });

  it("round-trips the durable custom-color palette through XLSX", async () => {
    const runtime = createRuntime();
    for (const color of ["#123456", "#ABCDEF", "#123456"]) await commit(runtime, {kind: "workbook.rememberColor", color});
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const stylesXml = new TextDecoder().decode(archive.parts.get("xl/styles.xml"));
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:124", serialized.bytes, [], true);

    expect(serialized.warnings).toEqual([]);
    expect(stylesXml).toContain(
      `<colors><mruColors><color rgb="FF123456"/><color rgb="FFABCDEF"/></mruColors></colors>`,
    );
    expect(parsed.warnings).toEqual([]);
    expect(parsed.state.customColors).toEqual(["#123456", "#abcdef"]);
  });

  it("round-trips durable worksheet tab colors through XLSX", async () => {
    const runtime = createRuntime(), sheetId = "sheet-1";
    await commit(runtime, {kind: "sheet.setTabColor", sheetId, color: " #AbC "});
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const worksheetXml = new TextDecoder().decode(
      archive.parts.get("xl/worksheets/sheet1.xml"),
    );
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:145", serialized.bytes, [], true);
    const parsedSheetId = parsed.state.sheetOrder[0]!;

    expect(serialized.warnings).toEqual([]);
    expect(worksheetXml).toContain('<sheetPr><tabColor rgb="FFAABBCC"/></sheetPr>');
    expect(parsed.warnings).toEqual([]);
    expect(parsed.state.sheets[parsedSheetId]?.tabColor).toBe("#aabbcc");

    const linkedWorksheetXml = worksheetXml.replace(
      'rgb="FFAABBCC"',
      'indexed="4" tint="0.5"',
    );
    const linkedPackage = createOoxmlPackage([
      ...[...archive.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", new TextEncoder().encode(linkedWorksheetXml)],
    ]);
    const linked = decodeXlsxCoreWorkbook(linkedPackage);
    expect(linked.workbook.sheets[0]?.tabColor).toBe("#7f7fff");
    expect(linked.warnings).toContainEqual({
      code: "custom-colors",
      message: "Indexed worksheet tab colors are imported as concrete RGB colors.",
      sheetName: "Sheet1",
    });

    const conflictingPackage = createOoxmlPackage([
      ...[...archive.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      [
        "xl/worksheets/sheet1.xml",
        new TextEncoder().encode(worksheetXml.replace(
          'rgb="FFAABBCC"',
          'rgb="FFAABBCC" indexed="4"',
        )),
      ],
    ]);
    expect(() => decodeXlsxCoreWorkbook(conflictingPackage))
      .toThrowError(/tab color defines multiple color sources/i);
  });

  it("round-trips threaded comments, replies, participants, mentions, and resolved state", async () => {
    const adaId = "11111111-1111-4111-8111-111111111111";
    const linId = "22222222-2222-4222-8222-222222222222";
    const rootId = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
    const replyId = "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb";
    const mentionId = "cccccccc-cccc-4ccc-8ccc-cccccccccccc";
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      commentPersons: [{
        id: adaId,
        displayName: "Ada",
        userId: "ada@example.com",
      }, {
        id: linId,
        displayName: "Lin",
        providerId: "Microsoft",
      }],
      sheets: [{
        name: "Review",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [{ row: 3, col: 2, value: { kind: "string", value: "Review target" } }],
        merges: [],
        threadedComments: [{
          row: 3,
          col: 2,
          id: rootId,
          personId: adaId,
          createdAt: "2026-08-19T10:00:00.000Z",
          text: "Ask Lin",
          done: true,
          mentions: [{
            id: mentionId,
            personId: linId,
            startIndex: 4,
            length: 3,
          }],
        }, {
          row: 3,
          col: 2,
          id: replyId,
          parentId: rootId,
          personId: linId,
          createdAt: "2026-08-19T10:05:00.000Z",
          text: "Reviewed",
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const personsXml = new TextDecoder().decode(pkg.parts.get("xl/persons/person.xml"));
    const commentsXml = new TextDecoder().decode(
      pkg.parts.get("xl/threadedComments/threadedComment1.xml"),
    );

    expect(graph.relationshipsBySource.get("xl/workbook.xml")?.relationships)
      .toContainEqual(expect.objectContaining({ type: expect.stringMatching(/\/person$/) }));
    expect(graph.relationshipsBySource.get("xl/worksheets/sheet1.xml")?.relationships)
      .toEqual([expect.objectContaining({ id: "rId1", type: expect.stringMatching(/\/threadedComment$/) })]);
    expect(personsXml).toContain(`id="{${adaId.toUpperCase()}}"`);
    expect(commentsXml).toContain(`parentId="{${rootId.toUpperCase()}}"`);
    expect(commentsXml).toContain("mentionpersonId=");
    expect(decoded.workbook).toEqual({...source, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true})), colorTheme: expectedOfficePalette, defaultFont: {family: "Calibri", size: 11, color: "#000000"}, defaultFontColor: "#000000"});
    expect(decoded.warnings).toEqual([]);

    const runtime = createRuntime(), sheetId = "sheet-1";
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 3, col: 2, input: "Review target"}]});
    const commentThread = {
      persons: source.commentPersons!.map((person) => ({ ...person })),
      comments: source.sheets[0]!.threadedComments!.map((comment) => ({
        id: comment.id,
        ...(comment.parentId ? { parentId: comment.parentId } : {}),
        personId: comment.personId,
        createdAt: comment.createdAt,
        text: comment.text,
        ...(comment.done !== undefined ? { done: comment.done } : {}),
        ...(comment.mentions ? { mentions: comment.mentions.map((mention) => ({ ...mention })) } : {}),
      })),
    };
    await commit(runtime, {kind: "cells.annotate", sheetId, writes: [{row: 3, col: 2, commentThread}]});
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:275", serialized.bytes, [], true);
    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(parsed.state.sheets["sheet-1"]?.cells["3,2"]?.commentThread)
      .toEqual(commentThread);
  });

  it("round-trips table semantics through PersistedState and warns only for active filters", async () => {
    const state = createCodecTableSeed(), sheetId = state.sheetOrder[0]!;
    const sourceTable = Object.values(state.tables!)[0]!;
    sourceTable.columns[2]!.calculatedFormula = "=[@Qty]*2";
    sourceTable.columns[1]!.total = {
      function: "none",
      customFormula: "=COUNTIF(SalesData[Qty],\">0\")",
    };

    const serialized = await serializeXlsxWorkbook(state);
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    const restoredTable = Object.values(parsed.state.tables ?? {})[0]!;
    const restoredSheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(restoredSheet.filters).toEqual({
      range: { start: { row: 0, col: 4 }, end: { row: 3, col: 5 } },
      criteria: {},
    });
    expect(restoredTable).toMatchObject({
      name: "SalesData",
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
      hasHeaders: true,
      showTotals: true,
      style: { showFilterButtons: true, bandedRows: true },
    });
    expect(restoredTable.columns[2]).toMatchObject({
      calculatedFormula: "=[@Qty]*2",
      total: { function: "sum" },
    });
    expect(restoredTable.columns[1]?.total).toEqual({
      function: "none",
      customFormula: "=COUNTIF(SalesData[Qty],\">0\")",
    });
    expect(parsed.warnings).toEqual([]);

    state.sheets[sheetId]!.filters!.criteria[4] = { type: "equals", value: "Tea" };
    state.sheets[sheetId]!.filters!.sort = { kind: "value", col: 5, order: "desc" };
    sourceTable.filter = {
      criteria: { 0: { type: "equals", value: "Tea" } },
      sort: { kind: "value", col: 2, order: "asc" },
    };
    const filtered = await serializeXlsxWorkbook(state);
    const reparsed = await parseXlsxWorkbook(filtered.bytes);
    const reparsedSheet = reparsed.state.sheets[reparsed.state.sheetOrder[0]!]!;
    const reparsedTable = Object.values(reparsed.state.tables ?? {})[0]!;
    expect(filtered.warnings).toEqual([]);
    expect(reparsed.warnings).toEqual([]);
    expect(reparsedSheet.filters?.criteria).toEqual({}); // Column E has no Tea body cell.
    expect(reparsedSheet.filters?.sort).toEqual({ kind: "value", col: 5, order: "desc" });
    expect(reparsedTable.filter).toEqual({
      criteria: { 0: { type: "equals", value: "Tea" } },
      sort: { kind: "value", col: 2, order: "asc" },
    });
    // The raw mapping fixture above intentionally omitted its custom total cell.
    // Compare coherent totals while retaining actual calculated-column overrides.
    state.sheets[sheetId]!.cells["3,1"] = {input: '=COUNTIF(SalesData[Qty],">0")',
      value: {kind: "number", value: 2}, source: {kind: "formula"}};
    // Runtime explicitly retains the unqualified total cell as an override of
    // its generated qualified formula. Export diagnoses replacing the underlying
    // definition; the full decoded document comparison still requires equality.
    await expectRuntimeAdapterParity("xlsx-codec.test:365", (await serializeXlsxWorkbook(state)).bytes, [{severity: "warning", code: "tables-and-filters",
      message: "A table total override was exported as the current cell content instead of its underlying total definition.", sheetName: "Sheet1"}]);
  });

  it("round-trips nested row and column outlines with collapsed state", async () => {
    const runtime = createRuntime({rows: 20, cols: 10}), sheetId = "sheet-1";
    await commit(runtime, {kind: "outline.create", sheetId, axis: "row", start: 1, end: 6, collapsed: false});
    await commit(runtime, {kind: "outline.create", sheetId, axis: "row", start: 2, end: 3, collapsed: true});
    await commit(runtime, {kind: "outline.create", sheetId, axis: "column", start: 1, end: 3, collapsed: true});
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const worksheetXml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:386", serialized.bytes, [], true);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(worksheetXml).toContain('outlineLevel="2"');
    expect(worksheetXml).toContain('collapsed="1"');
    expect(restored.rowGroups).toMatchObject([
      { start: 1, end: 6, collapsed: false },
      { start: 2, end: 3, collapsed: true },
    ]);
    expect(restored.columnGroups).toMatchObject([
      { start: 1, end: 3, collapsed: true },
    ]);
    expect(restored.hiddenRows).toEqual({});
    expect(restored.hiddenColumns).toEqual({});
  });

  it("round-trips value, wildcard, compound, date, and color filters and color sorts", async () => {
    const state = createCodecFilterSeed(), sheetId = state.sheetOrder[0]!;
    state.sheets[sheetId]!.filters = {
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 5 } },
      criteria: {
        0: { type: "oneOf", values: ["Tea", 2, true], includeBlank: true },
        1: { type: "contains", value: "a*b?" },
        2: {
          type: "compound",
          operator: "and",
          criteria: [
            { type: "greaterThan", value: 1 },
            { type: "lessThanOrEqual", value: 10 },
          ],
        },
        3: { type: "dateAfter", value: 45290 },
        4: { type: "color", target: "bgColor", color: "#ff0000" },
      },
      sort: { kind: "color", col: 5, target: "textColor", color: "#0000ff" },
    };
    state.sheets[sheetId]!.filteredRows = { 2: true };

    const serialized = await serializeXlsxWorkbook(state);
    await expectRuntimeAdapterParity("xlsx-codec.test:442", serialized.bytes);
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!.filters;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    // The generated E column has no own red fill; it is now lossy.
    expect(restored).toEqual({
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 5}},
      criteria: {
        0: {type: "oneOf", values: ["Tea", 2, true], includeBlank: true},
        1: {type: "contains", value: "a*b?"},
        2: {type: "compound", operator: "and", criteria: [{type: "greaterThan", value: 1}, {type: "lessThanOrEqual", value: 10}]},
        3: {type: "dateAfter", value: 45290},
      },
      sort: {kind: "color", col: 5, target: "textColor", color: "#0000ff"},
    });
    expect(parsed.state.sheets[parsed.state.sheetOrder[0]!]!.filteredRows).toEqual({ 2: true });
    expect(parsed.state.sheets[parsed.state.sheetOrder[0]!]!.hiddenRows).toEqual({});
  });

  it("round-trips supported conditional-format semantics through PersistedState", async () => {
    const state = createEmptyCodecDocument();
    const sheet = state.sheets[state.sheetOrder[0]!]!;
    const ranges = [{ start: { row: 0, col: 0 }, end: { row: 9, col: 0 } }];
    sheet.conditionalFormats = [
      {
        id: "value",
        ranges,
        priority: 0,
        stopIfTrue: true,
        condition: {
          type: "cellValue",
          operator: "greaterThan",
          value: { kind: "formula", formula: "=AVERAGE($A$1:$A$10)" },
        },
        format: {
          bold: true,
          italic: false,
          textColor: "#123456",
          bgColor: "#abcdef",
          align: "center",
          wrapStyle: "wrap",
          displayFormat: "0.00",
        },
      },
      {
        id: "text",
        ranges,
        priority: 1,
        condition: { type: "text", operator: "beginsWith", value: "Late" },
        format: { underline: true },
      },
      {
        id: "unique",
        ranges,
        priority: 2,
        condition: { type: "duplicateValues", operator: "unique" },
        format: { bgColor: "#fee2e2" },
      },
      {
        id: "average",
        ranges,
        priority: 3,
        condition: { type: "averageValues", operator: "atOrAboveAverage" },
        format: { textColor: "#166534" },
      },
      {
        id: "date",
        ranges,
        priority: 4,
        condition: { type: "date", operator: "thisMonth" },
        format: { bold: true },
      },
      {
        id: "scale",
        ranges,
        priority: 5,
        condition: {
          type: "colorScale",
          minColor: "#f8696b",
          min: { type: "number", value: 0 },
          midColor: "#ffeb84",
          mid: { type: "percentile", value: 50 },
          maxColor: "#63be7b",
          max: {
            type: "formula",
            value: { kind: "formula", formula: "=MAX($A$1:$A$10)" },
          },
        },
        format: {},
      },
      {
        id: "bar",
        ranges,
        priority: 6,
        condition: {
          type: "dataBar",
          color: "#5a8ac6",
          negativeColor: "#dc2626",
          axisColor: "#111827",
          max: { type: "percent", value: 90 },
          showValue: false,
        },
        format: {},
      },
      {
        id: "icons",
        ranges,
        priority: 7,
        condition: {
          type: "iconSet",
          iconSet: "3ArrowsGray",
          thresholds: [
            {
              type: "percentile",
              value: { kind: "formula", formula: "=$B$1" },
            },
            {
              type: "formula",
              value: { kind: "formula", formula: "=PERCENTILE($A$1:$A$10,0.67)" },
              inclusive: false,
            },
          ],
          reverse: true,
          showValue: false,
        },
        format: {},
      },
      {
        id: "exact-text",
        ranges,
        priority: 8,
        condition: { type: "text", operator: "equalTo", value: "On hold" },
        format: { italic: true },
      },
    ];

    const serialized = await serializeXlsxWorkbook(state);
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:573", serialized.bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored.conditionalFormats).toHaveLength(9);
    expect(restored.conditionalFormats?.map((rule) => rule.condition)).toEqual(
      sheet.conditionalFormats.map((rule) => rule.condition),
    );
    expect(restored.conditionalFormats?.[0]).toMatchObject({
      priority: 0,
      stopIfTrue: true,
      format: {
        bold: true,
        italic: false,
        textColor: "#123456",
        bgColor: "#abcdef",
        align: "center",
        wrapStyle: "wrap",
        displayFormat: "0.00",
      },
    });
  });

  it("normalizes formula-text and absolute-date rules to equivalent XLSX expressions", async () => {
    const state = createEmptyCodecDocument();
    const sheet = state.sheets[state.sheetOrder[0]!]!;
    const ranges = [{ start: { row: 0, col: 0 }, end: { row: 4, col: 0 } }];
    sheet.conditionalFormats = [
      {
        id: "formula-text",
        ranges,
        priority: 0,
        condition: {
          type: "text",
          operator: "contains",
          value: { kind: "formula", formula: "=$B$1" },
        },
        format: { bgColor: "#fee2e2" },
      },
      {
        id: "formula-exact-text",
        ranges,
        priority: 1,
        condition: {
          type: "text",
          operator: "equalTo",
          value: { kind: "formula", formula: "=$B$2" },
        },
        format: { textColor: "#991b1b" },
      },
      {
        id: "date-is",
        ranges,
        priority: 2,
        condition: { type: "date", operator: "dateIs", value: 45_300 },
        format: { bold: true },
      },
      {
        id: "date-before-formula",
        ranges,
        priority: 3,
        condition: {
          type: "date",
          operator: "dateBefore",
          value: { kind: "formula", formula: "=MAX($B$1:$B$2)" },
        },
        format: { italic: true },
      },
    ];

    const serialized = await serializeXlsxWorkbook(state);
    await expectRuntimeAdapterParity("xlsx-codec.test:646", serialized.bytes);
    const archive = await readOoxmlArchive(serialized.bytes);
    const worksheetXml = new TextDecoder().decode(
      archive.parts.get("xl/worksheets/sheet1.xml"),
    );
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([{
      code: "conditional-formats",
      message: "Conditional formats without a matching standard XLSX rule type are exported as equivalent formula rules.",
      sheetName: "Sheet1",
    }]);
    expect(parsed.warnings).toEqual([]);
    expect(worksheetXml).toContain("NOT(ISERROR(SEARCH(($B$1),A1)))");
    expect(worksheetXml).toContain("LOWER(A1)=LOWER(($B$2))");
    expect(worksheetXml).toContain("INT(A1)=INT(45300)");
    expect(worksheetXml).toContain("INT(A1)&lt;INT((MAX($B$1:$B$2)))");
    expect(restored.conditionalFormats).toHaveLength(4);
    expect(restored.conditionalFormats?.every((rule) => rule.condition.type === "formula"))
      .toBe(true);
  });

  it("round-trips supported data-validation semantics through PersistedState", async () => {
    const runtime = createRuntime({rows: 30, cols: 8}), rulesSheetId = "sheet-1", lookupSheetId = "sheet-2";
    await commit(runtime, {kind: "sheet.rename", sheetId: rulesSheetId, name: "Rules"});
    await commit(runtime, {kind: "sheet.create", name: "Lookup Values"});
    for (const [sheetId, col] of [[rulesSheetId, 3], [lookupSheetId, 0]] as const) {
      await commit(runtime, {kind: "cells.write", sheetId, writes: ["Red", "Green", "Blue"].map((input, row) => ({row, col, input}))});
    }
    await commit(runtime, {kind: "name.setRange", name: "AllowedColors", sheetId: lookupSheetId, start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    const definitions: Extract<WorkbookCommand, {kind: "dataValidation.create"}>["definition"][] = [
      {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
        condition: {kind: "list", source: {kind: "literal", values: ["North", "South"]}}, invalidBehavior: "reject", allowBlank: false,
        inputMessage: {title: "Region", message: "Choose a region"}, errorMessage: {title: "Invalid", message: "Use a listed region"}},
      {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
        condition: {kind: "list", source: {kind: "reference", formula: "=$D$1:$D$3"}, formulaAnchor: {row: 1, col: 0}}, invalidBehavior: "warn", allowBlank: true},
      {ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}],
        condition: {kind: "list", source: {kind: "reference", formula: "='Lookup Values'!$A$1:$A$3"}, formulaAnchor: {row: 2, col: 0}}, invalidBehavior: "reject", allowBlank: true},
      {ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}],
        condition: {kind: "list", source: {kind: "namedRange", name: "AllowedColors"}}, invalidBehavior: "reject", allowBlank: true},
      {ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}],
        condition: {kind: "number", mode: "wholeNumber", operator: "between", operand: {kind: "literal", value: 1}, operand2: {kind: "literal", value: 10}}, invalidBehavior: "reject", allowBlank: true},
      {ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}],
        condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: "=AVERAGE($D$1:$D$3)"}, formulaAnchor: {row: 5, col: 0}}, invalidBehavior: "warn", allowBlank: true},
      {ranges: [{start: {row: 6, col: 0}, end: {row: 6, col: 0}}],
        condition: {kind: "number", mode: "date", operator: "greaterThanOrEqual", operand: {kind: "literal", value: 45000}}, invalidBehavior: "reject", allowBlank: true},
      {ranges: [{start: {row: 7, col: 0}, end: {row: 7, col: 0}}],
        condition: {kind: "number", mode: "time", operator: "lessThan", operand: {kind: "literal", value: 0.5}}, invalidBehavior: "reject", allowBlank: true},
      {ranges: [{start: {row: 8, col: 0}, end: {row: 8, col: 0}}],
        condition: {kind: "number", mode: "textLength", operator: "notBetween", operand: {kind: "literal", value: 2}, operand2: {kind: "literal", value: 20}}, invalidBehavior: "reject", allowBlank: true},
      {ranges: [{start: {row: 9, col: 0}, end: {row: 9, col: 0}}],
        condition: {kind: "customFormula", formula: "=MOD(A10,2)=0", formulaAnchor: {row: 9, col: 0}}, invalidBehavior: "reject", allowBlank: true},
    ];
    for (const definition of definitions) await commit(runtime, {kind: "dataValidation.create", sheetId: rulesSheetId, definition});
    const sourceRules = runtime.snapshot().document().sheets[rulesSheetId].dataValidationRules!;
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:760", serialized.bytes, [], true);
    const restoredRules = parsed.state.sheets[parsed.state.sheetOrder[0]!]!
      .dataValidationRules!;
    const projectRules = (
      rules: typeof sourceRules,
      _sheets: Readonly<Record<string, {readonly name: string}>>,
    ) => rules.map((rule) => ({
      ranges: rule.ranges,
      condition: rule.condition.kind === "list" && rule.condition.source.kind === "literal"
        ? {...rule.condition, values: rule.condition.source.values}
        : rule.condition,
      invalidBehavior: rule.invalidBehavior,
      allowBlank: rule.allowBlank,
      inputMessage: rule.inputMessage,
      errorMessage: rule.errorMessage,
    })).sort((left, right) => (
      left.ranges[0]!.start.row - right.ranges[0]!.start.row
      || left.ranges[0]!.start.col - right.ranges[0]!.start.col
    ));

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restoredRules).toHaveLength(sourceRules.length);
    expect(projectRules(restoredRules, parsed.state.sheets))
      .toEqual(projectRules(sourceRules, runtime.snapshot().document().sheets));
  });

  it("round-trips durable hyperlink targets without conflating display metadata and cell text", async () => {
    const runtime = createRuntime(), linksSheetId = "sheet-1", targetSheetId = "sheet-2";
    await commit(runtime, {kind: "sheet.rename", sheetId: linksSheetId, name: "Links"});
    await commit(runtime, {kind: "sheet.create", name: "Target Sheet"});
    await commit(runtime, {kind: "cells.write", sheetId: linksSheetId, writes: [
      {row: 0, col: 0, input: "Visible cell text"}, {row: 1, col: 0, input: "Range link"}, {row: 2, col: 0, input: "Named link"},
    ]});
    await commit(runtime, {kind: "name.setRange", name: "NamedTarget", sheetId: targetSheetId, start: {row: 4, col: 1}, end: {row: 4, col: 1}});
    await commit(runtime, {kind: "cells.annotate", sheetId: linksSheetId, writes: [
      {row: 0, col: 0, hyperlink: {kind: "external", target: "mailto:hello@example.com", tooltip: "Send mail", display: "Metadata display"}},
      {row: 1, col: 0, hyperlink: {kind: "range", sheetId: targetSheetId, range: {start: {row: 2, col: 2}, end: {row: 3, col: 3}}, tooltip: "Jump"}},
      {row: 2, col: 0, hyperlink: {kind: "namedRange", name: "NamedTarget"}},
    ]});
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:827", serialized.bytes, [], true);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored.cells["0,0"]).toMatchObject({
      input: "Visible cell text",
      hyperlink: {
        kind: "external",
        target: "mailto:hello@example.com",
        tooltip: "Send mail",
        display: "Metadata display",
      },
    });
    expect(restored.cells["1,0"]?.hyperlink).toEqual({
      kind: "range",
      sheetId: "sheet-2",
      range: { start: { row: 2, col: 2 }, end: { row: 3, col: 3 } },
      tooltip: "Jump",
    });
    expect(restored.cells["2,0"]?.hyperlink).toEqual({
      kind: "namedRange",
      name: "NamedTarget",
    });
  });

  it("round-trips durable note authors and text without changing cell content", async () => {
    const runtime = createRuntime(), sheetId = "sheet-1";
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Visible value"}]});
    await commit(runtime, {kind: "cells.annotate", sheetId, writes: [
      {row: 0, col: 0, note: {author: "Ada Lovelace", text: "Review this value.\nKeep the formula unchanged."}},
      {row: 4, col: 2, note: {author: "Grace Hopper", text: "Note on an otherwise empty cell"}},
    ]});
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:870", serialized.bytes, [], true);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored.cells["0,0"]).toMatchObject({
      input: "Visible value",
      note: {
        author: "Ada Lovelace",
        text: "Review this value.\nKeep the formula unchanged.",
      },
    });
    expect(restored.cells["4,2"]).toEqual({
      input: "",
      value: null,
      note: { author: "Grace Hopper", text: "Note on an otherwise empty cell" },
    });
  });

  it("round-trips durable worksheet print settings through the XLSX path", async () => {
    const runtime = createRuntime(), sheetId = "sheet-1";
    await commit(runtime, {kind: "sheet.setPrintSettings", sheetId, settings: {
      orientation: "landscape",
      paperSize: { kind: "preset", id: "legal" },
      margins: { kind: "preset", id: "narrow" },
      scaling: { kind: "fit-width" },
      printGridlines: true,
      printHeadings: true,
      printArea: [{ start: { row: 1, col: 1 }, end: { row: 20, col: 7 } }],
      manualRowBreaks: [8, 16],
      manualColumnBreaks: [4],
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 0 },
      headerFooter: {
        header: { center: { kind: "sheet-name" } },
        footer: {
          left: { kind: "text", text: "Internal & reviewed" },
          right: { kind: "page-number" },
        },
      },
    }});
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:915", serialized.bytes, [], true);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored.printSettings).toEqual(runtime.snapshot().document().sheets[sheetId].printSettings);
    expect(parsed.state.namedRanges?.["_XLNM.PRINT_AREA"]).toBeUndefined();
    expect(parsed.state.namedRanges?.["_XLNM.PRINT_TITLES"]).toBeUndefined();
  });

  it("round-trips durable worksheet and cell protection through the XLSX path", async () => {
    const runtime = createRuntime(), sheetId = "sheet-1";
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Editable input"}, {row: 1, col: 0, input: '=A1&" reviewed"'},
    ]});
    await commit(runtime, {kind: "cells.format", sheetId, writes: [
      {row: 0, col: 0, format: {locked: false}}, {row: 1, col: 0, format: {locked: true, hiddenFormula: true}},
    ]});
    await commit(runtime, {kind: "sheet.protect", sheetId, definition: {
      permissions: {
        ...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
        selectLockedCells: false,
        formatCells: true,
        sort: true,
        autoFilter: true,
      },
      editableRanges: [{
        name: "OpenInput",
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        access: { kind: "open" },
      }],
    }});
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:953", serialized.bytes, [], true);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored.protection).toEqual(runtime.snapshot().document().sheets[sheetId].protection);
    expect(restored.cells["0,0"]?.format).toMatchObject({ locked: false });
    expect(restored.cells["1,0"]?.format).toMatchObject({
      locked: true,
      hiddenFormula: true,
    });
  });

  it("round-trips checkbox validation through its explicit XLSX approximation", async () => {
    const runtime = createRuntime(), sheetId = "sheet-1";
    const overlongTitle = "T".repeat(33);
    const overlongMessage = "M".repeat(256);
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      condition: {kind: "boolean"},
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
      presentation: { kind: "checkbox" },
      invalidBehavior: "reject",
      allowBlank: true,
      inputMessage: { title: overlongTitle, message: overlongMessage },
    }});
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:981", serialized.bytes, [], true);

    expect(serialized.warnings).toEqual([{
      code: "data-validation",
      message: "Checkbox presentation is exported as TRUE/FALSE validation without an Excel cell control.",
      sheetName: "Sheet1",
    }, {
      code: "data-validation",
      message: "An overlong data-validation title or message was truncated for XLSX.",
      sheetName: "Sheet1",
    }]);
    expect(parsed.warnings).toEqual([]);
    expect(parsed.state.sheets[parsed.state.sheetOrder[0]!]?.dataValidationRules)
      .toMatchObject([{
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
        condition: { kind: "boolean" },
        presentation: { kind: "checkbox" },
        invalidBehavior: "reject",
        allowBlank: true,
        inputMessage: {
          title: "T".repeat(32),
          message: "M".repeat(255),
        },
      }]);
  });

  it("preserves an out-of-range date-formatted number as a numeric cell", async () => {
    for (const dateSystem of ["1900", "1904"] as const) {
      const workbook: XlsxCoreWorkbookRecord = {
        dateSystem,
        calculationMode: "automatic",
        fullCalculationOnLoad: true,
        styles: [{}, { numberFormat: "m/d/yyyy" }],
        sheets: [{
          name: "Large serial",
          visibility: "visible",
          showGridlines: true,
          frozenRows: 0,
          frozenColumns: 0,
          columns: [],
          rows: [],
          cells: [{
            row: 0,
            col: 0,
            styleIndex: 1,
            value: { kind: "number", value: 1e9 },
          }],
          merges: [],
        }],
      };

      const bytes = await writeOoxmlArchive(encodeXlsxCoreWorkbook(workbook));
      await expectRuntimeAdapterParity("xlsx-codec.test:1033", bytes);
      const parsed = await parseXlsxWorkbook(bytes);

      expect(parsed.warnings).toEqual([]);
      expect(parsed.state.sheets["sheet-1"]?.cells["0,0"]).toMatchObject({
        input: "1000000000",
        value: { kind: "number", value: 1e9 },
        source: { kind: "number" },
        format: { displayFormat: "m/d/yyyy" },
      });
    }
  });

  it("round-trips x14 data-bar negative and axis colors", async () => {
    const state = createEmptyCodecDocument();
    const sheet = state.sheets[state.sheetOrder[0]!]!;
    const ranges = [{ start: { row: 0, col: 0 }, end: { row: 9, col: 0 } }];
    sheet.conditionalFormats = [
      {
        id: "advanced-bar",
        ranges,
        priority: 0,
        condition: {
          type: "dataBar",
          color: "#5a8ac6",
          negativeColor: "#dc2626",
          axisColor: "#111827",
          showValue: false,
        },
        format: {},
      },
      {
        id: "negative-only",
        ranges,
        priority: 1,
        condition: {
          type: "dataBar",
          color: "#2563eb",
          negativeColor: "#f97316",
        },
        format: {},
      },
      {
        id: "axis-only",
        ranges,
        priority: 2,
        condition: {
          type: "dataBar",
          color: "#16a34a",
          axisColor: "#334155",
        },
        format: {},
      },
    ];

    const serialized = await serializeXlsxWorkbook(state);
    const archive = await readOoxmlArchive(serialized.bytes);
    const worksheetXml = new TextDecoder().decode(
      archive.parts.get("xl/worksheets/sheet1.xml"),
    );
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:1095", serialized.bytes);

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(worksheetXml.match(/<extLst>/g)).toHaveLength(4);
    expect(worksheetXml).toContain('<x14:negativeFillColor rgb="FFDC2626"/>');
    expect(worksheetXml).toContain('<x14:axisColor rgb="FF111827"/>');
    expect(parsed.state.sheets["sheet-1"]?.conditionalFormats?.map((rule) => rule.condition))
      .toEqual(sheet.conditionalFormats.map((rule) => rule.condition));

    const replaceWorksheet = (mutate: (xml: string) => string) => {
      const changed = mutate(worksheetXml);
      expect(changed).not.toBe(worksheetXml);
      return createOoxmlPackage([
        ...[...archive.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
        ["xl/worksheets/sheet1.xml", new TextEncoder().encode(changed)],
      ]);
    };
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace(
        "{00000000-0000-4000-8000-000000000001}",
        "{not-a-guid}",
      ),
    ))).toThrowError(/valid GUID/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace(
        /(<x14:conditionalFormatting>[\s\S]*?<\/x14:conditionalFormatting>)/,
        "$1$1",
      ),
    ))).toThrowError(/duplicate x14 conditional-format GUIDs/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace(
        /(<xm:sqref\b[^>]*>)A1:A10(<\/xm:sqref>)/,
        "$1A1:A9$2",
      ),
    ))).toThrowError(/targets a different range/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('rgb="FFDC2626"', 'rgb="not-rgb"'),
    ))).toThrowError(/invalid RGB color/i);

    const gradient = decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('gradient="0"', 'gradient="1"'),
    ));
    expect(gradient.workbook.sheets[0]?.conditionalFormats?.[0]?.condition)
      .toMatchObject({
        type: "dataBar",
        negativeColor: "#dc2626",
        axisColor: "#111827",
      });
    expect(gradient.warnings).toContainEqual(expect.objectContaining({
      code: "conditional-formats",
      sheetName: "Sheet1",
    }));
  });

  it("validates defined-name scope, uniqueness, names, and expressions", async () => {
    const emptyWorkbook: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Sheet1",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
      }],
    };
    const base = encodeXlsxCoreWorkbook(emptyWorkbook);
    const workbookXml = new TextDecoder().decode(base.parts.get("xl/workbook.xml"));
    const withWorkbookXml = (definedNamesXml: string) => createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/workbook.xml"),
      [
        "xl/workbook.xml",
        new TextEncoder().encode(workbookXml.replace(
          "<calcPr",
          `<definedNames>${definedNamesXml}</definedNames><calcPr`,
        )),
      ],
    ]);

    expect(() => decodeXlsxCoreWorkbook(withWorkbookXml(
      `<definedName name="Local" localSheetId="1">Sheet1!$A$1</definedName>`,
    ))).toThrowError(/missing local worksheet/i);
    expect(() => decodeXlsxCoreWorkbook(withWorkbookXml(
      `<definedName name="Rate"></definedName>`,
    ))).toThrowError(/no expression/i);
    const relativeBytes = await writeOoxmlArchive(withWorkbookXml(
      `<definedName name="Relative" localSheetId="0">Sheet1!A1</definedName>`,
    ));
    await expectRuntimeAdapterParity("xlsx-codec.test:1190", relativeBytes);
    const relative = await parseXlsxWorkbook(relativeBytes);
    expect(relative.state.namedRanges?.["worksheet:sheet-1:RELATIVE"]).toMatchObject({
      refersTo: "=Sheet1!A1",
      baseCell: { row: 0, col: 0 },
    });
    for (const xml of [
      `<definedName name="Local" localSheetId="1">Sheet1!$A$1</definedName>`,
      `<definedName name="Rate"></definedName>`,
      `<definedName name="Backwards">Sheet1!$B$2:$A$1</definedName>`,
      `<definedName name="Rate">0.2</definedName><definedName name="rate">0.3</definedName>`,
    ]) {
      const bytes = await writeOoxmlArchive(withWorkbookXml(xml));
      await expect(parseXlsxWorkbook(bytes)).rejects.toMatchObject({code: "invalid-file"});
      await expect(new RuntimeWorkbookXlsxAdapter().import(bytes)).rejects.toMatchObject({code: "invalid-file"});
    }
    const invalidNameBytes = await writeOoxmlArchive(withWorkbookXml(`<definedName name="A1">0.2</definedName>`));
    const invalidName = await parseXlsxWorkbook(invalidNameBytes);
    expect(invalidName.document.namedRanges).toEqual({});
    expect(invalidName.warnings).toEqual([{code: "named-ranges", message: "An invalid workbook defined name was not imported."}]);
    await expectRuntimeAdapterParity("xlsx-codec.test:1210", invalidNameBytes);
    const linkedBytes = await writeOoxmlArchive(
      encodeXlsxCoreWorkbook({
        ...emptyWorkbook,
        definedNames: [
          { name: "HiddenRate", expression: "0.2", hidden: true },
          { name: "_xlnm.Print_Area", expression: "Sheet1!$A$1" },
        ],
      }),
    );
    await expectRuntimeAdapterParity("xlsx-codec.test:1220", linkedBytes);
    const linkedMetadata = await parseXlsxWorkbook(linkedBytes);
    expect(linkedMetadata.state.namedRanges?.HIDDENRATE).toMatchObject({
      name: "HiddenRate",
      refersTo: "=0.2",
    });
    expect(linkedMetadata.state.namedRanges?.["_XLNM.PRINT_AREA"]).toBeUndefined();
    expect(linkedMetadata.warnings).toContainEqual(expect.objectContaining({ code: "named-ranges" }));
    const hugeBytes = await writeOoxmlArchive(encodeXlsxCoreWorkbook({...emptyWorkbook,
      definedNames: [{name: "Huge", expression: "Sheet1!$A$1:$XFD$1048576"}]}));
    await expect(parseXlsxWorkbook(hugeBytes)).rejects.toMatchObject({code: "file-too-large"});
    await expect(new RuntimeWorkbookXlsxAdapter().import(hugeBytes)).rejects.toMatchObject({code: "file-too-large"});
    expect(() => encodeXlsxCoreWorkbook({
      ...emptyWorkbook,
      definedNames: [
        { name: "Rate", expression: "0.2" },
        { name: "rate", expression: "0.3" },
      ],
    })).toThrowError(/duplicate defined names/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...emptyWorkbook,
      definedNames: [{ name: "A1", expression: "=0.2" }],
    })).toThrowError(/defined name is invalid/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...emptyWorkbook,
      definedNames: [{ name: "Rate", expression: "=0.2" }],
    })).toThrowError(/invalid expression/i);
  });

  it("round-trips durable range charts through the XLSX path", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Revenue"],
      [0, 2, "Cost"],
      [1, 0, "Jan"],
      [1, 1, "10"],
      [1, 2, "4"],
      [2, 0, "Feb"],
      [2, 1, "15"],
      [2, 2, "6"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1,
      name: "Revenue chart",
      anchor: {
        cell: { row: 1, col: 4 },
        offsetX: 8,
        offsetY: 12,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        type: "line",
        title: "Revenue and cost",
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          orientation: "columns",
        },
        legend: { position: "bottom", overlay: false },
        dataLabels: true,
        dataLabelOptions: { showValue: true, position: "center" },
        dataOptions: {
          blankCellMode: "connect",
          includeFilteredRows: false,
          includeHiddenColumns: false,
          includeHiddenRows: false,
        },
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:1296", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored).toMatchObject({
      kind: "chart",
      name: "Revenue chart",
      sheetId: "sheet-1",
      anchor: {
        cell: { row: 1, col: 4 },
        offsetX: 8,
        offsetY: 12,
        width: 420,
        height: 260,
      },
      chart: {
        type: "line",
        title: "Revenue and cost",
        source: {
          kind: "range",
          sheetId: "sheet-1",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          orientation: "columns",
        },
        categorySource: {
          sheetId: "sheet-1",
          range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
        },
        series: [{
          nameSource: { sheetId: "sheet-1", cell: { row: 0, col: 1 } },
          valuesSource: {
            sheetId: "sheet-1",
            range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
          },
        }, {
          nameSource: { sheetId: "sheet-1", cell: { row: 0, col: 2 } },
          valuesSource: {
            sheetId: "sheet-1",
            range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
          },
        }],
        legend: { position: "bottom", overlay: false },
        dataLabels: true,
        dataLabelOptions: {
          position: "center",
          showCategoryName: false,
          showLegendKey: false,
          showPercentage: false,
          showSeriesName: false,
          showValue: true,
        },
        dataOptions: {
          blankCellMode: "connect",
          includeFilteredRows: false,
          includeHiddenColumns: false,
          includeHiddenRows: false,
        },
      },
    });
  });

  it("round-trips numeric Scatter category fallback as numeric x-values", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "X"], [0, 1, "Y"],
      [1, 0, "1"], [1, 1, "10"],
      [2, 0, "2"], [2, 1, "20"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1, name: "Chart 1",
      anchor: {cell: { row: 0, col: 4 }, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {
        showTitle: true,
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          sheetId,
        },
        type: "scatter",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const chartXml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:1383", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([]);
    expect(chartXml).toContain("<c:scatterChart>");
    expect(chartXml).toContain("<c:xVal><c:numRef>");
    expect(chartXml).toContain("'Sheet1'!$A$2:$A$3");
    expect(chartXml).toContain('<c:pt idx="0"><c:v>1</c:v></c:pt>');
    expect(restored).toMatchObject({
      kind: "chart",
      chart: {
        type: "scatter",
        series: [{
          xValuesSource: {
            range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
          },
        }],
      },
    });
  });

  it("warns and omits Scatter charts whose fallback categories are non-numeric", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "Category"], [0, 1, "Y"],
      [1, 0, "North"], [1, 1, "10"],
      [2, 0, "South"], [2, 1, "20"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1, name: "Chart 1",
      anchor: {cell: { row: 0, col: 4 }, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {
        showTitle: true,
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          sheetId,
        },
        type: "scatter",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);

    expect(serialized.warnings).toEqual([{
      code: "charts",
      message: "A Scatter chart with non-numeric fallback categories was not exported because XLSX requires numeric x-values.",
      sheetName: "Sheet1",
    }]);
    expect(archive.parts.has("xl/charts/chart1.xml")).toBe(false);
  });

  it("round-trips bubble charts with independent X, Y, and size ranges", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "X"],
      [0, 1, "Y"],
      [0, 2, "Size"],
      [1, 0, "1"],
      [1, 1, "10"],
      [1, 2, "25"],
      [2, 0, "2"],
      [2, 1, "20"],
      [2, 2, "100"],
      [3, 0, "3"],
      [3, 1, "15"],
      [3, 2, "50"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1,
      name: "Bubble chart",
      anchor: {
        cell: { row: 1, col: 4 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        type: "bubble",
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
          orientation: "columns",
        },
        series: [{
          sourceIndex: 0,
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
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const chartXml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:1488", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([{
      code: "charts",
      message: "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.",
      sheetName: "Sheet1",
    }]);
    expect(parsed.warnings).toEqual([]);
    expect(chartXml).toContain("<c:bubbleChart>");
    expect(chartXml).toContain("<c:xVal><c:numRef>");
    expect(chartXml).toContain("<c:yVal><c:numRef>");
    expect(chartXml).toContain("<c:bubbleSize><c:numRef>");
    expect(restored).toMatchObject({
      kind: "chart",
      chart: {
        type: "bubble",
        series: [{
          valuesSource: {
            range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
          },
          xValuesSource: {
            range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
          },
          bubbleSizeSource: {
            range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
          },
        }],
      },
    });
  });

  it("does not promote numeric Bubble category labels to a missing X range", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "Category"],
      [0, 1, "Y"],
      [0, 2, "Size"],
      [1, 0, "101"],
      [1, 1, "10"],
      [1, 2, "25"],
      [2, 0, "202"],
      [2, 1, "20"],
      [2, 2, "100"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {sheetId, zIndex: 1,
      name: "Incomplete Bubble",
      anchor: {
        cell: { row: 1, col: 4 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        categorySource: {
          sheetId,
          range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
        },
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          orientation: "columns",
        },
        series: [{
          valuesSource: {
            sheetId,
            range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
          },
          bubbleSizeSource: {
            sheetId,
            range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
          },
        }],
        type: "bubble",
      },
    }});
    const object = Object.values(runtime.snapshot().document().sheetObjects)[0];
    if (!object || object.kind !== "chart") throw new Error("Expected a Bubble chart.");

    expect(runtime.snapshot().chartSeriesDefinitions(object.id)?.series[0].xValuesSource).toBeUndefined();
    expect(runtime.snapshot().chartData(object.id)?.series[0].points).toHaveLength(2);
    expect(runtime.snapshot().chartData(object.id)?.series[0].points.every(point => point.x === undefined)).toBe(true);

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:1574", serialized.bytes, [], true);

    expect(serialized.warnings).toEqual([{
      code: "charts",
      message: "A Bubble chart series without an x-values range was not exported.",
      sheetName: "Sheet1",
    }]);
    expect(archive.parts.has("xl/charts/chart1.xml")).toBe(false);
    expect(parsed.warnings).toEqual([]);
    expect(Object.values(parsed.state.sheetObjects ?? {})).toEqual([]);
  });

  it("preserves a Bubble series color through a colorless fill component", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "X"],
      [0, 1, "Y"],
      [0, 2, "Size"],
      [1, 0, "1"],
      [1, 1, "10"],
      [1, 2, "25"],
      [2, 0, "2"],
      [2, 1, "20"],
      [2, 2, "100"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1,
      name: "Colored Bubble",
      anchor: {
        cell: { row: 1, col: 4 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          orientation: "columns",
        },
        series: [{
          color: "#123456",
          style: { fill: { transparency: 0 } },
          valuesSource: {
            sheetId,
            range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
          },
          xValuesSource: {
            sheetId,
            range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
          },
          bubbleSizeSource: {
            sheetId,
            range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
          },
        }],
        type: "bubble",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const chartXml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:1640", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(chartXml).toContain('<a:srgbClr val="123456"/>');
    expect(restored).toMatchObject({
      kind: "chart",
      chart: {
        type: "bubble",
        series: [{ style: { fill: { color: "#123456" } } }],
      },
    });
  });

  it("preserves every headerless Bubble point without inferring a series name", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [1, 0, "1"],
      [1, 1, "10"],
      [1, 2, "25"],
      [2, 0, "2"],
      [2, 1, "20"],
      [2, 2, "100"],
      [3, 0, "3"],
      [3, 1, "30"],
      [3, 2, "225"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {sheetId, zIndex: Object.keys(runtime.snapshot().document().sheetObjects).length + 1,
      name: "Headerless Bubble",
      anchor: {
        cell: { row: 1, col: 4 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 1, col: 0 }, end: { row: 3, col: 2 } },
          orientation: "columns",
        },
        series: [{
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
        type: "bubble",
      },
    }});

    const firstExport = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const firstArchive = await readOoxmlArchive(firstExport.bytes);
    const firstChartXml = new TextDecoder().decode(
      firstArchive.parts.get("xl/charts/chart1.xml"),
    );
    const firstImport = await parseXlsxWorkbook(firstExport.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:1709", firstExport.bytes, [], true);
    const firstObject = Object.values(firstImport.state.sheetObjects ?? {})[0];
    if (firstObject?.kind !== "chart") throw new Error("Expected an imported Bubble chart.");
    const firstRestored = await loadRuntime(firstExport.bytes);

    expect(firstExport.warnings).toEqual([]);
    expect(firstImport.warnings).toEqual([]);
    expect(firstChartXml).not.toContain("<c:tx>");
    expect(firstRestored.snapshot().chartData(firstObject.id)).toMatchObject({
      categories: [{text: "1"}, {text: "2"}, {text: "3"}],
      series: [{points: [
        {y: {numericValue: 10}, x: {numericValue: 1}, bubbleSize: {numericValue: 25}},
        {y: {numericValue: 20}, x: {numericValue: 2}, bubbleSize: {numericValue: 100}},
        {y: {numericValue: 30}, x: {numericValue: 3}, bubbleSize: {numericValue: 225}},
      ]}],
    });

    const secondExport = await serializeRuntimeXlsxWorkbook(firstRestored.snapshot().document());
    const secondArchive = await readOoxmlArchive(secondExport.bytes);
    const secondChartXml = new TextDecoder().decode(
      secondArchive.parts.get("xl/charts/chart1.xml"),
    );
    const secondImport = await parseXlsxWorkbook(secondExport.bytes);
    const secondObject = Object.values(secondImport.state.sheetObjects ?? {})[0];
    if (secondObject?.kind !== "chart") throw new Error("Expected a re-imported Bubble chart.");
    const secondRestored = await loadRuntime(secondExport.bytes);

    expect(secondExport.warnings).toEqual([]);
    expect(secondImport.warnings).toEqual([]);
    expect(secondChartXml).not.toContain("<c:tx>");
    expect(secondRestored.snapshot().chartData(secondObject.id)).toMatchObject({
      categories: [{text: "1"}, {text: "2"}, {text: "3"}],
      series: [{points: [
        {y: {numericValue: 10}, x: {numericValue: 1}, bubbleSize: {numericValue: 25}},
        {y: {numericValue: 20}, x: {numericValue: 2}, bubbleSize: {numericValue: 100}},
        {y: {numericValue: 30}, x: {numericValue: 3}, bubbleSize: {numericValue: 225}},
      ]}],
    });
  });

  it("exports a headerless implicit Bubble source without inventing a name", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [1, 1, "1"],
      [1, 2, "10"],
      [1, 3, "25"],
      [2, 1, "2"],
      [2, 2, "20"],
      [2, 3, "100"],
      [3, 1, "3"],
      [3, 2, "30"],
      [3, 3, "225"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1,
      name: "Implicit headerless Bubble",
      anchor: {
        cell: { row: 1, col: 5 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 1, col: 1 }, end: { row: 3, col: 3 } },
          orientation: "columns",
        },
        type: "bubble",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const chartXml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:1791", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(chartXml).not.toContain("<c:tx>");
    expect(chartXml).toContain("'Sheet1'!$B$2:$B$4");
    expect(chartXml).toContain("'Sheet1'!$C$2:$C$4");
    expect(chartXml).toContain("'Sheet1'!$D$2:$D$4");
    expect(restored).toMatchObject({
      kind: "chart",
      chart: {
        type: "bubble",
        series: [{
          valuesSource: {
            range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
          },
          xValuesSource: {
            range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
          },
          bubbleSizeSource: {
            range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
          },
        }],
      },
    });
  });

  it("exports exact horizontal Bubble roles and preserves name precedence", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Cell name"}]});
    for (const [row, values] of [
      [1, ["1", "2", "3"]],
      [2, ["10", "20", "30"]],
      [3, ["25", "100", "225"]],
    ] as const) {
      for (const [index, input] of values.entries()) {
        await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: row, col: index + 1, input: input}]});
      }
    }
    const roles = {
      valuesSource: {
        sheetId,
        range: { start: { row: 2, col: 1 }, end: { row: 2, col: 3 } },
      },
      xValuesSource: {
        sheetId,
        range: { start: { row: 1, col: 1 }, end: { row: 1, col: 3 } },
      },
      bubbleSizeSource: {
        sheetId,
        range: { start: { row: 3, col: 1 }, end: { row: 3, col: 3 } },
      },
    } as const;
    await commit(runtime, {kind: "chart.create", definition: {sheetId, zIndex: Object.keys(runtime.snapshot().document().sheetObjects).length + 1,
      name: "Horizontal Bubble",
      anchor: {
        cell: { row: 5, col: 1 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        series: [{
          ...roles,
          name: "Literal name",
          nameSource: { sheetId, cell: { row: 0, col: 0 } },
        }, {
          ...roles,
          nameSource: { sheetId, cell: { row: 0, col: 0 } },
        }],
        type: "bubble",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const chartXml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:1872", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(chartXml).toContain("<c:v>Literal name</c:v>");
    expect(chartXml).toContain("'Sheet1'!$A$1");
    expect(chartXml).toContain("'Sheet1'!$B$2:$D$2");
    expect(chartXml).toContain("'Sheet1'!$B$3:$D$3");
    expect(chartXml).toContain("'Sheet1'!$B$4:$D$4");
    expect(restored).toMatchObject({
      kind: "chart",
      chart: {
        type: "bubble",
        series: [{ name: "Literal name" }, {
          nameSource: { sheetId: "sheet-1", cell: { row: 0, col: 0 } },
        }],
      },
    });
  });

  it("reports missing Bubble Y and size roles without synthesizing them", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "1"],
      [0, 1, "10"],
      [0, 2, "25"],
      [1, 0, "2"],
      [1, 1, "20"],
      [1, 2, "100"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    const xValuesSource = {
      sheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
    } as const;
    const valuesSource = {
      sheetId,
      range: { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
    } as const;
    const bubbleSizeSource = {
      sheetId,
      range: { start: { row: 0, col: 2 }, end: { row: 1, col: 2 } },
    } as const;
    for (const [name, series, col] of [
      ["Missing Y", { xValuesSource, bubbleSizeSource }, 4],
      ["Missing size", { xValuesSource, valuesSource }, 8],
    ] as const) {
      await commit(runtime, {kind: "chart.create", definition: {sheetId, zIndex: Object.keys(runtime.snapshot().document().sheetObjects).length + 1,
        name,
        anchor: {
          cell: { row: 0, col },
          offsetX: 0,
          offsetY: 0,
          width: 320,
          height: 220,
        },
        chart: {
        showTitle: true, series: [series], type: "bubble" },
      }});
    }

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);

    expect(serialized.warnings).toEqual([{
      code: "charts",
      message: "A Bubble chart series without a y-values range was not exported.",
      sheetName: "Sheet1",
    }, {
      code: "charts",
      message: "A Bubble chart series without a bubble-size range was not exported.",
      sheetName: "Sheet1",
    }]);
    expect([...archive.parts.keys()].some((name) => name.startsWith("xl/charts/")))
      .toBe(false);
  });

  it("resolves and re-exports source-less cross-sheet Bubble role formulas", async () => {
    const runtime = createRuntime();
    const ySheetId = "sheet-1";
    const xSheetId = "sheet-2";
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    const sizeSheetId = "sheet-3";
    await commit(runtime, {kind: "sheet.create", name: "Sheet3"});
    await commit(runtime, {kind: "sheet.rename", sheetId: ySheetId, name: "Y Data"});
    await commit(runtime, {kind: "sheet.rename", sheetId: xSheetId, name: "X Data"});
    await commit(runtime, {kind: "sheet.rename", sheetId: sizeSheetId, name: "Size Data"});
    for (const [row, x, y, size] of [
      [0, "1", "10", "25"],
      [1, "2", "20", "100"],
      [2, "3", "30", "225"],
    ] as const) {
      await commit(runtime, {kind: "cells.write", sheetId: xSheetId, writes: [{row: row, col: 0, input: x}]});
      await commit(runtime, {kind: "cells.write", sheetId: ySheetId, writes: [{row: row, col: 0, input: y}]});
      await commit(runtime, {kind: "cells.write", sheetId: sizeSheetId, writes: [{row: row, col: 0, input: size}]});
    }
    await commit(runtime, {kind: "chart.create", definition: {sheetId: ySheetId, zIndex: Object.keys(runtime.snapshot().document().sheetObjects).length + 1,
      name: "Cross-sheet Bubble",
      anchor: {
        cell: { row: 1, col: 3 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        series: [{
          valuesSource: {
            sheetId: ySheetId,
            range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
          },
          xValuesSource: {
            sheetId: xSheetId,
            range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
          },
          bubbleSizeSource: {
            sheetId: sizeSheetId,
            range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
          },
        }],
        type: "bubble",
      },
    }});

    const firstExport = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const firstArchive = await readOoxmlArchive(firstExport.bytes);
    const firstChartXml = new TextDecoder().decode(
      firstArchive.parts.get("xl/charts/chart1.xml"),
    );
    const firstImport = await parseXlsxWorkbook(firstExport.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:2000", firstExport.bytes, [], true);
    const firstObject = Object.values(firstImport.state.sheetObjects ?? {})[0];
    if (firstObject?.kind !== "chart") throw new Error("Expected an imported Bubble chart.");
    const firstRestored = await loadRuntime(firstExport.bytes);

    expect(firstExport.warnings).toEqual([]);
    expect(firstImport.warnings).toEqual([]);
    expect(firstChartXml).not.toContain("<c:tx>");
    expect(firstObject.chart?.source).toBeUndefined();
    expect(firstRestored.snapshot().chartData(firstObject.id)).toMatchObject({
      categories: [{text: "1"}, {text: "2"}, {text: "3"}],
      series: [{points: [
        {y: {numericValue: 10}, x: {numericValue: 1}, bubbleSize: {numericValue: 25}},
        {y: {numericValue: 20}, x: {numericValue: 2}, bubbleSize: {numericValue: 100}},
        {y: {numericValue: 30}, x: {numericValue: 3}, bubbleSize: {numericValue: 225}},
      ]}],
    });

    const secondExport = await serializeRuntimeXlsxWorkbook(firstRestored.snapshot().document());
    const secondArchive = await readOoxmlArchive(secondExport.bytes);
    const secondChartXml = new TextDecoder().decode(
      secondArchive.parts.get("xl/charts/chart1.xml"),
    );
    const secondImport = await parseXlsxWorkbook(secondExport.bytes);
    const secondObject = Object.values(secondImport.state.sheetObjects ?? {})[0];
    if (secondObject?.kind !== "chart") throw new Error("Expected a re-imported Bubble chart.");
    const secondRestored = await loadRuntime(secondExport.bytes);

    expect(secondExport.warnings).toEqual([]);
    expect(secondImport.warnings).toEqual([]);
    expect(secondChartXml).not.toContain("<c:tx>");
    expect(secondChartXml).toContain("'X Data'!$A$1:$A$3");
    expect(secondChartXml).toContain("'Y Data'!$A$1:$A$3");
    expect(secondChartXml).toContain("'Size Data'!$A$1:$A$3");
    expect(secondRestored.snapshot().chartData(secondObject.id)).toMatchObject({
      categories: [{text: "1"}, {text: "2"}, {text: "3"}],
      series: [{points: [
        {y: {numericValue: 10}, x: {numericValue: 1}, bubbleSize: {numericValue: 25}},
        {y: {numericValue: 20}, x: {numericValue: 2}, bubbleSize: {numericValue: 100}},
        {y: {numericValue: 30}, x: {numericValue: 3}, bubbleSize: {numericValue: 225}},
      ]}],
    });
  });

  it("exports a dual-origin Bubble name from its exact metadata sheet", async () => {
    const runtime = createRuntime();
    const sourceSheetId = "sheet-1";
    const roleSheetId = "sheet-2";
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "sheet.rename", sheetId: sourceSheetId, name: "Metadata"});
    await commit(runtime, {kind: "sheet.rename", sheetId: roleSheetId, name: "Roles"});
    for (const [row, col, input] of [
      [0, 0, "Label"], [0, 1, "X"], [0, 2, "Metadata Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"],
      [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId: sourceSheetId, writes: [{row, col, input}]});
    for (const [row, col, input] of [
      [0, 0, "3"], [1, 0, "4"],
      [0, 1, "30"], [1, 1, "40"],
      [0, 2, "300"], [1, 2, "400"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId: roleSheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {sheetId: sourceSheetId, zIndex: Object.keys(runtime.snapshot().document().sheetObjects).length + 1,
      name: "Dual-origin Bubble",
      anchor: {
        cell: { row: 4, col: 0 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        series: [{
          bubbleSizeSource: {
            range: { start: { row: 0, col: 2 }, end: { row: 1, col: 2 } },
            sheetId: roleSheetId,
          },
          sourceIndex: 1,
          valuesSource: {
            range: { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
            sheetId: roleSheetId,
          },
          xValuesSource: {
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
            sheetId: roleSheetId,
          },
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
          sheetId: sourceSheetId,
        },
        type: "bubble",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const chartXml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:2103", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(chartXml).toContain("'Metadata'!$C$1");
    expect(chartXml).toContain("'Roles'!$A$1:$A$2");
    expect(chartXml).toContain("'Roles'!$B$1:$B$2");
    expect(chartXml).toContain("'Roles'!$C$1:$C$2");
    expect(restored).toMatchObject({
      kind: "chart",
      chart: {
        series: [{
          nameSource: { cell: { row: 0, col: 2 }, sheetId: "sheet-1" },
          valuesSource: { sheetId: "sheet-2" },
        }],
        type: "bubble",
      },
    });
  });

  it("exports legacy Bubble styles by spec index when source indexes are duplicated", async () => {
    const runtime = createRuntime();
    const sourceSheetId = "sheet-1";
    const roleSheetId = "sheet-2";
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    for (const [row, col, input] of [
      [0, 0, "Label"], [0, 1, "X"], [0, 2, "Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"],
      [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId: sourceSheetId, writes: [{row, col, input}]});
    for (const [row, col, input] of [
      [0, 0, "1"], [1, 0, "2"],
      [0, 1, "10"], [1, 1, "20"],
      [0, 2, "100"], [1, 2, "200"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId: roleSheetId, writes: [{row, col, input}]});
    const roles = {
      bubbleSizeSource: {
        range: { start: { row: 0, col: 2 }, end: { row: 1, col: 2 } },
        sheetId: roleSheetId,
      },
      sourceIndex: 1,
      valuesSource: {
        range: { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
        sheetId: roleSheetId,
      },
      xValuesSource: {
        range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
        sheetId: roleSheetId,
      },
    };
    await commit(runtime, {kind: "chart.create", definition: {sheetId: sourceSheetId, zIndex: Object.keys(runtime.snapshot().document().sheetObjects).length + 1,
      name: "Styled Bubble",
      anchor: {
        cell: { row: 4, col: 0 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        series: [roles, roles],
        seriesStyles: [{
          fill: { color: "#111111" },
          line: { color: "#222222", width: 2 },
          marker: { shape: "square", size: 6 },
        }, {
          fill: { color: "#333333" },
          line: { color: "#444444", width: 4 },
          marker: { shape: "diamond", size: 10 },
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
          sheetId: sourceSheetId,
        },
        type: "bubble",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:2183", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(restored).toMatchObject({
      kind: "chart",
      chart: {
        series: [{
          style: {
            fill: { color: "#111111" },
            line: { color: "#222222", width: 2 },
          },
        }, {
          style: {
            fill: { color: "#333333" },
            line: { color: "#444444", width: 4 },
          },
        }],
        type: "bubble",
      },
    });
  });

  it("warns when explicit Bubble category labels are omitted during export", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "X"],
      [0, 1, "Y"],
      [0, 2, "Size"],
      [0, 3, "Label"],
      [1, 0, "1"],
      [1, 1, "10"],
      [1, 2, "25"],
      [1, 3, "North"],
      [2, 0, "2"],
      [2, 1, "20"],
      [2, 2, "100"],
      [2, 3, "South"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1,
      name: "Explicit Bubble labels",
      anchor: {
        cell: { row: 1, col: 5 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        categorySource: {
          sheetId,
          range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
        },
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          orientation: "columns",
        },
        series: [{
          bubbleSizeSource: {
            sheetId,
            range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
          },
          valuesSource: {
            sheetId,
            range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
          },
          xValuesSource: {
            sheetId,
            range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
          },
        }],
        type: "bubble",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const chartXml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));

    expect(serialized.warnings).toEqual([{
      code: "charts",
      message: "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.",
      sheetName: "Sheet1",
    }]);
    expect(chartXml).toContain("<c:bubbleChart>");
    expect(chartXml).not.toContain("North");
    expect(chartXml).not.toContain("South");
  });

  it("exports an implicitly mapped label, X, Y, and size Bubble range", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "Bank"],
      [0, 1, "Balance"],
      [0, 2, "Cost"],
      [0, 3, "Unique"],
      [1, 0, "BP"],
      [1, 1, "200000"],
      [1, 2, "167000"],
      [1, 3, "200"],
      [2, 0, "AWB"],
      [2, 1, "300000"],
      [2, 2, "267000"],
      [2, 3, "400"],
      [3, 0, "Deel"],
      [3, 1, "262500"],
      [3, 2, "229500"],
      [3, 3, "556"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1,
      name: "Inferred Bubble chart",
      anchor: {
        cell: { row: 1, col: 5 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        seriesStyles: [{}, { fill: { transparency: 0.25 } }],
        type: "bubble",
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 3 } },
          orientation: "columns",
        },
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:2319", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([{
      code: "charts",
      message: "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.",
      sheetName: "Sheet1",
    }]);
    expect(parsed.warnings).toEqual([]);
    expect(new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml")))
      .toContain("<c:bubbleChart>");
    expect(restored).toMatchObject({
      kind: "chart",
      chart: {
        type: "bubble",
        series: [{
          valuesSource: {
            range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
          },
          xValuesSource: {
            range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
          },
          bubbleSizeSource: {
            range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
          },
        }],
      },
    });
  });

  it("exports an implicitly mapped transposed label, X, Y, and size Bubble range", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 1, "BP"],
      [0, 2, "AWB"],
      [0, 3, "Deel"],
      [1, 0, "Balance"],
      [1, 1, "200000"],
      [1, 2, "300000"],
      [1, 3, "262500"],
      [2, 0, "Cost"],
      [2, 1, "167000"],
      [2, 2, "267000"],
      [2, 3, "229500"],
      [3, 0, "Unique"],
      [3, 1, "200"],
      [3, 2, "400"],
      [3, 3, "556"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1,
      name: "Transposed inferred Bubble chart",
      anchor: {
        cell: { row: 1, col: 5 },
        offsetX: 0,
        offsetY: 0,
        width: 420,
        height: 260,
      },
      chart: {
        showTitle: true,
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 3, col: 3 } },
          orientation: "rows",
        },
        type: "bubble",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const chartXml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:2397", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([{
      code: "charts",
      message: "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.",
      sheetName: "Sheet1",
    }]);
    expect(parsed.warnings).toEqual([]);
    expect(chartXml).toContain("'Sheet1'!$B$2:$D$2");
    expect(chartXml).toContain("'Sheet1'!$B$3:$D$3");
    expect(chartXml).toContain("'Sheet1'!$B$4:$D$4");
    expect(restored).toMatchObject({
      kind: "chart",
      chart: {
        type: "bubble",
        series: [{
          valuesSource: {
            range: { start: { row: 2, col: 1 }, end: { row: 2, col: 3 } },
          },
          xValuesSource: {
            range: { start: { row: 1, col: 1 }, end: { row: 1, col: 3 } },
          },
          bubbleSizeSource: {
            range: { start: { row: 3, col: 1 }, end: { row: 3, col: 3 } },
          },
        }],
      },
    });
  });

  it("imports omitted chart visibility defaults and legend-only formatting", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Revenue"],
      [1, 0, "Jan"],
      [1, 1, "10"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1, name: "Chart 1",
      anchor: {
        cell: { row: 1, col: 3 },
        offsetX: 0,
        offsetY: 0,
        width: 360,
        height: 240,
      },
      chart: {
        showTitle: true,
        type: "line",
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
          orientation: "columns",
        },
        legend: { style: { bold: true, color: "#dc2626" } },
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const chartXml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));
    const importedChartXml = chartXml
      .replace(/<c:plotVisOnly\b[^>]*\/>/, "")
      .replace(/<c:legend>[\s\S]*?<\/c:legend>/, (legendXml) => (
        legendXml
          .replace(/<c:legendPos\b[^>]*\/>/, "")
          .replace(/<c:overlay\b[^>]*\/>/, "")
      ));
    expect(importedChartXml).not.toBe(chartXml);
    expect(importedChartXml).not.toContain("<c:plotVisOnly");
    expect(importedChartXml).not.toContain("<c:legendPos");
    expect(importedChartXml).not.toContain("<c:overlay");
    const importedPackage = createOoxmlPackage([
      ...[...archive.parts].filter(([name]) => name !== "xl/charts/chart1.xml"),
      ["xl/charts/chart1.xml", new TextEncoder().encode(importedChartXml)],
    ]);

    const bytes = await writeOoxmlArchive(importedPackage);
    await expectRuntimeAdapterParity("xlsx-codec.test:2477", bytes, [], true);
    const parsed = await parseXlsxWorkbook(bytes);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0]?.chart;

    expect(parsed.warnings).toEqual([]);
    expect(restored?.legend).toEqual({
      style: { bold: true, color: "#dc2626" },
    });
    expect(restored).toMatchObject({
      showLegend: true,
      dataOptions: {
        includeFilteredRows: false,
        includeHiddenColumns: false,
        includeHiddenRows: false,
      },
    });
  });

  it("round-trips durable combo and secondary-axis chart semantics", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Revenue"],
      [0, 2, "Margin"],
      [1, 0, "1"],
      [1, 1, "10"],
      [1, 2, "0.25"],
      [2, 0, "2"],
      [2, 1, "15"],
      [2, 2, "0.4"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1,
      name: "Revenue combo",
      anchor: {
        cell: { row: 1, col: 4 },
        offsetX: 8,
        offsetY: 12,
        width: 440,
        height: 280,
      },
      chart: {
        showTitle: true,
        type: "column",
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          orientation: "columns",
        },
        series: [
          { sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}} },
          {
            axisGroup: "secondary",
            chartType: "line",
            sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}},
            style: {
              line: { color: "#7c3aed", dash: "dash", width: 2 },
              marker: { shape: "circle", size: 8 },
            },
          },
        ],
        axes: {
          primaryValue: { maximum: 20, minimum: 0 },
          secondaryCategory: { labelRotation: -30, reverse: true },
          secondaryValue: {
            majorUnit: 0.25,
            maximum: 1,
            minimum: 0,
            numberFormat: "0%",
            title: { text: "Margin" },
          },
        },
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:2554", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0]?.chart;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored).toMatchObject({
      type: "column",
      axes: {
        primaryValue: { maximum: 20, minimum: 0 },
        secondaryCategory: { labelRotation: -30, reverse: true },
        secondaryValue: {
          majorUnit: 0.25,
          maximum: 1,
          minimum: 0,
          numberFormat: "0%",
          title: { text: "Margin" },
        },
      },
    });
    expect(restored?.series?.map((series) => ({
      axisGroup: series.axisGroup ?? "primary",
      chartType: series.chartType ?? "column",
      style: series.style,
    }))).toEqual([
      { axisGroup: "primary", chartType: "column", style: {fill: {color: "#4285f4"}} },
      {
        axisGroup: "secondary",
        chartType: "line",
        style: {
          line: { color: "#7c3aed", dash: "dash", width: 2 },
          marker: { shape: "circle", size: 8, fill: {color: "#7c3aed"}, line: {color: "#ffffff"} },
        },
      },
    ]);
  });

  it("normalizes XLSX-incompatible logarithmic bases at the bridge boundary", async () => {
    const createDocument = async (logBase: number) => {
      const runtime = createRuntime();
      const sheetId = "sheet-1";
      await commit(runtime, {kind: "cells.write", sheetId, writes:
        [["Category", "Value"], ["A", "1"], ["B", "10"]].flatMap((values, row) => values.map((input, col) => ({row, col, input})))});
      await commit(runtime, {kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
        anchor: {cell: {row: 4, col: 0}, offsetX: 0, offsetY: 0, width: 360, height: 240},
        chart: {showTitle: true,
          axes: { primaryValue: { logarithmic: true, logBase } },
          source: {
            kind: "range",
            orientation: "columns",
            range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
            sheetId,
          },
          type: "line",
        },
      }});
      return runtime.snapshot().document();
    };

    for (const invalidBase of [1.5, 1_001]) {
      const serialized = await serializeRuntimeXlsxWorkbook(await createDocument(invalidBase));
      expect(serialized.warnings).toContainEqual(expect.objectContaining({
        code: "charts",
        message: `A logarithmic chart axis base outside Excel's supported 2–1000 range was normalized from ${invalidBase} to 10.`,
      }));
      const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:2622", serialized.bytes, [], true);
      const chart = Object.values(parsed.state.sheetObjects ?? {})[0]?.chart;
      expect(chart?.axes?.primaryValue).toMatchObject({
        logarithmic: true,
        logBase: 10,
      });
    }

    for (const validBase of [2, 1_000]) {
      const serialized = await serializeRuntimeXlsxWorkbook(await createDocument(validBase));
      expect(serialized.warnings.some((warning) => (
        warning.message.includes("logarithmic chart axis base")
      ))).toBe(false);
      const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:2636", serialized.bytes, [], true);
      const chart = Object.values(parsed.state.sheetObjects ?? {})[0]?.chart;
      expect(chart?.axes?.primaryValue).toMatchObject({
        logarithmic: true,
        logBase: validBase,
      });
    }
  });

  it("round-trips every Doughnut series for concentric-ring rendering", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "Category"], [0, 1, "Inner"], [0, 2, "Outer"],
      [1, 0, "A"], [1, 1, "10"], [1, 2, "30"],
      [2, 0, "B"], [2, 1, "20"], [2, 2, "40"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1, name: "Chart 1",
      anchor: {cell: { row: 0, col: 4 }, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {
        showTitle: true,
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          sheetId,
        },
        type: "doughnut",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:2668", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored?.kind === "chart" ? restored.chart?.series : []).toHaveLength(2);
  });

  it("warns and exports only the first series of a Pie chart", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    for (const [row, col, input] of [
      [0, 0, "Category"], [0, 1, "First"], [0, 2, "Second"],
      [1, 0, "A"], [1, 1, "10"], [1, 2, "30"],
      [2, 0, "B"], [2, 1, "20"], [2, 2, "40"],
    ] as const) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit(runtime, {kind: "chart.create", definition: {
      sheetId, zIndex: 1, name: "Chart 1",
      anchor: {cell: { row: 0, col: 4 }, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {
        showTitle: true,
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          sheetId,
        },
        type: "pie",
      },
    }});

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const archive = await readOoxmlArchive(serialized.bytes);
    const chartXml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("xlsx-codec.test:2701", serialized.bytes, [], true);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([{
      code: "charts",
      message: "A Pie chart with multiple series was exported using only its first series; Pie charts are single-series.",
      sheetName: "Sheet1",
    }]);
    expect(chartXml.match(/<c:ser>/g)).toHaveLength(1);
    expect(parsed.warnings).toEqual([]);
    expect(restored?.kind === "chart" ? restored.chart?.series : []).toHaveLength(1);
  });

  it("warns and imports only the first series of a multi-series Pie chart", async () => {
    const range = (col: number) => ({
      sheetIndex: 0,
      range: { start: { row: 1, col }, end: { row: 2, col } },
    });
    const source: XlsxCoreWorkbookRecord = {
      calculationMode: "automatic",
      dateSystem: "1900",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Category" } },
          { row: 0, col: 1, value: { kind: "string", value: "First" } },
          { row: 0, col: 2, value: { kind: "string", value: "Second" } },
          { row: 1, col: 0, value: { kind: "string", value: "A" } },
          { row: 1, col: 1, value: { kind: "number", value: 10 } },
          { row: 1, col: 2, value: { kind: "number", value: 30 } },
          { row: 2, col: 0, value: { kind: "string", value: "B" } },
          { row: 2, col: 1, value: { kind: "number", value: 20 } },
          { row: 2, col: 2, value: { kind: "number", value: 40 } },
        ],
        charts: [{
          anchor: { row: 0, col: 4, offsetX: 0, offsetY: 0, width: 400, height: 240 },
          name: "Pie",
          series: [{
            categorySource: range(0),
            name: "First",
            valuesSource: range(1),
          }, {
            categorySource: range(0),
            name: "Second",
            valuesSource: range(2),
          }],
          showCategoryAxis: false,
          showGridlines: false,
          showLegend: true,
          showTitle: true,
          showValueAxis: false,
          type: "pie",
          zIndex: 1,
        }],
        columns: [],
        frozenColumns: 0,
        frozenRows: 0,
        merges: [],
        name: "Charts",
        rows: [],
        showGridlines: true,
        visibility: "visible",
      }],
    };

    const bytes = await writeOoxmlArchive(encodeXlsxCoreWorkbook(source));
    await expectRuntimeAdapterParity("xlsx-codec.test:2768", bytes);
    const parsed = await parseXlsxWorkbook(bytes);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(parsed.warnings).toContainEqual({
      code: "charts",
      message: "A Pie chart with multiple series was imported using only its first series; Pie charts are single-series.",
      sheetName: "Charts",
    });
    expect(restored?.kind === "chart" ? restored.chart?.series : []).toHaveLength(1);
    expect(restored?.kind === "chart" ? restored.chart?.series?.[0]?.name : null)
      .toBe("First");
  });

  it("round-trips the supported PersistedState slice deterministically", async () => {
    const runtime = createRuntime();
    const sheetId = "sheet-1";
    await commit(runtime, {kind: "sheet.rename", sheetId, name: "Core Data"});
    await commit(runtime, {kind: "sheet.setGridlines", sheetId, visible: false});
    await commit(runtime, {kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Revenue"}]});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "12.5"}]});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "7.5"}]});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "=A2+A3"}]});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 4, col: 0, input: "TRUE"}]});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 5, col: 0, input: "=1/0"}]});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 6, col: 0, input: "Revenue"}]});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 8, col: 0, input: "2026-08-18"}]});
    await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Aptos",
      fontSize: 14,
      textColor: "#166534",
      bgColor: "#dcfce7",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
      indent: 1,
    }}]});
    await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {
      displayFormat: "$#,##0.00",
    }}]});
    await commit(runtime, {kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 168}]});
    await commit(runtime, {kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 0, size: 36}]});
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 9, hidden: true}]});
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 3, hidden: true}]});
    await commit(runtime, {kind: "cells.borders", sheetId, writes: [{row: 0, col: 0, side: "bottom", style: {color: "#ff0000", width: 3, lineStyle: "solid"}}]});
    await commit(runtime, {kind: "cells.merge", sheetId, range: {start: {row: 7, col: 0}, end: {row: 7, col: 2}}, mode: "all", coveredContent: "reject"});
    await commit(runtime, {kind: "name.setRange", name: "RevenueValues",
      sheetId,
      start: { row: 1, col: 0 },
      end: { row: 2, col: 0 },
      comment: "Workbook revenue",
    });
    await commit(runtime, {kind: "name.setRange", name: "RevenueValues",
      sheetId,
      start: { row: 1, col: 0 },
      end: { row: 2, col: 0 },
      scope: { kind: "worksheet", sheetId },
      comment: "Local revenue",
    });
    await commit(runtime, {kind: "name.setFormula", name: "TaxRate", baseCell: {row: 0, col: 0},
      refersTo: "=0.2",
      sheetId,
      comment: "Sales tax",
    });
    await commit(runtime, {kind: "name.setFormula", name: "RevenueAreas", baseCell: {row: 0, col: 0},
      refersTo: "=$A$2:$A$3,$E$1:$E$2",
      sheetId,
    });
    await commit(runtime, {kind: "sheet.create", name: "Archive"});
    await commit(runtime, {kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"});
    const document = runtime.snapshot().document();
    const first = await serializeRuntimeXlsxWorkbook(document);
    const second = await serializeRuntimeXlsxWorkbook(document);
    const parsed = await parseXlsxWorkbook(first.bytes);
    const restoredId = parsed.state.sheetOrder[0]!;
    const restored = parsed.state.sheets[restoredId]!;

    expect(first.warnings.map((warning) => warning.code)).toEqual(["dimensions-approximated"]);
    expect(first.bytes).toEqual(second.bytes);
    expect(parsed.warnings.map((warning) => warning.code)).toEqual(["dimensions-approximated"]);
    expect(parsed.state.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(restored).toMatchObject({
      name: "Core Data",
      visibility: "visible",
      showGridlines: false,
      frozenRows: 1,
      frozenColumns: 1,
    });
    expect(parsed.state.sheets["sheet-2"]).toMatchObject({
      name: "Archive",
      visibility: "hidden",
    });
    expect(parsed.state.namedRanges?.REVENUEVALUES).toMatchObject({
      name: "RevenueValues",
      sheetId: "sheet-1",
      start: { row: 1, col: 0 },
      end: { row: 2, col: 0 },
      scope: { kind: "workbook" },
      comment: "Workbook revenue",
    });
    expect(parsed.state.namedRanges?.["worksheet:sheet-1:REVENUEVALUES"]).toMatchObject({
      name: "RevenueValues",
      sheetId: "sheet-1",
      scope: { kind: "worksheet", sheetId: "sheet-1" },
      comment: "Local revenue",
    });
    expect(parsed.state.namedRanges?.TAXRATE).toMatchObject({
      name: "TaxRate",
      sheetId: "sheet-1",
      refersTo: "=0.2",
      baseCell: { row: 0, col: 0 },
      comment: "Sales tax",
    });
    expect(parsed.state.namedRanges?.REVENUEAREAS).toMatchObject({
      name: "RevenueAreas",
      refersTo: "=$A$2:$A$3,$E$1:$E$2",
      baseCell: { row: 0, col: 0 },
    });
    expect(restored.cells["0,0"]).toMatchObject({ input: "Revenue", value: "Revenue" });
    expect(restored.cells["0,0"]?.format).toMatchObject({
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Aptos",
      fontSize: 14,
      textColor: "#166534",
      bgColor: "#dcfce7",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
      indent: 1,
    });
    expect(restored.cells["1,0"]).toMatchObject({
      input: "12.5",
      value: { kind: "number", value: 12.5 },
    });
    expect(restored.cells["3,0"]).toMatchObject({
      input: "=A2+A3",
      value: { kind: "number", value: 20 },
      source: { kind: "formula" },
    });
    expect(restored.cells["4,0"]).toMatchObject({ input: "TRUE", value: true });
    expect(restored.cells["5,0"]?.value?.toString()).toBe("#DIV/0!");
    expect(restored.cells["8,0"]).toMatchObject({
      source: { kind: "temporal", temporalKind: "date" },
      format: { displayFormat: "m/d/yy" },
    });
    expect(restored.columnWidths[0]).toBeCloseTo(168, 0);
    expect(restored.rowHeights[0]).toBeCloseTo(36, 0);
    expect(restored.hiddenRows?.[9]).toBe(true);
    expect(restored.hiddenColumns?.[3]).toBe(true);
    expect(getCellBorderStyle(restored.borderEdges, 0, 0, "bottom")).toMatchObject({
      color: "#ff0000",
      width: 3,
      lineStyle: "solid",
    });
    expect(restored.merges["7,0"]).toEqual({
      start: { row: 7, col: 0 },
      end: { row: 7, col: 2 },
    });

    const runtimeAdapter = new RuntimeWorkbookXlsxAdapter();
    const runtimeImport = await runtimeAdapter.import(first.bytes);
    const runtimeExport = await runtimeAdapter.export(runtimeImport.document);
    const runtimeDecoded = await parseXlsxWorkbook(runtimeExport.bytes);
    expect(runtimeDecoded.document).toEqual(parsed.document);
  });

  it("canonicalizes shared formulas and maps legacy arrays into spill state", async () => {
    const base = encodeXlsxCoreWorkbook({
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Formula Families",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
      }],
    });
    const worksheetXml = `<?xml version="1.0" encoding="UTF-8"?>`
      + `<worksheet xmlns="${SPREADSHEETML_NAMESPACE}"><sheetData>`
      + `<row r="1"><c r="A1"><v>10</v></c><c r="B1"><v>20</v></c></row>`
      + `<row r="2">`
      + `<c r="A2"><f t="shared" si="0" ref="A2:B3">A1+$A$1</f><v>20</v></c>`
      + `<c r="B2"><f t="shared" si="0"/><v>30</v></c>`
      + `<c r="D2"><f t="array" ref="D2:E3">_xlfn.SEQUENCE(2,2)</f><v>1</v></c>`
      + `<c r="E2"><v>2</v></c></row>`
      + `<row r="3"><c r="A3"><f t="shared" si="0"/><v>30</v></c>`
      + `<c r="B3"><f t="shared" si="0"/><v>40</v></c>`
      + `<c r="D3"><v>3</v></c><c r="E3"><v>4</v></c></row>`
      + `</sheetData></worksheet>`;
    const pkg = createOoxmlPackage([
      ...[...base.parts].filter(([partName]) => partName !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", new TextEncoder().encode(worksheetXml)],
    ]);
    const bytes = await writeOoxmlArchive(pkg);
    await expectRuntimeAdapterParity("xlsx-codec.test:2985", bytes);
    const parsed = await parseXlsxWorkbook(bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(restored.cells["1,0"]?.input).toBe("=A1+$A$1");
    expect(restored.cells["1,1"]?.input).toBe("=B1+$A$1");
    expect(restored.cells["2,0"]?.input).toBe("=A2+$A$1");
    expect(restored.cells["2,1"]?.input).toBe("=B2+$A$1");
    expect(restored.cells["1,3"]).toMatchObject({
      input: "=SEQUENCE(2,2)",
      value: { kind: "number", value: 1 },
      spill: { kind: "anchor", width: 2, height: 2 },
    });
    expect(restored.cells["1,4"]).toMatchObject({
      input: "",
      value: { kind: "number", value: 2 },
      spill: { kind: "child", anchor: { row: 1, col: 3 } },
    });
    expect(restored.cells["2,3"]?.spill).toEqual({
      kind: "child",
      anchor: { row: 1, col: 3 },
    });
    expect(restored.cells["2,4"]?.value).toEqual({ kind: "number", value: 4 });
    expect(parsed.warnings).toContainEqual(expect.objectContaining({
      code: "formula-result",
      sheetName: "Formula Families",
    }));
  });

  it("round-trips dynamic arrays with Office metadata and cached spill values", async () => {
    const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
    const runtime = createRuntime(options), sheetId = "sheet-1";
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=SEQUENCE(2,2,10,5)"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.spill).toEqual({
      kind: "anchor", width: 2, height: 2,
    });
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document(), options);
    await expectRuntimeAdapterParity("xlsx-codec.test:3026", serialized.bytes, [], true);
    const pkg = await readOoxmlArchive(serialized.bytes);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(pkg.parts.has("xl/metadata.xml")).toBe(true);
    expect(decoded.workbook.sheets[0]?.cells[0]?.formula).toEqual({
      kind: "dynamic-array",
      expression: "SEQUENCE(2,2,10,5)",
      reference: "A1:B2",
    });
    expect(restored.cells["0,0"]).toMatchObject({
      input: "=SEQUENCE(2,2,10,5)",
      value: { kind: "number", value: 10 },
      spill: { kind: "anchor", width: 2, height: 2 },
    });
    expect(restored.cells["0,1"]).toMatchObject({
      input: "",
      value: { kind: "number", value: 15 },
      spill: { kind: "child", anchor: { row: 0, col: 0 } },
    });
    expect(restored.cells["1,0"]?.value).toEqual({ kind: "number", value: 20 });
    expect(restored.cells["1,1"]?.value).toEqual({ kind: "number", value: 25 });
    expect(parsed.warnings).toEqual([]);

  });

  it("flattens data tables and rejects malformed formula families", async () => {
    const emptyWorkbook: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Sheet1",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
      }],
    };
    const base = encodeXlsxCoreWorkbook(emptyWorkbook);
    const withWorksheet = (xml: string) => createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", new TextEncoder().encode(xml)],
    ]);
    const worksheet = (cellXml: string) => (
      `<?xml version="1.0" encoding="UTF-8"?>`
      + `<worksheet xmlns="${SPREADSHEETML_NAMESPACE}"><sheetData><row r="1">`
      + cellXml
      + `</row></sheetData></worksheet>`
    );

    const dataTableBytes = await writeOoxmlArchive(withWorksheet(
      worksheet(`<c r="A1"><f t="dataTable" ref="A1:B2"/><v>7</v></c>`),
    ));
    await expectRuntimeAdapterParity("xlsx-codec.test:3088", dataTableBytes);
    const dataTable = await parseXlsxWorkbook(dataTableBytes);
    expect(dataTable.state.sheets["sheet-1"]?.cells["0,0"]).toMatchObject({
      input: "7",
      value: { kind: "number", value: 7 },
      source: { kind: "number" },
    });
    expect(dataTable.warnings).toContainEqual(expect.objectContaining({
      code: "formula-result",
    }));

    const runtime = new RuntimeWorkbookXlsxAdapter();
    for (const [formula, code] of [[`<f t="shared" si="4"/>`, "invalid-file"],
      [`<f t="array" ref="A1:XFD1048576">1</f>`, "file-too-large"]] as const) {
      const bytes = await writeOoxmlArchive(withWorksheet(worksheet(`<c r="A1">${formula}<v>1</v></c>`)));
      await expect(parseXlsxWorkbook(bytes)).rejects.toMatchObject({code});
      await expect(runtime.import(bytes)).rejects.toMatchObject({code});
    }

    expect(() => encodeXlsxCoreWorkbook({
      ...emptyWorkbook,
      sheets: [{
        ...emptyWorkbook.sheets[0]!,
        cells: [{
          row: 0,
          col: 0,
          formula: { kind: "shared", expression: null, sharedIndex: 4 },
        }],
      }],
    })).toThrowError(/missing anchor/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...emptyWorkbook,
      sheets: [{
        ...emptyWorkbook.sheets[0]!,
        cells: [{
          row: 0,
          col: 0,
          formula: { kind: "data-table", expression: null, reference: "A1:B2" },
        }],
      }],
    })).toThrowError(/import-only/i);
  });

  it("canonicalises fontless inline rich text and rejects invalid shared-string references", async () => {
    const base = encodeXlsxCoreWorkbook({
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Sheet1",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [{ row: 0, col: 0, value: { kind: "string", value: "base" } }],
        merges: [],
      }],
    });
    const richWorksheet = new TextEncoder().encode(
      `<?xml version="1.0" encoding="UTF-8"?>`
      + `<worksheet xmlns="${SPREADSHEETML_NAMESPACE}"><sheetData><row r="1">`
      + `<c r="A1" t="inlineStr"><is><r><t>Rich </t></r><r><t>text</t></r></is></c>`
      + `</row></sheetData></worksheet>`,
    );
    const richPackage = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", richWorksheet],
    ]);
    const richBytes = await writeOoxmlArchive(richPackage);
    await expectRuntimeAdapterParity("xlsx-codec.test:3160", richBytes);
    const rich = await parseXlsxWorkbook(richBytes);
    expect(rich.state.sheets["sheet-1"]?.cells["0,0"]?.value).toBe("Rich text");
    expect(Object.keys(rich.state.sheets["sheet-1"].cells)).toEqual(["0,0"]);
    expect(rich.state.sheets["sheet-1"].cells["0,0"].richText).toBeUndefined();
    expect(rich.warnings).toEqual([]);

    const invalidWorksheet = new TextEncoder().encode(
      `<?xml version="1.0" encoding="UTF-8"?>`
      + `<worksheet xmlns="${SPREADSHEETML_NAMESPACE}"><sheetData><row r="1">`
      + `<c r="A1" t="s"><v>999</v></c></row></sheetData></worksheet>`,
    );
    const invalidPackage = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", invalidWorksheet],
    ]);
    const invalidBytes = await writeOoxmlArchive(invalidPackage);
    await expect(parseXlsxWorkbook(invalidBytes)).rejects.toBeInstanceOf(XlsxWorkbookFormatError);
    await expect(new RuntimeWorkbookXlsxAdapter().import(invalidBytes)).rejects.toBeInstanceOf(XlsxWorkbookFormatError);
  });
});
