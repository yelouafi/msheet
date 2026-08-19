import { execFile } from "node:child_process";
import { existsSync, mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { promisify } from "node:util";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import {
  CONTENT_TYPES_PART_NAME,
  createOoxmlPackage,
  createRelationshipSet,
  parseContentTypes,
  readOoxmlArchive,
  registerOverrideContentType,
  relationshipPartNameForSource,
  writeContentTypes,
  writeOoxmlArchive,
  writeRelationships,
} from "@msheet/ooxml";
import { SpreadsheetEngine } from "../src/SpreadsheetEngine";
import {
  parseXlsxWorkbookFirstParty,
  serializeXlsxWorkbookFirstParty,
} from "../src/xlsx-first-party";
import { createPivotTableImportFixture } from "./xlsx-pivot-import-fixture";

const run = promisify(execFile);
const repoRoot = fileURLToPath(new URL("../../../", import.meta.url));
const validatorProject = join(
  repoRoot,
  "tools/openxml-validator/openxml-validator.csproj",
);

let scratchDirectory = "";
let workbookPath = "";
let themedWorkbookPath = "";
let validationWorkbookPath = "";
let hyperlinkWorkbookPath = "";
let noteWorkbookPath = "";
let threadedCommentWorkbookPath = "";
let printWorkbookPath = "";
let protectionWorkbookPath = "";
let chartWorkbookPath = "";
let imageWorkbookPath = "";
let opaqueShapeWorkbookPath = "";
let opaqueUnsupportedChartWorkbookPath = "";
let pivotWorkbookPath = "";
let pivotRoundTripWorkbookPath = "";
let pivotChartWorkbookPath = "";
let pivotAdvancedWorkbookPath = "";
let pivotGroupingWorkbookPaths: string[] = [];

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DOCUMENT_RELATIONSHIPS_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

async function createOpaqueShapeWorkbookBytes(): Promise<Uint8Array> {
  const engine = new SpreadsheetEngine({ persistence: null });
  engine.setCellInput(engine.getState().sheetOrder[0]!, 0, 0, "Before");
  const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
  const pkg = await readOoxmlArchive(serialized.bytes);
  const parts = new Map(pkg.parts);
  const worksheetPartName = "xl/worksheets/sheet1.xml";
  const drawingPartName = "xl/drawings/shapeDrawing7.xml";
  const mediaPartName = "xl/media/shape-fill.png";
  const worksheetXml = new TextDecoder().decode(parts.get(worksheetPartName));
  const nextWorksheetXml = worksheetXml.replace(
    "</worksheet>",
    `<drawing xmlns="${SPREADSHEETML_NAMESPACE}" xmlns:r="${DOCUMENT_RELATIONSHIPS_NAMESPACE}" r:id="rId1"/></worksheet>`,
  );
  if (nextWorksheetXml === worksheetXml) throw new Error("Worksheet fixture injection failed.");
  parts.set(worksheetPartName, new TextEncoder().encode(nextWorksheetXml));
  parts.set(relationshipPartNameForSource(worksheetPartName), writeRelationships(
    createRelationshipSet(worksheetPartName, [{
      id: "rId1",
      type: `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/drawing`,
      target: "../drawings/shapeDrawing7.xml",
    }]),
  ));
  parts.set(drawingPartName, new TextEncoder().encode(
    `<?xml version="1.0" encoding="UTF-8"?>\
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${DOCUMENT_RELATIONSHIPS_NAMESPACE}">\
<xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>95250</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>190500</xdr:rowOff></xdr:from><xdr:ext cx="1905000" cy="952500"/>\
<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Opaque rectangle" descr="Preserved shape"/><xdr:cNvSpPr/></xdr:nvSpPr>\
<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:ln><a:solidFill><a:srgbClr val="2563EB"/></a:solidFill></a:ln></xdr:spPr>\
<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Opaque shape</a:t></a:r><a:endParaRPr lang="en-US"/></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`,
  ));
  parts.set(relationshipPartNameForSource(drawingPartName), writeRelationships(
    createRelationshipSet(drawingPartName, [{
      id: "rId1",
      type: `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/image`,
      target: "../media/shape-fill.png",
    }]),
  ));
  parts.set(
    mediaPartName,
    Uint8Array.from(Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=",
      "base64",
    )),
  );
  let contentTypes = parseContentTypes(parts.get(CONTENT_TYPES_PART_NAME)!);
  contentTypes = registerOverrideContentType(
    contentTypes,
    drawingPartName,
    "application/vnd.openxmlformats-officedocument.drawing+xml",
  );
  contentTypes = registerOverrideContentType(contentTypes, mediaPartName, "image/png");
  parts.set(CONTENT_TYPES_PART_NAME, writeContentTypes(contentTypes));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

async function createOpaqueUnsupportedChartWorkbookBytes(): Promise<Uint8Array> {
  const engine = new SpreadsheetEngine({ persistence: null });
  const sheetId = engine.getState().sheetOrder[0]!;
  engine.renameSheet(sheetId, "Radar Data");
  for (const [row, col, input] of [
    [0, 0, "Category"],
    [0, 1, "Value"],
    [1, 0, "A"],
    [1, 1, "10"],
    [2, 0, "B"],
    [2, 1, "20"],
  ] as const) engine.setCellInput(sheetId, row, col, input);
  const chart = engine.createChartSheetObject(sheetId, {
    name: "Unsupported radar",
    anchor: {
      cell: { row: 1, col: 3 },
      offsetX: 0,
      offsetY: 0,
      width: 320,
      height: 200,
    },
    chart: {
      type: "line",
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
        orientation: "columns",
      },
    },
  });
  if (!chart) throw new Error("Line chart fixture creation failed.");
  const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
  const pkg = await readOoxmlArchive(serialized.bytes);
  const parts = new Map(pkg.parts);
  const chartPartName = "xl/charts/chart1.xml";
  const lineXml = new TextDecoder().decode(parts.get(chartPartName));
  const radarXml = lineXml
    .replace("<c:lineChart>", "<c:radarChart>")
    .replace('<c:grouping val="standard"/>', '<c:radarStyle val="standard"/>')
    .split('<c:smooth val="0"/>').join("")
    .replace('<c:marker val="1"/>', "")
    .replace("</c:lineChart>", "</c:radarChart>");
  if (radarXml === lineXml || !radarXml.includes("<c:radarChart>")) {
    throw new Error("Radar chart fixture conversion failed.");
  }
  parts.set(chartPartName, new TextEncoder().encode(radarXml));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

beforeAll(async () => {
  scratchDirectory = mkdtempSync(join(tmpdir(), "msheet-first-party-xlsx-"));
  workbookPath = join(scratchDirectory, "first-party-core.xlsx");
  const engine = new SpreadsheetEngine({ persistence: null });
  const sheetId = engine.getState().sheetOrder[0]!;
  engine.renameSheet(sheetId, "Core Data");
  engine.rememberCustomColor("#123456");
  engine.rememberCustomColor("#abcdef");
  engine.setCellInput(sheetId, 0, 0, "Revenue");
  engine.setCellInput(sheetId, 1, 0, "12.5");
  engine.setCellInput(sheetId, 2, 0, "7.5");
  engine.setCellInput(sheetId, 3, 0, "=SUM(A2:A3)");
  engine.setCellInput(sheetId, 4, 0, "2026-08-18");
  engine.setCellInput(sheetId, 8, 0, "=SEQUENCE(2,2,10,5)");
  engine.setCellInput(sheetId, 0, 1, "Product");
  engine.setCellInput(sheetId, 0, 2, "Amount");
  engine.setCellInput(sheetId, 1, 1, "Tea");
  engine.setCellInput(sheetId, 1, 2, "10");
  engine.setCellInput(sheetId, 2, 1, "Coffee");
  engine.setCellInput(sheetId, 2, 2, "20");
  engine.setCellInput(sheetId, 0, 4, "Region");
  engine.setCellInput(sheetId, 0, 5, "Owner");
  engine.setCellInput(sheetId, 1, 4, "East");
  engine.setCellInput(sheetId, 1, 5, "Ada");
  engine.setCellInput(sheetId, 2, 4, "West");
  engine.setCellInput(sheetId, 2, 5, "Lin");
  engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
    bold: true,
    italic: true,
    textColor: "#166534",
    bgColor: "#dcfce7",
    align: "center",
    verticalAlign: "middle",
    wrapStyle: "wrap",
  });
  engine.formatCells(sheetId, [{ row: 1, col: 0 }], { displayFormat: "$#,##0.00" });
  engine.setColumnWidth(sheetId, 0, 168);
  engine.setRowHeight(sheetId, 0, 36);
  engine.hideRows(sheetId, 6);
  engine.hideColumns(sheetId, 3);
  engine.patchBorderEdges(sheetId, [{
    key: createBorderEdgeKey("horizontal", 1, 0),
    style: { color: "#ff0000", width: 3, lineStyle: "solid" },
  }]);
  engine.setFreezePanes(sheetId, 1, 1);
  const table = engine.createTableFromRange(sheetId, {
    topLeft: { row: 0, col: 1 },
    bottomRight: { row: 2, col: 2 },
  }, { name: "CoreSales" });
  expect(table).not.toBeNull();
  expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
  expect(engine.setTableColumnTotal(table!.id, 1, "sum")).not.toBeNull();
  expect(engine.applyRangeFilter(sheetId, {
    topLeft: { row: 0, col: 4 },
    bottomRight: { row: 2, col: 5 },
  }, {})).toBe(true);
  expect(engine.defineNamedRange("RevenueValues", {
    sheetId,
    start: { row: 1, col: 0 },
    end: { row: 2, col: 0 },
  })).toBe(true);
  expect(engine.defineNamedRange("LocalRevenue", {
    sheetId,
    start: { row: 1, col: 0 },
    end: { row: 2, col: 0 },
    scope: { kind: "worksheet", sheetId },
  })).toBe(true);
  expect(engine.defineNamedFormula("TaxRate", {
    refersTo: "=0.2",
    baseSheetId: sheetId,
  })).toBe(true);
  const archiveSheetId = engine.addSheet();
  engine.renameSheet(archiveSheetId, "Archive");
  engine.setSheetVisibility(archiveSheetId, "hidden");
  const state = engine.createPersistedState();
  state.sheets[sheetId]!.conditionalFormats = [{
    id: "greater-than-ten",
    ranges: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
    priority: 0,
    stopIfTrue: true,
    condition: { type: "cellValue", operator: "greaterThan", value: 10 },
    format: { bold: true, bgColor: "#fee2e2", textColor: "#991b1b" },
  }, {
    id: "revenue-scale",
    ranges: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
    priority: 1,
    condition: {
      type: "colorScale",
      minColor: "#f8696b",
      min: { type: "min" },
      midColor: "#ffeb84",
      mid: { type: "percentile", value: 50 },
      maxColor: "#63be7b",
      max: { type: "max" },
    },
    format: {},
  }];
  const serialized = await serializeXlsxWorkbookFirstParty(state);
  expect(serialized.warnings.map((warning) => warning.code)).toEqual(["dimensions-approximated"]);
  writeFileSync(workbookPath, serialized.bytes);

  const validationEngine = new SpreadsheetEngine({ persistence: null });
  const rulesSheetId = validationEngine.getState().sheetOrder[0]!;
  validationEngine.renameSheet(rulesSheetId, "Rules");
  const valuesSheetId = validationEngine.addSheet();
  validationEngine.renameSheet(valuesSheetId, "Lookup Values");
  ["Draft", "Approved", "Rejected"].forEach((value, row) => {
    validationEngine.setCellInput(valuesSheetId, row, 0, value);
  });
  expect(validationEngine.addNumericDataValidationRule(rulesSheetId, {
    ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
    mode: "wholeNumber",
    operator: "greaterThan",
    operand: 0,
    invalidBehavior: "reject",
  })).not.toBeNull();
  expect(validationEngine.addListDataValidationRule(rulesSheetId, {
    ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
    source: {
      kind: "range",
      sheetId: valuesSheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
    },
    invalidBehavior: "reject",
  })).not.toBeNull();
  const validationSerialized = await serializeXlsxWorkbookFirstParty(
    validationEngine.createPersistedState(),
  );
  expect(validationSerialized.warnings).toEqual([]);
  validationWorkbookPath = join(scratchDirectory, "first-party-validation.xlsx");
  writeFileSync(validationWorkbookPath, validationSerialized.bytes);

  const hyperlinkEngine = new SpreadsheetEngine({ persistence: null });
  const linksSheetId = hyperlinkEngine.getState().sheetOrder[0]!;
  hyperlinkEngine.renameSheet(linksSheetId, "Links");
  const targetsSheetId = hyperlinkEngine.addSheet();
  hyperlinkEngine.renameSheet(targetsSheetId, "Target Sheet");
  hyperlinkEngine.setCellInput(linksSheetId, 0, 0, "External link");
  hyperlinkEngine.setCellInput(linksSheetId, 1, 0, "Range link");
  hyperlinkEngine.setCellInput(linksSheetId, 2, 0, "Named link");
  hyperlinkEngine.setCellInput(targetsSheetId, 2, 1, "Range destination");
  hyperlinkEngine.setCellInput(targetsSheetId, 4, 2, "Named destination");
  expect(hyperlinkEngine.defineNamedRange("NamedDestination", {
    sheetId: targetsSheetId,
    start: { row: 4, col: 2 },
    end: { row: 4, col: 2 },
  })).toBe(true);
  const hyperlinkState = hyperlinkEngine.createPersistedState();
  hyperlinkState.sheets[linksSheetId]!.cells["0,0"]!.hyperlink = {
    kind: "external",
    target: "https://example.com/msheet",
    tooltip: "Open example",
    display: "External metadata",
  };
  hyperlinkState.sheets[linksSheetId]!.cells["1,0"]!.hyperlink = {
    kind: "range",
    sheetId: targetsSheetId,
    range: { start: { row: 2, col: 1 }, end: { row: 3, col: 2 } },
  };
  hyperlinkState.sheets[linksSheetId]!.cells["2,0"]!.hyperlink = {
    kind: "namedRange",
    name: "NamedDestination",
  };
  const hyperlinkSerialized = await serializeXlsxWorkbookFirstParty(hyperlinkState);
  expect(hyperlinkSerialized.warnings).toEqual([]);
  hyperlinkWorkbookPath = join(scratchDirectory, "first-party-hyperlinks.xlsx");
  writeFileSync(hyperlinkWorkbookPath, hyperlinkSerialized.bytes);

  const noteEngine = new SpreadsheetEngine({ persistence: null });
  const noteSheetId = noteEngine.getState().sheetOrder[0]!;
  noteEngine.renameSheet(noteSheetId, "Notes");
  noteEngine.setCellInput(noteSheetId, 0, 0, "Reviewed value");
  const noteState = noteEngine.createPersistedState();
  noteState.sheets[noteSheetId]!.cells["0,0"]!.note = {
    author: "Ada Lovelace",
    text: "First line\nSecond line — preserved",
  };
  noteState.sheets[noteSheetId]!.cells["3,2"] = {
    input: "",
    value: null,
    note: { author: "Grace Hopper", text: "Note on an empty cell" },
  };
  const noteSerialized = await serializeXlsxWorkbookFirstParty(noteState);
  expect(noteSerialized.warnings).toEqual([]);
  noteWorkbookPath = join(scratchDirectory, "first-party-notes.xlsx");
  writeFileSync(noteWorkbookPath, noteSerialized.bytes);

  const threadedCommentEngine = new SpreadsheetEngine({ persistence: null });
  const threadedCommentSheetId = threadedCommentEngine.getState().sheetOrder[0]!;
  threadedCommentEngine.renameSheet(threadedCommentSheetId, "Threaded Review");
  threadedCommentEngine.setCellInput(threadedCommentSheetId, 0, 0, "Reviewed value");
  const threadedCommentState = threadedCommentEngine.createPersistedState();
  threadedCommentState.sheets[threadedCommentSheetId]!.cells["0,0"]!.commentThread = {
    persons: [{
      id: "11111111-1111-4111-8111-111111111111",
      displayName: "Ada Lovelace",
      userId: "ada@example.com",
    }, {
      id: "22222222-2222-4222-8222-222222222222",
      displayName: "Grace Hopper",
      providerId: "Microsoft",
    }],
    comments: [{
      id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
      personId: "11111111-1111-4111-8111-111111111111",
      createdAt: "2026-08-19T10:00:00.000Z",
      text: "Ask Grace",
      done: true,
      mentions: [{
        id: "cccccccc-cccc-4ccc-8ccc-cccccccccccc",
        personId: "22222222-2222-4222-8222-222222222222",
        startIndex: 4,
        length: 5,
      }],
    }, {
      id: "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb",
      parentId: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
      personId: "22222222-2222-4222-8222-222222222222",
      createdAt: "2026-08-19T10:05:00.000Z",
      text: "Reviewed",
    }],
  };
  const threadedCommentSerialized = await serializeXlsxWorkbookFirstParty(
    threadedCommentState,
  );
  expect(threadedCommentSerialized.warnings).toEqual([]);
  threadedCommentWorkbookPath = join(
    scratchDirectory,
    "first-party-threaded-comments.xlsx",
  );
  writeFileSync(threadedCommentWorkbookPath, threadedCommentSerialized.bytes);

  const printEngine = new SpreadsheetEngine({ persistence: null });
  const printSheetId = printEngine.getState().sheetOrder[0]!;
  printEngine.renameSheet(printSheetId, "Print Layout");
  printEngine.setCellInput(printSheetId, 0, 0, "Report");
  printEngine.setCellInput(printSheetId, 20, 7, "End");
  expect(printEngine.setWorksheetPrintSettings(printSheetId, {
    orientation: "landscape",
    paperSize: { kind: "preset", id: "a3" },
    margins: { kind: "preset", id: "narrow" },
    scaling: { kind: "fit-width" },
    printGridlines: true,
    printHeadings: true,
    printArea: [
      { start: { row: 0, col: 0 }, end: { row: 10, col: 4 } },
      { start: { row: 12, col: 5 }, end: { row: 20, col: 7 } },
    ],
    manualRowBreaks: [8, 16],
    manualColumnBreaks: [4],
    repeatRows: { start: 0, end: 1 },
    repeatColumns: { start: 0, end: 0 },
    headerFooter: {
      header: {
        left: { kind: "text", text: "Internal report" },
        center: { kind: "sheet-name" },
      },
      footer: {
        center: { kind: "page-number" },
        right: { kind: "page-count" },
      },
    },
  })).toBe(true);
  const printSerialized = await serializeXlsxWorkbookFirstParty(
    printEngine.createPersistedState(),
  );
  expect(printSerialized.warnings).toEqual([]);
  printWorkbookPath = join(scratchDirectory, "first-party-print-settings.xlsx");
  writeFileSync(printWorkbookPath, printSerialized.bytes);

  const protectionEngine = new SpreadsheetEngine({ persistence: null });
  const protectionSheetId = protectionEngine.getState().sheetOrder[0]!;
  protectionEngine.renameSheet(protectionSheetId, "Protected Inputs");
  protectionEngine.setCellInput(protectionSheetId, 0, 0, "Editable");
  protectionEngine.setCellInput(protectionSheetId, 1, 0, "=1+1");
  expect(protectionEngine.setCellProtection(
    protectionSheetId,
    [{ row: 0, col: 0 }],
    { locked: false },
  )).toMatchObject({ ok: true });
  expect(protectionEngine.setCellProtection(
    protectionSheetId,
    [{ row: 1, col: 0 }],
    { locked: true, hiddenFormula: true },
  )).toMatchObject({ ok: true });
  expect(protectionEngine.setWorksheetProtection(protectionSheetId, {
    permissions: {
      selectLockedCells: false,
      selectUnlockedCells: true,
      formatCells: true,
      sort: true,
      autoFilter: true,
    },
    editableRanges: [{
      name: "OpenInputs",
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 2, col: 2 } }],
      access: { kind: "open" },
    }],
  })).toBe(true);
  const protectionSerialized = await serializeXlsxWorkbookFirstParty(
    protectionEngine.createPersistedState(),
  );
  expect(protectionSerialized.warnings).toEqual([]);
  protectionWorkbookPath = join(scratchDirectory, "first-party-protection.xlsx");
  writeFileSync(protectionWorkbookPath, protectionSerialized.bytes);

  const chartEngine = new SpreadsheetEngine({ persistence: null });
  const chartSheetId = chartEngine.getState().sheetOrder[0]!;
  chartEngine.renameSheet(chartSheetId, "Chart Data");
  for (const [row, col, input] of [
    [0, 0, "Month"],
    [0, 1, "Revenue"],
    [0, 2, "Cost"],
    [1, 0, "1"],
    [1, 1, "10"],
    [1, 2, "4"],
    [2, 0, "2"],
    [2, 1, "15"],
    [2, 2, "6"],
    [3, 0, "3"],
    [3, 1, "12"],
    [3, 2, "5"],
  ] as const) chartEngine.setCellInput(chartSheetId, row, col, input);
  (["column", "bar", "line", "area", "pie", "doughnut", "scatter"] as const)
    .forEach((type, index) => {
      expect(chartEngine.createChartSheetObject(chartSheetId, {
        name: `${type} chart`,
        anchor: {
          cell: { row: index * 13, col: 4 },
          offsetX: 6,
          offsetY: 8,
          width: 420,
          height: 240,
        },
        chart: {
          type,
          title: `${type} title`,
          source: {
            kind: "range",
            sheetId: chartSheetId,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
            orientation: "columns",
          },
          legend: { position: "bottom" },
          ...(type === "column"
            ? {
                series: [
                  { sourceIndex: 0 },
                  {
                    axisGroup: "secondary" as const,
                    chartType: "line" as const,
                    sourceIndex: 1,
                    style: {
                      line: { color: "#7c3aed", dash: "dash" as const, width: 2 },
                      marker: { shape: "circle" as const, size: 8 },
                    },
                  },
                ],
                axes: {
                  primaryValue: { maximum: 20, minimum: 0 },
                  secondaryCategory: { labelRotation: -30, reverse: true },
                  secondaryValue: {
                    majorUnit: 2,
                    maximum: 10,
                    minimum: 0,
                    numberFormat: "0.0",
                    title: { text: "Secondary values" },
                  },
                },
              }
            : {}),
          ...(type === "bar"
            ? {
                series: [
                  { sourceIndex: 0 },
                  {
                    axisGroup: "secondary" as const,
                    chartType: "line" as const,
                    sourceIndex: 1,
                  },
                ],
                axes: {
                  secondaryCategory: { position: "right" as const, reverse: true },
                  secondaryValue: { maximum: 10, minimum: 0, position: "top" as const },
                },
              }
            : {}),
          ...(type === "area"
            ? {
                series: [
                  { sourceIndex: 0 },
                  {
                    axisGroup: "secondary" as const,
                    chartType: "scatter" as const,
                    sourceIndex: 1,
                  },
                ],
                axes: {
                  secondaryCategory: { maximum: 4, minimum: 0 },
                  secondaryValue: { maximum: 10, minimum: 0 },
                },
              }
            : {}),
          ...(type === "scatter"
            ? {
                series: [
                  { sourceIndex: 0 },
                  { axisGroup: "secondary" as const, sourceIndex: 1 },
                ],
                axes: {
                  primaryCategory: { maximum: 4, minimum: 0 },
                  primaryValue: { maximum: 20, minimum: 0 },
                  secondaryCategory: { maximum: 4, minimum: 0 },
                  secondaryValue: { maximum: 10, minimum: 0 },
                },
              }
            : {}),
          ...(type === "line"
            ? {
                titleOptions: {
                  position: "overlay" as const,
                  style: {
                    bold: true,
                    color: "#1e3a8a",
                    fontFamily: "Aptos Display",
                    fontSize: 16,
                  },
                },
                legend: {
                  position: "top" as const,
                  style: { color: "#334155", fontFamily: "Aptos", fontSize: 10 },
                },
                dataLabels: true,
                dataLabelOptions: {
                  numberFormat: "0.0",
                  position: "center" as const,
                  separator: " | ",
                  showValue: true,
                  style: { bold: true, color: "#111827", fontSize: 9 },
                },
                axes: {
                  primaryCategory: {
                    axisType: "date" as const,
                    labelRotation: -30,
                    majorUnit: 1,
                    position: "top" as const,
                    reverse: true,
                    title: { text: "Period", style: { bold: true, color: "#475569" } },
                  },
                  primaryValue: {
                    logarithmic: true,
                    logBase: 10,
                    majorGridlines: {
                      line: { color: "#94a3b8", dash: "dot" as const, width: 0.75 },
                    },
                    maximum: 100,
                    minimum: 1,
                    numberFormat: "$0.00",
                    position: "right" as const,
                    title: { text: "Amount", style: { italic: true, color: "#0f172a" } },
                  },
                },
                seriesStyles: [{
                  line: { color: "#2563eb", dash: "dashDot" as const, width: 2.5 },
                  marker: {
                    shape: "diamond" as const,
                    size: 11,
                    fill: { color: "#f59e0b" },
                    line: { color: "#78350f", width: 1.5 },
                  },
                }],
                categoryStyles: [{ fill: { color: "#ef4444" } }],
                style: {
                  chartArea: {
                    fill: { color: "#ffffff" },
                    line: { color: "#64748b", width: 1 },
                  },
                  plotArea: {
                    fill: { color: "#f8fafc" },
                    line: { color: "#cbd5e1", dash: "dot" as const, width: 0.5 },
                  },
                },
              }
            : {}),
        },
      })).not.toBeNull();
    });
  const chartSerialized = await serializeXlsxWorkbookFirstParty(
    chartEngine.createPersistedState(),
  );
  expect(chartSerialized.warnings).toEqual([]);
  const chartArchive = await readOoxmlArchive(chartSerialized.bytes);
  const chartXml = [...chartArchive.parts]
    .filter(([name]) => /^xl\/charts\/chart\d+\.xml$/.test(name))
    .map(([, bytes]) => new TextDecoder().decode(bytes))
    .join("\n");
  expect(chartXml).toContain("<c:strCache>");
  expect(chartXml).toContain("<c:numCache>");
  expect(chartXml).toContain("<c:ptCount val=\"3\"/>");
  const chartThemeSourcePath = join(
    repoRoot,
    "packages/workbook/src/__tests__/fixtures/xlsx-corpus/apache-poi/WithVariousData.xlsx",
  );
  const chartThemeSource = await readOoxmlArchive(readFileSync(chartThemeSourcePath));
  const themeBytes = chartThemeSource.parts.get("xl/theme/theme1.xml");
  expect(themeBytes).toBeDefined();
  const lineChartPart = [...chartArchive.parts].find(([name, bytes]) => (
    /^xl\/charts\/chart\d+\.xml$/.test(name)
    && new TextDecoder().decode(bytes).includes('val="2563EB"')
  ));
  expect(lineChartPart).toBeDefined();
  const lineChartXml = new TextDecoder().decode(lineChartPart![1])
    .replace(
      /<a:solidFill\b[^>]*><a:srgbClr val="2563EB"\/><\/a:solidFill>/,
      '<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:gsLst>'
        + '<a:gs pos="0"><a:schemeClr val="accent1"><a:tint val="20000"/></a:schemeClr></a:gs>'
        + '<a:gs pos="100000"><a:sysClr val="windowText" lastClr="2563EB">'
        + '<a:lumMod val="80000"/></a:sysClr></a:gs>'
        + '</a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill>',
    )
    .replace(
      /<a:solidFill\b[^>]*><a:srgbClr val="FFFFFF"\/><\/a:solidFill>/,
      '<a:pattFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" prst="pct25">'
        + '<a:fgClr><a:prstClr val="white"><a:lumMod val="90000"/>'
        + '<a:lumOff val="5000"/></a:prstClr></a:fgClr>'
        + '<a:bgClr><a:srgbClr val="F8FAFC"/></a:bgClr>'
        + '</a:pattFill>',
    );
  expect(lineChartXml).toContain("<a:schemeClr");
  expect(lineChartXml).toContain("<a:sysClr");
  expect(lineChartXml).toContain("<a:prstClr");
  expect(lineChartXml).toContain("<a:lumMod");
  expect(lineChartXml).toContain("<a:lumOff");
  expect(lineChartXml).toContain("<a:gradFill");
  expect(lineChartXml).toContain("<a:pattFill");
  const workbookRelationshipsPart = "xl/_rels/workbook.xml.rels";
  const contentTypesPart = "[Content_Types].xml";
  const workbookRelationshipsXml = new TextDecoder().decode(
    chartArchive.parts.get(workbookRelationshipsPart),
  ).replace(
    "</Relationships>",
    '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>',
  );
  const contentTypesXml = new TextDecoder().decode(chartArchive.parts.get(contentTypesPart)).replace(
    "</Types>",
    '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>',
  );
  const themedChartArchive = createOoxmlPackage([
    ...[...chartArchive.parts].filter(([name]) => (
      name !== lineChartPart![0]
      && name !== workbookRelationshipsPart
      && name !== contentTypesPart
    )),
    [lineChartPart![0], new TextEncoder().encode(lineChartXml)],
    [workbookRelationshipsPart, new TextEncoder().encode(workbookRelationshipsXml)],
    [contentTypesPart, new TextEncoder().encode(contentTypesXml)],
    ["xl/theme/theme1.xml", themeBytes!],
  ]);
  const themedChartBytes = await writeOoxmlArchive(themedChartArchive);
  const themeParsed = await parseXlsxWorkbookFirstParty(themedChartBytes);
  expect(themeParsed.warnings).toContainEqual(expect.objectContaining({ code: "charts" }));
  chartWorkbookPath = join(scratchDirectory, "first-party-charts.xlsx");
  writeFileSync(chartWorkbookPath, themedChartBytes);

  const themedSourcePath = join(
    repoRoot,
    "packages/workbook/src/__tests__/fixtures/xlsx-corpus/apache-poi/WithVariousData.xlsx",
  );
  const themedSource = await parseXlsxWorkbookFirstParty(readFileSync(themedSourcePath));
  const themedSheet = themedSource.state.sheets[themedSource.state.sheetOrder[0]!]!;
  expect(themedSheet.cells["3,2"]?.format).toMatchObject({
    underline: true,
    textColor: "#0000ff",
  });
  expect(themedSource.state.namedRanges?.ALLANUMBERS).toMatchObject({
    name: "AllANumbers",
    comment: "All the numbers in A",
  });
  themedWorkbookPath = join(scratchDirectory, "first-party-themed.xlsx");
  const themedSerialized = await serializeXlsxWorkbookFirstParty(themedSource.state);
  writeFileSync(themedWorkbookPath, themedSerialized.bytes);
  pivotWorkbookPath = join(scratchDirectory, "first-party-pivot-import.xlsx");
  const pivotImportBytes = await writeOoxmlArchive(createPivotTableImportFixture());
  writeFileSync(pivotWorkbookPath, pivotImportBytes);
  const pivotImported = await parseXlsxWorkbookFirstParty(pivotImportBytes);
  pivotRoundTripWorkbookPath = join(scratchDirectory, "first-party-pivot-roundtrip.xlsx");
  writeFileSync(
    pivotRoundTripWorkbookPath,
    (await serializeXlsxWorkbookFirstParty(pivotImported.state)).bytes,
  );
  const pivotChartState = structuredClone(pivotImported.state);
  pivotChartState.sheetObjects = {
    "pivot-chart": {
      id: "pivot-chart",
      kind: "chart",
      name: "Sales PivotChart",
      sheetId: "sheet-2",
      anchor: {
        cell: { row: 2, col: 9 },
        offsetX: 0,
        offsetY: 0,
        width: 520,
        height: 340,
      },
      zIndex: 1,
      chart: {
        type: "column",
        pivotChart: true,
        source: {
          kind: "pivotTableResult",
          orientation: "columns",
          pivotTableId: "xlsx-pivot-table-2-1",
        },
        title: "Sales by region",
      },
    },
  };
  pivotChartWorkbookPath = join(scratchDirectory, "first-party-pivot-chart.xlsx");
  const pivotChartSerialized = await serializeXlsxWorkbookFirstParty(pivotChartState);
  expect(pivotChartSerialized.warnings).toEqual([]);
  writeFileSync(pivotChartWorkbookPath, pivotChartSerialized.bytes);

  const advancedPivotState = structuredClone(pivotImported.state);
  const advancedPivot = advancedPivotState.pivotTables?.["xlsx-pivot-table-2-1"]!;
  const advancedMeasureId = advancedPivot.definition.measures[0]!.id;
  advancedPivotState.pivotTables![advancedPivot.id] = {
    ...advancedPivot,
    definition: {
      ...advancedPivot.definition,
      filters: [{
        id: "advanced-label",
        kind: "label",
        fieldId: "xlsx-pivot-source-1:field:1",
        operator: "beginsWith",
        value: "E",
      }, {
        id: "advanced-value",
        kind: "value",
        fieldId: "xlsx-pivot-source-1:field:2",
        measureId: advancedMeasureId,
        operator: "greaterThanOrEqual",
        value: { kind: "number", value: 10 },
      }, {
        id: "advanced-rank",
        kind: "rank",
        fieldId: "xlsx-pivot-source-1:field:1",
        measureId: advancedMeasureId,
        direction: "top",
        count: 2,
      }],
      sort: [{
        fieldId: "xlsx-pivot-source-1:field:2",
        direction: "descending",
        by: { kind: "value", measureId: advancedMeasureId },
      }],
    },
  };
  pivotAdvancedWorkbookPath = join(scratchDirectory, "first-party-pivot-advanced.xlsx");
  writeFileSync(
    pivotAdvancedWorkbookPath,
    (await serializeXlsxWorkbookFirstParty(advancedPivotState)).bytes,
  );

  const manualGroupingState = structuredClone(pivotImported.state);
  const manualPivot = manualGroupingState.pivotTables?.["xlsx-pivot-table-2-1"]!;
  manualGroupingState.pivotTables![manualPivot.id] = {
    ...manualPivot,
    definition: {
      ...manualPivot.definition,
      columnFieldIds: [],
      manualGroupings: [{
        fieldId: "xlsx-pivot-source-1:field:1",
        fieldName: "Region Groups",
        groups: [{
          id: "all-regions",
          name: "All Regions",
          items: ["East", "West"],
        }],
      }],
    },
  };
  const numericGroupingState = structuredClone(pivotImported.state);
  const numericPivot = numericGroupingState.pivotTables?.["xlsx-pivot-table-2-1"]!;
  numericGroupingState.pivotTables![numericPivot.id] = {
    ...numericPivot,
    definition: {
      ...numericPivot.definition,
      rowFieldIds: ["xlsx-pivot-source-1:field:4"],
      columnFieldIds: [],
      numericGroupings: [{
        fieldId: "xlsx-pivot-source-1:field:4",
        start: { kind: "number", value: 10 },
        end: { kind: "number", value: 40 },
        step: { kind: "number", value: 10 },
      }],
    },
  };
  const dateEngine = new SpreadsheetEngine({
    persistence: { load: () => structuredClone(pivotImported.state), save: () => undefined },
  });
  dateEngine.setCellInput("sheet-1", 1, 1, "2025-01-15");
  dateEngine.setCellInput("sheet-1", 2, 1, "2025-04-15");
  dateEngine.setCellInput("sheet-1", 3, 1, "2026-01-15");
  dateEngine.setCellInput("sheet-1", 4, 1, "2026-04-15");
  const dateGroupingState = dateEngine.createPersistedState();
  const datePivot = dateGroupingState.pivotTables?.["xlsx-pivot-table-2-1"]!;
  dateGroupingState.pivotTables![datePivot.id] = {
    ...datePivot,
    definition: {
      ...datePivot.definition,
      rowFieldIds: ["xlsx-pivot-source-1:field:2"],
      columnFieldIds: [],
      dateGroupings: [{
        fieldId: "xlsx-pivot-source-1:field:2",
        levels: ["year", "quarter"],
      }],
    },
  };
  pivotGroupingWorkbookPaths = await Promise.all([
    ["manual", manualGroupingState],
    ["numeric", numericGroupingState],
    ["date", dateGroupingState],
  ].map(async ([name, state]) => {
    const path = join(scratchDirectory, `first-party-pivot-${name}-grouping.xlsx`);
    writeFileSync(path, (await serializeXlsxWorkbookFirstParty(state)).bytes);
    return path;
  }));

  const imageEngine = new SpreadsheetEngine({ persistence: null });
  const imageState = imageEngine.createPersistedState();
  const imageSheetId = imageState.sheetOrder[0]!;
  imageState.sheetObjects = {
    "interop-image-1": {
      id: "interop-image-1",
      kind: "image",
      name: "Interop logo",
      sheetId: imageSheetId,
      anchor: {
        cell: { row: 1, col: 1 },
        offsetX: 6,
        offsetY: 8,
        width: 128,
        height: 96,
      },
      zIndex: 1,
      image: {
        contentType: "image/png",
        data: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=",
        description: "One-pixel interoperability fixture",
        title: "Interop image",
      },
    },
  };
  imageWorkbookPath = join(scratchDirectory, "first-party-images.xlsx");
  writeFileSync(
    imageWorkbookPath,
    (await serializeXlsxWorkbookFirstParty(imageState)).bytes,
  );

  const opaqueShapeSource = await createOpaqueShapeWorkbookBytes();
  const opaqueShapeParsed = await parseXlsxWorkbookFirstParty(opaqueShapeSource);
  expect(opaqueShapeParsed.roundTripEnvelope).toBeDefined();
  const opaqueShapeEngine = new SpreadsheetEngine({
    persistence: { load: () => opaqueShapeParsed.state, save: () => undefined },
  });
  opaqueShapeEngine.setCellInput(opaqueShapeEngine.getState().sheetOrder[0]!, 0, 0, "After");
  opaqueShapeWorkbookPath = join(scratchDirectory, "first-party-opaque-shape.xlsx");
  writeFileSync(
    opaqueShapeWorkbookPath,
    (await serializeXlsxWorkbookFirstParty(opaqueShapeEngine.createPersistedState(), {
      roundTripEnvelope: opaqueShapeParsed.roundTripEnvelope,
    })).bytes,
  );

  const opaqueUnsupportedChartSource = await createOpaqueUnsupportedChartWorkbookBytes();
  const opaqueUnsupportedChartParsed = await parseXlsxWorkbookFirstParty(
    opaqueUnsupportedChartSource,
  );
  expect(opaqueUnsupportedChartParsed.roundTripEnvelope).toBeDefined();
  const opaqueUnsupportedChartEngine = new SpreadsheetEngine({
    persistence: {
      load: () => opaqueUnsupportedChartParsed.state,
      save: () => undefined,
    },
  });
  opaqueUnsupportedChartEngine.setCellInput(
    opaqueUnsupportedChartEngine.getState().sheetOrder[0]!,
    0,
    0,
    "Edited category",
  );
  opaqueUnsupportedChartWorkbookPath = join(
    scratchDirectory,
    "first-party-opaque-unsupported-chart.xlsx",
  );
  writeFileSync(
    opaqueUnsupportedChartWorkbookPath,
    (await serializeXlsxWorkbookFirstParty(
      opaqueUnsupportedChartEngine.createPersistedState(),
      { roundTripEnvelope: opaqueUnsupportedChartParsed.roundTripEnvelope },
    )).bytes,
  );
});

afterAll(() => {
  if (scratchDirectory && process.env.MSHEET_KEEP_FIRST_PARTY_INTEROP !== "1") {
    rmSync(scratchDirectory, { recursive: true, force: true });
  }
});

describe("first-party XLSX external consumers", () => {
  it("passes Microsoft Open XML SDK validation", async () => {
    await run(process.env.DOTNET_BIN ?? "dotnet", [
      "run",
      "--project",
      validatorProject,
      "--",
      workbookPath,
      themedWorkbookPath,
      validationWorkbookPath,
      hyperlinkWorkbookPath,
      noteWorkbookPath,
      threadedCommentWorkbookPath,
      printWorkbookPath,
      protectionWorkbookPath,
      chartWorkbookPath,
      imageWorkbookPath,
      opaqueShapeWorkbookPath,
      opaqueUnsupportedChartWorkbookPath,
      pivotWorkbookPath,
      pivotRoundTripWorkbookPath,
      pivotChartWorkbookPath,
      pivotAdvancedWorkbookPath,
      ...pivotGroupingWorkbookPaths,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });
  }, 60_000);

  it("opens, resaves, and re-envelopes an opaque worksheet shape in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-opaque-shape-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-opaque-shape-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      opaqueShapeWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-opaque-shape.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const libreOfficeBytes = readFileSync(outputPath);
    const libreOfficePackage = await readOoxmlArchive(libreOfficeBytes);
    const drawingEntry = [...libreOfficePackage.parts.entries()].find(([partName, bytes]) => (
      partName.startsWith("xl/drawings/")
      && partName.endsWith(".xml")
      && new TextDecoder().decode(bytes).includes("<xdr:sp")
    ));
    expect(drawingEntry).toBeDefined();

    const parsed = await parseXlsxWorkbookFirstParty(libreOfficeBytes);
    expect(parsed.roundTripEnvelope).toBeDefined();
    const reserialized = await serializeXlsxWorkbookFirstParty(parsed.state, {
      roundTripEnvelope: parsed.roundTripEnvelope,
    });
    const reserializedPackage = await readOoxmlArchive(reserialized.bytes);
    expect(reserializedPackage.parts.get(drawingEntry![0])).toEqual(drawingEntry![1]);
  }, 60_000);

  it("opens, resaves, and re-envelopes an unsupported radar chart in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-opaque-chart-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-opaque-chart-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      opaqueUnsupportedChartWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(
      outputDirectory,
      "first-party-opaque-unsupported-chart.xlsx",
    );
    expect(existsSync(outputPath)).toBe(true);
    const libreOfficeBytes = readFileSync(outputPath);
    const libreOfficePackage = await readOoxmlArchive(libreOfficeBytes);
    const radarEntry = [...libreOfficePackage.parts.entries()].find(([partName, bytes]) => (
      partName.startsWith("xl/charts/")
      && partName.endsWith(".xml")
      && new TextDecoder().decode(bytes).includes("<c:radarChart")
    ));
    expect(radarEntry).toBeDefined();

    const parsed = await parseXlsxWorkbookFirstParty(libreOfficeBytes);
    expect(parsed.roundTripEnvelope).toBeDefined();
    expect(Object.values(parsed.state.sheetObjects ?? {})).toEqual([]);
    const reserialized = await serializeXlsxWorkbookFirstParty(parsed.state, {
      roundTripEnvelope: parsed.roundTripEnvelope,
    });
    const reserializedPackage = await readOoxmlArchive(reserialized.bytes);
    expect(reserializedPackage.parts.get(radarEntry![0])).toEqual(radarEntry![1]);
  }, 60_000);

  it("opens, resaves, and reimports an embedded worksheet image in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-image-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-image-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      imageWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-images.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    const image = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.kind === "image",
    );
    expect(image).toMatchObject({
      kind: "image",
      image: {
        contentType: "image/png",
        description: "One-pixel interoperability fixture",
      },
    });
    expect(image?.kind === "image" && image.image.data.startsWith("iVBORw0KGgo"))
      .toBe(true);
  }, 60_000);

  it("opens, resaves, and reimports a PivotTable in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-pivot-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-pivot-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      pivotRoundTripWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-pivot-roundtrip.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    expect(Object.values(parsed.state.pivotTables ?? {})).toEqual([
      expect.objectContaining({ name: "Sales Pivot", sourceId: "xlsx-pivot-source-1" }),
    ]);
    const engine = new SpreadsheetEngine({
      persistence: { load: () => parsed.state, save: () => undefined },
    });
    expect(engine.getPivotTableResultState("Sales Pivot")?.region).not.toBeNull();
  }, 60_000);

  it("pins LibreOffice dropping PivotCharts while retaining their PivotTables", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-pivot-chart-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-pivot-chart-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      pivotChartWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-pivot-chart.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    expect(parsed.state.pivotTables?.["xlsx-pivot-table-2-1"])
      .toMatchObject({ name: "Sales Pivot" });
    expect(Object.values(parsed.state.sheetObjects ?? {})).toEqual([]);
  }, 60_000);

  it("pins LibreOffice normalization of advanced PivotTable filters", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-pivot-advanced-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-pivot-advanced-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      pivotAdvancedWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-pivot-advanced.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    const definition = parsed.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition;
    expect(definition?.filters).toEqual([]);
    expect(definition?.sort).toEqual([]);
  }, 60_000);

  it("opens, resaves, and reimports a manually grouped PivotTable in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-pivot-grouping-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-pivot-grouping-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      pivotGroupingWorkbookPaths[0]!,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-pivot-manual-grouping.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    expect(parsed.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition.manualGroupings)
      .toEqual([expect.objectContaining({
        fieldId: "xlsx-pivot-source-1:field:1",
        fieldName: "Region2",
        groups: [expect.objectContaining({ name: "All Regions", items: ["East", "West"] })],
      })]);
  }, 60_000);

  it("opens and resaves all seven base chart families in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-chart-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-chart-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      chartWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-charts.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    expect(Object.values(parsed.state.sheetObjects ?? {}).map((object) => object.chart?.type))
      .toEqual(["column", "bar", "line", "area", "pie", "doughnut", "scatter"]);
    const lineChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "line",
    );
    expect(lineChart?.chart).toMatchObject({
      axes: {
        primaryCategory: { axisType: "date", labelRotation: -30, reverse: true },
        primaryValue: { logarithmic: true, logBase: 10, maximum: 100, minimum: 1 },
      },
      dataLabels: true,
      titleOptions: {
        style: {
          bold: true,
          color: "#1e3a8a",
          fontFamily: "Aptos Display",
          fontSize: 16,
        },
      },
    });
    const comboChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "column",
    );
    expect(comboChart?.chart).toMatchObject({
      axes: {
        secondaryCategory: { labelRotation: -30, reverse: true },
        secondaryValue: { maximum: 10, minimum: 0, numberFormat: "0.0" },
      },
    });
    expect(comboChart?.chart?.series?.map((series) => ({
      axisGroup: series.axisGroup ?? "primary",
      chartType: series.chartType ?? "column",
    }))).toEqual([
      { axisGroup: "primary", chartType: "column" },
      { axisGroup: "secondary", chartType: "line" },
    ]);
    const horizontalComboChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "bar",
    );
    expect(horizontalComboChart?.chart).toMatchObject({
      axes: {
        secondaryCategory: { reverse: true },
        secondaryValue: { maximum: 10, minimum: 0 },
      },
    });
    expect(horizontalComboChart?.chart?.series?.map((series) => ({
      axisGroup: series.axisGroup ?? "primary",
      chartType: series.chartType ?? "bar",
    }))).toEqual([
      { axisGroup: "primary", chartType: "bar" },
      { axisGroup: "secondary", chartType: "line" },
    ]);
    const scatterOverlayChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "area",
    );
    expect(scatterOverlayChart?.chart).toMatchObject({
      axes: {
        secondaryCategory: { maximum: 4, minimum: 0 },
        secondaryValue: { maximum: 10, minimum: 0 },
      },
    });
    expect(scatterOverlayChart?.chart?.series?.map((series) => ({
      axisGroup: series.axisGroup ?? "primary",
      chartType: series.chartType ?? "area",
    }))).toEqual([
      { axisGroup: "primary", chartType: "area" },
      { axisGroup: "secondary", chartType: "scatter" },
    ]);
    const scatterChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "scatter",
    );
    expect(scatterChart?.chart).toMatchObject({
      axes: {
        secondaryCategory: { maximum: 4, minimum: 0 },
        secondaryValue: { maximum: 10, minimum: 0 },
      },
    });
    expect(scatterChart?.chart?.series?.map((series) => series.axisGroup ?? "primary"))
      .toEqual(["primary", "secondary"]);
  }, 60_000);

  it("opens and resaves external, range, and named-range hyperlinks in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-hyperlink-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-hyperlink-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      hyperlinkWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-hyperlinks.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    const links = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(links.cells["0,0"]?.hyperlink).toMatchObject({
      kind: "external",
      target: "https://example.com/msheet",
    });
    expect(links.cells["1,0"]?.hyperlink).toMatchObject({
      kind: "range",
      sheetId: "sheet-2",
      range: { start: { row: 2, col: 1 }, end: { row: 3, col: 2 } },
    });
    expect(links.cells["2,0"]?.hyperlink).toMatchObject({
      kind: "namedRange",
      name: "NamedDestination",
    });
  }, 60_000);

  it("opens and resaves single-author cell notes in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-note-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-note-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      noteWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-notes.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    const notes = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(notes.cells["0,0"]?.note).toEqual({
      author: "Ada Lovelace",
      text: "First line\nSecond line — preserved",
    });
    expect(notes.cells["3,2"]?.note).toEqual({
      author: "Grace Hopper",
      text: "Note on an empty cell",
    });
  }, 60_000);

  it("opens and resaves a workbook containing threaded comments in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-threaded-comment-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-threaded-comment-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      threadedCommentWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-threaded-comments.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(sheet.cells["0,0"]?.input).toBe("Reviewed value");
    expect(sheet.cells["0,0"]?.commentThread).toBeUndefined();
  }, 60_000);

  it("opens and resaves practical print settings in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-print-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-print-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      printWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-print-settings.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    const settings = parsed.state.sheets[parsed.state.sheetOrder[0]!]!.printSettings!;
    expect(settings).toMatchObject({
      orientation: "landscape",
      paperSize: { kind: "preset", id: "a3" },
      margins: { kind: "preset", id: "narrow" },
      scaling: { kind: "fit-width" },
      printGridlines: true,
      printHeadings: true,
      printArea: [
        { start: { row: 0, col: 0 }, end: { row: 10, col: 4 } },
        { start: { row: 12, col: 5 }, end: { row: 20, col: 7 } },
      ],
      manualRowBreaks: [8, 16],
      manualColumnBreaks: [4],
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 0 },
      headerFooter: {
        header: {
          left: { kind: "text", text: "Internal report" },
          center: { kind: "sheet-name" },
        },
        footer: {
          center: { kind: "page-number" },
          right: { kind: "page-count" },
        },
      },
    });
  }, 60_000);

  it("opens and resaves worksheet and cell protection in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-protection-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-protection-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      protectionWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-protection.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(sheet.protection?.permissions).toMatchObject({
      selectLockedCells: false,
      selectUnlockedCells: true,
      formatCells: true,
      sort: true,
      autoFilter: true,
    });
    expect(sheet.protection?.editableRanges).toEqual([{
      name: "OpenInputs",
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 2, col: 2 } }],
      access: { kind: "open" },
    }]);
    expect(sheet.cells["0,0"]?.format).toMatchObject({ locked: false });
    expect(sheet.cells["1,0"]?.format).toMatchObject({
      locked: true,
      hiddenFormula: true,
    });
  }, 60_000);

  it("opens and resaves standard and x14 validations in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-validation-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-validation-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      validationWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-validation.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const validation = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    const validationSheet = validation.state.sheets[validation.state.sheetOrder[0]!]!;
    expect(validationSheet.dataValidationRules?.map((rule) => rule.condition)).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          kind: "number",
          mode: "wholeNumber",
          operator: "greaterThan",
          operand: { kind: "literal", value: 0 },
        }),
        {
          kind: "list",
          source: {
            kind: "range",
            sheetId: "sheet-2",
            range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
          },
        },
      ]),
    );
  }, 60_000);

  it("opens and resaves in LibreOffice without losing the core slice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      workbookPath,
      themedWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-core.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(parsed.state.sheetOrder.map((id) => parsed.state.sheets[id]?.name))
      .toEqual(["Core Data", "Archive"]);
    expect(sheet.cells["3,0"]).toMatchObject({
      input: "=SUM(A2:A3)",
      value: { kind: "number", value: 20 },
    });
    expect(sheet.frozenRows).toBe(1);
    expect(sheet.frozenColumns).toBe(1);
    expect(sheet.filters).toEqual({
      range: { start: { row: 0, col: 4 }, end: { row: 2, col: 5 } },
      criteria: {},
    });
    expect(sheet.conditionalFormats?.map((rule) => rule.condition)).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          type: "cellValue",
          operator: "greaterThan",
          value: 10,
        }),
        expect.objectContaining({
          type: "colorScale",
          minColor: "#f8696b",
          midColor: "#ffeb84",
          maxColor: "#63be7b",
        }),
      ]),
    );
    expect(Object.values(parsed.state.tables ?? {})).toContainEqual(expect.objectContaining({
      name: "CoreSales",
      sheetId: "sheet-1",
      range: { start: { row: 0, col: 1 }, end: { row: 3, col: 2 } },
      showTotals: true,
      columns: [
        expect.objectContaining({ name: "Product" }),
        expect.objectContaining({ name: "Amount", total: { function: "sum" } }),
      ],
    }));
    expect(sheet.cells["0,0"]?.format).toMatchObject({
      bold: true,
      italic: true,
      textColor: "#166534",
      bgColor: "#dcfce7",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
    });
    expect(sheet.cells["1,0"]?.format?.displayFormat.replace(/\\\$/g, "$"))
      .toBe("$#,##0.00");
    expect(sheet.cells["4,0"]?.source).toMatchObject({ kind: "temporal", temporalKind: "date" });
    expect(sheet.cells["8,0"]).toMatchObject({
      spill: { kind: "anchor", width: 2, height: 2 },
      value: { kind: "number", value: 10 },
    });
    expect(sheet.cells["8,1"]).toMatchObject({
      spill: { kind: "child", anchor: { row: 8, col: 0 } },
      value: { kind: "number", value: 15 },
    });
    expect(sheet.cells["9,0"]?.value).toEqual({ kind: "number", value: 20 });
    expect(sheet.cells["9,1"]?.value).toEqual({ kind: "number", value: 25 });
    expect(sheet.columnWidths[0]).toBeCloseTo(168, 0);
    expect(sheet.rowHeights[0]).toBeCloseTo(36, 0);
    expect(sheet.hiddenRows?.[6]).toBe(true);
    expect(sheet.hiddenColumns?.[3]).toBe(true);
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({
      color: "#ff0000",
      width: 3,
      lineStyle: "solid",
    });
    expect(parsed.state.sheets["sheet-2"]?.visibility).toBe("hidden");
    expect(parsed.state.namedRanges?.REVENUEVALUES).toMatchObject({
      name: "RevenueValues",
      sheetId: "sheet-1",
      start: { row: 1, col: 0 },
      end: { row: 2, col: 0 },
      scope: { kind: "workbook" },
    });
    expect(parsed.state.namedRanges?.["worksheet:sheet-1:LOCALREVENUE"]).toMatchObject({
      name: "LocalRevenue",
      sheetId: "sheet-1",
      scope: { kind: "worksheet", sheetId: "sheet-1" },
    });
    expect(parsed.state.namedRanges?.TAXRATE).toMatchObject({
      name: "TaxRate",
      refersTo: "=0.2",
      baseCell: { row: 0, col: 0 },
    });

    const themedOutputPath = join(outputDirectory, "first-party-themed.xlsx");
    expect(existsSync(themedOutputPath)).toBe(true);
    const themed = await parseXlsxWorkbookFirstParty(readFileSync(themedOutputPath));
    const themedSheet = themed.state.sheets[themed.state.sheetOrder[0]!]!;
    expect(themedSheet.cells["3,2"]).toMatchObject({
      input: "Link to http://poi.apache.org/",
      format: { underline: true, textColor: "#0000ff" },
    });
    expect(themed.state.namedRanges?.ALLANUMBERS).toMatchObject({
      name: "AllANumbers",
      sheetId: "sheet-1",
      start: { row: 1, col: 0 },
      end: { row: 6, col: 0 },
    });
  }, 60_000);
});
