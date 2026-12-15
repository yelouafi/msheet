import {expectedThemeExport} from "./fixtures/runtime-adapter-parity";
import {RuntimeWorkbookXlsxAdapter, serializeRuntimeXlsxWorkbook, parseRuntimeXlsxWorkbook} from "../runtime";
import oracle from "./fixtures/public-workbook-oracle.json";
import {decodeBase64} from "../binary-base64";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {
  createOoxmlPackage,
  readOoxmlArchive,
  writeOoxmlArchive,
} from "@msheet/ooxml";
import { describe, expect, it, afterEach } from "vitest";
import {
  parseXlsxWorkbook,
} from "../index";
import { XlsxWorkbookFormatError } from "@msheet/xlsx";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const runtimes: ReturnType<typeof createWorkbookRuntime>[] = [];
function create() {const runtime = createWorkbookRuntime(options, error => {throw error;}); runtimes.push(runtime); return runtime;}
async function commit(runtime: ReturnType<typeof create>, command: WorkbookCommand) {
  expect(await runtime.execute(command)).toMatchObject({status: "committed"});
}
async function compareReference(bytes: Uint8Array, index: number) {
  expect(oracle).toHaveLength(2);
  const originalBytes = bytes.slice();
  const original = await parseXlsxWorkbook(bytes), adapter = new RuntimeWorkbookXlsxAdapter(options);
  const imported = await adapter.import(bytes), before = JSON.stringify(imported.document);
  const exported = await adapter.export(imported.document);
  const expected = oracle[index], reference = await parseXlsxWorkbook(decodeBase64(expected.base64)!);
  expect(imported.diagnostics).toEqual(original.warnings.map(warning => ({severity: "warning", ...warning})));
  expect(exported.diagnostics).toEqual(expected.warnings.map(warning => ({severity: "warning", ...warning})));
  const actual = await parseXlsxWorkbook(exported.bytes);
  expect(actual.document).toEqual(expectedThemeExport(reference.document, true));
  expect(actual.warnings).toEqual(reference.warnings);
  expect(bytes).toEqual(originalBytes);
  expect(JSON.stringify(imported.document)).toBe(before);
}

describe("public XLSX workbook interchange", () => {
  afterEach(() => {for (const runtime of runtimes.splice(0)) runtime.dispose();});
  it("round-trips the core grid through the workbook-owned codec", async () => {
    const workbook = create();
    const sheetId = "sheet-1";
    await commit(workbook, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Revenue"}]});
    await commit(workbook, {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "12.5"}]});
    await commit(workbook, {kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "7.5"}]});
    await commit(workbook, {kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "=SUM(A2:A3)"}]});
    await commit(workbook, {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {
      bold: true,
      bgColor: "#dcfce7",
      textColor: "#166534",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
    }}]});
    await commit(workbook, {kind: "cells.format", sheetId, writes: [1, 2].map(row => ({row, col: 0, format: {displayFormat: "$#,##0.00"}}))});
    await commit(workbook, {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"});
    await commit(workbook, {kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 168}]});
    await commit(workbook, {kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 0, size: 36}]});
    await commit(workbook, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 4, hidden: true}]});
    await commit(workbook, {kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 3, hidden: true}]});
    await commit(workbook, {kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});

    const exported = await serializeRuntimeXlsxWorkbook(workbook.snapshot().document(), options);
    await compareReference(exported.bytes, 0);
    const parsed = await parseXlsxWorkbook(exported.bytes);
    const current = await parseRuntimeXlsxWorkbook(exported.bytes, options, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    const loaded = loadWorkbookRuntime(current.document, options, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    runtimes.push(loaded.runtime);
    const restored = loaded.runtime.snapshot(), restoredId = current.document.sheetOrder[0];
    const sheet = parsed.document.sheets[restoredId];

    expect(exported.bytes.slice(0, 2)).toEqual(Uint8Array.from([0x50, 0x4b]));
    expect(restored.cell(restoredId, {row: 0, col: 0})).toMatchObject({
      input: "Revenue",
      format: {
        align: "center",
        bgColor: "#dcfce7",
        bold: true,
        textColor: "#166534",
        verticalAlign: "middle",
        wrapStyle: "wrap",
      },
    });
    expect(restored.cell(restoredId, {row: 3, col: 0})).toMatchObject({
      input: "=SUM(A2:A3)",
      value: { kind: "number", value: 20 },
    });
    expect(sheet.merges["0,0"]?.end).toEqual({ row: 0, col: 1 });
    expect(sheet.columnWidths[0]).toBeCloseTo(168, 0);
    expect(sheet.rowHeights[0]).toBeCloseTo(36, 0);
    expect(sheet.hiddenRows?.[4]).toBe(true);
    expect(sheet.hiddenColumns?.[3]).toBe(true);
    expect(sheet.frozenRows).toBe(1);
    expect(sheet.frozenColumns).toBe(1);
  });

  it("preserves workbook-owned hyperlink, note, and threaded-comment metadata", async () => {
    const workbook = create();
    const sheetId = "sheet-1";
    await commit(workbook, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Review target"}]});
    const hyperlink = {
      kind: "external" as const,
      target: "https://example.com",
      display: "Separate metadata",
    };
    const note = {
      author: "Ada",
      text: "Legacy note",
    };
    const commentThread = {
      persons: [{
        id: "11111111-1111-4111-8111-111111111111",
        displayName: "Ada",
      }],
      comments: [{
        id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
        personId: "11111111-1111-4111-8111-111111111111",
        createdAt: "2026-08-19T10:00:00.000Z",
        text: "Threaded review",
      }],
    };

    await commit(workbook, {kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink, note, commentThread}]});
    const exported = await serializeRuntimeXlsxWorkbook(workbook.snapshot().document(), options);
    await compareReference(exported.bytes, 1);
    const parsed = await parseXlsxWorkbook(exported.bytes);
    const cell = parsed.state.sheets[parsed.state.sheetOrder[0]!]!.cells["0,0"]!;

    expect(exported.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(cell.hyperlink).toMatchObject({
      kind: "external",
      target: "https://example.com",
    });
    expect(cell.note).toEqual({ author: "Ada", text: "Legacy note" });
    expect(cell.commentThread?.comments).toEqual([
      expect.objectContaining({ text: "Threaded review" }),
    ]);
  });

  it("emits SpreadsheetML font children in schema order", async () => {
    const workbook = create();
    const sheetId = "sheet-1";
    await commit(workbook, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Styled"}]});
    await commit(workbook, {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {
      bold: true,
      italic: true,
      textColor: "#166534",
      underline: true,
    }}]});

    const exported = await serializeRuntimeXlsxWorkbook(workbook.snapshot().document(), options);
    const archive = await readOoxmlArchive(exported.bytes);
    const stylesXml = new TextDecoder().decode(archive.parts.get("xl/styles.xml"));
    const fontBodies = [...stylesXml.matchAll(/<font\b[^>]*>([\s\S]*?)<\/font>/g)]
      .map((match) => match[1] ?? "");
    const order = [
      "b", "i", "strike", "condense", "extend", "outline", "shadow", "u",
      "vertAlign", "sz", "color", "name", "family", "charset", "scheme",
    ];

    expect(fontBodies.length).toBeGreaterThan(0);
    for (const body of fontBodies) {
      const ranks = [...body.matchAll(/<([A-Za-z][\w.-]*)\b/g)]
        .map((match) => order.indexOf(match[1]!));
      expect(ranks).not.toContain(-1);
      expect(ranks).toEqual([...ranks].sort((left, right) => left - right));
    }
  });

  it("rejects invalid and oversized input with typed errors", async () => {
    const runtime = new RuntimeWorkbookXlsxAdapter();
    for (const parse of [parseXlsxWorkbook, (bytes: Uint8Array) => runtime.import(bytes)]) {
      await expect(parse(new Uint8Array())).rejects.toMatchObject({
        code: "invalid-file",
    });
    await expect(parse(new TextEncoder().encode("not a zip"))).rejects
      .toBeInstanceOf(XlsxWorkbookFormatError);
    await expect(parse(new Uint8Array(50 * 1024 * 1024 + 1))).rejects
      .toMatchObject({ code: "file-too-large" });
    }

    const workbook = create();
    const sheetId = "sheet-1";
    await commit(workbook, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Value"}]});
    await commit(workbook, {kind: "name.setRange", name: "HugeRange", sheetId,
      start: {row: 0, col: 0}, end: {row: 1, col: 0}});
    const exported = await serializeRuntimeXlsxWorkbook(workbook.snapshot().document(), options);
    const archive = await readOoxmlArchive(exported.bytes);
    const workbookXml = new TextDecoder().decode(archive.parts.get("xl/workbook.xml"));
    const expandedXml = workbookXml.replace("$A$1:$A$2", "$A$1:$A$100001");
    expect(expandedXml).not.toBe(workbookXml);
    const parts = new Map(archive.parts);
    parts.set("xl/workbook.xml", new TextEncoder().encode(expandedXml));
    const expandedName = await writeOoxmlArchive(createOoxmlPackage(parts));

    await expect(runtime.import(expandedName)).rejects.toMatchObject({code: "file-too-large"});
    await expect(parseXlsxWorkbook(expandedName)).rejects.toMatchObject({
      code: "file-too-large",
    });
  });
});
