import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {expectRuntimeAdapterParity} from "./fixtures/runtime-adapter-parity";
import {
  createOoxmlPackage,
  readOoxmlArchive,
  writeOoxmlArchive,
} from "@msheet/ooxml";
import { describe, expect, it } from "vitest";
import {
  parseXlsxWorkbook,
  serializeXlsxWorkbook,
} from "../index";
import {
  SpreadsheetEngine,
  type WorkbookDocument,
} from "@msheet/workbook";
import { XlsxWorkbookFormatError } from "@msheet/xlsx";

function restore(state: WorkbookDocument): SpreadsheetEngine {
  return new SpreadsheetEngine({
    persistence: { load: () => state, save: () => undefined },
  });
}

describe("public XLSX workbook interchange", () => {
  it("round-trips the core grid through the workbook-owned codec", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Revenue");
    engine.setCellInput(sheetId, 1, 0, "12.5");
    engine.setCellInput(sheetId, 2, 0, "7.5");
    engine.setCellInput(sheetId, 3, 0, "=SUM(A2:A3)");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      bold: true,
      bgColor: "#dcfce7",
      textColor: "#166534",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
    });
    engine.formatCells(sheetId, [{ row: 1, col: 0 }, { row: 2, col: 0 }], {
      displayFormat: "$#,##0.00",
    });
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 1 },
    });
    engine.setColumnWidth(sheetId, 0, 168);
    engine.setRowHeight(sheetId, 0, 36);
    engine.hideRows(sheetId, 4);
    engine.hideColumns(sheetId, 3);
    engine.setFreezePanes(sheetId, 1, 1);

    const exported = await serializeXlsxWorkbook(engine.createPersistedState());
    await expectRuntimeAdapterParity(exported.bytes);
    const parsed = await parseXlsxWorkbook(exported.bytes);
    const restored = restore(parsed.state);
    const restoredId = restored.getState().sheetOrder[0]!;
    const sheet = restored.getSheet(restoredId)!;

    expect(exported.bytes.slice(0, 2)).toEqual(Uint8Array.from([0x50, 0x4b]));
    expect(restored.getCellData(restoredId, 0, 0)).toMatchObject({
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
    expect(restored.getCellData(restoredId, 3, 0)).toMatchObject({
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
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Review target");
    const state = engine.createPersistedState();
    state.sheets[sheetId]!.cells["0,0"]!.hyperlink = {
      kind: "external",
      target: "https://example.com",
      display: "Separate metadata",
    };
    state.sheets[sheetId]!.cells["0,0"]!.note = {
      author: "Ada",
      text: "Legacy note",
    };
    state.sheets[sheetId]!.cells["0,0"]!.commentThread = {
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

    const exported = await serializeXlsxWorkbook(state);
    await expectRuntimeAdapterParity(exported.bytes);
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
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Styled");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      bold: true,
      italic: true,
      textColor: "#166534",
      underline: true,
    });

    const exported = await serializeXlsxWorkbook(engine.createPersistedState());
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

    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Value");
    expect(engine.defineNamedRange("HugeRange", {
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    })).toBe(true);
    const exported = await serializeXlsxWorkbook(engine.createPersistedState());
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
