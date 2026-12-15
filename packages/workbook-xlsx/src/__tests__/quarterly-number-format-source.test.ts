import {resolveColor, resolvedColorHex} from "@msheet/core/colors";
import {expect, it} from "vitest";
import {readOoxmlArchive} from "@msheet/ooxml";
import {readXlsx, type XlsxWorkbook} from "@msheet/xlsx";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {loadWorkbookRuntime, type WorkbookSnapshot} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {formatCellDisplay} from "@msheet/formula/display-format";

const sourceFormat = "#,##0.00_ ;[Red]\\-#,##0.00\\ ";
const damagedFormat = "#,##0.00_ ;[Red]\\-#,##0.00\\";
const ordinaryFormat = "#,##0.00;[Red]#,##0.00";
const editedControls = [
  [5, 4, 225.68], [6, 5, 1600], [5, 14, 225.68], [5, 16, -296.49],
  [6, 15, 15200], [6, 16, -4111.07], [17, 1, 80008.53], [17, 14, 31442.33],
  [17, 15, 44824.85], [17, 16, -3741.35], [53, 1, 83414], [53, 14, 28331.26],
  [53, 15, 47655.6], [53, 16, 7427.14], [20, 16, 1347.56], [52, 16, -220],
] as const;
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, resultAgreement: "strict" as const};
async function fixture(name: string): Promise<Uint8Array> {
  const fsModule = "node:fs/promises", {readFile} = await import(fsModule);
  return new Uint8Array(await readFile(new URL(`../../test-data/quarterly-report/${name}.xlsx`, import.meta.url)));
}
const hex = (bytes: Uint8Array) => [...bytes].map(byte => byte.toString(16).padStart(2, "0")).join("");
const sha256 = async (bytes: Uint8Array) => hex(new Uint8Array(await crypto.subtle.digest("SHA-256", new Uint8Array(bytes))));

// Literal expanded formula oracle from the preserved workbook XML, independent
// of msheet's importer, recalculation, and formula serializer.
const formulas: readonly (readonly [number, number, string])[] = [
  [4, 14, "=SUM(C5:E5)"],
  [4, 15, "=SUM(F5:N5)"],
  [4, 16, "=SUM(O5:P5)-B5"],
  [5, 14, "=SUM(C6:E6)"],
  [5, 15, "=SUM(F6:N6)"],
  [5, 16, "=SUM(O6:P6)-B6"],
  [6, 14, "=SUM(C7:E7)"],
  [6, 15, "=SUM(F7:N7)"],
  [6, 16, "=SUM(O7:P7)-B7"],
  [7, 14, "=SUM(C8:E8)"],
  [7, 15, "=SUM(F8:N8)"],
  [7, 16, "=SUM(O8:P8)-B8"],
  [8, 14, "=SUM(C9:E9)"],
  [8, 15, "=SUM(F9:N9)"],
  [8, 16, "=SUM(O9:P9)-B9"],
  [9, 14, "=SUM(C10:E10)"],
  [9, 15, "=SUM(F10:N10)"],
  [9, 16, "=SUM(O10:P10)-B10"],
  [10, 14, "=SUM(C11:E11)"],
  [10, 15, "=SUM(F11:N11)"],
  [10, 16, "=SUM(O11:P11)-B11"],
  [11, 14, "=SUM(C12:E12)"],
  [11, 15, "=SUM(F12:N12)"],
  [11, 16, "=SUM(O12:P12)-B12"],
  [12, 2, "=B13/2"],
  [12, 14, "=SUM(C13:E13)"],
  [12, 15, "=SUM(F13:N13)"],
  [12, 16, "=SUM(O13:P13)-B13"],
  [13, 14, "=SUM(C14:E14)"],
  [13, 15, "=SUM(F14:N14)"],
  [13, 16, "=SUM(O14:P14)-B14"],
  [14, 14, "=SUM(C15:E15)"],
  [14, 15, "=SUM(F15:N15)"],
  [14, 16, "=SUM(O15:P15)-B15"],
  [15, 14, "=SUM(C16:E16)"],
  [15, 15, "=SUM(F16:N16)"],
  [15, 16, "=SUM(O16:P16)-B16"],
  [16, 14, "=SUM(C17:E17)"],
  [16, 15, "=SUM(F17:N17)"],
  [16, 16, "=SUM(O17:P17)-B17"],
  [17, 1, "=SUM(B5:B17)"],
  [17, 2, "=SUM(C5:C17)"],
  [17, 3, "=SUM(D5:D17)"],
  [17, 4, "=SUM(E5:E17)"],
  [17, 5, "=SUM(F5:F17)"],
  [17, 6, "=SUM(G5:G17)"],
  [17, 7, "=SUM(H5:H17)"],
  [17, 8, "=SUM(I5:I17)"],
  [17, 9, "=SUM(J5:J17)"],
  [17, 10, "=SUM(K5:K17)"],
  [17, 11, "=SUM(L5:L17)"],
  [17, 12, "=SUM(M5:M17)"],
  [17, 13, "=SUM(N5:N17)"],
  [17, 14, "=SUM(O5:O17)"],
  [17, 15, "=SUM(P5:P17)"],
  [17, 16, "=SUM(Q5:Q17)"],
  [20, 3, "=1625.34+213.2+148.95"],
  [20, 5, "=1600.26+1625.34+213"],
  [20, 14, "=SUM(C21:E21)"],
  [20, 15, "=SUM(F21:N21)"],
  [20, 16, "=B21-SUM(O21:P21)"],
  [21, 14, "=SUM(C22:E22)"],
  [21, 15, "=SUM(F22:N22)"],
  [21, 16, "=B22-SUM(O22:P22)"],
  [22, 14, "=SUM(C23:E23)"],
  [22, 15, "=SUM(F23:N23)"],
  [22, 16, "=B23-SUM(O23:P23)"],
  [23, 14, "=SUM(C24:E24)"],
  [23, 15, "=SUM(F24:N24)"],
  [23, 16, "=B24-SUM(O24:P24)"],
  [24, 14, "=SUM(C25:E25)"],
  [24, 15, "=SUM(F25:N25)"],
  [24, 16, "=B25-SUM(O25:P25)"],
  [25, 14, "=SUM(C26:E26)"],
  [25, 15, "=SUM(F26:N26)"],
  [25, 16, "=B26-SUM(O26:P26)"],
  [26, 14, "=SUM(C27:E27)"],
  [26, 15, "=SUM(F27:N27)"],
  [26, 16, "=B27-SUM(O27:P27)"],
  [27, 14, "=SUM(C28:E28)"],
  [27, 15, "=SUM(F28:N28)"],
  [27, 16, "=B28-SUM(O28:P28)"],
  [28, 14, "=SUM(C29:E29)"],
  [28, 15, "=SUM(F29:N29)"],
  [28, 16, "=B29-SUM(O29:P29)"],
  [29, 14, "=SUM(C30:E30)"],
  [29, 15, "=SUM(F30:N30)"],
  [29, 16, "=B30-SUM(O30:P30)"],
  [30, 14, "=SUM(C31:E31)"],
  [30, 15, "=SUM(F31:N31)"],
  [30, 16, "=B31-SUM(O31:P31)"],
  [31, 5, "=50+89"],
  [31, 7, "=50+89"],
  [31, 10, "=50+89"],
  [31, 13, "=50+89"],
  [31, 14, "=SUM(C32:E32)"],
  [31, 15, "=SUM(F32:N32)"],
  [31, 16, "=B32-SUM(O32:P32)"],
  [32, 14, "=SUM(C33:E33)"],
  [32, 15, "=SUM(F33:N33)"],
  [32, 16, "=B33-SUM(O33:P33)"],
  [33, 14, "=SUM(C34:E34)"],
  [33, 15, "=SUM(F34:N34)"],
  [33, 16, "=B34-SUM(O34:P34)"],
  [34, 14, "=SUM(C35:E35)"],
  [34, 15, "=SUM(F35:N35)"],
  [34, 16, "=B35-SUM(O35:P35)"],
  [35, 9, "=629+89"],
  [35, 14, "=SUM(C36:E36)"],
  [35, 15, "=SUM(F36:N36)"],
  [35, 16, "=B36-SUM(O36:P36)"],
  [36, 14, "=SUM(C37:E37)"],
  [36, 15, "=SUM(F37:N37)"],
  [36, 16, "=B37-SUM(O37:P37)"],
  [37, 14, "=SUM(C38:E38)"],
  [37, 15, "=SUM(F38:N38)"],
  [37, 16, "=B38-SUM(O38:P38)"],
  [38, 14, "=SUM(C39:E39)"],
  [38, 15, "=SUM(F39:N39)"],
  [38, 16, "=B39-SUM(O39:P39)"],
  [39, 14, "=SUM(C40:E40)"],
  [39, 15, "=SUM(F40:N40)"],
  [39, 16, "=B40-SUM(O40:P40)"],
  [40, 14, "=SUM(C41:E41)"],
  [40, 15, "=SUM(F41:N41)"],
  [40, 16, "=B41-SUM(O41:P41)"],
  [41, 14, "=SUM(C42:E42)"],
  [41, 15, "=SUM(F42:N42)"],
  [41, 16, "=B42-SUM(O42:P42)"],
  [42, 14, "=SUM(C43:E43)"],
  [42, 15, "=SUM(F43:N43)"],
  [42, 16, "=B43-SUM(O43:P43)"],
  [43, 14, "=SUM(C44:E44)"],
  [43, 15, "=SUM(F44:N44)"],
  [43, 16, "=B44-SUM(O44:P44)"],
  [44, 14, "=SUM(C45:E45)"],
  [44, 15, "=SUM(F45:N45)"],
  [44, 16, "=B45-SUM(O45:P45)"],
  [45, 14, "=SUM(C46:E46)"],
  [45, 15, "=SUM(F46:N46)"],
  [45, 16, "=B46-SUM(O46:P46)"],
  [46, 14, "=SUM(C47:E47)"],
  [46, 15, "=SUM(F47:N47)"],
  [46, 16, "=B47-SUM(O47:P47)"],
  [47, 14, "=SUM(C48:E48)"],
  [47, 15, "=SUM(F48:N48)"],
  [47, 16, "=B48-SUM(O48:P48)"],
  [48, 14, "=SUM(C49:E49)"],
  [48, 15, "=SUM(F49:N49)"],
  [48, 16, "=B49-SUM(O49:P49)"],
  [49, 14, "=SUM(C50:E50)"],
  [49, 15, "=SUM(F50:N50)"],
  [49, 16, "=B50-SUM(O50:P50)"],
  [50, 14, "=SUM(C51:E51)"],
  [50, 15, "=SUM(F51:N51)"],
  [50, 16, "=B51-SUM(O51:P51)"],
  [51, 14, "=SUM(C52:E52)"],
  [51, 15, "=SUM(F52:N52)"],
  [51, 16, "=B52-SUM(O52:P52)"],
  [52, 14, "=SUM(C53:E53)"],
  [52, 15, "=SUM(F53:N53)"],
  [52, 16, "=B53-SUM(O53:P53)"],
  [53, 1, "=SUM(B21:B53)"],
  [53, 2, "=SUM(C21:C53)"],
  [53, 3, "=SUM(D21:D53)"],
  [53, 4, "=SUM(E21:E53)"],
  [53, 5, "=SUM(F21:F53)"],
  [53, 6, "=SUM(G21:G53)"],
  [53, 7, "=SUM(H21:H53)"],
  [53, 8, "=SUM(I21:I53)"],
  [53, 9, "=SUM(J21:J53)"],
  [53, 10, "=SUM(K21:K53)"],
  [53, 11, "=SUM(L21:L53)"],
  [53, 12, "=SUM(M21:M53)"],
  [53, 13, "=SUM(N21:N53)"],
  [53, 14, "=SUM(O21:O53)"],
  [53, 15, "=SUM(P21:P53)"],
  [53, 16, "=SUM(Q21:Q53)"],
];

function assertXlsxSource(book: XlsxWorkbook, format: string) {
  expect(book.sheets).toHaveLength(1);
  const sheet = book.sheets[0];
  expect(sheet.name).toBe("Sheet1");
  expect(sheet.cells).toHaveLength(1399);
  const affected = sheet.cells.filter(cell => cell.col === 16 && cell.row >= 20 && cell.row <= 52);
  expect(affected).toHaveLength(33);
  for (const cell of affected) expect(book.styles[cell.styleIndex!]?.numberFormat, `Q${cell.row + 1}`).toBe(format);
  const actual = sheet.cells.filter(cell => cell.formula).sort((a, b) => a.row - b.row || a.col - b.col)
    .map(cell => [cell.row, cell.col, `=${cell.formula!.expression}`]);
  expect(actual).toHaveLength(178);
  expect(actual).toEqual(formulas);
}

function assertXlsxColors(book: XlsxWorkbook, color: string) {
  expect(book.sheets).toHaveLength(1);
  for (const [row, col] of [[4, 2], [5, 4]]) {
    const cells = book.sheets[0].cells.filter(cell => cell.row === row && cell.col === col);
    expect(cells).toHaveLength(1);
    const spec = book.styles[cells[0].styleIndex!]?.font?.color;
    expect(spec).toEqual(color === "#000000" ? {kind: "theme", slot: "dk1"} : "#ffffff");
    expect(resolvedColorHex(resolveColor(spec!, book.colorTheme))).toBe(color);
    expect(book.styles[cells[0].styleIndex!]?.fillColor).toBeUndefined();
  }
}

function assertSnapshot(snapshot: WorkbookSnapshot) {
  expect(snapshot.sheets).toHaveLength(1);
  const sheetId = snapshot.sheets[0].id, document = snapshot.document();
  expect(document.sheets[sheetId].cells).toHaveLength(1399);
  const actual = document.sheets[sheetId].cells.filter(cell => cell.data.content.kind === "formula")
    .sort((a, b) => a.row - b.row || a.col - b.col)
    .map(cell => [cell.row, cell.col, snapshot.cell(sheetId, cell)!.input]);
  expect(actual).toHaveLength(178);
  expect(actual).toEqual(formulas);
  for (let row = 20; row <= 52; row++) expect(snapshot.cell(sheetId, {row, col: 16})?.format?.displayFormat).toBe(sourceFormat);
  // Excel 16.114, 2026-10-20: numeric values retain literal trailing spaces.
  for (const [row, expected] of [[20, {text: '1,347.56 '}], [52, {text: '-220.00 ', color: '#ff0000'}]] as const) {
    const cell = snapshot.cell(sheetId, {row, col: 16});
    if (!cell || typeof cell.value !== 'object' || cell.value?.kind !== 'number') throw Error('Expected numeric display control');
    expect(formatCellDisplay({input: cell.input, value: cell.value, format: cell.format}, 'en-US')).toEqual(expected);
  }
  for (const [row, col] of [[5, 4], [6, 5], [5, 16], [6, 16]]) {
    expect(snapshot.cell(sheetId, {row, col})?.format?.displayFormat).toBe(ordinaryFormat);
  }
  for (const [row, col] of [[4, 2], [5, 4]]) {
    expect(snapshot.cell(sheetId, {row, col})?.format?.textColor).toEqual({kind: "theme", slot: "dk1"});
    expect(snapshot.format(sheetId, {row, col}).format?.textColor).toEqual({hex: "#000000"});
    expect(snapshot.cell(sheetId, {row, col})?.format?.bgColor).toBeUndefined();
  }
  // Edited controls and both section totals, with independent literal oracles.
  for (const [row, col, expected] of editedControls) {
    const value = snapshot.cell(sheetId, {row, col})?.value;
    expect(value, `${row},${col}`).toMatchObject({kind: "number"});
    if (value === null || typeof value !== "object" || value.kind !== "number") throw Error("Expected numeric control");
    expect(value.value, `${row},${col}`).toBeCloseTo(expected, 8);
  }
}

it("pins the untouched public source and immutable known-bad browser export, including their UTF-8 suffixes", async () => {
  const original = await fixture("stanton-q1-original"), failed = await fixture("stanton-q1-repair-required");
  expect(await sha256(original)).toBe("e9fda8ea7eee1afbb11295492a4c332cafe75fea12c0091416750d6dde2bcad9");
  expect(await sha256(failed)).toBe("3f81ef2d76ae198498346c6642fe55fb62f0c2200dbe9912061505d9dae8b1b0");
  expect(hex(new TextEncoder().encode(sourceFormat))).toBe("232c2323302e30305f203b5b5265645d5c2d232c2323302e30305c20");
  expect(hex(new TextEncoder().encode(damagedFormat))).toBe("232c2323302e30305f203b5b5265645d5c2d232c2323302e30305c");
  const source = (await readXlsx(original)).workbook, bad = (await readXlsx(failed)).workbook;
  assertXlsxSource(source, sourceFormat);
  assertXlsxSource(bad, damagedFormat);
  assertXlsxColors(source, "#000000");
  // The preserved failed export already authored white RGB; do not repair it.
  assertXlsxColors(bad, "#ffffff");
  const sourceBytes = new TextEncoder().encode(source.styles[source.sheets[0].cells.find(cell => cell.row === 20 && cell.col === 16)!.styleIndex!].numberFormat!);
  const badBytes = new TextEncoder().encode(bad.styles[bad.sheets[0].cells.find(cell => cell.row === 20 && cell.col === 16)!.styleIndex!].numberFormat!);
  expect([...sourceBytes.subarray(-2)]).toEqual([0x5c, 0x20]);
  expect([...badBytes.subarray(-2)]).toEqual([0x30, 0x5c]);
});

it("preserves quarterly-report custom format source through runtime edits, strict native roundtrip and XLSX exchange", async () => {
  const original = await fixture("stanton-q1-original"), adapter = new RuntimeWorkbookXlsxAdapter(options);
  const imported = await adapter.import(original);
  const loaded = loadWorkbookRuntime(imported.document, options, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const runtime = loaded.runtime, sheetId = runtime.snapshot().sheets[0].id;
    expect(runtime.snapshot().format(sheetId, {row: 4, col: 2}).format?.textColor).toEqual({hex: "#000000"});
    expect(runtime.snapshot().format(sheetId, {row: 5, col: 4}).format?.textColor).toEqual({hex: "#000000"});
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 2})?.value).toEqual({kind: "number", value: 9978.27});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 4})?.value).toEqual({kind: "number", value: 205.68});
    expect(runtime.snapshot().cell(sheetId, {row: 20, col: 16})?.format?.displayFormat).toBe(sourceFormat);
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 4, input: "225.68"}]}))
      .toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 6, col: 5, input: "1600"}]}))
      .toMatchObject({status: "committed"});
    const edited = runtime.snapshot();
    assertSnapshot(edited);
    const native = new RuntimeMsheetFormatAdapter(options), saved = await native.export(edited.document());
    const reopened = await native.import(saved.bytes);
    expect(saved.diagnostics).toEqual([]);
    expect(reopened.diagnostics).toEqual([]);
    expect(reopened.document).toEqual(edited.document());
    const nativeLoad = loadWorkbookRuntime(reopened.document, options, error => {throw error;});
    expect(nativeLoad.status).toBe("loaded");
    if (nativeLoad.status !== "loaded") throw Error(nativeLoad.message);
    try {
      assertSnapshot(nativeLoad.runtime.snapshot());
      const exported = await adapter.export(nativeLoad.runtime.snapshot().document());
      const decoded = (await readXlsx(exported.bytes)).workbook;
      assertXlsxSource(decoded, sourceFormat);
      assertXlsxColors(decoded, "#000000");
      for (const [row, col, expected] of editedControls) {
        const value = decoded.sheets[0].cells.find(cell => cell.row === row && cell.col === col)?.value;
        expect(value?.kind, `${row},${col}`).toBe("number");
        if (value?.kind !== "number") throw Error("Expected exported numeric control");
        expect(value.value, `${row},${col}`).toBeCloseTo(expected, 8);
      }
      expect(decoded.styles.filter(style => style.numberFormat === sourceFormat)).toHaveLength(2);
      expect(decoded.styles.filter(style => style.numberFormat === damagedFormat)).toEqual([]);
      const archive = await readOoxmlArchive(exported.bytes);
      const xml = new TextDecoder().decode(archive.parts.get("xl/styles.xml"));
      expect(xml).toContain('theme="1"');
      expect(xml).toContain('rgb="FF000000"');
      expect(xml).toContain('formatCode="#,##0.00_ ;[Red]\\-#,##0.00\\ "');
      expect(xml).not.toContain('formatCode="#,##0.00_ ;[Red]\\-#,##0.00\\"');
      const reimported = await adapter.import(exported.bytes);
      const xlsxLoad = loadWorkbookRuntime(reimported.document, options, error => {throw error;});
      expect(xlsxLoad.status).toBe("loaded");
      if (xlsxLoad.status !== "loaded") throw Error(xlsxLoad.message);
      try {assertSnapshot(xlsxLoad.runtime.snapshot());} finally {xlsxLoad.runtime.dispose();}
      expect(runtime.snapshot()).toBe(edited);
    } finally {nativeLoad.runtime.dispose();}
    expect(await sha256(original)).toBe("e9fda8ea7eee1afbb11295492a4c332cafe75fea12c0091416750d6dde2bcad9");
  } finally {loaded.runtime.dispose();}
  // No waits: a real workbook is imported twice, loaded with strict result agreement three times and exported to native
  // and XLSX, all synchronous CPU work that runs past 5 s on a loaded runner.
}, 30_000);
