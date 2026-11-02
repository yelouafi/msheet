import {expect, it} from "vitest";
import {writeXlsx} from "@msheet/xlsx";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

const adapter = new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
const sheet = (name: string, cells: {row: number; col: number; value: string | number}[]) => ({
  name, visibility: "visible" as const, showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], merges: [],
  cells: cells.map(({row, col, value}) => ({row, col, value: typeof value === "number" ? {kind: "number" as const, value} : {kind: "string" as const, value}}))});
const master = `SUMIF('Data S'!A:A,"x",'Data S'!B:B)+COUNT($A:A)`;

// The LIASSE pattern: a quoted sheet name, SUMIF over whole columns, shared formulas, Excel caches.
it("expands shared whole-column formulas per cell, matches the cached results and exports the text", async () => {
  const written = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: false, styles: [{}], sheets: [
    sheet("Main", [{row: 0, col: 0, value: 7}, {row: 1, col: 0, value: 8}]),
    sheet("Data S", [["x", 1, 10], ["y", 2, 20], ["x", 4, 40]].flatMap((line, row) => line.map((value, col) => ({row, col, value}))))]});
  const archive = await readOoxmlArchive(written), path = "xl/worksheets/sheet1.xml";
  const xml = new TextDecoder().decode(archive.parts.get(path)).replace(/<sheetData>.*<\/sheetData>/, "<sheetData>"
    + `<row r="1"><c r="A1"><v>7</v></c><c r="B1"><f t="shared" ref="B1:C2" si="0">${master.replaceAll('"', "&quot;")}</f><v>7</v></c><c r="C1"><f t="shared" si="0"/><v>4</v></c></row>`
    + `<row r="2"><c r="A2"><v>8</v></c><c r="B2"><f t="shared" si="0"/><v>7</v></c><c r="C2"><f t="shared" si="0"/><v>4</v></c></row></sheetData>`);
  const parts = new Map(archive.parts); parts.set(path, new TextEncoder().encode(xml));
  const imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  const cells = imported.document.sheets["sheet-1"].cells.filter(cell => cell.data.content.kind === "formula");
  const shifted = `SUMIF('Data S'!B:B,"x",'Data S'!C:C)+COUNT($A:B)`;
  expect(cells.map(cell => [cell.row, cell.col, cell.data.content])).toEqual([[0, 1, master], [0, 2, shifted], [1, 1, master], [1, 2, shifted]]
    .map(([row, col, formula]) => [row, col, {kind: "formula", formula: `=${formula}`}]));
  expect(imported.document.results.cells["sheet-1"].filter(cell => cell.col > 0).map(cell => cell.data.value))
    .toEqual([7, 4, 7, 4].map(value => ({kind: "number", value})));
  expect(imported.diagnostics.filter(item => item.code === "formula-result")).toEqual([]);
  const exported = await readOoxmlArchive((await adapter.export(imported.document)).bytes);
  const formulas = [...new TextDecoder().decode(exported.parts.get(path)).matchAll(/<f[^>]*>([^<]*)<\/f>/g)].map(match => match[1].replaceAll("&quot;", '"'));
  expect(formulas).toEqual([master, shifted, master, shifted]);
});
