import {expect, it} from "vitest";
import {readXlsx, writeXlsx, type XlsxWorkbook} from "../index";

async function fixture() {
  const sheet = {visibility: "visible" as const, showGridlines: true, frozenRows: 0, frozenColumns: 0,
    columns: [], rows: [], merges: [], cells: Array.from({length: 2050}, (_, row) => ({row, col: 0, value: {kind: "number" as const, value: 7}}))};
  return writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    sheets: [{...sheet, name: "First"}, {...sheet, name: "Second"}]} satisfies XlsxWorkbook);
}

it("yields within large sheetData and between worksheet parts while preserving records and warnings", async () => {
  const bytes = await fixture(), phases: string[] = [], pauses: string[] = [];
  let phase = "";
  const yielded = await readXlsx(bytes, {onProgress(value) {phase = value; phases.push(value);}, async yieldControl() {pauses.push(phase);}});
  expect(yielded).toEqual(await readXlsx(bytes));
  expect(phases).toEqual(["xlsxUnzip", "xlsxParse"]);
  expect([...new Set(pauses)]).toEqual(["xlsxUnzip", "xlsxParse"]);
  expect(pauses.filter(value => value === "xlsxParse").length).toBeGreaterThan(6);
  expect(yielded.workbook.sheets).toHaveLength(2);
  expect(yielded.workbook.sheets[0].cells).toHaveLength(2050);
  expect(yielded.workbook.sheets[1].cells).toHaveLength(2050);
  expect(yielded.workbook.sheets[1].cells[2049]).toEqual({row: 2049, col: 0, value: {kind: "number", value: 7}});
  expect(yielded.warnings).toEqual([]);
});

it.each(["xlsxUnzip", "xlsxParse"])("preserves typed cancellation at %s and a later read still succeeds", async target => {
  class Cancelled extends Error {}
  const bytes = await fixture(), error = new Cancelled("Cancelled"); let phase = "", pauses = 0;
  await expect(readXlsx(bytes, {onProgress(value) {phase = value;}, async yieldControl() {
    if (phase === target && ++pauses === 3) throw error;
  }})).rejects.toBe(error);
  expect((await readXlsx(bytes)).workbook.sheets).toHaveLength(2);
});
