import {expect, it} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {formatWorkbookChartReference, resolveWorkbookChartReferenceInput} from "../workbook-chart-reference-input";
const sheetId = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
it("round-trips ordered split and repeated areas without a bounding rectangle", () => {
  const workbook = createWorkbookRuntime({rows: 20, cols: 10}, () => {}).snapshot();
  const result = resolveWorkbookChartReferenceInput(workbook, sheetId, "=($B$3:$B$1;B7:B8,B1)", "vector");
  expect(result).toEqual({ok: true, reference: {sheetId, areas: [range(0, 1, 2, 1), range(6, 1, 7, 1), range(0, 1)]}});
  if (!result.ok) throw Error("Expected parsed reference");
  expect(formatWorkbookChartReference(result.reference)).toBe("B1:B3,B7:B8,B1");
  expect(resolveWorkbookChartReferenceInput(workbook, sheetId, formatWorkbookChartReference(result.reference), "vector")).toEqual(result);
  expect(Object.isFrozen(result.reference.areas)).toBe(true);
});
it("parses quoted worksheet punctuation and rejects mixed worksheet role references", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "O'Brien, Inc"});
  expect(resolveWorkbookChartReferenceInput(runtime.snapshot(), sheetId, "'O''Brien, Inc'!A1:A3,'O''Brien, Inc'!A7", "vector"))
    .toEqual({ok: true, reference: {sheetId: "sheet-2", areas: [range(0, 0, 2, 0), range(6, 0)]}});
  expect(resolveWorkbookChartReferenceInput(runtime.snapshot(), sheetId, "'O''Brien, Inc'!A1,A2")).toEqual({ok: false, code: "multipleSheets"});
});
it("expands static names in scope and validates exact cell/vector roles and bounds", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  const name = runtime.snapshot().sheets[0].name;
  await runtime.execute({kind: "name.setFormula", name: "Split", sheetId, baseCell: {row: 0, col: 0},
    refersTo: `=('${name}'!$A$1:$A$3,'${name}'!$A$7:$A$8)`});
  // Formula text can refer outside the grid while its authoring base remains
  // valid. Static range-name authoring now rejects such endpoints up front.
  expect((await runtime.execute({kind: "name.setFormula", name: "Outside", sheetId,
    baseCell: {row: 0, col: 0}, refersTo: "=$A$1:$A$1000"})).status).toBe("committed");
  const workbook = runtime.snapshot();
  expect(resolveWorkbookChartReferenceInput(workbook, sheetId, "Split", "vector")).toEqual({ok: true, reference: {sheetId, areas: [range(0, 0, 2, 0), range(6, 0, 7, 0)]}});
  expect(resolveWorkbookChartReferenceInput(workbook, sheetId, "Split", "cell")).toEqual({ok: false, code: "expectedCell"});
  expect(resolveWorkbookChartReferenceInput(workbook, sheetId, "A1:B2", "cell")).toEqual({ok: false, code: "expectedCell"});
  expect(resolveWorkbookChartReferenceInput(workbook, sheetId, "A1:B2", "vector")).toEqual({ok: false, code: "expectedVector"});
  expect(resolveWorkbookChartReferenceInput(workbook, sheetId, "A1:B2", "source")).toMatchObject({ok: true});
  expect(resolveWorkbookChartReferenceInput(workbook, sheetId, "Outside")).toEqual({ok: false, code: "invalidReference"});
  expect(resolveWorkbookChartReferenceInput(workbook, sheetId, "A1", "cell")).toEqual({ok: true, reference: {sheetId, range: range(0, 0)}});
});
it.each(["A1,", ",A1", "A1,,A3", "(A1,A2", "A1+A2", "'Bad!A1", "SUM(A1:A3)"])("rejects malformed reference %s", input => {
  const workbook = createWorkbookRuntime({rows: 20, cols: 10}, () => {}).snapshot();
  expect(resolveWorkbookChartReferenceInput(workbook, sheetId, input).ok).toBe(false);
});
