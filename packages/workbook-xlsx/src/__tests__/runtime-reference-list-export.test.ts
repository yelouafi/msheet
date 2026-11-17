import {afterEach, expect, it} from "vitest";
import {readXlsx} from "@msheet/xlsx";
import {createWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";
const id = "sheet-1", runtimes: WorkbookRuntime[] = [];
const area = (row: number, col: number, last = row) => ({start: {row, col}, end: {row: last, col}});
afterEach(() => {for (const rt of runtimes.splice(0)) rt.dispose();});
async function commit(rt: WorkbookRuntime, command: WorkbookCommand) {
  const result = await rt.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
}
async function fixture(formula: string) {
  const rt = createWorkbookRuntime({rows: 30, cols: 15}, () => {}); runtimes.push(rt);
  await commit(rt, {kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(0, 0, 2)],
    condition: {kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
  return rt;
}
it("exports bound absolute lists after a source insertion and copy without stale template warnings", async () => {
  const rt = await fixture("=$H$1:$H$3");
  await commit(rt, {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 1, count: 1});
  await commit(rt, {kind: "range.copy", sourceSheetId: id, sourceRange: area(0, 0), targetSheetId: id, targetStart: {row: 9, col: 4}});
  const exported = await serializeRuntimeXlsxWorkbook(rt.snapshot().document());
  expect(exported.warnings).toEqual([]);
  const raw = await readXlsx(exported.bytes), rules = raw.workbook.sheets[0].dataValidations!;
  expect(rules).toHaveLength(2);
  expect(rules.map(rule => rule.formula1)).toEqual(["$H$1:$H$4", "$H$1:$H$4"]);
});
it("exports diverged P5b relative list bindings as correctly rebased per-region rules", async () => {
  const rt = await fixture("=H1:H3");
  await commit(rt, {kind: "range.shiftCells", sheetId: id, range: area(1, 0), axis: "row", operation: "insert"});
  const exported = await serializeRuntimeXlsxWorkbook(rt.snapshot().document());
  const raw = await readXlsx(exported.bytes), rules = raw.workbook.sheets[0].dataValidations!;
  expect(rules).toHaveLength(2);
  expect(rules.map(rule => ({ranges: rule.ranges, formula: rule.formula1}))).toEqual([
    {ranges: [area(0, 0, 1)], formula: "H1:H3"}, {ranges: [area(2, 0, 3)], formula: "H2:H4"},
  ]);
  expect(exported.warnings).toEqual([]);
});
it("round-trips x14 qualified absolute list sources and anchors", async () => {
  const rt = await fixture("='Sheet 2'!$H$1:$H$3");
  await commit(rt, {kind: "sheet.create", name: "Sheet 2"});
  const exported = await serializeRuntimeXlsxWorkbook(rt.snapshot().document());
  expect(exported.warnings).toEqual([]);
  const raw = await readXlsx(exported.bytes);
  expect(raw.workbook.sheets[0].dataValidations).toHaveLength(1);
  expect(raw.workbook.sheets[0].dataValidations![0]).toMatchObject({dialect: "x14", formula1: "'Sheet 2'!$H$1:$H$3"});
  const reopened = await parseRuntimeXlsxWorkbook(exported.bytes);
  expect(reopened.warnings).toEqual([]);
  expect(reopened.document.sheets[id].dataValidationRules).toHaveLength(1);
  expect(reopened.document.sheets[id].dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "='Sheet 2'!$H$1:$H$3"}, formulaAnchor: {row: 0, col: 0}});
});
it("exports broken references with the existing deleted-source warning and no formula1", async () => {
  const rt = await fixture("=#REF!");
  const exported = await serializeRuntimeXlsxWorkbook(rt.snapshot().document());
  expect(exported.warnings.map(warning => warning.message)).toEqual(["A validation source deleted by structural edits was not exported."]);
  const raw = await readXlsx(exported.bytes);
  expect(raw.workbook.sheets[0].dataValidations ?? []).toEqual([]);
});

it("retains the existing missing source worksheet export diagnostic", async () => {
  const rt = await fixture("=Missing!$H$1:$H$3");
  const exported = await serializeRuntimeXlsxWorkbook(rt.snapshot().document());
  expect(exported.warnings.map(warning => warning.message)).toEqual(["A validation source worksheet is missing."]);
  const raw = await readXlsx(exported.bytes);
  expect(raw.workbook.sheets[0].dataValidations ?? []).toEqual([]);
});
