import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as reference } from "@msheet/formula-pack-reference";
import { createWorkbookRuntime } from "../index";
const sheetId = "sheet-1";
async function fixture(policy: "manual" | "onSourceChange" = "manual") {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: [reference]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
    {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "10"},
    {row: 2, col: 0, input: "South"}, {row: 2, col: 1, input: "20"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: policy},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "total", sourceFieldId: "sales", caption: "Total Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 10, col: 0, input: '=GETPIVOTDATA("Total Sales",E1,"Region","North")'},
    {row: 11, col: 0, input: '=GETPIVOTDATA("Total Sales",E1)'},
    {row: 12, col: 0, input: '=A11+1'},
  ]});
  return runtime;
}
it("queries semantic values, retains manual results, and refreshes dependents with exact restoration", async () => {
  const runtime = await fixture();
  expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 10});
  expect(runtime.snapshot().cell(sheetId, {row: 11, col: 0})?.value).toEqual({kind: "number", value: 30});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "15"}]});
  expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 10});
  const before = runtime.snapshot(); const refreshed = await runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  expect(refreshed.status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 15});
  expect(runtime.snapshot().cell(sheetId, {row: 12, col: 0})?.value).toEqual({kind: "number", value: 16});
  if (refreshed.status === "committed") {
    await runtime.restore(refreshed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 10});
  }
});
it("updates on automatic refresh and invalidates deleted/moved report anchors", async () => {
  const runtime = await fixture("onSourceChange");
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "19"}]});
  expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 19});
  await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId, anchor: {row: 0, col: 7}}]});
  expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toMatchObject({kind: "error", type: "#REF!"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: '=GETPIVOTDATA("Total Sales",H1,"Region","North")'}]});
  expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 19});
  await runtime.execute({kind: "pivot.delete", pivotIds: ["pivot-1"]});
  expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toMatchObject({kind: "error", type: "#REF!"});
});

it("rejects a Pivot source cycle without publishing the initiating write", async () => {
  const runtime = await fixture("onSourceChange"), before = runtime.snapshot();
  const outcome = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: '=GETPIVOTDATA("Total Sales",E1)'}]});
  expect(outcome).toMatchObject({status: "rejected", code: "pivotDependencyCycle"}); expect(runtime.snapshot()).toBe(before);
});
it("bounds semantic lookup construction with the calculation budget", async () => {
  const { createPivotDataResolver } = await import("../features/pivot-data-resolver");
  const { createCalculationBudget, resolveCalculationLimits } = await import("../model/calculation-limits");
  const { WorkbookRuntime } = await import("../WorkbookRuntime");
  const internal = new WorkbookRuntime({formulaFunctionPacks: [reference]}, () => {});
  await internal.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Sales"}, {row: 1, col: 0, input: "1"}]});
  await internal.execute({kind: "pivot.create", name: "Small", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Total", summarizeBy: "sum"}]}});
  const state = internal.read().state;
  const resolve = createPivotDataResolver(state.document.pivotTables, state.calculation.pivots,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})), "en-US");
  expect(() => resolve(sheetId, 0, 4, {dataField: "Total"})).toThrow("maxMaterializedCells");
});

it("invalidates semantic queries when refreshed hidden detail changes but projected cells do not", async () => {
  const { WorkbookRuntime } = await import("../WorkbookRuntime");
  const runtime = new WorkbookRuntime({rows: 20, cols: 12, formulaFunctionPacks: [reference]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Product"}, {row: 0, col: 2, input: "Sales"},
    {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "A"}, {row: 1, col: 2, input: "10"},
    {row: 2, col: 0, input: "North"}, {row: 2, col: 1, input: "B"}, {row: 2, col: 2, input: "20"},
  ]});
  const definition = {rowFieldIds: ["region", "product"], columnFieldIds: [], filters: [], measures: [{id: "total", sourceFieldId: "sales", caption: "Total", summarizeBy: "sum" as const}]};
  await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "product", "sales"], refreshPolicy: "onSourceChange"}, definition});
  const north = runtime.read().state.calculation.pivots["pivot-1"].result.rowTree[0].id;
  await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, collapsedRowMemberIds: [north]}}]});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: '=GETPIVOTDATA("Total",E1,"Region","North","Product","A")'}]});
  expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 10});
  const before = runtime.read().state;
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "15"}, {row: 2, col: 2, input: "15"}]})).status).toBe("committed");
  expect(runtime.read().state.calculation.pivots["pivot-1"].layout).toEqual(before.calculation.pivots["pivot-1"].layout);
  expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 15});
});

it("builds semantic editor references from retained detail and totals with ordinary-cell fallback", async () => {
  const runtime = await fixture(), snapshot = runtime.snapshot();
  expect(snapshot.pivotFormulaReference(sheetId, {row: 1, col: 5}, sheetId)).toBe('GETPIVOTDATA("Total Sales",$E$1,"Region","North")');
  expect(snapshot.pivotFormulaReference(sheetId, {row: 3, col: 5}, sheetId)).toBe('GETPIVOTDATA("Total Sales",$E$1)');
  expect(snapshot.pivotFormulaReference(sheetId, {row: 1, col: 4}, sheetId)).toBeNull();
  expect(snapshot.pivotFormulaReference(sheetId, {row: 20, col: 0}, sheetId)).toBeNull();
  expect(() => snapshot.pivotFormulaReference(sheetId, {row: -1, col: 0}, sheetId)).toThrow();
  await runtime.execute({kind: "pivot.delete", pivotIds: ["pivot-1"]});
  expect(runtime.snapshot().pivotFormulaReference(sheetId, {row: 1, col: 5}, sheetId)).toBeNull();
  expect(snapshot.pivotFormulaReference(sheetId, {row: 1, col: 5}, sheetId)).toBe('GETPIVOTDATA("Total Sales",$E$1,"Region","North")');
});
it("localizes semantic references and quotes cross-sheet anchors", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.rename", sheetId, name: "O'Brien Data"});
  await runtime.execute({kind: "sheet.create", name: "Editor"});
  const editor = runtime.snapshot().sheets.find(sheet => sheet.name === "Editor")!.id;
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
  const label = runtime.snapshot().pivotFormulaReference(sheetId, {row: 1, col: 5}, editor);
  expect(label).toBe('LIREDONNEESTABCROISDYNAMIQUE("Total Sales";\'O\'\'Brien Data\'!$E$1;"Region";"North")');
  expect((await runtime.execute({kind: "cells.write", sheetId: editor, writes: [{row: 0, col: 0, input: `=${label}`}]})).status).toBe("committed");
  expect(runtime.snapshot().cell(editor, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 10});
  const noPack = createWorkbookRuntime({}, () => {});
  expect(noPack.snapshot().pivotFormulaReference(sheetId, {row: 0, col: 0}, sheetId)).toBeNull();
});
it("captures sparse report presentation independently of later deletion", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  const range = {start: {row: 0, col: 4}, end: {row: 3, col: 5}};
  const styles = before.pivotCellStyles(sheetId, range);
  expect(styles.find(cell => cell.row === 1 && cell.col === 5)?.pivotTableStyle).toMatchObject({role: "value", bodyRowIndex: 0, dataColumnIndex: 0});
  expect(Object.isFrozen(styles[0].pivotTableStyle)).toBe(true);
  expect(before.pivotCellStyles(sheetId, {start: {row: 10, col: 0}, end: {row: 10, col: 0}})).toEqual([]);
  expect(() => before.pivotCellStyles("missing", range)).toThrow(RangeError);
  expect(() => before.pivotCellStyles(sheetId, {...range, sheet: "Sheet1"})).toThrow(RangeError);
  await runtime.execute({kind: "pivot.delete", pivotIds: ["pivot-1"]});
  expect(runtime.snapshot().pivotCellStyles(sheetId, range)).toEqual([]);
  expect(before.pivotCellStyles(sheetId, range)).toEqual(styles);
});
