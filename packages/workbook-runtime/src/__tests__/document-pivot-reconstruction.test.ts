import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { reconstructDocumentPivots } from "../reconstruct-document-pivots";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { CellEditor } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
function input(runtime: WorkbookRuntime) {
  const state = runtime.read().state;
  return {results: JSON.parse(JSON.stringify(runtime.snapshot().document().results.pivots)), owners: state.document.pivotTables,
    sources: state.document.pivotSources, sheets: state.document.sheets, calculatedCells: state.calculation.cells,
    tables: state.document.tables, locale: state.document.settings.locale};
}
async function fixture(refreshPolicy: "manual" | "onSourceChange" = "onSourceChange") {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  for (const [name, sourceCol, targetCol] of [["First", 0, 4], ["Second", 4, 8]] as const) {
    const upstream = runtime.read().state.calculation.pivots["pivot-1"]?.layout.cells.find(cell => cell.value && typeof cell.value === "object" && cell.value.kind === "number");
    const coordinate = {row: upstream?.offset.row ?? 0, col: 4 + (upstream?.offset.col ?? 0)};
    const source = sourceCol === 0
      ? {kind: "range" as const, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy}
      : {kind: "region" as const, sheetId: "sheet-1", headerRow: null, dataRange: {start: coordinate, end: coordinate},
        fields: [{id: "amount", name: "Amount", sourceColumn: coordinate.col}], refreshPolicy};
    const created = await runtime.execute({kind: "pivot.create", name, sheetId: "sheet-1", anchor: {row: 0, col: targetCol}, source, definition});
    expect(created.status, JSON.stringify(created)).toBe("committed");
  }
  return runtime;
}

it("rebuilds generated providers before validating downstream automatic captures", async () => {
  const runtime = await fixture(), state = runtime.read().state;
  const restored = reconstructDocumentPivots(input(runtime), budget());
  expect(restored.pivots).toEqual(state.calculation.pivots);
  expect(restored.generated).toEqual(state.calculation.generated);
  expect(restored.pivots["pivot-2"].sourceSnapshot.records).toEqual([{amount: {kind: "number", value: 3}}]);
  expect(Object.isFrozen(restored.generated["sheet-1"])).toBe(true);
});

it("rejects individually valid results whose current source cells disagree", async () => {
  for (const policy of ["manual", "onSourceChange"] as const) {
    const runtime = await fixture(policy), original = input(runtime);
    const editor = new CellEditor<AuthoredCell>(original.sheets["sheet-1"].cells);
    editor.set(1, 0, {content: {kind: "literal", input: "99", value: {kind: "number", value: 99}}});
    expect(() => reconstructDocumentPivots({...original, sheets: {...original.sheets, "sheet-1": {...original.sheets["sheet-1"], cells: editor.finish().cells}}}, budget())).toThrow(TypeError);
    expect(reconstructDocumentPivots(original, budget()).pivots).toEqual(runtime.read().state.calculation.pivots);
  }
});

it("preserves deliberately stale manual results and their generated cells", async () => {
  const runtime = await fixture("manual"), before = runtime.read().state;
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]})).status).toBe("committed");
  const restored = reconstructDocumentPivots(input(runtime), budget());
  expect(restored.pivots).toEqual(before.calculation.pivots);
  expect(restored.generated).toEqual(before.calculation.generated);
});

it("does not return partially reconstructed providers when the shared budget fails", async () => {
  const runtime = await fixture(), state = runtime.read().state;
  expect(() => reconstructDocumentPivots(input(runtime), budget({maxCellReads: 1}))).toThrow("Calculation limit");
  expect(runtime.read().state).toBe(state);
  expect(reconstructDocumentPivots(input(runtime), budget()).generated).toEqual(state.calculation.generated);
});
