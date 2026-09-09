import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { CellShift } from "../internal/cell-shift";
import { ownData } from "../internal/owned-data";
import { prepareCellShiftOrdinaryConditionalFormat } from "../features/cell-shift-ordinary-conditional-format";
import { prepareCellShiftSheetBase } from "../prepare-cell-shift-sheet-base";
import { prepareCalculatedState } from "../prepare-calculated-state";
import { createCandidateFormatReader } from "../create-candidate-format-reader";
import { createFormulaEnvironment } from "../formula-environment";
import { exportWorkbookDocument } from "../export-workbook-document";
import { loadWorkbookRuntime } from "../index";
import type { AuthoredConditionalFormatRule } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const limits = resolveCalculationLimits(), budget = () => createCalculationBudget(limits), registry = createFormulaEnvironment([]);

it("evaluates moved formulas without admitting adjacent cells and retains one owner through public reload", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 1, input: "8"}]});
  const before = runtime.read(), state = before.state, sheet = state.document.sheets["sheet-1"], host = {id: sheet.id, name: sheet.name};
  const rule: AuthoredConditionalFormatRule = {id: "conditional-format-1", priority: 7, stopIfTrue: true,
    ranges: [{start: {row: 1, col: 0}, end: {row: 5, col: 2}}], formulaAnchor: {row: 1, col: 0},
    condition: {type: "formula", formula: "=$B$5>3"}, format: {bold: true}};
  const shift = new CellShift("insert", "row", 10, 1, 1, 1, 1);
  const moved = prepareCellShiftOrdinaryConditionalFormat(rule, host, host, shift, budget())!;
  expect(moved).toMatchObject({id: rule.id, priority: 7, stopIfTrue: true});
  const local = prepareCellShiftSheetBase(sheet, shift, budget());
  const candidate = ownData({...state, document: {...state.document, sheets: {...state.document.sheets,
    [sheet.id]: {...local.sheet, conditionalFormats: [moved]}}}});
  const calculated = prepareCalculatedState(candidate, {[sheet.id]: local.changes}, registry, limits, new Date(0), budget());
  if (calculated.status !== "prepared") throw new Error(JSON.stringify(calculated));
  const reader = createCandidateFormatReader(ownData(calculated.state), registry, new Date(0), budget());
  expect(reader.read(sheet.id, {row: 6, col: 1}).format).toMatchObject({bold: true});
  expect(reader.read(sheet.id, {row: 6, col: 0}).format?.bold).not.toBe(true);
  expect(reader.read(sheet.id, {row: 1, col: 1}).format?.bold).not.toBe(true);
  expect(reader.read(sheet.id, {row: 1, col: 0}).format).toMatchObject({bold: true});
  const loaded = loadWorkbookRuntime(exportWorkbookDocument(ownData(calculated.state), budget()), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  expect((await loaded.runtime.execute({kind: "sheet.spliceAxis", sheetId: sheet.id, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");
  expect(runtime.read()).toBe(before);
});

it("retains a single threshold population, selects a surviving anchor and removes exhausted coverage", () => {
  const host = {id: "s", name: "Data"};
  const rule: AuthoredConditionalFormatRule = {id: "r", priority: 0, formulaAnchor: {row: 1, col: 1},
    ranges: [{start: {row: 1, col: 0}, end: {row: 3, col: 2}}], condition: {type: "dataBar", color: "#0000ff",
      min: {type: "formula", value: {kind: "formula", formula: "=B7"}}}, format: {}};
  const moved = prepareCellShiftOrdinaryConditionalFormat(rule, host, host, new CellShift("delete", "row", 10, 1, 1, 1, 1), budget())!;
  expect(moved.id).toBe("r"); expect(moved.formulaAnchor).toEqual(moved.ranges[0].start);
  // The surviving anchor is A2, one column left of the original B2 basis.
  expect(moved.condition).toEqual({...rule.condition, min: {type: "formula", value: {kind: "formula", formula: "=A7"}}});
  expect(moved.formulaBindings).toHaveLength(1);
  expect(prepareCellShiftOrdinaryConditionalFormat(moved, host, host, new CellShift("delete", "row", 10, 0, 10, 0, 9), budget())).toBeNull();
});
