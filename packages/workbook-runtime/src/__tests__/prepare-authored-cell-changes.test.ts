import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {prepareAuthoredCellChanges} from "../prepare-authored-cell-changes";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import {createFormulaEnvironment} from "../formula-environment";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";

it("calculates prepared rich content without reparsing literal input or publishing a provisional state", () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {}), original = runtime.read();
  const editor = new CellEditor<AuthoredCell>(original.state.document.sheets["sheet-1"].cells);
  editor.set(0, 0, {content: {kind: "literal", input: "=1+2", value: "=1+2"}, note: {author: "Ada", text: "literal"}});
  editor.set(0, 1, {content: {kind: "literal", input: "001", value: {kind: "number", value: 1}}, format: {bold: true}});
  editor.set(0, 2, {content: {kind: "formula", formula: "=B1+1"}});
  const limits = resolveCalculationLimits();
  const prepared = prepareAuthoredCellChanges(original.state, "sheet-1", {...editor.finish(), requiredRows: 1, requiredCols: 3},
    createFormulaEnvironment([]), limits, new Date(0), createCalculationBudget(limits));
  if (prepared.status !== "prepared") throw new Error(`Unexpected ${prepared.status}`);
  expect(readStoredCell(prepared.state.document.sheets["sheet-1"].cells, 0, 0)).toMatchObject({value: {
    content: {kind: "literal", input: "=1+2", value: "=1+2"}, note: {text: "literal"}}});
  expect(readStoredCell(prepared.state.calculation.cells["sheet-1"], 0, 2)).toMatchObject({value: {value: {kind: "number", value: 2}}});
  expect(runtime.read()).toBe(original);
});
