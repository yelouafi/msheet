import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareWorkbookSheetCopyOwners } from "../prepare-sheet-copy-owners";
import { copyAuthoredSheet } from "../features/sheet-copy-sheet";
import { readStoredCell } from "../internal/cell-store";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { WorkbookCommand } from "../commands";
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("assembles a visible copied worksheet with independently owned rules and outlines", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  const commands: WorkbookCommand[] = [
    {kind: "sheet.create", name: "Other"},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=Sheet1!B1"}]},
    {kind: "outline.create", sheetId: "sheet-1", axis: "row", start: 2, end: 4, collapsed: true},
    {kind: "outline.create", sheetId: "sheet-1", axis: "column", start: 2, end: 3, collapsed: false},
    {kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}],
      condition: {type: "formula", formula: "=Sheet1!A1>0"}, format: {bold: true}}},
    {kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 1},
    {kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false},
    {kind: "sheet.setTabColor", sheetId: "sheet-1", color: "#ff0000"},
    {kind: "sheet.setVisibility", sheetId: "sheet-1", visibility: "hidden"},
  ];
  for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.read().state, source = before.document.sheets["sheet-1"]!;
  const plan = prepareWorkbookSheetCopyOwners(before, source.id, budget());
  const copied = copyAuthoredSheet(source, plan.bindings, plan.mapping, budget());
  expect(copied).toMatchObject({id: "sheet-3", name: "Sheet1 (2)", visibility: "visible", showGridlines: false,
    frozenRows: 1, frozenColumns: 1, tabColor: source.tabColor});
  expect(copied.rowGroups).toEqual(source.rowGroups!.map(group => ({...group, id: plan.mapping.outlines[group.id]})));
  expect(copied.columnGroups).toEqual(source.columnGroups!.map(group => ({...group, id: plan.mapping.outlines[group.id]})));
  expect(copied.conditionalFormats![0]).toMatchObject({id: plan.mapping.rules[source.conditionalFormats![0]!.id],
    condition: {type: "formula", formula: "='Sheet1 (2)'!A1>0"}});
  expect(readStoredCell(copied.cells, 0, 0)).toMatchObject({value: {content: {formula: "='Sheet1 (2)'!B1"}}});
  expect(copied.borderEdges).toBe(source.borderEdges);
  expect(Object.isFrozen(copied.rowGroups)).toBe(true);
  expect(runtime.read().state).toBe(before);
  expect(source.visibility).toBe("hidden");
  expect(() => copyAuthoredSheet(source, plan.bindings, {...plan.mapping, outlines: {}}, budget())).toThrow("child identity");
  expect(() => copyAuthoredSheet(source, plan.bindings, plan.mapping,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
  expect(runtime.read().state).toBe(before);
});
