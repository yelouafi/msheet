import { expect, it } from "vitest";
import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareWorkbookSheetCopyOwners } from "../prepare-sheet-copy-owners";
import { prepareWorkbookSheetCopyNames } from "../prepare-sheet-copy-names";
import { decodeDocumentNames } from "../features/document-names";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("assembles copied local names and complete new-caller coverage without replacing existing histories", async () => {
  const runtime = new WorkbookRuntime({rows: 16, cols: 5}, () => {});
  expect((await runtime.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
  for (const [name, sheetId, local] of [["Global", "sheet-1", false], ["Local", "sheet-1", true], ["Local", "sheet-2", true]] as const)
    expect((await runtime.execute({kind: "name.setFormula", name, sheetId, baseCell: {row: 0, col: 0}, refersTo: "=SUM($A$4:A1)",
      ...(local ? {scope: {kind: "worksheet", sheetId}} : {})})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 3, count: 1})).status).toBe("committed");
  const before = runtime.read().state, plan = prepareWorkbookSheetCopyOwners(before, "sheet-1", budget());
  const names = prepareWorkbookSheetCopyNames(before, plan, budget());
  expect(Object.keys(names)).toHaveLength(4);
  const globalKey = getNamedRangeStorageKey("Global"), globalBefore = before.document.namedRanges[globalKey]!;
  expect(names[globalKey]!.refersTo).toBe(globalBefore.refersTo);
  expect(names[globalKey]!.formulaBindings).toHaveLength(3);
  for (const old of globalBefore.formulaBindings!) expect(names[globalKey]!.formulaBindings!.find(caller => caller.callerSheetId === old.callerSheetId)).toBe(old);
  const copiedKey = getNamedRangeStorageKey("Local", {kind: "worksheet", sheetId: plan.bindings.target.id});
  expect(names[copiedKey]!.scope).toEqual({kind: "worksheet", sheetId: plan.bindings.target.id});
  expect(names[copiedKey]!.formulaBindings).toHaveLength(3);
  const copiedSheet = {...before.document.sheets["sheet-1"]!, ...plan.bindings.target};
  expect(decodeDocumentNames(JSON.parse(JSON.stringify(names)), {...before.document.sheets, [copiedSheet.id]: copiedSheet}, budget())).toEqual(names);
  expect(() => prepareWorkbookSheetCopyNames(before, plan, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
  expect(runtime.read().state).toBe(before);
});
