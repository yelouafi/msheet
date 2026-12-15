import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it.each(["workbook", "worksheet"] as const)("preserves uniform converted-table %s names, future callers and later edits without a loss warning", async kind => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime({...options, rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  try {
    await commit({kind: "sheet.create", name: "Other"});
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "Amount"}, {row: 2, col: 1, input: "3"}]});
    await commit({kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 1}});
    await commit({kind: "name.setFormula", sheetId, name: "TotalAmount", scope: kind === "workbook" ? {kind} : {kind, sheetId},
      baseCell: {row: 0, col: 0}, refersTo: "=SUM(T[Amount])"});
    await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document, options);
    expect(exported.warnings).toEqual([]);
    expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(document);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, options, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    const reopened = loaded.runtime;
    try {
      expect(await reopened.execute({kind: "sheet.create", name: "Later"})).toMatchObject({status: "committed"});
      const later = reopened.snapshot().sheets.find(sheet => sheet.name === "Later")!.id;
      const callers = [sheetId, "sheet-2", later];
      for (const caller of callers) {
        const formula = kind === "worksheet" ? "=Sheet1!TotalAmount" : "=TotalAmount";
        expect(await reopened.execute({kind: "cells.write", sheetId: caller, writes: [{row: 7, col: 5, input: formula}]})).toMatchObject({status: "committed"});
        expect(reopened.snapshot().cell(caller, {row: 7, col: 5})?.value).toEqual({kind: "number", value: 3});
      }
      expect(await reopened.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "9"}]})).toMatchObject({status: "committed"});
      for (const caller of callers) expect(reopened.snapshot().cell(caller, {row: 7, col: 5})?.value).toEqual({kind: "number", value: 9});
    } finally {reopened.dispose();}
  } finally {runtime.dispose();}
});

it("keeps the warning for explicit current-row names whose converted formula depends on the caller", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  try {
    for (const command of [
      {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "Amount"}, {row: 2, col: 1, input: "3"}]},
      {kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 1}},
      {kind: "name.setFormula", sheetId, name: "CurrentAmount", baseCell: {row: 2, col: 1}, refersTo: "=T[@Amount]"},
      {kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"},
    ] satisfies WorkbookCommand[]) expect(await runtime.execute(command)).toMatchObject({status: "committed"});
    const exported = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    expect(exported.warnings).toContainEqual(expect.objectContaining({code: "named-ranges", message: expect.stringContaining('Named formula "CurrentAmount" loses')}));
  } finally {runtime.dispose();}
});
