import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it("rewrites copied cells and renamed or deleted formula owners independently of host locale", async () => {
  const NativeNumberFormat = Intl.NumberFormat;
  const spy = vi.spyOn(Intl, "NumberFormat").mockImplementation(function (locale, options) {
    return new NativeNumberFormat(locale === undefined ? "de-DE" : locale, options);
  });
  const sheetId = "sheet-1", point = {row: 0, col: 0};
  const options = {rows: 10, cols: 10, formulaFunctionPacks: [FORMULA_FUNCTION_PACK]};
  const runtime = createWorkbookRuntime(options, () => {});
  const commit = async (command: WorkbookCommand) => {
    const before = runtime.snapshot().document();
    const result = await runtime.execute(command);
    if (result.status !== "committed") throw new Error(JSON.stringify(result));
    const after = runtime.snapshot().document();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), options, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    expect(loaded.runtime.snapshot().document()).toEqual(after);
    loaded.runtime.dispose();
  };
  try {
    await runtime.execute({kind: "workbook.setSettings", settings: {locale: "en-US", decimalSeparator: ".", thousandsSeparator: ","}});
    await commit({kind: "sheet.create", name: "Source"});
    await commit({kind: "cells.write", sheetId: "sheet-2", writes: [{...point, input: "2"}]});
    await commit({kind: "name.setFormula", name: "Rate", sheetId, baseCell: point, refersTo: "=SUM(Source!$A$1,1.5)"});
    await commit({kind: "cells.write", sheetId, writes: [
      {...point, input: "4"}, {row: 1, col: 0, input: "8"},
      {row: 0, col: 1, input: "=SUM(A1,1.5)"}, {row: 0, col: 2, input: "=SUM(Rate,0.5)"},
    ]});
    await commit({kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId,
      sourceRange: {start: {row: 0, col: 1}, end: {row: 0, col: 1}}, targetStart: {row: 1, col: 1}});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})).toMatchObject({input: "=SUM(A2,1.5)", value: {kind: "number", value: 9.5}});
    await commit({kind: "sheet.rename", sheetId: "sheet-2", name: "Renamed"});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 4});
    await commit({kind: "name.rename", name: "Rate", newName: "NewRate"});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})).toMatchObject({input: "=SUM(NewRate,0.5)", value: {kind: "number", value: 4}});
    await commit({kind: "sheet.delete", sheetId: "sheet-2"});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toMatchObject({kind: "error", type: "#REF!"});
  } finally {runtime.dispose(); spy.mockRestore();}
});
