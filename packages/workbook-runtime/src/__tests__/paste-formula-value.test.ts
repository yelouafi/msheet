import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", range = (row: number) => ({start: {row, col: 0}, end: {row, col: 0}});
const options = {mode: "values" as const, operation: "none" as const, transpose: false, skipBlanks: false};

it.each([
  {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: ".", expected: "92307,69"},
  {locale: "en-US", decimalSeparator: ".", thousandsSeparator: ",", expected: "92307.69"},
])("freezes captured displayed precision using destination locale $locale and exact history", async ({expected, ...settings}) => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=120000/1.3"}]});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "#,##0.00"}}]});
    const source = runtime.snapshot().captureRange(sheetId, range(0));
    await runtime.execute({kind: "workbook.setSettings", settings});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "100"}]});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "0"}}, {row: 3, col: 0, format: {bold: true}}]});
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(3), options});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})).toMatchObject({input: expected, value: {kind: "number", value: 92307.69}, format: {bold: true}, source: {kind: "number", fractionDigits: 2}});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.format?.displayFormat).toBeUndefined();
    const after = runtime.snapshot().document();
    if (result.status !== "committed") throw Error("Expected paste commit");
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("falls back to the captured numeric value for nonnumeric custom display text", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=1/8"}]});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: '"quantity "0.00'}}]});
    const source = runtime.snapshot().captureRange(sheetId, range(0));
    await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ","}});
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(3), options})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})).toMatchObject({input: "0,125", value: {kind: "number", value: 0.125}});
  } finally {runtime.dispose();}
});
