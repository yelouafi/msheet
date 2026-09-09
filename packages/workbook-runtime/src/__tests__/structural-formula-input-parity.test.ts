import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1";
it("rewrites a same-sheet formula and value after inserting the leading worksheet row", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "=A1+5"}]});
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.input).toBe("10");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})).toMatchObject({input: "=A2+5", value: {kind: "number", value: 15}});
    if (result.status !== "committed") throw Error("Expected insert commit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("rewrites canonical French-input formulas through row insertion without changing their value", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "20"}, {row: 2, col: 0, input: "=SOMME(A1;A2)"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.input).toBe("=SUM(A1,A2)");
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 1, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})).toMatchObject({input: "=SUM(A1,A3)", value: {kind: "number", value: 30}});
    expect(runtime.snapshot().cellEditorInput(sheetId, {row: 3, col: 0})).toBe("=SOMME(A1;A3)");
  } finally {runtime.dispose();}
});
it("rewrites canonical French-input formulas through row deletion without changing their value", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "20"}, {row: 2, col: 0, input: "30"}, {row: 3, col: 0, input: "=SOMME(A1;A3)"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.input).toBe("=SUM(A1,A3)");
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 1, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})).toMatchObject({input: "=SUM(A1,A2)", value: {kind: "number", value: 40}});
    expect(runtime.snapshot().cellEditorInput(sheetId, {row: 2, col: 0})).toBe("=SOMME(A1;A2)");
  } finally {runtime.dispose();}
});
it("quotes a renamed sheet in dependent formulas and preserves their numeric values", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
    await runtime.execute({kind: "cells.edit", sheetId, row: 0, col: 0, input: "100"});
    await runtime.execute({kind: "cells.edit", sheetId: "sheet-2", row: 0, col: 0, input: "=Sheet1!A1"});
    expect((await runtime.execute({kind: "sheet.rename", sheetId, name: "Input Data"})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})).toMatchObject({input: "='Input Data'!A1", value: {kind: "number", value: 100}});
  } finally {runtime.dispose();}
});
