import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {decodeDocumentSheetHeaders} from "../features/document-sheet-headers";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const sheetId = "sheet-1";
const budget = () => createCalculationBudget(resolveCalculationLimits());
it.each([true, false])("decodes and round-trips showZeros=%s through duplication and history", async showZeros => {
  const seed = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  const document = seed.snapshot().document(); seed.dispose();
  const input = {...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId], showZeros}}};
  const headers = decodeDocumentSheetHeaders(input.sheets, input.sheetOrder, null, budget());
  expect(Object.keys(headers.sheets)).toEqual([sheetId]);
  expect(headers.sheets[sheetId]).toMatchObject({showZeros});
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(input)), {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    expect(runtime.snapshot().sheet(sheetId)).toMatchObject({showZeros});
    expect(runtime.snapshot().document()).toEqual(input);
    const result = await runtime.execute({kind: "sheet.duplicate", sheetId, beforeSheetId: null});
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected duplicate commit");
    const copied = runtime.snapshot().document();
    expect(copied.sheetOrder).toEqual([sheetId, "sheet-2"]);
    expect(copied.sheets["sheet-2"]).toMatchObject({showZeros});
    expect(runtime.snapshot().sheet("sheet-2")).toMatchObject({showZeros});
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(input);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(copied);
  } finally {runtime.dispose();}
});
it.each([null, 0, 1, "false", "true", {}, []])("rejects non-boolean native showZeros %j", showZeros => {
  const sheet = {id: "s", name: "Sheet", gridRows: 5, gridCols: 5, showZeros};
  expect(() => decodeDocumentSheetHeaders({s: sheet}, ["s"], null, budget())).toThrow(TypeError);
});
it("keeps an absent native showZeros absent and exposes the true default", () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const document = runtime.snapshot().document();
    expect(document.sheets[sheetId]).not.toHaveProperty("showZeros");
    expect(runtime.snapshot().sheet(sheetId)).toMatchObject({showZeros: true});
    const headers = decodeDocumentSheetHeaders(document.sheets, document.sheetOrder, null, budget());
    expect(headers.sheets[sheetId]).not.toHaveProperty("showZeros");
  } finally {runtime.dispose();}
});
