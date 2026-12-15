import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookReferenceHighlightsReadModel} from "../workbook-reference-highlights";
it("owns compact panel ranges without workbook/history writes and preserves the host across navigation", async () => {
  const session = createWorkbookSession({rows: 1000000, cols: 10}, () => {}), initial = session.snapshot(), listener = vi.fn();
  const ranges = [{start: {row: 0, col: 0}, end: {row: 999999, col: 1}}];
  const unsubscribe = session.subscribe(listener);
  session.setConditionalFormatReference({target: "applyRange", sheetId: "sheet-1", cell: {row: 0, col: 0}, ranges});
  expect(listener).toHaveBeenCalledTimes(1); unsubscribe();
  const captured = session.snapshot(), model = getWorkbookReferenceHighlightsReadModel(captured);
  ranges[0].end.row = 0;
  expect(model).toMatchObject({status: "available", refs: [{sheet: "Sheet1", cells: [{row: 0, col: 0}, {row: 999999, col: 1}]}]});
  expect(captured.workbook).toBe(initial.workbook); expect(captured.history).toBe(initial.history);
  await session.createSheet("Other");
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toEqual(model);
  session.setConditionalFormatReference(null);
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot()).status).toBe("inactive");
  expect(getWorkbookReferenceHighlightsReadModel(captured)).toEqual(model);
  session.dispose();
});
it("prioritizes cell edit references, then restores panel references", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  session.setConditionalFormatReference({target: "formulaInput", sheetId: "sheet-1", cell: {row: 0, col: 0}, input: "=B2"});
  session.beginEdit("=C3");
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toMatchObject({refs: [{label: "C3"}]});
  session.cancelEdit();
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toMatchObject({refs: [{label: "B2", sheet: "Sheet1"}]});
  session.dispose();
});
it("rejects invalid origins atomically, reports read limits, and suppresses deleted owners", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxExpressionSteps: 4}}, () => {}), initial = session.snapshot();
  expect(() => session.setConditionalFormatReference({target: "applyRange", sheetId: "sheet-1", cell: {row: 0, col: 0},
    ranges: [{start: {row: 0, col: 0}, end: {row: 1048576, col: 0}}]})).toThrow();
  expect(session.snapshot()).toBe(initial);
  session.setConditionalFormatReference({target: "formulaInput", sheetId: "sheet-1", cell: {row: 0, col: 0}, input: "=A1:B3"});
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toEqual({status: "calculationLimit"});
  session.setConditionalFormatReference({target: "formulaInput", sheetId: "sheet-1", cell: {row: 0, col: 0}, input: "=A1"});
  const capture = session.snapshot(); await session.createSheet("Other");
  await session.execute({kind: "sheet.delete", sheetId: "sheet-1"});
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot()).status).toBe("inactive");
  expect(getWorkbookReferenceHighlightsReadModel(capture).status).toBe("available");
  session.dispose();
});
