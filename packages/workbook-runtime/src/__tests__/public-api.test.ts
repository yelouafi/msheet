import { expect, it, vi } from "vitest";
import * as api from "@msheet/workbook-runtime";
import * as validation from "@msheet/workbook-runtime/validation";
import type { WorkbookCommand, WorkbookHistoryChange, WorkbookRuntime } from "@msheet/workbook-runtime";

it("exports semantic factories, prepared loads, document validation and provenance, range adapters, fixed color criteria and the read-budget error", () => {
  expect(Object.keys(api).sort()).toEqual(["AXIS_PASTE_EDGE_MESSAGE", "CALCULATION_SEMANTICS_VERSION", "CalculationLimitError", "authoredPageFormulaCoordinates", "axisSpans", "captureWorkbookDocument", "captureWorkbookFormulaFunctionPacks", "captureWorkbookNumericBackend", "chartCategoryLineOrientation", "chartCategorySourceLine", "chartDataCategoryPoints", "chartRangeSourceBounds", "chartSourceLineIdentity", "chartSourceLineMatchesPoints", "chartUsesSourceIndex", "concreteEffectiveFormat", "createCalculationBudget", "createWorkbookRangeDocumentImportTask", "createWorkbookRuntime", "dedupeChartCategoryLines", "exportWorkbookRangeDocument", "importWorkbookRangeDocument", "importWorkbookRangeDocuments", "importWorkbookRuntime", "isCommittedWorkbookDocument", "loadPreparedWorkbookRuntime", "loadWorkbookRuntime", "normalizeWorkbookRegionalSettings", "packAuthoredCellPages", "prepareWorkbookImportLoad", "prepareWorkbookLoad", "preparedWorkbookLoadDocument", "preparedWorkbookLoadReader", "readSheetFilterMode", "readSheetFilteredRows", "resolveCalculationLimits", "resolveChartCategoryStyles", "resolveChartSeriesSource", "startLoadWorkbookRuntime", "validateWorkbookDocument", "validateWorkbookDocumentReader", "validationFormulaBasis"]);
  expect(Object.keys(validation)).toEqual(["validateWorkbookDocument", "validateWorkbookDocumentReader", "isCommittedWorkbookDocument"]);
  expect(validation.isCommittedWorkbookDocument).toBe(api.isCommittedWorkbookDocument);
  expect(validation.validateWorkbookDocument).toBe(api.validateWorkbookDocument);
  const runtime: WorkbookRuntime = api.createWorkbookRuntime({}, () => {});
  expect(Object.keys(runtime).sort()).toEqual(["attachRowHeightResolver", "cancelPendingCommands", "checkCellShift", "composeHistory", "dispose", "execute", "pendingCommandCount", "refreshRowHeights", "restore", "restoreWithRowHeightRefresh", "setFormulaFunctionPacks", "snapshot", "submit", "subscribe", "subscribePendingCommands"]);
  expect(Object.getPrototypeOf(runtime)).toBe(Object.prototype);
  expect(Object.isFrozen(runtime)).toBe(true);
  expect(runtime).not.toHaveProperty("read");
  expect(runtime).not.toHaveProperty("prepare");
  const {snapshot, execute, restore, subscribe, setFormulaFunctionPacks} = runtime;
  expect(snapshot()).toBe(runtime.snapshot());
  expect(typeof execute).toBe("function");
  expect(typeof restore).toBe("function");
  expect(typeof setFormulaFunctionPacks).toBe("function");
  const unsubscribe = subscribe(() => {});
  expect(typeof unsubscribe).toBe("function");
  unsubscribe();
});

it("owns submitted data and queues observer commands through detached public methods", async () => {
  const report = vi.fn(), runtime = api.createWorkbookRuntime({}, report);
  const {snapshot, execute, subscribe, restore} = runtime;
  const initial = snapshot();
  let nested: ReturnType<WorkbookRuntime["execute"]> | undefined;
  subscribe(commit => {
    if (commit.after.revision === 1) nested = execute({kind: "workbook.rememberColor", color: "#abcdef"});
  });
  const writes = [{row: 0, col: 0, input: "7"}];
  const command: WorkbookCommand = {kind: "cells.write", sheetId: "sheet-1", writes};
  const pending = execute(command);
  writes[0].input = "99";
  const result = await pending, later = await nested;
  if (result.status !== "committed" || later?.status !== "committed") throw new Error("Expected two commits");
  expect(later.commit.before).toBe(result.commit.after);
  expect(result.commit.after.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
  expect(initial.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(snapshot().customColors).toEqual(["#abcdef"]);
  const history: WorkbookHistoryChange = later.commit.history;
  expect((await restore(history, "undo")).status).toBe("committed");
  expect(snapshot().customColors).toEqual([]);
  expect((await restore(result.commit.history, "undo")).status).toBe("committed");
  expect(snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(report).not.toHaveBeenCalled();
});

it("rejects invalid history direction without interpreting it as redo", async () => {
  const runtime = api.createWorkbookRuntime({}, () => {});
  const result = await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false});
  if (result.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(result.commit.history, "undo");
  const before = runtime.snapshot();
  // @ts-expect-error Simulate an untyped host passing an invalid direction.
  expect(await runtime.restore(result.commit.history, "anything")).toMatchObject({status: "rejected", code: "invalidHistoryDirection"});
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
});

it("validates host callbacks and reports bounded read errors through the public entry point", () => {
  // @ts-expect-error Simulate an untyped host omitting its required reporter.
  expect(() => api.createWorkbookRuntime({})).toThrow(TypeError);
  const runtime = api.createWorkbookRuntime({calculationLimits: {maxArrayCells: 1}}, () => {});
  // @ts-expect-error Simulate an untyped host passing an invalid listener.
  expect(() => runtime.subscribe(null)).toThrow(TypeError);
  expect(() => runtime.snapshot().cells("sheet-1", {start: {row: 0, col: 0}, end: {row: 1, col: 1}}))
    .toThrow(api.CalculationLimitError);
});

it("document validation accepts no option to tolerate recorded resource errors", () => {
  type ValidationOptions = NonNullable<Parameters<typeof api.validateWorkbookDocument>[1]>;
  const keys = ["calculationLimits", "capturedFormulaFunctionPacks", "formulaFunctionPacks", "numericBackend", "resultAgreement"] as const satisfies readonly (keyof ValidationOptions)[];
  // @ts-expect-error acceptRecordedResourceErrors was removed: a recorded #CALC! agrees under plain strict validation.
  const removed: ValidationOptions = {acceptRecordedResourceErrors: true};
  expect(keys).toHaveLength(5);
  expect(Object.keys(removed)).toEqual(["acceptRecordedResourceErrors"]);
});
