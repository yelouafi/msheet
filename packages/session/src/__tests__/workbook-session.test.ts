import { expect, it, vi } from "vitest";
import type { PivotComputationOutput } from "@msheet/pivot";
import { createWorkbookSession, loadWorkbookSession, type WorkbookSessionSnapshot } from "../workbook-session";
const write = (input: string) => ({kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});

it("disposes an in-flight Pivot task and leaves retained workbook/history snapshots unchanged", async () => {
  let reject!: (error: unknown) => void;
  const computation = new Promise<PivotComputationOutput>((_resolve, no) => {reject = no;});
  const cancel = vi.fn(), execute = vi.fn(() => ({result: computation, cancel}));
  const session = createWorkbookSession({rows: 10, cols: 10, pivotComputationExecutor: {execute}}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  const before = session.snapshot(), listener = vi.fn(); session.subscribe(listener);
  const pending = session.execute({kind: "pivot.createOnNewSheet", name: "Report", sheetName: "Report",
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  await vi.waitFor(() => expect(execute).toHaveBeenCalledOnce());
  session.dispose(); session.dispose();
  expect(await pending).toMatchObject({status: "rejected", code: "disposed"});
  expect(cancel).toHaveBeenCalledOnce(); expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().pendingCommandCount).toBe(0);
  reject(new Error("Worker ended late")); await Promise.resolve();
  expect(listener).toHaveBeenCalledOnce(); expect(session.snapshot().history).toEqual(before.history);
});

it("cancels in-flight work without closing the session and then executes queued edits in order", async () => {
  const cancel = vi.fn(), execute = vi.fn(() => ({result: new Promise<PivotComputationOutput>(() => {}), cancel}));
  const session = createWorkbookSession({rows: 10, cols: 10, pivotComputationExecutor: {execute}}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  const before = session.snapshot(), counts: number[] = [];
  session.subscribe(snapshot => counts.push(snapshot.pendingCommandCount));
  const pending = session.execute({kind: "pivot.createOnNewSheet", name: "Report", sheetName: "Report",
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  await vi.waitFor(() => expect(session.snapshot().pendingCommandCount).toBe(1));
  expect(session.snapshot().workbook).toBe(before.workbook);
  const queued = session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "7"}]});
  expect(session.cancelPendingCommands()).toBe(true);
  expect(session.cancelPendingCommands()).toBe(false);
  expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
  expect((await queued).status).toBe("committed");
  expect(counts.slice(1)).toHaveLength(2);
  expect(cancel).toHaveBeenCalledOnce(); expect(counts[0]).toBe(1); expect(counts.slice(1).every(count => count === 0)).toBe(true);
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  session.dispose();
});

it("publishes workbook and history coherently through one owned session root", async () => {
  const session = createWorkbookSession({}, () => {}), observed: WorkbookSessionSnapshot[] = [];
  session.subscribe(snapshot => {expect(session.snapshot()).toBe(snapshot); observed.push(snapshot);});
  const first = write("10"), pending = session.execute(first);
  first.writes[0].input = "999";
  await pending;
  expect(observed).toHaveLength(1);
  expect(observed[0].workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  expect(observed[0].history).toEqual({undoDepth: 1, redoDepth: 0});
  await session.execute(write("10"));
  await session.execute({...write("20"), sheetId: "missing"});
  expect(observed).toHaveLength(1);
  await session.undo();
  expect(observed[1].workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(observed[1].history).toEqual({undoDepth: 0, redoDepth: 1});
  await session.redo();
  expect(observed[2].workbook.document()).toEqual(observed[0].workbook.document());
  expect(observed[0].history).toEqual({undoDepth: 1, redoDepth: 0});
  expect(Object.keys(session).sort()).toEqual(["activateSheet", "applyBorderPreset", "applyFormulaCompletion", "applyFormulaSignatureOption", "attachRowHeightResolver", "autoFitHeader", "beginEdit", "beginReferencePick", "canPickFormulaReference", "cancelEdit", "cancelFormatPainter", "cancelHeaderAutoFit", "cancelPendingCommands", "cancelReferencePick", "captureFormatPainter", "captureNavigation", "clearClipboard", "clearHistory", "clearSelection", "clearValidationFeedback", "commitEdit", "commitEditAndNavigate", "commitEditAndSelect", "commitEditAndTab", "commitNameBoxValue", "commitReferencePick", "copySelection", "createSheet", "createTableFromReference", "cutSelection", "dismissClipboardOverlay", "dispatchNamedRangeCommand", "dispose", "duplicateSheet", "execute", "exportClipboardDocuments", "fillSelection", "findAll", "findNext", "finishFormulaReference", "formatSelection", "goTo", "goToLastCell", "handleFormulaAssistKey", "importRows", "insertEditText", "markReferencePickGesture", "moveFormulaReference", "moveSheetBefore", "navigate", "paintFormats", "pasteClipboard", "pasteClipboardDocuments", "pasteSpecial", "pasteSpecialDocuments", "pasteText", "pickFormulaReference", "prepareContextMenu", "redo", "refreshRowHeights", "replaceAll", "replaceAndFindNext", "replaceMatch", "replaceNext", "requestCellShiftAvailability", "select", "selectAll", "selectCell", "selectCellsByKind", "selectCurrentRegion", "selectEntire", "selectFindMatch", "selectHeader", "selectSheetObject", "selectVisibleCells", "setBorderStyle", "setChartReference", "setConditionalFormatReference", "setEditInput", "setEditSelection", "setFormulaAssistIndex", "setFormulaFunctionPacks", "setPrintScope", "snapshot", "startFormulaSuggestion", "subscribe", "tab", "trackRangeTarget", "undo"]);
  expect(Object.isFrozen(session)).toBe(true);
  session.dispose();
});

it("isolates observers and queues their commands after the publication they observe", async () => {
  const failure = new Error("observer"), errors: unknown[] = [], session = createWorkbookSession({}, error => errors.push(error));
  let followup: ReturnType<typeof session.execute> | undefined;
  session.subscribe(() => {throw failure;});
  session.subscribe(snapshot => {if (snapshot.workbook.revision === 1) followup = session.execute(write("20"));});
  await session.execute(write("10")); await followup;
  expect(errors).toEqual([failure, failure]);
  expect(session.snapshot().history.undoDepth).toBe(2);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("20");
  const old = session.snapshot();
  await session.clearHistory();
  expect(session.snapshot().workbook).toBe(old.workbook);
  expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
  session.dispose();
});

it("validates document loading into a new isolated session and cancels undispatched work on disposal", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute(write("10"));
  const loaded = loadWorkbookSession(session.snapshot().workbook.document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(loaded.session.snapshot().workbook.document()).toEqual(session.snapshot().workbook.document());
  expect(loaded.session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
  await loaded.session.execute(write("20"));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  expect(loadWorkbookSession({}, {}, () => {}).status).toBe("rejected");
  const pending = loaded.session.execute(write("30"));
  loaded.session.dispose();
  await expect(pending).rejects.toThrow("disposed");
  expect(loaded.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("20");
  expect(() => loaded.session.subscribe(() => {})).toThrow("disposed");
  session.dispose();
});
