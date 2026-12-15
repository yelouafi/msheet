import { expect, it, vi } from "vitest";
import { createSelection } from "@msheet/core/selection";
import { createWorkbookSession } from "@msheet/session";
import { WorkbookInteractionController } from "../workbook-interaction";

function setup() {
  const session = createWorkbookSession({ rows: 10, cols: 10 }, () => {});
  const errors = vi.fn();
  const controller = new WorkbookInteractionController(session, errors);
  return { session, controller, errors, dispose: () => { controller.dispose(); session.dispose(); } };
}

it("dismisses a captured grid copy with Escape without changing the workbook or selection", async () => {
  const {session, controller, dispose} = setup();
  await session.pasteText("3\t=A1*2");
  const copied = controller.handleCopyRange("grid");
  if (copied?.status !== "copied") throw new Error("Expected rich copy");
  const before = session.snapshot();
  expect(controller.handlePasteCaptured("formulaBar", copied.clipboard)).toBeNull();
  await controller.handleGridKey({key: "Escape"});
  expect(session.snapshot().clipboard).toBeNull();
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toEqual(before.history);
  expect(session.snapshot().selection).toBe(before.selection);
  expect(controller.handlePasteCaptured("grid", copied.clipboard)).toBeNull();
  const cleared = session.snapshot();
  await controller.handleGridKey({key: "Escape"});
  expect(session.snapshot()).toBe(cleared);
  dispose();
});

it("leaves clipboard dismissal to grid Escape while an editor is active", async () => {
  const {session, controller, dispose} = setup();
  controller.handleCopyRange("grid");
  const clipboard = session.snapshot().clipboard;
  session.beginEdit("draft");
  expect(controller.handleGridKey({key: "Escape"})).toBeNull();
  expect(session.snapshot().clipboard).toBe(clipboard);
  expect(controller.handleCopyRange("cell")).toBeNull();
  dispose();
});

it("extends header drags on their original axis through headers and body cells", async () => {
  const {session, controller, dispose} = setup();
  await controller.beginHeaderPointer(1, "sheet-1", {kind: "row", index: 2});
  expect(controller.getSelectionPointer(1)).toEqual({sheetId: "sheet-1", axis: "row"});
  expect(controller.getSelectionPointer(2)).toBeNull();
  await controller.moveHeaderPointer(2, "sheet-1", {kind: "row", index: 8});
  await controller.moveHeaderPointer(1, "sheet-1", {kind: "column", index: 8});
  expect(session.snapshot().selectionFocus).toMatchObject({row: 2, axis: "row"});
  await controller.moveHeaderPointer(1, "sheet-1", {kind: "row", index: 5});
  await controller.moveCellPointer(1, "sheet-1", {row: 6, col: 4});
  expect(session.snapshot().selection.ranges).toEqual([{whole: "rows", start: {row: 2, col: 0}, end: {row: 6, col: 9}}]);
  controller.endCellPointer(1);
  expect(controller.getSelectionPointer(1)).toBeNull();
  await controller.moveHeaderPointer(1, "sheet-1", {kind: "row", index: 8});
  expect(session.snapshot().selectionFocus).toMatchObject({row: 6, axis: "row"});
  await controller.beginHeaderPointer(3, "sheet-1", {kind: "column", index: 4});
  await controller.moveHeaderPointer(3, "sheet-1", {kind: "column", index: 1});
  expect(session.snapshot().selection.ranges).toEqual([{whole: "columns", start: {row: 0, col: 4}, end: {row: 9, col: 1}}]);
  expect(session.snapshot().history.undoDepth).toBe(0); dispose();
});

it("drags whole-axis formula references through header and body targets without committing the draft", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "=SUM("});
  await controller.beginHeaderPointer(4, "sheet-1", {kind: "column", index: 1});
  expect(session.snapshot().editing?.input).toBe("=SUM(B:B");
  expect(controller.getSelectionPointer(4)).toEqual({sheetId: "sheet-1", axis: "column"});
  await controller.moveHeaderPointer(4, "sheet-1", {kind: "column", index: 3});
  await controller.moveCellPointer(4, "sheet-1", {row: 6, col: 4});
  expect(session.snapshot().editing?.input).toBe("=SUM(B:E");
  controller.endCellPointer(4);
  await controller.moveHeaderPointer(4, "sheet-1", {kind: "column", index: 6});
  expect(session.snapshot().editing?.input).toBe("=SUM(B:E");
  expect(controller.getState().keyboardTarget).toBe("editor");
  expect(session.snapshot().history.undoDepth).toBe(0); dispose();
});

it("picks the corner in formula point mode without starting a drag or committing", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "=SUM("});
  const before = session.snapshot();
  await controller.beginHeaderPointer(4, "sheet-1", {kind: "all"});
  expect(session.snapshot().editing).toMatchObject({input: "=SUM(1:1048576", status: "editing"});
  expect(controller.getSelectionPointer(4)).toBeNull();
  expect(controller.getState()).toEqual({keyboardTarget: "editor", formulaReferencePointerId: null, cellSelectionPointerId: null});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
  dispose();
});

it("replaces an existing axis reference with the corner and resets the next Shift header anchor", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "=SUM("});
  const before = session.snapshot();
  await controller.beginHeaderPointer(4, "sheet-1", {kind: "column", index: 2});
  expect(session.snapshot().editing?.input).toBe("=SUM(C:C");
  await controller.beginHeaderPointer(5, "sheet-1", {kind: "row", index: 4}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(5:5");
  expect(controller.getSelectionPointer(5)).toEqual({sheetId: "sheet-1", axis: "row"});
  await controller.beginHeaderPointer(6, "sheet-1", {kind: "all"});
  expect(session.snapshot().editing).toMatchObject({input: "=SUM(1:1048576", status: "editing", reference: {axis: "all"}});
  expect(controller.getState()).toEqual({keyboardTarget: "editor", formulaReferencePointerId: null, cellSelectionPointerId: null});
  expect(controller.getSelectionPointer(4)).toBeNull();
  expect(controller.getSelectionPointer(5)).toBeNull();
  expect(controller.getSelectionPointer(6)).toBeNull();
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
  await controller.beginHeaderPointer(7, "sheet-1", {kind: "column", index: 4}, true);
  expect(session.snapshot().editing).toMatchObject({input: "=SUM(E:E", status: "editing", reference: {axis: "column", anchor: {row: 0, col: 4}}});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
  dispose();
});

it("retains a released header drag across draft commit and invalidates it on newer input", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  const begin = controller.beginHeaderPointer(1, "sheet-1", {kind: "column", index: 2});
  await controller.moveHeaderPointer(1, "sheet-1", {kind: "column", index: 5});
  controller.endCellPointer(1);
  expect((await begin)?.status).toBe("committed");
  expect(session.snapshot().selection.ranges).toEqual([{whole: "columns", start: {row: 0, col: 2}, end: {row: 9, col: 5}}]);
  expect(controller.getState().cellSelectionPointerId).toBeNull();
  expect(session.snapshot().history.undoDepth).toBe(1);
  await controller.beginHeaderPointer(2, "sheet-1", {kind: "row", index: 1});
  session.select("sheet-1", createSelection({row: 7, col: 7}));
  await controller.moveHeaderPointer(2, "sheet-1", {kind: "row", index: 8});
  expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 7});
  expect(controller.getState().cellSelectionPointerId).toBeNull(); dispose();
});

it("copies grid text without changing history and leaves editor copy native", async () => {
  const {session, controller, dispose} = setup();
  await session.pasteText("one\ttwo");
  const before = session.snapshot();
  expect(controller.handleCopyText("grid")).toMatchObject({status: "available", text: "one\ttwo"});
  expect(session.snapshot()).toBe(before);
  expect(controller.handleCopyText("cell")).toBeNull();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  expect(controller.handleCopyText("grid")).toBeNull();
  expect(controller.handleCopyText("formulaBar")).toBeNull();
  dispose();
});

it("routes grid text paste to one command and editor paste to draft insertion", async () => {
  const {session, controller, dispose} = setup();
  expect((await controller.handlePasteText("1\t2", "grid"))?.status).toBe("committed");
  expect(session.snapshot().history.undoDepth).toBe(1);
  await controller.dispatch({kind: "beginEdit", input: "hello"});
  session.setEditSelection(1, 4);
  expect(controller.handlePasteText("ignored", "grid")).toBeNull();
  await controller.handlePasteText("A\tB\nC", "cell");
  expect(session.snapshot().editing?.input).toBe("hA\tB\nCo");
  expect(session.snapshot().history.undoDepth).toBe(1);
  session.setEditSelection(0, session.snapshot().editing!.input.length);
  await controller.handlePasteText("formula bar", "formulaBar");
  expect(session.snapshot().editing?.input).toBe("formula bar");
  expect(session.snapshot().history.undoDepth).toBe(1);
  dispose();
});

it("leaves editor paste unhandled when no editable draft exists", async () => {
  const {session, controller, dispose} = setup();
  expect(controller.handlePasteText("text", "cell")).toBeNull();
  await controller.dispatch({kind: "beginEdit", input: "1"});
  const pending = session.commitEdit();
  expect(controller.handlePasteText("text", "formulaBar")).toBeNull();
  await pending;
  dispose();
});

it("publishes an edit and pointer destination atomically and restores both through history", async () => {
  const { session, controller, dispose } = setup();
  await controller.dispatch({ kind: "beginEdit", input: "42" });
  expect(controller.getState().keyboardTarget).toBe("editor");
  const observed: string[] = [];
  session.subscribe(snapshot => {
    if (!snapshot.editing) observed.push(`${snapshot.workbook.cell("sheet-1", { row: 0, col: 0 })?.input}:${snapshot.selection.activeCell.row}`);
  });
  const result = await controller.dispatch({ kind: "select", sheetId: "sheet-1", selection: createSelection({ row: 2, col: 1 }) });
  expect(result?.status).toBe("committed");
  expect(observed).toEqual(["42:2"]);
  expect(controller.getState().keyboardTarget).toBe("grid");
  await controller.dispatch({ kind: "undo" });
  expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
  expect(session.snapshot().workbook.cell("sheet-1", { row: 0, col: 0 })).toBeUndefined();
  await controller.dispatch({ kind: "redo" });
  expect(session.snapshot().selection.activeCell).toEqual({ row: 2, col: 1 });
  dispose();
});

it("preserves newer pointer selection while a previous edit commit is pending", async () => {
  const { session, controller, dispose } = setup();
  await controller.dispatch({ kind: "beginEdit", input: "7" });
  const first = controller.dispatch({ kind: "select", sheetId: "sheet-1", selection: createSelection({ row: 1, col: 0 }) });
  await controller.dispatch({ kind: "select", sheetId: "sheet-1", selection: createSelection({ row: 5, col: 0 }) });
  await first;
  expect(session.snapshot().selection.activeCell.row).toBe(5);
  expect(session.snapshot().workbook.cell("sheet-1", { row: 0, col: 0 })?.input).toBe("7");
  expect(session.snapshot().history.undoDepth).toBe(1);
  dispose();
});

it("leaves a rejected edit available and does not navigate", async () => {
  const { session, controller, dispose } = setup();
  await controller.dispatch({ kind: "beginEdit", input: "7" });
  await session.execute({ kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "99" }] });
  const result = await controller.dispatch({ kind: "select", sheetId: "sheet-1", selection: createSelection({ row: 2, col: 0 }) });
  expect(result?.status).toBe("rejected");
  expect(session.snapshot().editing?.input).toBe("7");
  expect(session.snapshot().selection.activeCell.row).toBe(0);
  expect(controller.getState().keyboardTarget).toBe("editor");
  await controller.dispatch({ kind: "cancelEdit" });
  expect(session.snapshot().editing).toBeNull();
  dispose();
});

it("isolates observers and disposal without disposing the shared session", async () => {
  const { session, controller, errors, dispose } = setup();
  const listener = vi.fn();
  controller.subscribe(() => { throw new Error("observer"); });
  controller.subscribe(listener);
  await controller.dispatch({ kind: "beginEdit", input: "1" });
  expect(errors).toHaveBeenCalledTimes(1);
  expect(listener).toHaveBeenCalledTimes(1);
  const pending = controller.dispatch({ kind: "commitEdit" });
  controller.dispose();
  await pending;
  expect(listener).toHaveBeenCalledTimes(1);
  await expect(controller.dispatch({ kind: "undo" })).rejects.toThrow("disposed");
  expect(session.snapshot().workbook.cell("sheet-1", { row: 0, col: 0 })?.input).toBe("1");
  dispose();
});

it("respects newer focus intents submitted by session observers", async () => {
  const { session, controller, dispose } = setup();
  session.subscribe(snapshot => {
    if (snapshot.editing) void controller.dispatch({ kind: "keyboardTarget", target: "grid" });
  });
  await controller.dispatch({ kind: "beginEdit", input: "9" });
  expect(session.snapshot().editing?.input).toBe("9");
  expect(controller.getState().keyboardTarget).toBe("grid");
  dispose();
});

it("initializes from an existing edit and follows external cancellation", async () => {
  const session = createWorkbookSession({ rows: 10, cols: 10 }, () => {});
  session.beginEdit("3");
  const controller = new WorkbookInteractionController(session, () => {});
  expect(controller.getState().keyboardTarget).toBe("editor");
  session.cancelEdit();
  expect(controller.getState().keyboardTarget).toBe("grid");
  controller.dispose(); session.dispose();
});

it("normalizes grid arrows, edit initiation and history while leaving editor and unsupported keys alone", async () => {
  const { session, controller, dispose } = setup();
  await controller.handleGridKey({ key: "ArrowRight" });
  await controller.handleGridKey({ key: "ArrowDown", shift: true });
  expect(session.snapshot().selection.ranges[0]).toEqual({ start: { row: 0, col: 1 }, end: { row: 1, col: 1 } });
  expect(controller.handleGridKey({ key: "ArrowRight", ctrl: true })).toBeNull();
  expect(controller.handleGridKey({ key: "Tab", ctrl: true })).toBeNull();
  await controller.handleGridKey({ key: "8" });
  expect(controller.handleGridKey({ key: "ArrowLeft" })).toBeNull();
  await controller.dispatch({ kind: "commitEdit" });
  await controller.handleGridKey({ key: "Z", meta: true });
  expect(session.snapshot().history.redoDepth).toBe(1);
  await controller.handleGridKey({ key: "Z", meta: true, shift: true });
  expect(session.snapshot().workbook.cell("sheet-1", { row: 0, col: 1 })?.input).toBe("8");
  await controller.handleGridKey({ key: "Delete" });
  expect(session.snapshot().workbook.cell("sheet-1", { row: 0, col: 1 })).toBeUndefined();
  dispose();
});

it("routes cell Enter/Tab with Shift and keeps formula-bar Enter stationary", async () => {
  const { session, controller, dispose } = setup();
  session.goTo("C3");
  await controller.dispatch({ kind: "beginEdit", input: "1" });
  await controller.handleEditorKey({ key: "Enter" }, "cell");
  expect(session.snapshot().selection.activeCell).toEqual({ row: 3, col: 2 });
  await controller.dispatch({ kind: "beginEdit", input: "2" });
  await controller.handleEditorKey({ key: "Tab", shift: true }, "cell");
  expect(session.snapshot().selection.activeCell).toEqual({ row: 3, col: 1 });
  await controller.dispatch({ kind: "beginEdit", input: "3" });
  expect(controller.handleEditorKey({ key: "Tab" }, "formulaBar")).toBeNull();
  expect(controller.handleEditorKey({ key: "ArrowLeft", alt: true }, "formulaBar")).toBeNull();
  await controller.handleEditorKey({ key: "Enter" }, "formulaBar");
  expect(session.snapshot().selection.activeCell).toEqual({ row: 3, col: 1 });
  expect(controller.getState().keyboardTarget).toBe("grid");
  dispose();
});
it("keeps rejected editor submissions focused and supports Escape cancellation", async () => {
  const { session, controller, dispose } = setup();
  await controller.dispatch({ kind: "beginEdit", input: "1" });
  await session.execute({ kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "2" }] });
  expect((await controller.handleEditorKey({ key: "Tab" }, "cell"))?.status).toBe("rejected");
  expect(controller.getState().keyboardTarget).toBe("editor");
  expect(session.snapshot().editing?.input).toBe("1");
  await controller.handleEditorKey({ key: "Escape" }, "cell");
  expect(controller.getState().keyboardTarget).toBe("grid");
  expect(session.snapshot().editing).toBeNull();
  expect(controller.handleEditorKey({ key: "Enter" }, "cell")).toBeNull();
  dispose();
});

it("uses table-aware Tab from both the grid and cell editor", async () => {
  const { session, controller, dispose } = setup();
  await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  session.goTo("B2");
  await controller.handleGridKey({key: "Tab"});
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 0});
  await controller.handleGridKey({key: "Tab", shift: true});
  expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
  session.goTo("B3"); await controller.dispatch({kind: "beginEdit", input: "17"});
  expect((await controller.handleEditorKey({key: "Tab"}, "cell"))?.status).toBe("committed");
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 0});
  expect(session.snapshot().workbook.tables["table-1"].range.end.row).toBe(3);
  expect(controller.getState().keyboardTarget).toBe("grid");
  dispose();
});

it("inserts soft line breaks at the session caret for cell and formula-bar editors", async () => {
  const { session, controller, dispose } = setup();
  for (const surface of ["cell", "formulaBar"] as const) {
    await controller.dispatch({kind: "beginEdit", input: "abcd"});
    await controller.dispatch({kind: "editSelection", start: 1, end: 3});
    await controller.handleEditorKey({key: "Enter", alt: true}, surface);
    expect(session.snapshot().editing).toMatchObject({input: "a\nd", selectionStart: 2, selectionEnd: 2});
    expect(session.snapshot().history.undoDepth).toBe(0);
    await controller.dispatch({kind: "editInput", input: "changed", selectionStart: 2, selectionEnd: 5});
    expect(session.snapshot().editing).toMatchObject({input: "changed", selectionStart: 2, selectionEnd: 5});
  }
  dispose();
});

it("consumes formula completion keys before editor commit and Escape cancellation", async () => {
  const { FORMULA_FUNCTION_PACK } = await import("@msheet/formula-pack-aggregates");
  const session = createWorkbookSession({formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  await controller.dispatch({kind: "beginEdit", input: "=SU"});
  await controller.handleEditorKey({key: "Tab"}, "cell");
  expect(session.snapshot().editing?.input).toBe("=SUM(");
  expect(session.snapshot().history.undoDepth).toBe(0);
  await controller.dispatch({kind: "editInput", input: "=SU"});
  await controller.handleEditorKey({key: "Escape"}, "cell");
  expect(session.snapshot().editing?.input).toBe("=SU");
  await controller.handleEditorKey({key: "Escape"}, "cell");
  expect(session.snapshot().editing).toBeNull();
  controller.dispose(); session.dispose();
});

it("routes formula reference picks without committing and respects newer focus intents", async () => {
  const { session, controller, dispose } = setup();
  expect(controller.handleFormulaReferencePick("sheet-1", {row: 1, col: 1})).toBe(false);
  await controller.dispatch({kind: "beginEdit", input: "="});
  const off = session.subscribe(() => { void controller.dispatch({kind: "keyboardTarget", target: "grid"}); });
  expect(controller.handleFormulaReferencePick("sheet-1", {row: 1, col: 1})).toBe(true);
  expect(controller.getState().keyboardTarget).toBe("grid"); off();
  expect(controller.handleFormulaReferencePick("sheet-1", {row: 2, col: 2}, true)).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=B2:C3");
  expect(controller.getState().keyboardTarget).toBe("editor");
  expect(session.snapshot().history.undoDepth).toBe(0); dispose();
});

it("routes arrows and a grid pick into formula references only at insertion points", async () => {
  const { session, controller, dispose } = setup();
  await controller.dispatch({kind: "beginEdit", input: "=1+"});
  await controller.handleEditorKey({key: "ArrowDown"}, "cell");
  expect(session.snapshot().editing?.input).toBe("=1+A2");
  await controller.handleEditorKey({key: "ArrowRight", shift: true}, "cell");
  expect(session.snapshot().editing?.input).toBe("=1+A2:B2");
  await controller.dispatch({kind: "select", sheetId: "sheet-1", selection: createSelection({row: 3, col: 3})});
  expect(session.snapshot().editing?.input).toBe("=1+D4");
  expect(session.snapshot().history.undoDepth).toBe(0);
  await controller.dispatch({kind: "editInput", input: '= "string('});
  expect(controller.handleEditorKey({key: "ArrowLeft"}, "cell")).toBeNull();
  dispose();
});

it("tracks a formula reference drag by pointer identity without committing or moving selection", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "="});
  const before = session.snapshot();
  expect(controller.beginFormulaReferencePointer(7, "sheet-1", {row: 1, col: 1})).toBe(true);
  expect(controller.getState()).toMatchObject({keyboardTarget: "editor", formulaReferencePointerId: 7});
  expect(controller.moveFormulaReferencePointer(8, "sheet-1", {row: 4, col: 4})).toBe(false);
  expect(controller.moveFormulaReferencePointer(7, "missing", {row: 4, col: 4})).toBe(false);
  expect(controller.moveFormulaReferencePointer(7, "sheet-1", {row: 3, col: 2})).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=B2:C4");
  expect(controller.moveFormulaReferencePointer(7, "sheet-1", {row: 1, col: 1})).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=B2");
  expect(session.snapshot().selection).toEqual(before.selection);
  expect(session.snapshot().history).toBe(before.history);
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(controller.endFormulaReferencePointer(8)).toBe(false);
  expect(controller.endFormulaReferencePointer(7)).toBe(true);
  expect(controller.getState().formulaReferencePointerId).toBeNull();
  expect(controller.moveFormulaReferencePointer(7, "sheet-1", {row: 3, col: 3})).toBe(false);
  expect(session.snapshot().editing?.reference).not.toBeNull();
  dispose();
});

it("invalidates dragging when a newer edit or focus intent supersedes the pick", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "="});
  expect(controller.beginFormulaReferencePointer(-1, "sheet-1", {row: 1, col: 1})).toBe(false);
  controller.beginFormulaReferencePointer(1, "sheet-1", {row: 1, col: 1});
  session.setEditInput("=123");
  expect(controller.getState().formulaReferencePointerId).toBeNull();
  expect(controller.moveFormulaReferencePointer(1, "sheet-1", {row: 3, col: 3})).toBe(false);
  expect(session.snapshot().editing?.input).toBe("=123");
  expect(controller.beginFormulaReferencePointer(1, "sheet-1", {row: 1, col: 1})).toBe(false);
  session.setEditInput("=");
  const off = session.subscribe(() => { void controller.dispatch({kind: "keyboardTarget", target: "grid"}); });
  expect(controller.beginFormulaReferencePointer(2, "sheet-1", {row: 1, col: 1})).toBe(true);
  expect(controller.getState()).toMatchObject({keyboardTarget: "grid", formulaReferencePointerId: null});
  off();
  controller.beginFormulaReferencePointer(3, "sheet-1", {row: 1, col: 1});
  session.cancelEdit();
  expect(controller.getState()).toMatchObject({keyboardTarget: "grid", formulaReferencePointerId: null});
  dispose();
});

it("does not attach a drag to a reference replaced by a session observer", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "="});
  let replace = true;
  const off = session.subscribe(() => {
    if (replace) { replace = false; session.pickFormulaReference("sheet-1", {row: 4, col: 4}); }
  });
  expect(controller.beginFormulaReferencePointer(1, "sheet-1", {row: 1, col: 1})).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=E5");
  expect(controller.getState().formulaReferencePointerId).toBeNull();
  expect(controller.moveFormulaReferencePointer(1, "sheet-1", {row: 3, col: 3})).toBe(false);
  off(); dispose();
});

it("keeps a drag ended by an observer from being reactivated by the same move", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "="});
  controller.beginFormulaReferencePointer(1, "sheet-1", {row: 1, col: 1});
  const off = session.subscribe(() => { controller.endFormulaReferencePointer(1); });
  expect(controller.moveFormulaReferencePointer(1, "sheet-1", {row: 2, col: 2})).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=B2:C3");
  expect(controller.getState().formulaReferencePointerId).toBeNull();
  off(); dispose();
});

it("routes body cell intents through edit acceptance and reference picking", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  expect((await controller.dispatch({kind: "selectCell", sheetId: "sheet-1", cell: {row: 2, col: 2}}))?.status).toBe("committed");
  expect(controller.getState().keyboardTarget).toBe("grid");
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
  await controller.dispatch({kind: "beginEdit", input: "="});
  await controller.dispatch({kind: "keyboardTarget", target: "grid"});
  await controller.dispatch({kind: "selectCell", sheetId: "sheet-1", cell: {row: 0, col: 0}});
  expect(session.snapshot().editing?.input).toBe("=A1");
  expect(controller.getState().keyboardTarget).toBe("editor");
  expect(session.snapshot().history.undoDepth).toBe(1);
  dispose();
});

it("extends and shrinks a body drag, rejecting other pointer identities and ending cleanly", async () => {
  const {session, controller, dispose} = setup();
  await controller.beginCellPointer(4, "sheet-1", {row: 1, col: 1});
  expect(controller.getState().cellSelectionPointerId).toBe(4);
  await controller.moveCellPointer(5, "sheet-1", {row: 8, col: 8});
  expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
  await controller.moveCellPointer(4, "sheet-1", {row: 4, col: 3});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 1, col: 1}, end: {row: 4, col: 3}}]);
  await controller.moveCellPointer(4, "sheet-1", {row: 2, col: 2});
  expect(session.snapshot().selection.ranges[0].end).toEqual({row: 2, col: 2});
  expect(controller.endCellPointer(5)).toBe(false);
  expect(controller.endCellPointer(4)).toBe(true);
  const ended = session.snapshot();
  await controller.moveCellPointer(4, "sheet-1", {row: 8, col: 8});
  expect(session.snapshot()).toBe(ended);
  expect(session.snapshot().history.undoDepth).toBe(0); dispose();
});
it.each([false, true])("retains the final pointer destination while edit acceptance settles (yield: %s)", async yieldBeforeRelease => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  const begin = controller.beginCellPointer(1, "sheet-1", {row: 1, col: 1});
  const move = controller.moveCellPointer(1, "sheet-1", {row: 4, col: 3});
  if (yieldBeforeRelease) await move;
  expect(controller.endCellPointer(1)).toBe(true);
  await controller.moveCellPointer(1, "sheet-1", {row: 8, col: 8});
  await move; expect((await begin)?.status).toBe("committed");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 4, col: 3}}]});
  expect(controller.getState().cellSelectionPointerId).toBeNull();
  expect(session.snapshot().history.undoDepth).toBe(1); dispose();
});
it("cancels pending drag movement without cancelling the accepted cell edit", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  const begin = controller.beginCellPointer(1, "sheet-1", {row: 1, col: 1});
  void controller.moveCellPointer(1, "sheet-1", {row: 4, col: 3});
  controller.endCellPointer(1, true);
  await begin;
  expect(session.snapshot().selection.ranges[0]).toEqual({start: {row: 1, col: 1}, end: {row: 1, col: 1}});
  expect(session.snapshot().history.undoDepth).toBe(1); dispose();
});
it("invalidates body drags on external selection, newer input and rejected edits", async () => {
  const {session, controller, dispose} = setup();
  await controller.beginCellPointer(1, "sheet-1", {row: 1, col: 1});
  session.select("sheet-1", createSelection({row: 5, col: 5}));
  await controller.moveCellPointer(1, "sheet-1", {row: 8, col: 8});
  expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 5});
  expect(controller.getState().cellSelectionPointerId).toBeNull();
  await controller.beginCellPointer(2, "sheet-1", {row: 1, col: 1});
  await controller.dispatch({kind: "navigate", direction: "down"});
  expect(controller.getState().cellSelectionPointerId).toBeNull();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 9, col: 0, input: "changed"}]});
  const begin = controller.beginCellPointer(3, "sheet-1", {row: 4, col: 4});
  void controller.moveCellPointer(3, "sheet-1", {row: 6, col: 6});
  expect((await begin)?.status).toBe("rejected");
  expect(controller.getState().cellSelectionPointerId).toBeNull();
  expect(session.snapshot().editing?.input).toBe("draft"); dispose();
});
it("routes unified body pointer methods into formula reference dragging", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "="});
  await controller.beginCellPointer(3, "sheet-1", {row: 1, col: 1});
  expect(controller.getSelectionPointer(3)).toEqual({sheetId: "sheet-1", axis: "both"});
  await controller.moveCellPointer(3, "sheet-1", {row: 3, col: 3});
  expect(session.snapshot().editing?.input).toBe("=B2:D4");
  expect(controller.getState()).toMatchObject({formulaReferencePointerId: 3, cellSelectionPointerId: null});
  controller.endCellPointer(3);
  expect(controller.getState().formulaReferencePointerId).toBeNull(); dispose();
});

it("does not resume a released pending drag after host teardown", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  const begin = controller.beginCellPointer(1, "sheet-1", {row: 1, col: 1});
  void controller.moveCellPointer(1, "sheet-1", {row: 4, col: 3});
  controller.endCellPointer(1);
  controller.cancelPointers();
  await begin;
  expect(session.snapshot().selection.ranges[0]).toEqual({start: {row: 1, col: 1}, end: {row: 1, col: 1}});
  expect(controller.getState().cellSelectionPointerId).toBeNull();
  dispose(); expect(() => controller.cancelPointers()).not.toThrow();
});

it("preserves a newer external selection while a drag's edit is still pending", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  const begin = controller.beginCellPointer(1, "sheet-1", {row: 1, col: 1});
  void controller.moveCellPointer(1, "sheet-1", {row: 4, col: 3});
  session.select("sheet-1", createSelection({row: 7, col: 7}));
  await begin;
  expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 7});
  expect(controller.getState().cellSelectionPointerId).toBeNull();
  expect(session.snapshot().history.undoDepth).toBe(1); dispose();
});

it("commits a draft before a header selection and returns keyboard input to the grid", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  expect((await controller.dispatch({kind: "selectHeader", sheetId: "sheet-1", header: {kind: "column", index: 2}}))?.status).toBe("committed");
  expect(controller.getState().keyboardTarget).toBe("grid");
  expect(session.snapshot().selectionFocus).toEqual({row: 0, col: 2, axis: "column"});
  expect(session.snapshot().history.undoDepth).toBe(1); dispose();
});

it("routes grid cut to the session and preserves native editor cut", async () => {
  const {session, controller, dispose} = setup();
  await session.pasteText("3");
  expect(controller.handleCutRange("cell")).toBeNull();
  expect(controller.handleCutRange("formulaBar")).toBeNull();
  const cut = controller.handleCutRange("grid");
  expect(cut?.status).toBe("cut");
  session.beginEdit();
  expect(controller.handleCutRange("grid")).toBeNull();
  session.cancelEdit();
  await controller.handleGridKey({key: "Escape"});
  expect(session.snapshot().clipboard).toBeNull();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toMatchObject({value: 3});
  dispose();
});
it("fills down and right with grid shortcuts and supports undo", async () => {
  const {session, controller, dispose} = setup(), id = "sheet-1";
  await session.pasteText("=B1+1\t2");
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}]});
  expect((await controller.handleGridKey({key: "D", ctrl: true}))?.status).toBe("committed");
  expect(session.snapshot().workbook.cell(id, {row: 2, col: 0})?.input).toBe("=B3+1");
  session.select(id, {activeCell: {row: 0, col: 1}, ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 3}}]});
  expect((await controller.handleGridKey({key: "r", meta: true}))?.status).toBe("committed");
  expect(session.snapshot().workbook.cell(id, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 2});
  await controller.handleGridKey({key: "z", ctrl: true});
  expect(session.snapshot().workbook.cell(id, {row: 0, col: 3})).toBeUndefined();
  dispose();
});
it("leaves modified fill keys and non-grid focus to the host", async () => {
  const {session, controller, dispose} = setup();
  for (const input of [{key: "d", ctrl: true, shift: true}, {key: "r", meta: true, alt: true}])
    expect(controller.handleGridKey(input)).toBeNull();
  await controller.dispatch({kind: "keyboardTarget", target: "editor"});
  expect(controller.handleGridKey({key: "d", ctrl: true})).toBeNull();
  session.beginEdit("draft");
  expect(controller.handleGridKey({key: "r", meta: true})).toBeNull();
  expect(session.snapshot().editing?.input).toBe("draft");
  dispose();
});

it("toggles the selected checkbox with Space while preserving history and ignoring unrelated keys", async () => {
  const {session, controller, dispose} = setup();
  try {
    expect(controller.handleGridKey({key: " "})).toBeNull();
    await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "warn"}});
    const blank = session.snapshot().workbook.document();
    for (const modifier of [{meta: true}, {alt: true}]) expect(controller.handleGridKey({key: " ", ...modifier})).toBeNull();
    const column = controller.handleGridKey({key: " ", ctrl: true}); expect(column).not.toBeNull(); await column;
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 9, col: 0}, whole: "columns"}]);
    expect(session.snapshot().workbook.document()).toEqual(blank);
    await session.selectCell("sheet-1", {row: 0, col: 0});
    const row = controller.handleGridKey({key: " ", shift: true}); expect(row).not.toBeNull(); await row;
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 0, col: 9}, whole: "rows"}]);
    expect(session.snapshot().workbook.document()).toEqual(blank);
    await session.selectCell("sheet-1", {row: 0, col: 0});
    expect((await controller.handleGridKey({key: " "}))?.status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe(true);
    const checked = session.snapshot().workbook.document();
    expect((await controller.handleGridKey({key: " "}))?.status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe(false);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(checked);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(blank);
    session.beginEdit("draft"); expect(controller.handleGridKey({key: " "})).toBeNull(); session.cancelEdit();
    await session.pasteText("invalid"); const invalid = session.snapshot();
    expect(controller.handleGridKey({key: " "})).toBeNull(); expect(session.snapshot()).toBe(invalid);
  } finally {dispose();}
});

it("keeps dragging through synchronous conditional-reference overlay publications", async () => {
  const {session, controller, dispose} = setup();
  let selection = session.snapshot().selection;
  const unsubscribe = session.subscribe(() => {
    const snapshot = session.snapshot();
    if (snapshot.selection === selection) return;
    selection = snapshot.selection;
    session.setConditionalFormatReference({sheetId: snapshot.activeSheetId, cell: selection.activeCell, target: "applyRange", ranges: selection.ranges});
  });
  await controller.beginCellPointer(1, "sheet-1", {row: 0, col: 1});
  expect(controller.getState().cellSelectionPointerId).toBe(1);
  await controller.moveCellPointer(1, "sheet-1", {row: 0, col: 1});
  const stable = session.snapshot().selection;
  session.setConditionalFormatReference({sheetId: "sheet-1", cell: {row: 0, col: 1}, target: "formulaInput", input: "=B1"});
  expect(session.snapshot().selection).toBe(stable);
  expect(controller.getState().cellSelectionPointerId).toBe(1);
  await controller.moveCellPointer(1, "sheet-1", {row: 1, col: 2});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 1}, end: {row: 1, col: 2}}]);
  session.select("sheet-1", createSelection({row: 5, col: 5}));
  expect(controller.getState().cellSelectionPointerId).toBeNull();
  unsubscribe(); dispose();
});

it("still cancels a drag redirected by synchronous external selection", async () => {
  const {session, controller, dispose} = setup();
  let redirected = false;
  const unsubscribe = session.subscribe(() => {
    if (redirected) return;
    redirected = true;
    session.select("sheet-1", createSelection({row: 5, col: 5}));
  });
  await controller.beginCellPointer(1, "sheet-1", {row: 0, col: 1});
  expect(controller.getState().cellSelectionPointerId).toBeNull();
  await controller.moveCellPointer(1, "sheet-1", {row: 1, col: 2});
  expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 5});
  unsubscribe(); dispose();
});

it("drags an added range while preserving earlier ranges and pending edit history", async () => {
  const {session, controller, dispose} = setup();
  session.beginEdit("9");
  const begin = controller.beginCellPointer(4, "sheet-1", {row: 2, col: 2}, false, true);
  void controller.moveCellPointer(4, "sheet-1", {row: 4, col: 4});
  controller.endCellPointer(4);
  expect((await begin)?.status).toBe("committed");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 2, col: 2}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 2}, end: {row: 4, col: 4}}]});
  expect(session.snapshot().history.undoDepth).toBe(1);
  await session.undo(); expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  await session.redo(); expect(session.snapshot().selection.ranges).toHaveLength(2);
  await controller.beginHeaderPointer(5, "sheet-1", {kind: "row", index: 6}, false, true);
  await controller.moveHeaderPointer(5, "sheet-1", {kind: "row", index: 7});
  expect(session.snapshot().selection.ranges).toHaveLength(3);
  expect(session.snapshot().selection.ranges[2]).toEqual({whole: "rows", start: {row: 6, col: 0}, end: {row: 7, col: 9}});
  session.select("sheet-1", createSelection({row: 9, col: 9}));
  await controller.moveHeaderPointer(5, "sheet-1", {kind: "row", index: 8});
  expect(session.snapshot().selection.activeCell).toEqual({row: 9, col: 9}); dispose();
});

it("keeps additive modifiers from changing formula-reference and format-painter modes", async () => {
  const {session, controller, dispose} = setup();
  session.beginEdit("=");
  await controller.beginCellPointer(1, "sheet-1", {row: 2, col: 2}, false, true);
  await controller.moveCellPointer(1, "sheet-1", {row: 3, col: 3});
  expect(session.snapshot().editing?.input).toBe("=C3:D4");
  expect(session.snapshot().selection.ranges).toHaveLength(1);
  controller.endCellPointer(1); session.cancelEdit();
  await session.formatSelection({bold: true}); controller.startFormatPainting();
  await controller.beginCellPointer(2, "sheet-1", {row: 5, col: 5}, false, true);
  await controller.finishCellPointer(2);
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 5, col: 5}, end: {row: 5, col: 5}}]);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 5, col: 5})?.format?.bold).toBe(true); dispose();
});

it("exposes pending pointer semantics for host movement without enabling animation scrolling", async () => {
  const {session, controller, dispose} = setup();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  const begin = controller.beginHeaderPointer(7, "sheet-1", {kind: "column", index: 1});
  expect(controller.getSelectionPointer(7)).toBeNull();
  expect(controller.getSelectionPointer(7, true)).toEqual({sheetId: "sheet-1", axis: "column"});
  await controller.moveCellPointer(7, "sheet-1", {row: 0, col: 4});
  controller.endCellPointer(7);
  expect(controller.getSelectionPointer(7, true)).toBeNull();
  await begin;
  expect(session.snapshot().selection.ranges[0].end.col).toBe(4); dispose();
});

it("promotes repeated table-edge selections, supports additive selection and leaves formula picking intact", async () => {
  const {session, controller, dispose} = setup();
  const sheetId = session.snapshot().activeSheetId;
  const data = {start: {row: 1, col: 1}, end: {row: 3, col: 1}};
  const full = {start: {row: 0, col: 1}, end: {row: 4, col: 1}};
  const before = session.snapshot();
  await controller.dispatch({kind: "selectTable", sheetId, data, full});
  expect(session.snapshot().selection.ranges).toEqual([data]);
  await controller.dispatch({kind: "selectTable", sheetId, data, full});
  expect(session.snapshot().selection.ranges).toEqual([full]);
  session.select(sheetId, createSelection({row: 8, col: 8}));
  await controller.dispatch({kind: "selectTable", sheetId, data, full, add: true});
  expect(session.snapshot().selection.ranges).toEqual([createSelection({row: 8, col: 8}).ranges[0], data]);
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().history).toEqual(before.history);
  session.beginEdit("=");
  const editing = session.snapshot();
  await controller.dispatch({kind: "selectTable", sheetId, data, full});
  expect(session.snapshot()).toBe(editing);
  dispose();
});
