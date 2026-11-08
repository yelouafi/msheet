// @vitest-environment jsdom
import {contextSubmenu} from "./workbook-toolbar-test-helpers";
import { act, cleanup, fireEvent, render, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { WorkbookInteractionController } from "@msheet/interaction";
import { WorkbookGrid } from "../WorkbookGrid";
import { useState } from "react";
import { ReferenceField } from "../controls/ReferenceField";
import { useReferencePickField } from "../controls/use-reference-pick-field";
afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals();});
function fixture(rows = 10, options?: Parameters<typeof WorkbookGrid>[0]["options"]) {
  vi.stubGlobal("PointerEvent", class extends MouseEvent {
    readonly pointerId: number;
    readonly isPrimary: boolean;
    readonly pointerType: string;
    constructor(type: string, init: PointerEventInit = {}) {super(type, init); this.pointerId = init.pointerId ?? 1; this.isPrimary = init.isPrimary ?? true; this.pointerType = init.pointerType ?? "";}
  });
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {
    get(target, key) {return Reflect.get(target, key) ?? (() => {});},
    set(target, key, value) {return Reflect.set(target, key, value);},
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const onError = vi.fn(), onOutcome = vi.fn();
  const view = render(<WorkbookGrid session={session} controller={controller} options={options} viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}}
    onError={onError} onOutcome={onOutcome} />);
  return {session, controller, view, onError, onOutcome, root: view.getByTestId("workbook-grid"),
    dispose: () => {controller.dispose(); session.dispose();}};
}
it("combines cell pointer selection, editing, commit navigation and native grid clipboard events", async () => {
  const f = fixture();
  const outside = document.createElement("input"); document.body.append(outside); outside.focus();
  fireEvent.pointerDown(f.root, {button: 0, clientX: 160, clientY: 65});
  await waitFor(() => expect(document.activeElement).toBe(f.root));
  expect(f.session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
  fireEvent.keyDown(f.root, {key: "h"});
  const input = f.view.getByLabelText("Cell editor");
  expect(document.activeElement).toBe(input);
  fireEvent.change(input, {target: {value: "hello"}});
  fireEvent.keyDown(input, {key: "Enter"});
  await waitFor(() => expect(f.session.snapshot().editing).toBeNull());
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.value).toBe("hello");
  expect(f.session.snapshot().selection.activeCell).toEqual({row: 2, col: 1});
  expect(document.activeElement).toBe(f.root);
  fireEvent.paste(f.root, {clipboardData: {types: ["text/plain"], getData: () => "pasted"}});
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 2, col: 1})?.value).toBe("pasted"));
  const setData = vi.fn(); fireEvent.copy(f.root, {clipboardData: {setData}});
  expect(setData).toHaveBeenCalledWith("text/plain", "pasted");
  expect(f.session.snapshot().history.undoDepth).toBe(2);
  expect(f.onError).not.toHaveBeenCalled(); outside.remove(); f.dispose();
});
it("ignores header double clicks and commits an existing draft before a body pointer selection", async () => {
  const f = fixture();
  fireEvent.doubleClick(f.root, {clientX: 10, clientY: 10});
  expect(f.session.snapshot().editing).toBeNull();
  f.root.focus(); fireEvent.keyDown(f.root, {key: "x"});
  fireEvent.pointerDown(f.root, {button: 0, clientX: 260, clientY: 90});
  await waitFor(() => expect(f.session.snapshot().editing).toBeNull());
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("x");
  expect(f.session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
  expect(document.activeElement).toBe(f.root);
  fireEvent.pointerDown(f.root, {button: 0, clientX: 360, clientY: 115, shiftKey: true});
  await waitFor(() => expect(f.session.snapshot().selection.ranges[0].end).toEqual({row: 3, col: 3}));
  expect(f.session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("keeps a rejected draft focused and reports the rejected selection attempt", async () => {
  const f = fixture();
  f.root.focus(); fireEvent.keyDown(f.root, {key: "x"});
  await act(async () => {await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 0, input: "20"}]});});
  fireEvent.pointerDown(f.root, {button: 0, clientX: 260, clientY: 90});
  await waitFor(() => expect(f.onOutcome).toHaveBeenCalledWith(expect.objectContaining({status: "rejected", code: "staleRevision"})));
  expect(f.session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  expect(f.session.snapshot().editing?.input).toBe("x");
  expect(document.activeElement).toBe(f.view.getByLabelText("Cell editor"));
  expect(f.session.snapshot().history.undoDepth).toBe(1);
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("extends body selections and formula references until pointer release or cancellation", async () => {
  const f = fixture();
  fireEvent.pointerDown(f.root, {pointerId: 4, button: 0, clientX: 160, clientY: 65});
  fireEvent.pointerMove(f.root, {pointerId: 4, clientX: 360, clientY: 115});
  fireEvent.pointerUp(f.root, {pointerId: 4, clientX: 360, clientY: 115});
  await waitFor(() => expect(f.session.snapshot().selection.ranges[0].end).toEqual({row: 3, col: 3}));
  fireEvent.pointerMove(f.root, {pointerId: 4, clientX: 560, clientY: 165});
  expect(f.session.snapshot().selection.ranges[0].end).toEqual({row: 3, col: 3});
  fireEvent.keyDown(f.root, {key: "="});
  fireEvent.pointerDown(f.root, {pointerId: 5, button: 0, clientX: 60, clientY: 35});
  fireEvent.pointerMove(f.root, {pointerId: 5, clientX: 260, clientY: 90});
  fireEvent.pointerCancel(f.root, {pointerId: 5});
  await waitFor(() => expect(f.session.snapshot().editing?.input).toBe("=A1:C3"));
  fireEvent.pointerMove(f.root, {pointerId: 5, clientX: 560, clientY: 165});
  expect(f.session.snapshot().editing?.input).toBe("=A1:C3");
  expect(document.activeElement).toBe(f.view.getByLabelText("Cell editor"));
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("scrolls by wheel and scrollbar while keeping body hit testing aligned", async () => {
  const f = fixture(100);
  expect(fireEvent.wheel(f.root, {deltaY: 240, deltaMode: 0})).toBe(false);
  fireEvent.pointerDown(f.root, {pointerId: 1, button: 0, clientX: 160, clientY: 65});
  fireEvent.pointerUp(f.root, {pointerId: 1});
  await waitFor(() => expect(f.session.snapshot().selection.activeCell).toEqual({row: 11, col: 1}));
  fireEvent.keyDown(f.root, {key: "x"});
  const editor = f.view.getByLabelText("Cell editor");
  const top = parseFloat(editor.parentElement!.style.top);
  fireEvent.wheel(f.root, {deltaY: 24});
  expect(parseFloat(editor.parentElement!.style.top)).toBe(top - 24);
  expect(document.activeElement).toBe(editor);
  expect(editor.parentElement!.parentElement!.style.overflow).toBe("hidden");
  fireEvent.keyDown(editor, {key: "Escape"});
  await waitFor(() => expect(document.activeElement).toBe(f.root));
  // The vertical thumb has moved down the track; clicking below it pages down.
  fireEvent.pointerDown(f.root, {pointerId: 2, button: 0, clientX: 594, clientY: 250});
  fireEvent.pointerUp(f.root, {pointerId: 2});
  expect(f.session.snapshot().selection.activeCell).toEqual({row: 11, col: 1});
  fireEvent.pointerDown(f.root, {pointerId: 3, button: 0, clientX: 160, clientY: 65});
  fireEvent.pointerUp(f.root, {pointerId: 3});
  await waitFor(() => expect(f.session.snapshot().selection.activeCell.row).toBeGreaterThan(11));
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("reveals keyboard destinations and a new edit after manual scrolling", async () => {
  const f = fixture(100); f.root.focus();
  for (let index = 0; index < 20; index++) fireEvent.keyDown(f.root, {key: "ArrowDown"});
  expect(f.session.snapshot().selectionFocus.row).toBe(20);
  fireEvent.keyDown(f.root, {key: "x"});
  const editor = f.view.getByLabelText("Cell editor");
  expect(parseFloat(editor.parentElement!.style.top)).toBeGreaterThanOrEqual(0);
  expect(parseFloat(editor.parentElement!.style.top)).toBeLessThan(264);
  fireEvent.keyDown(editor, {key: "Escape"});
  await waitFor(() => expect(document.activeElement).toBe(f.root));
  fireEvent.wheel(f.root, {deltaY: 1000});
  fireEvent.keyDown(f.root, {key: "y"});
  expect(parseFloat(f.view.getByLabelText("Cell editor").parentElement!.style.top)).toBeGreaterThanOrEqual(0);
  expect(document.activeElement).toBe(f.view.getByLabelText("Cell editor"));
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("restores each sheet's viewport before subsequent body hit testing", async () => {
  const f = fixture(100);
  fireEvent.wheel(f.root, {deltaY: 240});
  await act(async () => {await f.session.createSheet("Other");});
  const otherId = f.session.snapshot().activeSheetId;
  fireEvent.wheel(f.root, {deltaY: 48});
  act(() => {f.session.activateSheet("sheet-1");});
  fireEvent.pointerDown(f.root, {pointerId: 1, button: 0, clientX: 160, clientY: 65});
  fireEvent.pointerUp(f.root, {pointerId: 1});
  await waitFor(() => expect(f.session.snapshot().selection.activeCell.row).toBe(11));
  act(() => {f.session.activateSheet(otherId);});
  fireEvent.pointerDown(f.root, {pointerId: 2, button: 0, clientX: 160, clientY: 65});
  fireEvent.pointerUp(f.root, {pointerId: 2});
  await waitFor(() => expect(f.session.snapshot().selection.activeCell.row).toBe(3));
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("clips a body editor behind frozen panes without discarding or blurring its draft", async () => {
  const f = fixture(100);
  await act(async () => {
    await f.session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 1});
    await f.session.selectCell("sheet-1", {row: 1, col: 1}); f.session.beginEdit("body draft");
  });
  const editor = f.view.getByLabelText("Cell editor");
  fireEvent.wheel(f.root, {deltaX: 50, deltaY: 12});
  expect(editor.parentElement!.style.clipPath).toBe("inset(12px 0px 0px 50px)");
  fireEvent.wheel(f.root, {deltaX: 500, deltaY: 500});
  expect(editor.parentElement!.style.clipPath).toBe("inset(100%)");
  expect(document.activeElement).toBe(editor);
  expect(f.session.snapshot().editing?.input).toBe("body draft");
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("toggles a rendered checkbox and restores its value through undo", async () => {
  const f = fixture();
  await act(async () => {await f.session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject",
  }});});
  const checkbox = f.view.getByRole("checkbox");
  expect(checkbox.getAttribute("aria-checked")).toBe("false");
  fireEvent.pointerDown(checkbox, {pointerId: 1, button: 0}); fireEvent.click(checkbox);
  await waitFor(() => expect(checkbox.getAttribute("aria-checked")).toBe("true"));
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.value).toBe(true);
  expect(f.session.snapshot().history.undoDepth).toBe(2);
  expect(f.controller.getState().cellSelectionPointerId).toBeNull();
  await act(async () => {await f.session.undo();});
  expect(f.view.getByRole("checkbox").getAttribute("aria-checked")).toBe("false");
  act(() => {f.view.getByRole("checkbox").focus();});
  await userEvent.setup().keyboard("[Space]");
  await waitFor(() => expect(f.view.getByRole("checkbox").getAttribute("aria-checked")).toBe("true"));
  expect(f.session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
  act(() => {f.session.beginEdit("unsaved");});
  expect(f.view.queryByRole("checkbox")).toBeNull();
  act(() => {f.session.cancelEdit(); f.session.goTo("A1"); f.session.beginEdit("unsaved");});
  expect((f.view.getByRole("checkbox") as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(f.view.getByRole("checkbox"));
  expect(f.session.snapshot().editing?.input).toBe("unsaved");
  expect(f.session.snapshot().history.undoDepth).toBe(2);
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("selects row, column and corner headers through renderer hits", async () => {
  const f = fixture();
  fireEvent.pointerMove(f.root, {clientX: 150, clientY: 8});
  expect(f.root.style.cursor).toBe("col-resize");
  fireEvent.pointerLeave(f.root); expect(f.root.style.cursor).toBe("");
  fireEvent.pointerDown(f.root, {button: 0, clientX: 20, clientY: 65});
  await waitFor(() => expect(f.session.snapshot().selection.ranges).toEqual([{whole: "rows", start: {row: 1, col: 0}, end: {row: 1, col: 9}}]));
  fireEvent.pointerDown(f.root, {button: 0, clientX: 20, clientY: 115, shiftKey: true});
  await waitFor(() => expect(f.session.snapshot().selection.ranges[0].end.row).toBe(3));
  fireEvent.pointerDown(f.root, {button: 0, clientX: 260, clientY: 10});
  await waitFor(() => expect(f.session.snapshot().selection.ranges).toEqual([{whole: "columns", start: {row: 0, col: 2}, end: {row: 9, col: 2}}]));
  fireEvent.pointerDown(f.root, {button: 0, clientX: 20, clientY: 10});
  await waitFor(() => expect(f.session.snapshot().selection.ranges).toEqual([{whole: "sheet", start: {row: 0, col: 0}, end: {row: 9, col: 9}}]));
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("extends header drags through header and body hits until cancellation", async () => {
  const f = fixture();
  fireEvent.pointerDown(f.root, {pointerId: 7, button: 0, clientX: 20, clientY: 65});
  fireEvent.pointerMove(f.root, {pointerId: 7, clientX: 20, clientY: 115});
  await waitFor(() => expect(f.session.snapshot().selection.ranges).toEqual([{whole: "rows", start: {row: 1, col: 0}, end: {row: 3, col: 9}}]));
  fireEvent.pointerMove(f.root, {pointerId: 7, clientX: 260, clientY: 140});
  await waitFor(() => expect(f.session.snapshot().selection.ranges[0].end.row).toBe(4));
  fireEvent.pointerCancel(f.root, {pointerId: 7});
  fireEvent.pointerMove(f.root, {pointerId: 7, clientX: 20, clientY: 180});
  expect(f.session.snapshot().selection.ranges[0].end.row).toBe(4);
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("previews header resizing, commits once on release and discards cancelled movement", async () => {
  const f = fixture();
  fireEvent.pointerMove(f.root, {pointerId: 2, clientX: 150, clientY: 10});
  expect(f.root.style.cursor).toBe("col-resize");
  expect(f.view.queryByTestId("workbook-resize-preview")).toBeNull();
  fireEvent.pointerLeave(f.root);
  expect(f.root.style.cursor).toBe("");
  fireEvent.pointerDown(f.root, {pointerId: 1, button: 0, clientX: 80, clientY: 10});
  await act(async () => {});
  expect(f.controller.getSelectionPointer(1)).not.toBeNull();
  fireEvent.pointerDown(f.root, {pointerId: 2, button: 0, clientX: 150, clientY: 10});
  expect(f.controller.getSelectionPointer(1)).toBeNull();
  fireEvent.pointerMove(f.root, {pointerId: 2, clientX: 200, clientY: 10});
  expect(f.view.getByTestId("workbook-resize-preview").style.left).toBe("200px");
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  fireEvent.pointerUp(f.root, {pointerId: 2});
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBe(150));
  expect(f.view.queryByTestId("workbook-resize-preview")).toBeNull();
  expect(f.session.snapshot().history.undoDepth).toBe(1);
  for (const cancel of [() => fireEvent.keyDown(f.root, {key: "Escape"}), () => fireEvent.blur(window)]) {
    const beforeCancel = f.session.snapshot();
    fireEvent.pointerDown(f.root, {pointerId: 3, button: 0, clientX: 20, clientY: 48});
    fireEvent.pointerMove(f.root, {pointerId: 3, clientX: 20, clientY: 68});
    expect(f.view.queryByTestId("workbook-resize-preview")).not.toBeNull();
    cancel();
    fireEvent.pointerUp(f.root, {pointerId: 3});
    expect(f.view.queryByTestId("workbook-resize-preview")).toBeNull();
    expect(f.session.snapshot()).toBe(beforeCancel);
  }
  await act(async () => {await f.session.undo();});
  expect(f.session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBeUndefined();
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("extends edge drags on animation ticks and removes pending ticks on cancellation and unmount", async () => {
  const f = fixture(100), callbacks = new Map<number, FrameRequestCallback>();
  let id = 0;
  vi.stubGlobal("requestAnimationFrame", (callback: FrameRequestCallback) => {callbacks.set(++id, callback); return id;});
  vi.stubGlobal("cancelAnimationFrame", (value: number) => {callbacks.delete(value);});
  fireEvent.pointerDown(f.root, {pointerId: 4, button: 0, clientX: 160, clientY: 65});
  fireEvent.pointerMove(f.root, {pointerId: 4, clientX: 160, clientY: 400});
  await act(async () => {});
  await act(async () => {
    const pending = [...callbacks.values()]; callbacks.clear(); pending.forEach(callback => callback(50));
  });
  expect(f.session.snapshot().selection.ranges[0].end.row).toBeGreaterThan(10);
  expect(callbacks.size).toBe(1);
  fireEvent.pointerCancel(f.root, {pointerId: 4});
  expect(callbacks.size).toBe(0);
  expect(f.controller.getSelectionPointer(4)).toBeNull();
  fireEvent.pointerDown(f.root, {pointerId: 5, button: 0, clientX: 160, clientY: 65});
  fireEvent.pointerMove(f.root, {pointerId: 5, clientX: 160, clientY: 400});
  expect(callbacks.size).toBe(1);
  f.view.unmount();
  expect(callbacks.size).toBe(0);
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("picks whole-column references through header dragging while preserving editor focus", async () => {
  const f = fixture();
  f.root.focus(); fireEvent.keyDown(f.root, {key: "="});
  fireEvent.pointerDown(f.root, {pointerId: 6, button: 0, clientX: 200, clientY: 10});
  fireEvent.pointerMove(f.root, {pointerId: 6, clientX: 400, clientY: 10});
  fireEvent.pointerUp(f.root, {pointerId: 6, clientX: 400, clientY: 10});
  await waitFor(() => expect(f.session.snapshot().editing?.input).toBe("=B1:D10"));
  expect(document.activeElement).toBe(f.view.getByLabelText("Cell editor"));
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("changes a table total using its overlay command and restores the prior total on undo", async () => {
  const f = fixture();
  await act(async () => {
    await f.session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    const tableId = Object.keys(f.session.snapshot().workbook.tables)[0];
    await f.session.execute({kind: "table.setTotalsVisible", tableId, visible: true});
    await f.session.selectCell("sheet-1", {row: 3, col: 1});
  });
  const picker = f.view.getByTestId("workbook-table-total-function") as HTMLSelectElement;
  expect(picker.value).toBe("none");
  const before = f.session.snapshot().history.undoDepth;
  fireEvent.change(picker, {target: {value: "sum"}});
  await waitFor(() => expect(picker.value).toBe("sum"));
  expect(f.session.snapshot().history.undoDepth).toBe(before + 1);
  await act(async () => {await f.session.undo();});
  expect(picker.value).toBe("none");
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

for (const target of ["range", "table"] as const) it(`automatically applies repeated ${target} filter edits and supports manual drafts`, async () => {
  const f = fixture();
  await act(async () => {
    await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: ["Status", "Closed", "Open"].map((input, row) => ({row, col: 0, input}))});
    if (target === "table") await f.session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    else await f.session.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, criteria: {}});
  });
  const initial = f.session.snapshot();
  fireEvent.click(f.view.getByTestId("workbook-table-filter-0"));
  const automatic = f.view.getByTestId("workbook-table-filter-auto-apply") as HTMLInputElement;
  expect(automatic.checked).toBe(true);
  expect(f.view.getByRole("checkbox", {name: "Auto apply"})).toBe(automatic);
  fireEvent.click(f.view.getByTestId("workbook-table-filter-mode-values"));
  await waitFor(() => expect(f.view.getByTestId("workbook-table-filter-menu").getAttribute("aria-busy")).toBe("false"));
  expect(f.session.snapshot().history.undoDepth).toBe(initial.history.undoDepth);
  const first = () => f.view.getByTestId("workbook-table-filter-value-0").querySelector("input")!;
  first().focus(); fireEvent.click(first());
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({1: true}));
  await waitFor(() => expect(f.view.getByTestId("workbook-table-filter-menu").getAttribute("aria-busy")).toBe("false"));
  expect(first().checked).toBe(false); expect(document.activeElement).toBe(first());
  expect(f.session.snapshot().history.undoDepth).toBe(initial.history.undoDepth + 1);
  fireEvent.click(first());
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({}));
  await waitFor(() => expect(f.view.getByTestId("workbook-table-filter-menu").getAttribute("aria-busy")).toBe("false"));
  expect(f.session.snapshot().history.undoDepth).toBe(initial.history.undoDepth + 2);
  fireEvent.click(automatic); fireEvent.click(first());
  expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({});
  expect(f.session.snapshot().history.undoDepth).toBe(initial.history.undoDepth + 2);
  fireEvent.click(automatic);
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({1: true}));
  await waitFor(() => expect(f.view.getByTestId("workbook-table-filter-menu").getAttribute("aria-busy")).toBe("false"));
  expect(f.session.snapshot().history.undoDepth).toBe(initial.history.undoDepth + 3);
  await act(async () => {await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 5, input: "external"}]});});
  expect(f.view.queryByTestId("workbook-table-filter-menu")).toBeNull();
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

for (const completion of ["external", "reopen"] as const) it(`handles ${completion} while its own filter publication is pending`, async () => {
  const f = fixture();
  await act(async () => {
    await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: ["Status", "Closed", "Open"].map((input, row) => ({row, col: 0, input}))});
    await f.session.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, criteria: {}});
  });
  const execute = f.session.execute.bind(f.session);
  let release!: () => void;
  const gate = new Promise<void>(resolve => {release = resolve;});
  const delayedSession = {...f.session, execute: async (command: Parameters<typeof execute>[0]) => {
    const result = await execute(command);
    if (command.kind === "session.setRangeColumnFilter") await gate;
    return result;
  }};
  f.view.rerender(<WorkbookGrid session={delayedSession} controller={f.controller} viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}}
    onError={f.onError} onOutcome={f.onOutcome} />);
  fireEvent.click(f.view.getByTestId("workbook-table-filter-0"));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-value-0").querySelector("input")!);
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({1: true}));
  expect(f.view.getByTestId("workbook-table-filter-menu").getAttribute("aria-busy")).toBe("true");
  if (completion === "external") {
    const beforeExternal = f.session.snapshot().history.undoDepth;
    fireEvent.click(f.view.getByTestId("workbook-table-filter-value-0").querySelector("input")!);
    await act(async () => {await execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 5, input: "external"}]}); release();});
    await waitFor(() => expect(f.view.queryByTestId("workbook-table-filter-menu")).toBeNull());
    expect(f.session.snapshot().workbook.cell("sheet-1", {row: 5, col: 5})?.value).toBe("external");
    expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({1: true});
    expect(f.session.snapshot().history.undoDepth).toBe(beforeExternal + 1);
  } else {
    const before = f.session.snapshot();
    fireEvent.click(f.view.getByTestId("workbook-table-filter-value-0").querySelector("input")!);
    fireEvent.keyDown(f.view.getByTestId("workbook-table-filter-menu"), {key: "Escape"});
    fireEvent.click(f.view.getByTestId("workbook-table-filter-0"));
    await act(async () => {release();});
    expect(f.view.getByTestId("workbook-table-filter-menu").getAttribute("aria-busy")).toBe("false");
    expect(f.session.snapshot().workbook).toBe(before.workbook);
    expect(f.session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
    expect((f.view.getByTestId("workbook-table-filter-value-0").querySelector("input")!).checked).toBe(false);
  }
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

for (const failure of ["rejected", "thrown"] as const) it(`settles ${failure} automatic filtering without retrying or changing the workbook`, async () => {
  const f = fixture();
  await act(async () => {
    await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: ["Status", "Closed", "Open"].map((input, row) => ({row, col: 0, input}))});
    await f.session.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, criteria: {}});
  });
  const before = f.session.snapshot(), error = new Error("Filter failed");
  const execute = vi.fn(async () => {
    if (failure === "thrown") throw error;
    return {status: "rejected", code: "staleRevision", message: "The workbook changed."} as const;
  });
  f.view.rerender(<WorkbookGrid session={{...f.session, execute}} controller={f.controller} viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}}
    onError={f.onError} onOutcome={f.onOutcome} />);
  fireEvent.click(f.view.getByTestId("workbook-table-filter-0"));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-value-0").querySelector("input")!);
  await waitFor(() => expect(f.view.queryByTestId("workbook-table-filter-menu")).toBeNull());
  expect(execute).toHaveBeenCalledTimes(1);
  expect(f.session.snapshot().workbook).toBe(before.workbook);
  expect(f.session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  if (failure === "thrown") expect(f.onError).toHaveBeenCalledWith(error);
  else {expect(f.onOutcome).toHaveBeenCalledWith(expect.objectContaining({status: "rejected", code: "staleRevision"})); expect(f.onError).not.toHaveBeenCalled();}
  f.dispose();
});

it("navigates filter controls with arrows and Enter while preserving native input keys", async () => {
  const f = fixture();
  await act(async () => {
    await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Status"}, {row: 1, col: 0, input: "Closed"}, {row: 2, col: 0, input: "Open"}]});
    await f.session.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, criteria: {}});
  });
  const trigger = f.view.getByTestId("workbook-table-filter-0"); fireEvent.click(trigger); fireEvent.click(f.view.getByTestId("workbook-table-filter-auto-apply"));
  const search = f.view.getByTestId("workbook-table-filter-search");
  expect(document.activeElement).toBe(search);
  expect(fireEvent.keyDown(search, {key: "Home"})).toBe(true);
  expect(fireEvent.keyDown(search, {key: "ArrowDown", ctrlKey: true})).toBe(true);
  fireEvent.keyDown(search, {key: "ArrowDown"});
  expect(document.activeElement).toBe(f.view.getByTestId("workbook-table-filter-all"));
  fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"});
  const checkbox = f.view.getByTestId("workbook-table-filter-value-0").querySelector("input")!;
  expect(document.activeElement).toBe(checkbox); fireEvent.keyDown(checkbox, {key: "Enter"});
  expect(checkbox.checked).toBe(false);
  fireEvent.keyDown(checkbox, {key: "Home"}); expect(document.activeElement).toBe(f.view.getByTestId("workbook-table-sort-asc"));
  fireEvent.keyDown(document.activeElement!, {key: "ArrowUp"}); expect(document.activeElement).toBe(f.view.getByTestId("workbook-table-filter-apply"));
  fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"}); expect(document.activeElement).toBe(f.view.getByTestId("workbook-table-sort-asc"));
  fireEvent.keyDown(document.activeElement!, {key: "End"}); expect(document.activeElement).toBe(f.view.getByTestId("workbook-table-filter-apply"));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-mode-conditions"));
  const operator = f.view.getByTestId("workbook-table-filter-condition-0-operator"); operator.focus();
  expect(fireEvent.keyDown(operator, {key: "ArrowDown"})).toBe(true); expect(document.activeElement).toBe(operator);
  fireEvent.keyDown(operator, {key: "Escape"}); await waitFor(() => expect(document.activeElement).toBe(trigger));
  expect(f.view.queryByTestId("workbook-table-filter-menu")).toBeNull();
  expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({});
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("applies table value choices, clears the filter, and restores focus on menu dismissal", async () => {
  const f = fixture();
  await act(async () => {
    await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "x"}, {row: 2, col: 0, input: "y"}]});
    await f.session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  });
  const trigger = f.view.getByTestId("workbook-table-filter-0");
  const unfilteredIcon = trigger.innerHTML;
  expect(trigger.getAttribute("data-filtered")).toBe("false");
  expect(trigger.getAttribute("data-sorted")).toBe("false");
  fireEvent.click(trigger); fireEvent.click(f.view.getByTestId("workbook-table-filter-auto-apply"));
  expect(document.activeElement).toBe(f.view.getByTestId("workbook-table-filter-search"));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-all"));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-value-0").querySelector("input")!);
  fireEvent.click(f.view.getByTestId("workbook-table-filter-apply"));
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({2: true}));
  expect(trigger.getAttribute("data-filtered")).toBe("true");
  expect(trigger.innerHTML).not.toBe(unfilteredIcon);
  expect(f.view.queryByTestId("workbook-table-filter-menu")).toBeNull();
  fireEvent.click(trigger); fireEvent.click(f.view.getByTestId("workbook-table-filter-auto-apply"));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-clear"));
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({}));
  expect(trigger.getAttribute("data-filtered")).toBe("false");
  expect(trigger.innerHTML).toBe(unfilteredIcon);
  fireEvent.click(trigger); fireEvent.click(f.view.getByTestId("workbook-table-filter-auto-apply"));
  fireEvent.click(f.view.getByTestId("workbook-table-sort-desc"));
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.value).toBe("y"));
  expect(trigger.getAttribute("data-sorted")).toBe("true");
  expect(trigger.innerHTML).not.toBe(unfilteredIcon);
  await act(async () => {await f.session.undo();});
  expect(trigger.getAttribute("data-sorted")).toBe("false");
  expect(trigger.innerHTML).toBe(unfilteredIcon);
  fireEvent.click(trigger); fireEvent.click(f.view.getByTestId("workbook-table-filter-auto-apply"));
  fireEvent.keyDown(f.view.getByTestId("workbook-table-filter-search"), {key: "Escape"});
  await waitFor(() => expect(document.activeElement).toBe(trigger));
  expect(f.view.queryByTestId("workbook-table-filter-menu")).toBeNull();
  fireEvent.click(trigger); fireEvent.click(f.view.getByTestId("workbook-table-filter-auto-apply"));
  await act(async () => {await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 4, input: "changed"}]});});
  expect(f.view.queryByTestId("workbook-table-filter-menu")).toBeNull();
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});


it("keeps keys typed in the filter search box from the grid, and Escape closes only the filter", async () => {
  const f = fixture(), user = userEvent.setup();
  try {
    await act(async () => {
      await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: ["Status", "Closed", "Open"].map((input, row) => ({row, col: 0, input}))});
      await f.session.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, criteria: {}});
      f.session.goTo("A2"); f.session.copySelection();
    });
    const before = f.session.snapshot(), trigger = f.view.getByTestId("workbook-table-filter-0");
    expect(before.clipboard?.mode).toBe("copy");
    fireEvent.click(trigger);
    const search = f.view.getByTestId("workbook-table-filter-search") as HTMLInputElement;
    expect(document.activeElement).toBe(search);
    await user.keyboard("cx{Backspace}l{Delete}{ArrowLeft}{ArrowRight}{F2}");
    expect(search.value).toBe("cl");
    expect(f.view.getAllByTestId(/^workbook-table-filter-value-/).map(option => option.textContent)).toEqual(["Closed1"]);
    expect(f.session.snapshot().editing).toBeNull();
    expect(f.session.snapshot().selection).toEqual(before.selection);
    expect(f.session.snapshot().workbook).toBe(before.workbook);
    await user.keyboard("{Escape}");
    expect(f.view.queryByTestId("workbook-table-filter-menu")).toBeNull();
    await waitFor(() => expect(document.activeElement).toBe(trigger));
    expect(f.session.snapshot().clipboard?.mode).toBe("copy");
    expect(f.session.snapshot().selection).toEqual(before.selection);
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.dispose();}
});

it("closes the column filter on a grid wheel but not on a wheel or scroll inside it", async () => {
  const f = fixture();
  try {
    await act(async () => {
      await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: ["Status", "Closed", "Open"].map((input, row) => ({row, col: 0, input}))});
      await f.session.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, criteria: {}});
    });
    fireEvent.click(f.view.getByTestId("workbook-table-filter-0"));
    const option = f.view.getByTestId("workbook-table-filter-value-0");
    fireEvent.wheel(option, {deltaY: 40}); fireEvent.scroll(option.parentElement!);
    expect(f.view.getByTestId("workbook-table-filter-menu")).toBeTruthy();
    fireEvent.wheel(f.root, {deltaY: 40});
    expect(f.view.queryByTestId("workbook-table-filter-menu")).toBeNull();
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.dispose();}
});

it("validates, applies and reopens compound table filter conditions", async () => {
  const f = fixture();
  await act(async () => {
    await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [1, 3, 7].map((value, index) => ({row: index + 1, col: 0, input: String(value)}))});
    await f.session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 3, col: 0}});
  });
  fireEvent.click(f.view.getByTestId("workbook-table-filter-0")); fireEvent.click(f.view.getByTestId("workbook-table-filter-auto-apply"));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-mode-conditions"));
  const apply = f.view.getByTestId("workbook-table-filter-apply") as HTMLButtonElement;
  expect(apply.disabled).toBe(true);
  fireEvent.change(f.view.getByTestId("workbook-table-filter-condition-0-operator"), {target: {value: "greaterThan"}});
  fireEvent.change(f.view.getByTestId("workbook-table-filter-condition-0-value"), {target: {value: "2"}});
  expect(apply.disabled).toBe(false);
  fireEvent.change(f.view.getByTestId("workbook-table-filter-condition-1-operator"), {target: {value: "lessThan"}});
  expect(apply.disabled).toBe(true);
  fireEvent.change(f.view.getByTestId("workbook-table-filter-condition-1-value"), {target: {value: "5"}});
  fireEvent.click(apply);
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({1: true, 3: true}));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-0")); fireEvent.click(f.view.getByTestId("workbook-table-filter-auto-apply"));
  expect((f.view.getByTestId("workbook-table-filter-condition-0-value") as HTMLInputElement).value).toBe("2");
  expect(document.activeElement).toBe(f.view.getByTestId("workbook-table-filter-condition-0-operator"));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-clear"));
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({}));
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});


it("applies, reopens, clears and sorts table color choices", async () => {
  const f = fixture();
  await act(async () => {
    await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "a"}, {row: 2, col: 0, input: "b"}]});
    await f.session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 2, col: 0, format: {bgColor: "#ff0000"}}]});
    await f.session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    await f.session.execute({kind: "table.setStyle", tableId: Object.keys(f.session.snapshot().workbook.tables)[0], options: {bandedRows: false}});
  });
  const open = () => {fireEvent.click(f.view.getByTestId("workbook-table-filter-0")); fireEvent.click(f.view.getByTestId("workbook-table-filter-auto-apply"));};
  open(); fireEvent.click(f.view.getByTestId("workbook-table-filter-mode-color"));
  expect((f.view.getByTestId("workbook-table-filter-apply") as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(f.view.getByTestId("workbook-table-filter-color-bgColor-1"));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-apply"));
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({1: true}));
  open(); expect((f.view.getByTestId("workbook-table-filter-color-bgColor-1") as HTMLInputElement).checked).toBe(true);
  fireEvent.click(f.view.getByTestId("workbook-table-filter-clear"));
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({}));
  open(); fireEvent.click(f.view.getByTestId("workbook-table-filter-mode-color"));
  fireEvent.click(f.view.getByTestId("workbook-table-sort-color-bgColor-1"));
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.value).toBe("b"));
  await act(async () => {await f.session.undo();});
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.value).toBe("a");
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("applies, reopens, clears and sorts range color choices", async () => {
  const f = fixture();
  await act(async () => {
    await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "a"}, {row: 2, col: 0, input: "b"}]});
    await f.session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 2, col: 0, format: {bgColor: "#ff0000"}}]});
    await f.session.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1", filterId: "region"}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, criteria: {}});
  });
  const open = () => {fireEvent.click(f.view.getByTestId("workbook-table-filter-0")); fireEvent.click(f.view.getByTestId("workbook-table-filter-auto-apply"));};
  open(); fireEvent.click(f.view.getByTestId("workbook-table-filter-mode-color"));
  expect((f.view.getByTestId("workbook-table-filter-apply") as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(f.view.getByTestId("workbook-table-filter-color-bgColor-1"));
  fireEvent.click(f.view.getByTestId("workbook-table-filter-apply"));
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({1: true}));
  open(); expect((f.view.getByTestId("workbook-table-filter-color-bgColor-1") as HTMLInputElement).checked).toBe(true);
  fireEvent.click(f.view.getByTestId("workbook-table-filter-clear"));
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({}));
  open(); fireEvent.click(f.view.getByTestId("workbook-table-filter-mode-color"));
  fireEvent.click(f.view.getByTestId("workbook-table-sort-color-bgColor-1"));
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.value).toBe("b"));
  await act(async () => {await f.session.undo();});
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.value).toBe("a");
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("drags the table corner, commits once, undoes, and cancels with Escape", async () => {
  const f = fixture();
  await act(async () => {await f.session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}});});
  const tableId = Object.keys(f.session.snapshot().workbook.tables)[0], before = f.session.snapshot();
  fireEvent.pointerDown(f.root, {button: 0, pointerId: 1, clientX: 250, clientY: 96});
  fireEvent.pointerMove(f.root, {pointerId: 1, clientX: 350, clientY: 144});
  expect(f.session.snapshot().workbook).toBe(before.workbook);
  fireEvent.pointerUp(f.root, {pointerId: 1, clientX: 350, clientY: 144});
  await waitFor(() => expect(f.session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 4, col: 2}));
  expect(f.session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  await act(async () => {await f.session.undo();});
  fireEvent.pointerDown(f.root, {button: 0, pointerId: 2, clientX: 250, clientY: 96});
  fireEvent.pointerMove(f.root, {pointerId: 2, clientX: 350, clientY: 144});
  fireEvent.keyDown(f.root, {key: "Escape"});
  fireEvent.pointerUp(f.root, {pointerId: 2, clientX: 350, clientY: 144});
  expect(f.session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 2, col: 1});
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});
it("routes fill shortcuts through the session and prevents browser defaults", async () => {
  const f = fixture(), id = "sheet-1";
  await act(async () => {await f.session.pasteText("=B1+1\t2");
    f.session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}]});});
  f.root.focus();
  expect(fireEvent.keyDown(f.root, {key: "d", ctrlKey: true})).toBe(false);
  await waitFor(() => expect(f.session.snapshot().workbook.cell(id, {row: 2, col: 0})?.input).toBe("=B3+1"));
  act(() => f.session.select(id, {activeCell: {row: 0, col: 1}, ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 3}}]}));
  expect(fireEvent.keyDown(f.root, {key: "r", metaKey: true})).toBe(false);
  await waitFor(() => expect(f.session.snapshot().workbook.cell(id, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 2}));
  expect(f.onOutcome).toHaveBeenLastCalledWith(expect.objectContaining({status: "committed"}));
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});
it("renders live chart data and selects/deletes objects without changing underlying cells", async () => {
  const f = fixture(30);
  await act(async () => {
    await f.session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
    await f.session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Revenue", zIndex: 1,
      anchor: {cell: {row: 0, col: 2}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {source: {kind: "range", sheetId: "sheet-1", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}}}}});
  });
  const chart = f.view.getByTestId("workbook-chart-object-1"), before = f.session.snapshot().selection;
  expect(f.view.getByText("Revenue")).toBeTruthy();
  fireEvent.pointerDown(chart, {button: 0, clientX: 250, clientY: 60});
  expect(f.session.snapshot().selectedSheetObjectId).toBe("object-1");
  expect(f.session.snapshot().selection).toEqual(before); expect(document.activeElement).toBe(chart);
  await act(async () => {await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});});
  expect(f.view.getByTestId("chart-bar-object-1-0-0").getAttribute("data-value")).toBe("99");
  fireEvent.keyDown(chart, {key: "Escape"}); expect(f.session.snapshot().selectedSheetObjectId).toBeNull();
  fireEvent.pointerDown(chart, {button: 0}); fireEvent.keyDown(chart, {key: "Delete"});
  await waitFor(() => expect(f.view.queryByTestId("workbook-chart-object-1")).toBeNull());
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.input).toBe("99");
  expect(document.activeElement).toBe(f.root);
  await act(async () => {await f.session.undo();}); expect(f.view.getByTestId("workbook-chart-object-1")).toBeTruthy();
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});
it("previews chart movement/resizing, commits one history entry and cancels an interrupted gesture", async () => {
  const f = fixture(100);
  await act(async () => {await f.session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Drag", zIndex: 1,
    anchor: {cell: {row: 0, col: 1}, offsetX: 0, offsetY: 0, width: 200, height: 120}, chart: {type: "column"}}});});
  const chart = f.view.getByTestId("workbook-chart-object-1"), before = f.session.snapshot().history.undoDepth;
  fireEvent.pointerDown(chart, {button: 0, pointerId: 1, clientX: 100, clientY: 50});
  fireEvent.pointerUp(chart, {pointerId: 99, clientX: 500, clientY: 500});
  fireEvent.pointerCancel(chart, {pointerId: 99});
  fireEvent.pointerMove(chart, {pointerId: 1, clientX: 160, clientY: 80});
  expect(chart.style.left).toBe("160px"); expect(f.session.snapshot().history.undoDepth).toBe(before);
  fireEvent.pointerUp(chart, {pointerId: 1, clientX: 160, clientY: 80});
  await waitFor(() => expect(f.session.snapshot().history.undoDepth).toBe(before + 1));
  expect(chart.style.left).toBe("160px");
  fireEvent.pointerDown(f.view.getByTestId("workbook-chart-resize-object-1-se"), {button: 0, pointerId: 2, clientX: 300, clientY: 200});
  fireEvent.pointerMove(chart, {pointerId: 2, clientX: 350, clientY: 240});
  expect(chart.style.width).toBe("250px");
  fireEvent.pointerUp(chart, {pointerId: 2, clientX: 350, clientY: 240});
  await waitFor(() => expect(f.session.snapshot().workbook.object("object-1")?.anchor.width).toBe(250));
  fireEvent.pointerDown(chart, {button: 0, pointerId: 3, clientX: 160, clientY: 80});
  fireEvent.pointerMove(chart, {pointerId: 3, clientX: 200, clientY: 90});
  fireEvent.keyDown(chart, {key: "Escape"});
  fireEvent.pointerUp(chart, {pointerId: 3, clientX: 200, clientY: 90});
  expect(f.session.snapshot().history.undoDepth).toBe(before + 2); expect(chart.style.left).toBe("160px");
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("drags the fill handle into a series and cancels Escape, pointer cancel, pointer loss and blur", async () => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("1\n3");});
  const before = f.session.snapshot();
  fireEvent.pointerDown(f.root, {button: 0, pointerId: 1, clientX: 150, clientY: 72});
  expect(f.controller.getSelectionPointer(1)).toBeNull();
  expect(f.session.snapshot().selection).toEqual(before.selection);
  fireEvent.pointerMove(f.root, {pointerId: 1, clientX: 100, clientY: 130});
  expect(f.session.snapshot().workbook).toBe(before.workbook);
  fireEvent.pointerUp(f.root, {pointerId: 1, clientX: 100, clientY: 130});
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 4, col: 0})?.input).toBe("9"));
  expect(f.session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  await act(async () => {await f.session.undo();
    f.session.select("sheet-1", before.selection);});
  for (const cancel of [() => fireEvent.keyDown(f.root, {key: "Escape"}),
    () => fireEvent.pointerCancel(f.root, {pointerId: 2}),
    () => fireEvent.lostPointerCapture(f.root, {pointerId: 2}), () => fireEvent.blur(window)]) {
    const cancelledBefore = f.session.snapshot();
    fireEvent.pointerDown(f.root, {button: 0, pointerId: 2, clientX: 150, clientY: 72});
    fireEvent.pointerMove(f.root, {pointerId: 2, clientX: 100, clientY: 130});
    cancel(); fireEvent.pointerUp(f.root, {pointerId: 2, clientX: 100, clientY: 130});
    expect(f.session.snapshot()).toBe(cancelledBefore);
    expect(f.session.snapshot().workbook.cell("sheet-1", {row: 4, col: 0})).toBeUndefined();
  }
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("uses outline gutter buttons for collapse, levels and undo without selecting a header", async () => {
  const f = fixture(20);
  await act(async () => {
    for (const [start, end] of [[1, 5], [2, 3]]) await f.session.execute({kind: "outline.create", sheetId: "sheet-1", axis: "row", start, end, collapsed: false});
    f.session.goTo("B3"); f.session.clearHistory();
  });
  const before = f.session.snapshot().selection;
  const collapse = f.view.getByRole("button", {name: "Collapse rows 2–6"});
  fireEvent.pointerDown(collapse, {button: 0}); fireEvent.click(collapse);
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").rowGroups[0].collapsed).toBe(true));
  expect(f.session.snapshot().selection.activeCell).toEqual({row: 6, col: 1});
  expect(f.view.queryByRole("button", {name: "Collapse rows 3–4"})).toBeNull();
  expect(f.session.snapshot().history.undoDepth).toBe(1); expect(document.activeElement).toBe(f.root);
  fireEvent.keyDown(f.root, {key: "z", ctrlKey: true});
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").rowGroups[0].collapsed).toBe(false));
  expect(f.session.snapshot().selection).toEqual(before);
  fireEvent.click(f.view.getByRole("button", {name: "Show row outline level 2"}));
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").rowGroups.map(group => group.collapsed)).toEqual([false, true]));
  expect(f.view.getByRole("button", {name: "Show row outline level 2"}).getAttribute("aria-pressed")).toBe("true");
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("opens a row context menu over the selected band, groups it and returns focus", async () => {
  const f = fixture(20);
  await act(async () => {await f.session.selectHeader("sheet-1", {kind: "row", index: 1}); await f.session.selectHeader("sheet-1", {kind: "row", index: 3}, true);});
  const before = f.session.snapshot().selection;
  fireEvent.contextMenu(f.root, {clientX: 20, clientY: 85});
  const item = await f.view.findByRole("menuitem", {name: "Group rows"});
  expect(f.session.snapshot().selection).toEqual(before);
  fireEvent.click(item);
  await waitFor(() => expect(f.session.snapshot().workbook.sheet("sheet-1").rowGroups).toMatchObject([{start: 1, end: 3}]));
  await waitFor(() => expect(f.view.queryByRole("menu")).toBeNull());
  expect(document.activeElement).toBe(f.root); expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});
it("supports keyboard context menus, arrow focus, escape and dismissal on navigation", async () => {
  const f = fixture();
  act(() => {f.session.goTo("B2:C3");}); f.root.focus();
  fireEvent.keyDown(f.root, {key: "F10", shiftKey: true});
  await f.view.findByRole("menu");
  expect(document.activeElement).toBe(f.view.getByRole("menuitem", {name: "Cut"}));
  fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"});
  expect(document.activeElement).toBe(f.view.getByRole("menuitem", {name: "Copy"}));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(f.view.queryByRole("menu")).toBeNull(); expect(document.activeElement).toBe(f.root);
  fireEvent.keyDown(f.root, {key: "ContextMenu"}); await f.view.findByRole("menu");
  act(() => {f.session.goTo("F6");});
  await waitFor(() => expect(f.view.queryByRole("menu")).toBeNull());
  expect(f.session.snapshot().selection.activeCell).toEqual({row: 5, col: 5}); f.dispose();
});
it("opens the context menu at the pointer, clamped by its measured size inside the grid", async () => {
  const original = Element.prototype.getBoundingClientRect;
  vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function(this: Element) {
    return (this.getAttribute("data-testid") === "workbook-context-menu" ? {left: 0, top: 0, right: 240, bottom: 200, width: 240, height: 200} : original.call(this)) as DOMRect;
  });
  const f = fixture();
  try {
    const position = (menu: HTMLElement) => [menu.style.left, menu.style.top, menu.style.width, menu.style.maxHeight];
    fireEvent.contextMenu(f.root, {clientX: 160, clientY: 65});
    expect(position(await f.view.findByTestId("workbook-context-menu"))).toEqual(["160px", "65px", "240px", "292px"]);
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    fireEvent.contextMenu(f.root, {clientX: 500, clientY: 250});
    expect(position(await f.view.findByTestId("workbook-context-menu"))).toEqual(["356px", "96px", "240px", "292px"]);
  } finally {f.dispose();}
});
it("keeps typed letters in the open context menu: typeahead moves focus and no cell changes", async () => {
  const f = fixture(), user = userEvent.setup();
  try {
    await act(async () => {await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Keep"}]});});
    const before = f.session.snapshot().workbook.document();
    f.root.focus(); fireEvent.keyDown(f.root, {key: "ContextMenu"});
    const menu = await f.view.findByTestId("workbook-context-menu");
    expect(document.activeElement).toBe(within(menu).getByRole("menuitem", {name: "Cut"}));
    await user.keyboard("d");
    expect(document.activeElement).toBe(within(menu).getByRole("menuitem", {name: "Delete rows"}));
    expect(f.session.snapshot().editing).toBeNull();
    expect(f.session.snapshot().workbook.document()).toEqual(before);
    expect(f.view.getByTestId("workbook-context-menu")).toBe(menu);
  } finally {f.dispose();}
});
it("closes the context menu with Escape and keeps the copy marquee", async () => {
  const f = fixture();
  try {
    await act(async () => {await f.session.pasteText("42"); f.session.copySelection();});
    expect(f.session.snapshot().clipboard?.mode).toBe("copy");
    f.root.focus(); fireEvent.keyDown(f.root, {key: "ContextMenu"});
    await f.view.findByTestId("workbook-context-menu");
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    expect(f.view.queryByTestId("workbook-context-menu")).toBeNull();
    expect(document.activeElement).toBe(f.root);
    expect(f.session.snapshot().clipboard?.mode).toBe("copy");
  } finally {f.dispose();}
});
it("returns from a context submenu with Escape and dismisses on an outside pointer", async () => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("42"); f.session.copySelection();});
  f.root.focus();
  fireEvent.keyDown(f.root, {key: "ContextMenu"});
  const menu = await f.view.findByTestId("workbook-context-menu");
  const trigger = within(menu).getByTestId("workbook-context-pasteSpecial-trigger");
  trigger.focus();
  fireEvent.keyDown(trigger, {key: "ArrowRight"});
  const nested = await within(document.body).findByTestId("workbook-context-pasteSpecial-menu");
  await waitFor(() => expect(document.activeElement).toBe(within(nested).getAllByRole("menuitem")[0]));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(within(document.body).queryByTestId("workbook-context-pasteSpecial-menu")).toBeNull();
  expect(document.activeElement).toBe(trigger);
  expect(f.view.getByTestId("workbook-context-menu")).toBe(menu);
  fireEvent.pointerDown(document.body);
  expect(f.view.queryByTestId("workbook-context-menu")).toBeNull();
  f.dispose();
});
it("clears the existing cell selection through a right-click menu and undoes exactly", async () => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("1\t2\n3\t4"); f.session.goTo("A1:B2"); f.session.clearHistory();});
  const before = f.session.snapshot().workbook.document();
  fireEvent.contextMenu(f.root, {clientX: 160, clientY: 65});
  fireEvent.click(await f.view.findByRole("menuitem", {name: "Clear content"}));
  await waitFor(() => expect(f.session.snapshot().history.undoDepth).toBe(1));
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  fireEvent.keyDown(f.root, {key: "z", ctrlKey: true});
  await waitFor(() => expect(f.session.snapshot().workbook.document()).toEqual(before)); f.dispose();
});
it("does not retarget a delayed system-clipboard paste after navigation", async () => {
  const f = fixture(); let resolve!: (text: string) => void;
  vi.stubGlobal("navigator", {clipboard: {readText: () => new Promise<string>(yes => {resolve = yes;})}});
  fireEvent.contextMenu(f.root, {clientX: 160, clientY: 65});
  fireEvent.click(await f.view.findByRole("menuitem", {name: "Paste"}));
  act(() => {f.session.goTo("F6");}); await act(async () => {resolve("must not paste");});
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 5, col: 5})).toBeUndefined(); f.dispose();
});

it("edits, follows and removes hyperlinks through the cell menu", async () => {
  const f = fixture();
  fireEvent.contextMenu(f.root, {clientX: 60, clientY: 35});
  fireEvent.click(await f.view.findByTestId("workbook-context-hyperlink.insert"));
  const dialog = await f.view.findByTestId("hyperlink-dialog");
  // The kit ModalDialog moves initial focus on the next frame.
  await waitFor(() => expect(dialog.contains(document.activeElement)).toBe(true));
  const wheel = new WheelEvent("wheel", {deltaY: 100, bubbles: true, cancelable: true});
  dialog.dispatchEvent(wheel); expect(wheel.defaultPrevented).toBe(false);
  fireEvent.change(f.view.getByTestId("hyperlink-target-kind"), {target: {value: "range"}});
  fireEvent.change(f.view.getByTestId("hyperlink-target"), {target: {value: "F6"}});
  fireEvent.submit(dialog);
  await waitFor(() => expect(f.view.queryByTestId("hyperlink-dialog")).toBeNull());
  fireEvent.contextMenu(f.root, {clientX: 60, clientY: 35});
  fireEvent.click(await f.view.findByTestId("workbook-context-hyperlink.open"));
  await waitFor(() => expect(f.session.snapshot().selection.activeCell).toEqual({row: 5, col: 5}));
  act(() => {f.session.goTo("A1");});
  fireEvent.contextMenu(f.root, {clientX: 60, clientY: 35});
  fireEvent.click(await f.view.findByTestId("workbook-context-hyperlink.remove"));
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.hyperlink).toBeUndefined());
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});
const openContextItem = async (f: ReturnType<typeof fixture>, testId: string) => {
  fireEvent.contextMenu(f.root, {clientX: 60, clientY: 35});
  fireEvent.click(await f.view.findByTestId(testId));
};
const contextDialogs = [["Hyperlink", "workbook-context-hyperlink.insert", "Insert link"],
  ["Remove duplicates", "workbook-context-removeDuplicates", "Remove duplicates"], ["Note", "workbook-context-note.add", "Add note · A1"]] as const;
it("ends context-menu items that open a dialog with an ellipsis and says why Paste Special is unavailable", async () => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("a\nb");});
  fireEvent.contextMenu(f.root, {clientX: 60, clientY: 35});
  const label = async (testId: string) => (await f.view.findByTestId(testId)).querySelector("span.flex-1")!.textContent;
  expect(await label("workbook-context-removeDuplicates")).toBe("Remove duplicates…");
  expect(await label("workbook-context-note.add")).toBe("Add note…");
  expect(await label("workbook-context-hyperlink.insert")).toBe("Link…");
  expect(await label("workbook-context-trimWhitespace")).toBe("Trim whitespace");
  expect(await label("workbook-context-clear.content")).toBe("Clear content");
  const pasteSpecial = f.view.getByTestId("workbook-context-pasteSpecial-trigger") as HTMLButtonElement;
  expect([pasteSpecial.disabled, pasteSpecial.title]).toEqual([true, "Copy cells in this workbook first."]);
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  act(() => {f.session.copySelection();});
  fireEvent.contextMenu(f.root, {clientX: 60, clientY: 35});
  const enabled = await f.view.findByTestId("workbook-context-pasteSpecial-trigger") as HTMLButtonElement;
  expect([enabled.disabled, enabled.title]).toEqual([false, ""]);
  f.dispose();
});
it.each(contextDialogs)("returns focus to the grid when the context-menu %s dialog is cancelled", async (_name, testId, dialogName) => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("a\nb");});
  await openContextItem(f, testId);
  const dialog = await f.view.findByRole("dialog", {name: dialogName});
  await waitFor(() => expect(dialog.contains(document.activeElement)).toBe(true));
  fireEvent.click(within(dialog).getByRole("button", {name: "Cancel"}));
  expect(f.view.queryAllByRole("dialog")).toHaveLength(0);
  await waitFor(() => expect(document.activeElement).toBe(f.root));
  expect(f.session.snapshot().history.undoDepth).toBe(1); f.dispose();
});
it("keeps one context-menu dialog open at a time", async () => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("a\nb");});
  await openContextItem(f, "workbook-context-hyperlink.insert");
  await f.view.findByRole("dialog", {name: "Insert link"});
  await openContextItem(f, "workbook-context-removeDuplicates");
  expect(f.view.getAllByRole("dialog").map(dialog => dialog.getAttribute("data-testid"))).toEqual(["hyperlink-dialog"]);
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(f.view.queryAllByRole("dialog")).toHaveLength(0);
  await openContextItem(f, "workbook-context-removeDuplicates");
  expect(f.view.getAllByRole("dialog").map(dialog => dialog.getAttribute("data-testid"))).toEqual(["workbook-remove-duplicates-dialog"]);
  await openContextItem(f, "workbook-context-note.add");
  expect(f.view.getAllByRole("dialog").map(dialog => dialog.getAttribute("data-testid"))).toEqual(["workbook-remove-duplicates-dialog"]);
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  await openContextItem(f, "workbook-context-note.add");
  expect(f.view.getAllByRole("dialog").map(dialog => dialog.getAttribute("data-testid"))).toEqual(["note-dialog"]);
  await openContextItem(f, "workbook-context-hyperlink.insert");
  expect(f.view.getAllByRole("dialog").map(dialog => dialog.getAttribute("data-testid"))).toEqual(["note-dialog"]);
  f.dispose();
});
it.each(contextDialogs)("drops an open context-menu %s dialog when the grid switches to another session", async (_name, testId, dialogName) => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("a\nb");});
  await openContextItem(f, testId);
  await f.view.findByRole("dialog", {name: dialogName});
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  try {
    f.view.rerender(<WorkbookGrid session={session} controller={controller} viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}}
      onError={f.onError} onOutcome={f.onOutcome} />);
    expect(f.view.queryAllByRole("dialog")).toHaveLength(0);
  } finally {f.view.unmount(); controller.dispose(); session.dispose(); f.dispose();}
});
it("drops an open context-menu Paste special dialog when the grid switches to another session", async () => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("42"); f.session.copySelection();});
  fireEvent.contextMenu(f.root, {clientX: 60, clientY: 35});
  const menu = await f.view.findByTestId("workbook-context-menu");
  fireEvent.click(within(contextSubmenu(menu, "Paste special")).getByTestId("workbook-context-pasteSpecial.dialog"));
  expect(f.view.getAllByRole("dialog")).toHaveLength(1);
  expect(f.view.getByRole("dialog", {name: "Paste special"})).toBeTruthy();
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  try {
    f.view.rerender(<WorkbookGrid session={session} controller={controller} viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}}
      onError={f.onError} onOutcome={f.onOutcome} />);
    expect(f.view.queryAllByRole("dialog")).toHaveLength(0);
  } finally {f.view.unmount(); controller.dispose(); session.dispose(); f.dispose();}
});
it("trims selected literal whitespace from the context menu", async () => {
  const f = fixture(); await act(async () => {await f.session.pasteText("  tea   house  ");});
  fireEvent.contextMenu(f.root, {clientX: 60, clientY: 35});
  fireEvent.click(await f.view.findByTestId("workbook-context-trimWhitespace"));
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("tea house"));
  expect(document.activeElement).toBe(f.root); f.dispose();
});

it("inserts a native cut through the context menu and restores grid focus and history", async () => {
  const f = fixture();
  try {
    await act(async () => {await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "source"}, {row: 4, col: 4, input: "lane"}, {row: 8, col: 8, input: "=A1"},
    ]});});
    fireEvent.cut(f.root, {clipboardData: {setData: vi.fn()}});
    expect(f.session.snapshot().clipboard?.mode).toBe("cut");
    act(() => {f.session.selectCell("sheet-1", {row: 4, col: 4});});
    f.root.focus(); fireEvent.keyDown(f.root, {key: "ContextMenu"});
    const down = await f.view.findByTestId("workbook-context-insertCut.down");
    expect(down.textContent).toBe("Insert cut cells, shift down");
    expect((down as HTMLButtonElement).disabled).toBe(false);
    fireEvent.click(down);
    await waitFor(() => expect(f.session.snapshot().clipboard).toBeNull());
    expect(f.session.snapshot().workbook.cell("sheet-1", {row: 4, col: 4})?.input).toBe("source");
    expect(f.session.snapshot().workbook.cell("sheet-1", {row: 5, col: 4})?.input).toBe("lane");
    expect(f.session.snapshot().workbook.cell("sheet-1", {row: 8, col: 8})?.input).toBe("=E5");
    await waitFor(() => expect(document.activeElement).toBe(f.root));
    fireEvent.keyDown(f.root, {key: "z", ctrlKey: true});
    await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("source"));
    expect(f.session.snapshot().workbook.cell("sheet-1", {row: 4, col: 4})?.input).toBe("lane");
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.dispose();}
});

it("inserts a native copy through the context menu and retains its clipboard and undo history", async () => {
  const f = fixture();
  try {
    await act(async () => {await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=E5"}, {row: 4, col: 4, input: "7"},
    ]});});
    fireEvent.copy(f.root, {clipboardData: {setData: vi.fn()}});
    const clipboard = f.session.snapshot().clipboard;
    expect(clipboard?.mode).toBe("copy");
    act(() => {f.session.selectCell("sheet-1", {row: 4, col: 4});});
    f.root.focus(); fireEvent.keyDown(f.root, {key: "ContextMenu"});
    const down = await f.view.findByTestId("workbook-context-insertCopied.down");
    expect(down.textContent).toBe("Insert copied cells, shift down");
    fireEvent.click(down);
    await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 4, col: 4})?.input).toBe("=I10"));
    expect(f.session.snapshot().workbook.cell("sheet-1", {row: 5, col: 4})?.input).toBe("7");
    expect(f.session.snapshot().clipboard).toBe(clipboard);
    await waitFor(() => expect(document.activeElement).toBe(f.root));
    fireEvent.keyDown(f.root, {key: "z", ctrlKey: true});
    await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 4, col: 4})?.input).toBe("7"));
    expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("=E5");
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.dispose();}
});

it("routes pane wheel and pointer coordinates through renderer-owned pane state", async () => {
  const f = fixture(100, {splitPane: {preference: {verticalRatio: 0.5}}});
  try {
    fireEvent.wheel(f.root, {clientX: 400, clientY: 80, deltaX: 200, deltaY: 0});
    fireEvent.pointerDown(f.root, {button: 0, clientX: 400, clientY: 80});
    fireEvent.pointerUp(f.root, {button: 0, clientX: 400, clientY: 80});
    await waitFor(() => expect(f.session.snapshot().selection.activeCell).toEqual({row: 2, col: 5}));
    fireEvent.pointerDown(f.root, {button: 0, clientX: 100, clientY: 80});
    fireEvent.pointerUp(f.root, {button: 0, clientX: 100, clientY: 80});
    await waitFor(() => expect(f.session.snapshot().selection.activeCell).toEqual({row: 2, col: 0}));
    fireEvent.wheel(f.root, {clientX: 100, clientY: 80, deltaX: 100, deltaY: 0});
    fireEvent.pointerDown(f.root, {button: 0, clientX: 400, clientY: 80});
    fireEvent.pointerUp(f.root, {button: 0, clientX: 400, clientY: 80});
    await waitFor(() => expect(f.session.snapshot().selection.activeCell).toEqual({row: 2, col: 5}));
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});
it.each(["row", "column"] as const)("labels the %s menu opened inside a selected band and hides unrelated commands", async kind => {
  const f = fixture();
  try {
    await act(async () => {f.session.copySelection(); await f.session.selectHeader("sheet-1", {kind, index: 1});});
    fireEvent.contextMenu(f.root, {clientX: 160, clientY: 65});
    const menu = await f.view.findByRole("menu", {name: kind === "row" ? "Row actions" : "Column actions"});
    expect(menu.querySelector(`[data-testid="workbook-context-${kind}.hide"]`)).not.toBeNull();
    expect(menu.querySelector(`[data-testid="workbook-context-${kind === "row" ? "column" : "row"}.insertBefore"]`)).toBeNull();
    expect(menu.querySelector('[role="group"][aria-label="Paste special"]')).not.toBeNull();
    expect(Boolean(contextSubmenu(menu, "Paste special").querySelector('[data-testid="workbook-context-pasteSpecial.column-width"]'))).toBe(kind === "column");
  } finally {f.dispose();}
});
it.each(["Enter", " "])("activates a context command once with %j and restores grid focus", async key => {
  const f = fixture(), user = userEvent.setup();
  try {
    await act(async () => {await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Erase"}]});});
    fireEvent.contextMenu(f.root, {clientX: 60, clientY: 35});
    const clear = await f.view.findByRole("menuitem", {name: "Clear content"}); clear.focus(); f.onOutcome.mockClear();
    await user.keyboard(key === "Enter" ? "{Enter}" : " ");
    await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined());
    expect(f.onOutcome).toHaveBeenCalledTimes(1); expect(f.session.snapshot().history.undoDepth).toBe(2);
    expect(f.view.queryByRole("menu")).toBeNull(); expect(document.activeElement).toBe(f.root);
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.dispose();}
});

it("cancels selection and formula-reference drags when the window loses focus", async () => {
  const f = fixture(100), callbacks = new Map<number, FrameRequestCallback>();
  let id = 0;
  vi.stubGlobal("requestAnimationFrame", (callback: FrameRequestCallback) => {callbacks.set(++id, callback); return id;});
  vi.stubGlobal("cancelAnimationFrame", (value: number) => {callbacks.delete(value);});
  try {
    fireEvent.pointerDown(f.root, {pointerId: 31, button: 0, clientX: 160, clientY: 65});
    fireEvent.pointerMove(f.root, {pointerId: 31, clientX: 160, clientY: 400});
    await act(async () => {});
    expect(callbacks.size).toBeGreaterThan(0);
    fireEvent.blur(window);
    expect(callbacks.size).toBe(0);
    expect(f.controller.getSelectionPointer(31)).toBeNull();
    const selection = f.session.snapshot().selection;
    fireEvent.pointerMove(f.root, {pointerId: 31, clientX: 360, clientY: 115});
    expect(f.session.snapshot().selection).toBe(selection);
    fireEvent.keyDown(f.root, {key: "="});
    fireEvent.pointerDown(f.root, {pointerId: 32, button: 0, clientX: 60, clientY: 35});
    fireEvent.pointerMove(f.root, {pointerId: 32, clientX: 260, clientY: 90});
    await act(async () => {});
    const draft = f.session.snapshot().editing!.input;
    fireEvent.blur(window);
    expect(f.controller.getState().formulaReferencePointerId).toBeNull();
    fireEvent.pointerMove(f.root, {pointerId: 32, clientX: 560, clientY: 165});
    expect(f.session.snapshot().editing!.input).toBe(draft);
    expect(f.session.snapshot().history.undoDepth).toBe(0);
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});

it("owns body overlay cursor updates through runtime handlers", async () => {
  const f = fixture();
  try {
    await act(async () => {await f.session.pasteText("1");});
    const before = f.session.snapshot();
    fireEvent.pointerMove(f.root, {clientX: 149, clientY: 47});
    expect(f.root.style.cursor).toBe("crosshair");
    fireEvent.pointerLeave(f.root);
    expect(f.root.style.cursor).toBe("");
    expect(f.session.snapshot()).toBe(before);
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});

it("owns cell pointer drag lifecycle through runtime handlers", async () => {
  const f = fixture();
  try {
    fireEvent.pointerDown(f.root, {pointerId: 9, button: 0, clientX: 51, clientY: 25, shiftKey: true});
    await act(async () => {});
    const started = f.session.snapshot();
    fireEvent.pointerMove(f.root, {pointerId: 99, clientX: 351, clientY: 97});
    fireEvent.pointerUp(f.root, {pointerId: 99, clientX: 351, clientY: 97});
    await act(async () => {});
    expect(f.session.snapshot()).toBe(started);
    expect(f.controller.getSelectionPointer(9)).not.toBeNull();
    fireEvent.pointerMove(f.root, {pointerId: 9, clientX: 151, clientY: 49});
    fireEvent.pointerUp(f.root, {pointerId: 9, clientX: 251, clientY: 73});
    await act(async () => {});
    expect(f.session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]);
    expect(f.controller.getSelectionPointer(9)).toBeNull();
    const snapshot = f.session.snapshot();
    fireEvent.pointerMove(f.root, {pointerId: 9, clientX: 351, clientY: 97});
    expect(f.session.snapshot()).toBe(snapshot);
    expect(f.session.snapshot().history.undoDepth).toBe(0);
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});

it("selects table data at its corner without opening the editor on double click", async () => {
  const f = fixture();
  try {
    await act(async () => {await f.session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 3, col: 2}});});
    const before = f.session.snapshot();
    fireEvent.pointerMove(f.root, {clientX: 51, clientY: 25});
    expect(f.root.style.cursor).toBe("cell");
    expect(fireEvent.pointerDown(f.root, {pointerId: 7, button: 0, clientX: 51, clientY: 25})).toBe(false);
    await act(async () => {});
    expect(f.session.snapshot().selection.ranges).toEqual([{start: {row: 1, col: 0}, end: {row: 3, col: 2}}]);
    expect(f.controller.getSelectionPointer(7)).toBeNull();
    expect(document.activeElement).toBe(f.root);
    expect(fireEvent.doubleClick(f.root, {clientX: 51, clientY: 25})).toBe(false);
    expect(f.session.snapshot().editing).toBeNull();
    expect(f.session.snapshot().workbook).toBe(before.workbook);
    expect(f.session.snapshot().history).toEqual(before.history);
    fireEvent.pointerLeave(f.root); expect(f.root.style.cursor).toBe("");
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});

it("restores editor focus from renderer-owned formula reference drags", async () => {
  const f = fixture();
  try {
    f.root.focus(); fireEvent.keyDown(f.root, {key: "="});
    const editor = f.view.getByLabelText("Cell editor") as HTMLTextAreaElement;
    fireEvent.change(editor, {target: {value: "=SUM(", selectionStart: 5, selectionEnd: 5}});
    expect(f.session.canPickFormulaReference()).toBe(true);
    fireEvent.pointerDown(f.root, {pointerId: 8, button: 0, clientX: 51, clientY: 25});
    fireEvent.pointerUp(f.root, {pointerId: 8, clientX: 51, clientY: 25});
    await act(async () => {});
    expect(document.activeElement).toBe(editor);
    expect(editor.value).toBe("=SUM(A1");
    expect(editor.selectionStart).toBe(f.session.snapshot().editing!.selectionStart);
    expect(editor.selectionEnd).toBe(f.session.snapshot().editing!.selectionEnd);
    expect(f.session.snapshot().history.undoDepth).toBe(0);
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});

it("owns body double click and context menu target derivation through runtime handlers", async () => {
  const f = fixture();
  try {
    await act(async () => {await f.session.pasteText("left\tright"); await f.session.selectCell("sheet-1", {row: 0, col: 0});});
    fireEvent.contextMenu(f.root, {clientX: 60, clientY: 35}); await f.view.findByRole("menu");
    fireEvent.pointerDown(f.root, {pointerId: 18, button: 0, clientX: 151, clientY: 25});
    fireEvent.pointerUp(f.root, {pointerId: 18, clientX: 151, clientY: 25});
    fireEvent.doubleClick(f.root, {clientX: 151, clientY: 25});
    await act(async () => {});
    const editor = f.view.getByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("right"); expect(document.activeElement).toBe(editor);
    expect(f.session.snapshot().editing?.cell).toEqual({row: 0, col: 1});
    expect(f.view.queryByRole("menu")).toBeNull();
    fireEvent.keyDown(editor, {key: "Escape"}); await act(async () => {});
    expect(fireEvent.contextMenu(f.root, {clientX: 151, clientY: 25})).toBe(false);
    const menu = await f.view.findByRole("menu", {name: "Cell actions"});
    expect(menu.style.left).toBe("151px"); expect(menu.style.top).toBe("25px");
    expect(f.session.snapshot().selection.activeCell).toEqual({row: 0, col: 1});
    fireEvent.keyDown(menu, {key: "Escape"});
    expect(document.activeElement).toBe(f.root); expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});


it.each([{isPrimary: false, button: 0}, {isPrimary: true, button: 2}])(
  "ignores disallowed fill-handle pointers %j", async pointer => {
    const f = fixture();
    try {
      await act(async () => {await f.session.pasteText("1\n3");});
      const before = f.session.snapshot();
      expect(fireEvent.pointerDown(f.root, {...pointer, pointerId: 22, clientX: 150, clientY: 72})).toBe(true);
      fireEvent.pointerMove(f.root, {...pointer, pointerId: 22, clientX: 100, clientY: 130});
      fireEvent.pointerUp(f.root, {...pointer, pointerId: 22, clientX: 100, clientY: 130});
      await act(async () => {});
      expect(f.session.snapshot()).toBe(before);
      expect(f.controller.getSelectionPointer(22)).toBeNull();
      expect(f.onError).not.toHaveBeenCalled();
    } finally {f.view.unmount(); f.dispose();}
  },
);

it.each(["ctrlKey", "metaKey"] as const)("adds table data to an existing selection with %s", async modifier => {
  const f = fixture();
  try {
    await act(async () => {
      await f.session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 3, col: 2}});
      await f.session.selectCell("sheet-1", {row: 5, col: 4});
    });
    const before = f.session.snapshot();
    fireEvent.pointerDown(f.root, {button: 0, pointerId: 23, clientX: 51, clientY: 25, [modifier]: true});
    await act(async () => {});
    expect(f.session.snapshot().selection.ranges).toEqual([
      {start: {row: 5, col: 4}, end: {row: 5, col: 4}},
      {start: {row: 1, col: 0}, end: {row: 3, col: 2}},
    ]);
    expect(f.controller.getSelectionPointer(23)).toBeNull();
    expect(f.session.snapshot().workbook).toBe(before.workbook);
    expect(f.session.snapshot().history).toEqual(before.history);
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});

it("does not start a header drag when committing the current draft is rejected", async () => {
  const f = fixture();
  try {
    f.root.focus(); fireEvent.keyDown(f.root, {key: "x"});
    await act(async () => {await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 0, input: "20"}]});});
    const before = f.session.snapshot();
    fireEvent.pointerDown(f.root, {pointerId: 31, button: 0, clientX: 80, clientY: 10});
    await waitFor(() => expect(f.onOutcome).toHaveBeenCalledWith(expect.objectContaining({status: "rejected", code: "staleRevision"})));
    expect(f.controller.getSelectionPointer(31)).toBeNull();
    fireEvent.pointerMove(f.root, {pointerId: 31, clientX: 350, clientY: 10});
    fireEvent.pointerUp(f.root, {pointerId: 31, clientX: 450, clientY: 10});
    await act(async () => {});
    expect(f.session.snapshot().selection).toEqual(before.selection);
    expect(f.session.snapshot().workbook).toBe(before.workbook);
    expect(f.session.snapshot().editing?.input).toBe("x");
    expect(document.activeElement).toBe(f.view.getByLabelText("Cell editor"));
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});


it("ends a header mouse drag when movement reports the primary button released", async () => {
  const f = fixture();
  try {
    fireEvent.pointerDown(f.root, {pointerId: 41, pointerType: "mouse", button: 0, buttons: 1, clientX: 80, clientY: 10});
    await act(async () => {});
    const before = f.session.snapshot();
    expect(f.controller.getSelectionPointer(41)).not.toBeNull();
    fireEvent.pointerMove(f.root, {pointerId: 41, pointerType: "mouse", buttons: 0, clientX: 280, clientY: 10});
    await act(async () => {});
    expect(f.controller.getSelectionPointer(41)).toBeNull();
    fireEvent.pointerMove(f.root, {pointerId: 41, pointerType: "mouse", buttons: 1, clientX: 380, clientY: 10});
    await act(async () => {});
    expect(f.session.snapshot()).toBe(before);
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});


it("converts client coordinates relative to an offset grid for cells and headers and ignores detached events", async () => {
  const f = fixture();
  vi.spyOn(f.root, "getBoundingClientRect").mockReturnValue({left: 110, top: 220, right: 710, bottom: 520, width: 600, height: 300, x: 110, y: 220, toJSON: () => ({})});
  fireEvent.pointerDown(f.root, {button: 0, pointerId: 71, clientX: 272, clientY: 254});
  await act(async () => {});
  expect(f.session.snapshot().selection.activeCell).toEqual({row: 0, col: 1});
  fireEvent.pointerUp(f.root, {pointerId: 71, clientX: 272, clientY: 254});
  fireEvent.pointerDown(f.root, {button: 0, pointerId: 72, clientX: 372, clientY: 230});
  await act(async () => {});
  expect(f.session.snapshot().selection.ranges).toEqual([{whole: "columns", start: {row: 0, col: 2}, end: {row: 9, col: 2}}]);
  fireEvent.pointerUp(f.root, {pointerId: 72, clientX: 372, clientY: 230});
  f.view.unmount();
  const before = f.session.snapshot();
  fireEvent.pointerDown(f.root, {button: 0, pointerId: 73, clientX: 472, clientY: 300});
  fireEvent.pointerMove(f.root, {pointerId: 73, clientX: 572, clientY: 350});
  fireEvent.pointerUp(f.root, {pointerId: 73, clientX: 572, clientY: 350});
  await act(async () => {});
  expect(f.session.snapshot()).toBe(before); expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("keeps a validation-rejected draft open when double-clicking another cell", async () => {
  const f = fixture();
  try {
    await act(async () => {
      await f.session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {kind: "list", source: {kind: "literal", values: ["Yes"]}},
        allowBlank: true, invalidBehavior: "reject", errorMessage: {message: "Choose Yes."},
      }});
      f.session.beginEdit("Maybe");
    });
    const before = f.session.snapshot();
    for (let click = 0; click < 2; click++) {
      fireEvent.pointerDown(f.root, {pointerId: 31, button: 0, clientX: 160, clientY: 65});
      fireEvent.pointerUp(f.root, {pointerId: 31, clientX: 160, clientY: 65});
      await act(async () => {});
    }
    fireEvent.doubleClick(f.root, {clientX: 160, clientY: 65});
    await act(async () => {});
    expect(f.session.snapshot().editing).toMatchObject({cell: {row: 0, col: 0}, input: "Maybe"});
    expect(f.session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {message: {message: "Choose Yes."}}});
    expect(f.session.snapshot().workbook).toBe(before.workbook);
    expect(f.session.snapshot().history).toEqual(before.history);
    expect(f.session.snapshot().selection).toEqual(before.selection);
    const editor = f.view.getByLabelText("Cell editor");
    expect((editor as HTMLTextAreaElement).value).toBe("Maybe");
    expect(document.activeElement).toBe(editor);
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});

it("opens the clicked cell text after a complete double-click pointer sequence", async () => {
  const f = fixture();
  try {
    await act(async () => {await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "hello"}]});});
    const before = f.session.snapshot();
    for (let click = 0; click < 2; click++) {
      fireEvent.pointerDown(f.root, {pointerId: 31, button: 0, clientX: 160, clientY: 65});
      fireEvent.pointerUp(f.root, {pointerId: 31, clientX: 160, clientY: 65});
      await act(async () => {});
    }
    fireEvent.doubleClick(f.root, {clientX: 160, clientY: 65});
    await waitFor(() => expect(f.session.snapshot().editing).toMatchObject({cell: {row: 1, col: 1}, input: "hello"}));
    expect(f.session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
    expect((f.view.getByLabelText("Cell editor") as HTMLTextAreaElement).value).toBe("hello");
    expect(document.activeElement).toBe(f.view.getByLabelText("Cell editor"));
    expect(f.session.snapshot().workbook).toBe(before.workbook);
    expect(f.session.snapshot().history).toEqual(before.history);
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.view.unmount(); f.dispose();}
});

it("keeps note text context clicks inside the modal without changing the sheet selection", async () => {
  const f=fixture();
  try {
    await act(async()=>{await f.session.execute({kind:"cells.annotate",sheetId:"sheet-1",writes:[{row:0,col:0,note:{author:"Ada",text:"Read and copy this note"}}]});});
    f.root.focus();fireEvent.keyDown(f.root,{key:"ContextMenu"});
    fireEvent.click(await f.view.findByTestId("workbook-context-note.view"));
    const text=await f.view.findByTestId("note-text");
    await waitFor(()=>expect(f.view.queryByTestId("workbook-context-menu")).toBeNull());
    const before=f.session.snapshot();
    await act(async()=>{fireEvent.contextMenu(text,{clientX:560,clientY:240});});
    expect(f.session.snapshot().selection).toEqual(before.selection);
    expect(f.view.queryByTestId("workbook-context-menu")).toBeNull();
    expect(f.view.getByTestId("note-dialog")).toBeTruthy();
  }finally{f.dispose();}
});

it("separates protected header filtering from value/color sorting and prevents sort-only menu auto-apply", async () => {
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS: defaults} = await import("@msheet/core/protection");
  for (const autoFilter of [false,true]) {
    const f = fixture();
    await act(async () => {
      await f.session.execute({kind:"cells.write",sheetId:"sheet-1",writes:[{row:1,col:0,input:"B"},{row:2,col:0,input:"A"}]});
      await f.session.execute({kind:"cells.formatRanges",sheetId:"sheet-1",ranges:[{start:{row:1,col:0},end:{row:2,col:0}}],format:{locked:false,bgColor:"#ff0000"}});
      await f.session.execute({kind:"table.create",sheetId:"sheet-1",start:{row:0,col:0},end:{row:2,col:0}});
      await f.session.execute({kind:"sheet.protect",sheetId:"sheet-1",definition:{permissions:{...defaults,autoFilter,sort:!autoFilter}}});
    });
    const before=f.session.snapshot(),trigger=f.view.getByTestId("workbook-table-filter-0");
    expect((trigger as HTMLButtonElement).disabled).toBe(false);fireEvent.click(trigger);
    const disabled=(id:string)=>(f.view.getByTestId(id) as HTMLInputElement).disabled;
    expect(disabled("workbook-table-sort-asc")).toBe(autoFilter);
    expect(disabled("workbook-table-filter-all")).toBe(!autoFilter);
    expect(disabled("workbook-table-filter-auto-apply")).toBe(!autoFilter);
    expect(disabled("workbook-table-filter-clear")).toBe(!autoFilter);
    fireEvent.change(f.view.getByTestId("workbook-table-filter-search"),{target:{value:"A"}});
    fireEvent.click(f.view.getByTestId("workbook-table-filter-mode-conditions"));
    expect(disabled("workbook-table-filter-condition-0-operator")).toBe(!autoFilter);
    if(!autoFilter){
      f.view.getByTestId("workbook-table-filter-mode-color").focus();
      fireEvent.keyDown(document.activeElement!,{key:"ArrowDown"});
      expect(document.activeElement?.textContent).toBe("Cancel");
    }
    expect((f.view.getByTestId("workbook-table-filter-condition-0-operator") as HTMLSelectElement).closest("fieldset")?.disabled).toBe(!autoFilter);
    fireEvent.click(f.view.getByTestId("workbook-table-filter-mode-color"));
    expect(disabled("workbook-table-sort-color-bgColor-0")).toBe(autoFilter);
    expect(disabled("workbook-table-filter-color-bgColor-0")).toBe(!autoFilter);
    if(!autoFilter){
      expect(f.session.snapshot().workbook).toBe(before.workbook);
      expect(f.session.snapshot().history).toEqual(before.history);
      expect(disabled("workbook-table-filter-apply")).toBe(true);
      fireEvent.click(f.view.getByTestId("workbook-table-sort-asc"));
      await waitFor(()=>expect(f.session.snapshot().workbook.cell("sheet-1",{row:1,col:0})?.value).toBe("A"));
    }else{
      fireEvent.keyDown(f.view.getByTestId("workbook-table-filter-menu"),{key:"Escape"});
      fireEvent.click(trigger);
      fireEvent.click(f.view.getByTestId("workbook-table-filter-all"));
      await waitFor(()=>expect(f.session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({1:true,2:true}));
    }
    f.view.unmount();f.dispose();
  }
});

// A focused reference field picks only from cell-selection gestures: the grid's own controls keep working.
function PickField({session}: {session: ReturnType<typeof createWorkbookSession>}) {
  const [value, setValue] = useState("A1");
  const pick = useReferencePickField({picker: session, targetId: "field", mode: "range", allowMultiple: false, sheetPolicy: "any",
    ownerSheetId: "sheet-1", onCommit: result => setValue(result.value)});
  return <ReferenceField pick={pick} value={value} onValueChange={setValue} inputTestId="pick-field" pickLabel="Pick" doneLabel="Done" />;
}
it("starts a focused field's pick from a cell click, not from a table filter button or a scrollbar drag", async () => {
  const f = fixture(100);
  await act(async () => {
    await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: ["Status", "Closed", "Open"].map((input, row) => ({row, col: 0, input}))});
    await f.session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  });
  const field = render(<PickField session={f.session} />).getByTestId("pick-field") as HTMLInputElement;
  const prior = f.session.snapshot().selection;
  field.focus();
  const filter = f.view.getByTestId("workbook-table-filter-0");
  fireEvent.pointerDown(filter, {pointerId: 1, button: 0});
  fireEvent.click(filter);
  expect(f.session.snapshot().referencePick).toBeNull();
  expect(f.view.getByTestId("workbook-table-filter-menu")).toBeTruthy();
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  field.focus();
  // Clicking the vertical track below the thumb pages down instead of picking.
  fireEvent.pointerDown(f.root, {pointerId: 2, button: 0, clientX: 594, clientY: 250});
  fireEvent.pointerUp(f.root, {pointerId: 2});
  expect(f.session.snapshot().referencePick).toBeNull();
  expect(field.value).toBe("A1");
  fireEvent.pointerDown(f.root, {pointerId: 3, button: 0, clientX: 160, clientY: 65});
  fireEvent.pointerUp(f.root, {pointerId: 3, clientX: 160, clientY: 65});
  await waitFor(() => expect(f.session.snapshot().selection.activeCell.row).toBeGreaterThan(1));
  expect(f.session.snapshot().referencePick).toMatchObject({targetId: "field", prior: {activeSheetId: "sheet-1", selection: prior}});
  expect(field.value).toBe(`B${f.session.snapshot().selection.activeCell.row + 1}`);
  f.dispose();
});

// While a modal range field shows the grid through its backdrop (`data-pick-only`), only selection gestures act.
it("in pick-only mode a scrollbar press stands down while a cell press still selects", async () => {
  const f = fixture(100);
  f.root.parentElement!.setAttribute("data-pick-only", "");
  expect(f.root.hasAttribute("data-pick-target")).toBe(true);
  fireEvent.pointerDown(f.root, {pointerId: 1, button: 0, clientX: 594, clientY: 250});
  fireEvent.pointerUp(f.root, {pointerId: 1});
  fireEvent.pointerDown(f.root, {pointerId: 2, button: 0, clientX: 160, clientY: 65});
  fireEvent.pointerUp(f.root, {pointerId: 2, clientX: 160, clientY: 65});
  // Unscrolled: the press on row 2 selects B2.
  await waitFor(() => expect(f.session.snapshot().selection.activeCell).toEqual({row: 1, col: 1}));
  f.root.parentElement!.removeAttribute("data-pick-only");
  fireEvent.pointerDown(f.root, {pointerId: 3, button: 0, clientX: 594, clientY: 250});
  fireEvent.pointerUp(f.root, {pointerId: 3});
  fireEvent.pointerDown(f.root, {pointerId: 4, button: 0, clientX: 160, clientY: 65});
  fireEvent.pointerUp(f.root, {pointerId: 4, clientX: 160, clientY: 65});
  await waitFor(() => expect(f.session.snapshot().selection.activeCell.row).toBeGreaterThan(1));
  f.dispose();
});
