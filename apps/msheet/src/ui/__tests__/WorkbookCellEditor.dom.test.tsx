// @vitest-environment jsdom
import { useSyncExternalStore } from "react";
import { act, cleanup, fireEvent, render, waitFor } from "@testing-library/react";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { WorkbookInteractionController } from "@msheet/interaction";
import { createWorkbookGridFrame } from "@msheet/renderer";
import { WorkbookCellEditor } from "../WorkbookCellEditor";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
import { FULL_PRESET_FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
function fixture() {
  const session = createWorkbookSession({formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const onError = vi.fn(), onOutcome = vi.fn(), returnFocusToGrid = vi.fn();
  function Host() {
    const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
    const frame = createWorkbookGridFrame(snapshot, {width: 600, height: 300, scrollLeft: 0, scrollTop: 0});
    return <WorkbookCellEditor model={frame.editor} edit={snapshot.editing} controller={controller}
      onError={onError} onOutcome={onOutcome} returnFocusToGrid={returnFocusToGrid} />;
  }
  return {session, controller, Host, onError, onOutcome, returnFocusToGrid,
    dispose: () => {controller.dispose(); session.dispose();}};
}
it("synchronizes typing, caret and paste before committing one edit", async () => {
  const f = fixture(); f.session.beginEdit("hello");
  const view = render(<f.Host />), input = view.getByRole("textbox") as HTMLTextAreaElement;
  expect(document.activeElement).toBe(input);
  fireEvent.change(input, {target: {value: "hello world", selectionStart: 5, selectionEnd: 11}});
  expect(f.session.snapshot().editing).toMatchObject({input: "hello world", selectionStart: 5, selectionEnd: 11});
  fireEvent.paste(input, {clipboardData: {types: ["text/plain"], getData: () => "!"}});
  expect(f.session.snapshot().editing?.input).toBe("hello!");
  expect(input.value).toBe("hello!");
  expect(input.selectionStart).toBe(6);
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  fireEvent.keyDown(input, {key: "Enter"}); fireEvent.keyUp(input, {key: "Enter"});
  await waitFor(() => expect(f.session.snapshot().editing).toBeNull());
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("hello!");
  expect(f.session.snapshot().history.undoDepth).toBe(1);
  expect(f.onError).not.toHaveBeenCalled();
  f.dispose();
});

it("measures intrinsic text and lets renderer growth shrink again with a shorter draft", () => {
  vi.spyOn(HTMLTextAreaElement.prototype, "scrollWidth", "get").mockImplementation(function(this: HTMLTextAreaElement) {
    return this.value.length > 10 ? 400 : 20;
  });
  vi.spyOn(HTMLTextAreaElement.prototype, "scrollHeight", "get").mockImplementation(function(this: HTMLTextAreaElement) {
    return this.value.includes("\n") ? 80 : 20;
  });
  const f = fixture(); f.session.beginEdit("long multiline\ndraft");
  const view = render(<f.Host />), input = view.getByRole("textbox") as HTMLTextAreaElement;
  expect(parseFloat(input.style.width)).toBeGreaterThan(400);
  expect(parseFloat(input.style.height)).toBeGreaterThan(80);
  expect(input.style.paddingLeft).not.toBe("0px");
  fireEvent.change(input, {target: {value: "short"}});
  expect(parseFloat(input.style.width)).toBeLessThan(400);
  expect(parseFloat(input.style.height)).toBeLessThan(80);
  expect(input.value).toBe("short");
  f.dispose();
});
it("keeps IME input local until composition ends and ignores composition Enter", async () => {
  const f = fixture(); f.session.beginEdit("");
  const view = render(<f.Host />), input = view.getByRole("textbox") as HTMLTextAreaElement;
  fireEvent.compositionStart(input);
  fireEvent.change(input, {target: {value: "漢", selectionStart: 1, selectionEnd: 1}});
  fireEvent.keyDown(input, {key: "Enter", isComposing: true});
  expect(f.session.snapshot().editing?.input).toBe("");
  expect(input.value).toBe("漢");
  fireEvent.compositionEnd(input, {data: "漢"});
  expect(f.session.snapshot().editing?.input).toBe("漢");
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  fireEvent.keyDown(input, {key: "Enter"});
  await waitFor(() => expect(f.session.snapshot().editing).toBeNull());
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("漢");
  expect(f.onError).not.toHaveBeenCalled();
  f.dispose();
});
it("discards composition from a draft that was replaced externally", () => {
  const f = fixture(); f.session.beginEdit("old");
  const view = render(<f.Host />), input = view.getByRole("textbox") as HTMLTextAreaElement;
  fireEvent.compositionStart(input);
  fireEvent.change(input, {target: {value: "old漢"}});
  act(() => {f.session.cancelEdit(); f.session.beginEdit("new"); f.session.setEditSelection(1, 2);});
  fireEvent.change(input, {target: {value: "old漢字"}});
  expect(f.session.snapshot().editing?.input).toBe("new");
  fireEvent.compositionEnd(input, {data: "漢"});
  fireEvent.input(input, {inputType: "insertCompositionText", target: {value: "old漢字"}});
  expect(f.session.snapshot().editing?.input).toBe("new");
  expect(input.value).toBe("new");
  expect([input.selectionStart, input.selectionEnd]).toEqual([1, 2]);
  fireEvent.change(input, {target: {value: "new text"}});
  expect(f.session.snapshot().editing?.input).toBe("new text");
  f.dispose();
});

it("keeps focus in another input while synchronizing external draft and caret changes", () => {
  const f = fixture(); f.session.beginEdit("original");
  const view = render(<><f.Host /><input aria-label="Other input" /></>);
  const editor = view.getByLabelText("Cell editor") as HTMLTextAreaElement;
  const other = view.getByLabelText("Other input");
  act(() => {other.focus();});
  // WebKit may focus a textarea when its selection is updated. Simulate that
  // behavior so jsdom also catches focus stolen from the formula bar.
  const setSelectionRange = editor.setSelectionRange.bind(editor);
  const selection = vi.spyOn(editor, "setSelectionRange").mockImplementation((start, end, direction) => {
    editor.focus(); setSelectionRange(start, end, direction);
  });
  act(() => {f.session.setEditInput("replacement", 1, 4);});
  expect(document.activeElement).toBe(other);
  expect(editor.value).toBe("replacement");
  expect(selection).not.toHaveBeenCalled();
  act(() => {editor.focus();});
  expect([editor.selectionStart, editor.selectionEnd]).toEqual([1, 4]);
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  f.dispose();
});

it("shows completion choices, applies a pointer choice and hides help during composition or blur", async () => {
  const f = fixture(); f.session.beginEdit("=SU");
  const view = render(<><f.Host /><input aria-label="Other input" /></>);
  const input = view.getByLabelText("Cell editor") as HTMLTextAreaElement;
  const options = await view.findAllByRole("option");
  const sum = options.find(option => option.textContent?.startsWith("SUM"))!;
  fireEvent.mouseEnter(sum);
  expect(sum.getAttribute("aria-selected")).toBe("true");
  fireEvent.mouseDown(sum); fireEvent.click(sum);
  expect(f.session.snapshot().editing?.input).toBe("=SUM(");
  expect(document.activeElement).toBe(input);
  expect(input.selectionStart).toBe(5);
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  act(() => {f.session.setEditInput("=SU");});
  await view.findAllByRole("option");
  fireEvent.compositionStart(input);
  expect(view.queryAllByRole("option")).toHaveLength(0);
  fireEvent.compositionEnd(input);
  await view.findAllByRole("option");
  act(() => {view.getByLabelText("Other input").focus();});
  expect(view.queryAllByRole("option")).toHaveLength(0);
  expect(f.onError).not.toHaveBeenCalled();
  f.dispose();
});

it("applies a signature option through pointer input without leaving the editor", async () => {
  const f = fixture(); f.session.beginEdit("=SUBTOTAL(9,A1:A3)"); f.session.setEditSelection(11, 11);
  const view = render(<f.Host />);
  const input = view.getByLabelText("Cell editor") as HTMLTextAreaElement;
  const option = await view.findByTestId("formula-signature-option-109");
  fireEvent.mouseEnter(option);
  expect(option.getAttribute("aria-selected")).toBe("true");
  fireEvent.mouseDown(option); fireEvent.click(option);
  expect(f.session.snapshot().editing?.input).toBe("=SUBTOTAL(109,A1:A3)");
  expect([input.selectionStart, input.selectionEnd]).toEqual([13, 13]);
  expect(document.activeElement).toBe(input);
  expect(f.session.snapshot().history.undoDepth).toBe(0);
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("reopens literal formula-like text and commits it without interpreting it as a formula", async () => {
  const f = fixture();
  try {
    await f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=North", interpretation: "text"}]});
    f.session.beginEdit();
    const view = render(<f.Host />), input = view.getByRole("textbox") as HTMLTextAreaElement;
    expect(input.value).toBe("'=North");
    fireEvent.keyDown(input, {key: "Enter"});
    await waitFor(() => expect(f.session.snapshot().editing).toBeNull());
    expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toMatchObject({input: "'=North", value: "=North", source: {kind: "text"}});
    expect(f.onError).not.toHaveBeenCalled();
  } finally {f.dispose();}
});
