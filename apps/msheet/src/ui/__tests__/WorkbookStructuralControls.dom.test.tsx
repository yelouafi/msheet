// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import * as runtimeApi from "@msheet/workbook-runtime";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {WorkbookStructuralControls} from "../WorkbookStructuralControls";
afterEach(cleanup);
it("requests checks only when opened, fails closed, retries and closes with Escape", async () => {
  const original = runtimeApi.createWorkbookRuntime;
  let fail = true;
  const checks = vi.fn();
  const factory = vi.spyOn(runtimeApi, "createWorkbookRuntime").mockImplementation((...args) => {
    const runtime = original(...args);
    return {...runtime, checkCellShift: query => {
      checks(query);
      return fail ? Promise.resolve({status: "unavailable", revision: runtime.snapshot().revision,
        code: "cellShiftPlanningFailed", message: "allocation failed"}) : runtime.checkCellShift(query);
    }};
  });
  const state = await fixture(); factory.mockRestore();
  const {view, session, onOutcome} = state;
  try {
    const before = session.snapshot().workbook, trigger = view.getByTestId("workbook-structure-cells");
    expect(checks).not.toHaveBeenCalled();
    fireEvent.click(trigger);
    await waitFor(() => expect(view.getByRole("menuitem", {name: "Retry"})).toBeTruthy());
    expect(checks).toHaveBeenCalledTimes(4);
    expect((view.getByTestId("workbook-cell-shift-delete-row") as HTMLButtonElement).disabled).toBe(true);
    expect(session.snapshot().workbook).toBe(before); expect(onOutcome).not.toHaveBeenCalled();
    fail = false; fireEvent.click(view.getByRole("menuitem", {name: "Retry"}));
    await waitFor(() => expect((view.getByTestId("workbook-cell-shift-delete-row") as HTMLButtonElement).disabled).toBe(false));
    expect(checks).toHaveBeenCalledTimes(8);
    fireEvent.keyDown(view.getByTestId("workbook-cell-shift-delete-row"), {key: "Escape"});
    expect(view.queryByRole("menu", {name: "Cells"})).toBeNull();
    await waitFor(() => expect(document.activeElement).toBe(trigger));
  } finally {factory.mockRestore(); view.unmount(); session.dispose();}
});
async function fixture() {
  const session = createWorkbookSession({rows: 6, cols: 6}, () => {});
  await session.pasteText("1\t=A1*2\n3\t=A2*2"); session.goTo("A2:B3"); session.clearHistory();
  const props = {session, displayLanguage: "en" as const, onOutcome: vi.fn(), onError: vi.fn(), returnFocusToGrid: vi.fn()};
  return {...props, view: render(<WorkbookStructuralControls {...props} />)};
}
it.each((["row", "column"] as const).flatMap(axis => (["insertBefore", "insertAfter", "delete"] as const).map(operation => ({axis, operation}))))(
  "runs $axis $operation from the toolbar and restores focus", async ({axis, operation}) => {
    const {session, view, onOutcome, returnFocusToGrid} = await fixture();
    const select = view.getByTestId(`workbook-structure-${axis}`);
    fireEvent.change(select, {target: {value: operation}});
    await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(1));
    expect(onOutcome.mock.calls[0][0].status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1")[axis === "row" ? "rows" : "columns"]).toBe(operation === "delete" ? 6 : 8);
    const workbook = session.snapshot().workbook;
    if (axis === "row") {
      expect(workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("1");
      if (operation === "delete") expect(workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBeUndefined();
      else expect(workbook.cell("sheet-1", {row: operation === "insertBefore" ? 3 : 1, col: 0})?.input).toBe("3");
    } else if (operation === "delete") expect(workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBeUndefined();
    else expect(workbook.cell("sheet-1", {row: 0, col: operation === "insertBefore" ? 2 : 0})?.input).toBe("1");
    expect(session.snapshot().history.undoDepth).toBe(1);
    expect(returnFocusToGrid).toHaveBeenCalledTimes(1); expect((select as HTMLSelectElement).value).toBe("");
    view.unmount(); session.dispose();
  });

it.each(["insert-row", "insert-column", "delete-row", "delete-column"])("runs %s cell shifts from semantic options and restores focus", async value => {
  const {session, view, onOutcome, returnFocusToGrid} = await fixture();
  const before = session.snapshot().selection;
  fireEvent.click(view.getByTestId("workbook-structure-cells"));
  const shift = view.getByTestId(`workbook-cell-shift-${value}`) as HTMLButtonElement;
  await waitFor(() => expect(shift.disabled).toBe(false));
  fireEvent.click(shift);
  await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(1));
  expect(onOutcome.mock.calls[0][0].status).toBe("committed");
  expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({rows: 6, columns: 6});
  expect(session.snapshot().selection).toEqual(before); expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
  expect(session.snapshot().history.undoDepth).toBe(1);
  view.unmount(); session.dispose();
});

it("disables overflowing cell shifts before submission and localizes the options", async () => {
  const state = await fixture(), {session, view, returnFocusToGrid} = state;
  await act(async () => {session.goTo("A6"); await session.pasteText("keep"); session.goTo("A2");});
  view.rerender(<WorkbookStructuralControls {...state} displayLanguage="fr" />);
  fireEvent.click(view.getByTestId("workbook-structure-cells"));
  expect(view.getByRole("menuitem", {name: /Insérer des cellules, décaler vers le bas/})).toBeTruthy();
  const before = session.snapshot().workbook;
  await waitFor(() => expect(session.snapshot().cellShiftAvailability?.status).toBe("ready"));
  const shift = view.getByTestId("workbook-cell-shift-insert-row") as HTMLButtonElement;
  expect(shift.disabled).toBe(true);
  fireEvent.click(shift);
  expect(state.onOutcome).not.toHaveBeenCalled();
  expect(session.snapshot().workbook).toBe(before); expect(returnFocusToGrid).not.toHaveBeenCalled();
  view.unmount(); session.dispose();
});
it("keeps a rejected deletion visible without changing the workbook", async () => {
  const {session, view, onOutcome, returnFocusToGrid} = await fixture();
  await act(async () => {await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {
    permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, deleteRows: true}}});});
  const before = session.snapshot().workbook;
  fireEvent.change(view.getByTestId("workbook-structure-row"), {target: {value: "delete"}});
  await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
  expect(onOutcome.mock.calls[0][0].code).toBe("worksheetProtected");
  expect(session.snapshot().workbook).toBe(before); expect(returnFocusToGrid).not.toHaveBeenCalled();
  expect(view.getByTestId("workbook-structure-column").matches(":disabled")).toBe(true);
  view.unmount(); session.dispose();
});
it("prevents repeated submission and does not report a late failure after unmount", async () => {
  const state = await fixture(), {session, view, onOutcome, onError, returnFocusToGrid} = state;
  let reject!: (error: unknown) => void;
  const execute = vi.fn(() => new Promise<Awaited<ReturnType<typeof session.execute>>>((_, no) => {reject = no;}));
  view.rerender(<WorkbookStructuralControls {...state} session={{...session, execute}} />);
  fireEvent.change(view.getByTestId("workbook-structure-row"), {target: {value: "delete"}});
  fireEvent.change(view.getByTestId("workbook-structure-column"), {target: {value: "delete"}});
  expect(execute).toHaveBeenCalledTimes(1);
  expect(view.getByTestId("workbook-structure-row").matches(":disabled")).toBe(true);
  view.unmount(); await act(async () => {reject(new Error("Late failure"));});
  expect(onOutcome).not.toHaveBeenCalled(); expect(onError).not.toHaveBeenCalled(); expect(returnFocusToGrid).not.toHaveBeenCalled();
  session.dispose();
});
it("disables the controls while editing and permits clearing a whole fixed-size axis", async () => {
  const {session, view, onOutcome} = await fixture(); act(() => {session.goTo("A1:F6");});
  expect(view.getByRole("option", {name: "Delete rows"}).matches(":disabled")).toBe(false);
  expect(view.getByRole("option", {name: "Delete columns"}).matches(":disabled")).toBe(false);
  fireEvent.change(view.getByTestId("workbook-structure-row"), {target: {value: "delete"}});
  await waitFor(() => expect(onOutcome).toHaveBeenCalledOnce());
  expect(onOutcome.mock.calls[0][0].status).toBe("committed");
  expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({rows: 6, columns: 6});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBeUndefined();
  act(() => {session.beginEdit();});
  expect(view.getAllByRole("combobox").every(select => select.matches(":disabled"))).toBe(true);
  view.unmount(); session.dispose();
});

it.each(["row", "column"] as const)("hides and shows the selected %s through the same toolbar control", async axis => {
  const {session, view, onOutcome, returnFocusToGrid} = await fixture();
  const select = view.getByTestId(`workbook-structure-${axis}`), key = axis === "row" ? "hiddenRows" : "hiddenColumns";
  expect(view.getByRole("option", {name: axis === "row" ? "Show hidden rows" : "Show hidden columns"}).matches(":disabled")).toBe(true);
  fireEvent.change(select, {target: {value: "hide"}});
  await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(1));
  expect(session.snapshot().workbook.sheet("sheet-1")[key]).toEqual(axis === "row" ? {1: true} : {0: true});
  expect(session.snapshot().selection.activeCell).toEqual(axis === "row" ? {row: 2, col: 0} : {row: 1, col: 1});
  fireEvent.change(select, {target: {value: "show"}});
  await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(2));
  expect(session.snapshot().workbook.sheet("sheet-1")[key]).toEqual({});
  expect(returnFocusToGrid).toHaveBeenCalledTimes(2); expect(session.snapshot().history.undoDepth).toBe(2);
  view.unmount(); session.dispose();
});

it.each(["row", "column"] as const)("groups and expands %s outlines with level controls", async axis => {
  const {session, view, onOutcome} = await fixture();
  await act(async () => {await session.selectHeader("sheet-1", {kind: axis, index: 1});
    await session.selectHeader("sheet-1", {kind: axis, index: 3}, true);});
  fireEvent.change(view.getByTestId(`workbook-structure-${axis}`), {target: {value: "group"}});
  await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(1));
  const noun = axis === "row" ? "rows 2–4" : "columns B–D";
  fireEvent.click(view.getByRole("button", {name: axis === "row" ? "Group rows" : "Group columns"}));
  fireEvent.click(view.getByRole("button", {name: `Collapse ${noun}`}));
  await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(2));
  expect(session.snapshot().workbook.sheet("sheet-1")[axis === "row" ? "rowGroups" : "columnGroups"][0].collapsed).toBe(true);
  // Applying closes the outline popover; reopen it for the next control.
  const outline = () => fireEvent.click(view.getByRole("button", {name: axis === "row" ? "Group rows" : "Group columns"}));
  expect(view.queryByRole("dialog")).toBeNull(); outline();
  fireEvent.click(view.getByRole("button", {name: `Show ${axis} outline level 2`}));
  await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(3));
  outline(); expect(view.getByRole("button", {name: `Collapse ${noun}`})).toBeTruthy();
  await act(async () => {await session.selectHeader("sheet-1", {kind: axis, index: 2});});
  fireEvent.change(view.getByTestId(`workbook-structure-${axis}`), {target: {value: "ungroup"}});
  await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(4));
  expect(session.snapshot().workbook.sheet("sheet-1")[axis === "row" ? "rowGroups" : "columnGroups"]).toEqual([]);
  view.unmount(); session.dispose();
});

it("closes the Cells menu and the outline popover when they apply, returning focus to the grid and leaving Escape to it", async () => {
  const {session, view, onOutcome, returnFocusToGrid} = await fixture();
  fireEvent.click(view.getByTestId("workbook-structure-cells"));
  const shift = view.getByTestId("workbook-cell-shift-insert-row") as HTMLButtonElement;
  await waitFor(() => expect(shift.disabled).toBe(false));
  fireEvent.click(shift);
  expect(view.queryByRole("menu", {name: "Cells"})).toBeNull();
  await waitFor(() => expect(returnFocusToGrid).toHaveBeenCalledTimes(1));
  expect(fireEvent.keyDown(document.body, {key: "Escape"})).toBe(true);
  await act(async () => {await session.selectHeader("sheet-1", {kind: "row", index: 1}); await session.selectHeader("sheet-1", {kind: "row", index: 2}, true);});
  fireEvent.change(view.getByTestId("workbook-structure-row"), {target: {value: "group"}});
  await waitFor(() => expect(onOutcome).toHaveBeenCalledTimes(2));
  const trigger = view.getByRole("button", {name: "Group rows"});
  fireEvent.click(trigger);
  fireEvent.click(view.getByRole("button", {name: "Collapse rows 2–3"}));
  expect(trigger.getAttribute("aria-expanded")).toBe("false");
  await waitFor(() => expect(returnFocusToGrid).toHaveBeenCalledTimes(3));
  expect(fireEvent.keyDown(document.body, {key: "Escape"})).toBe(true);
  view.unmount(); session.dispose();
});

it("focuses the first available cell shift once availability resolves after opening", async () => {
  const state = await fixture(), {session, view} = state;
  // Availability resolves only after the menu's opening frame.
  let release!: () => void;
  const gate = new Promise<void>(resolve => {release = resolve;});
  view.rerender(<WorkbookStructuralControls {...state} session={{...session, requestCellShiftAvailability: () => gate.then(() => session.requestCellShiftAvailability())}} />);
  const trigger = view.getByTestId("workbook-structure-cells");
  act(() => trigger.focus()); fireEvent.click(trigger);
  const menu = view.getByRole("menu", {name: "Cells"});
  await act(async () => {await new Promise(resolve => requestAnimationFrame(resolve));});
  expect(document.activeElement).toBe(trigger);
  await act(async () => {release();});
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-cell-shift-insert-row")));
  expect((document.activeElement as HTMLButtonElement).disabled).toBe(false);
  fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"});
  expect(document.activeElement).toBe(view.getByTestId("workbook-cell-shift-insert-column"));
  expect(menu.contains(document.activeElement)).toBe(true);
  view.unmount(); session.dispose();
});
