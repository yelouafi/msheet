// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, within } from "@testing-library/react";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession, executeWorkbookGoToCommand, getWorkbookGoToReadModel } from "@msheet/session/runtime";
import {GoToDialogContent} from "../GoToDialogView";
import {WorkbookGoToDialog} from "../WorkbookGoToDialog";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Go To must not load the legacy store.");});

afterEach(cleanup);
// ModalDialog returns focus on the frame after it closes.
const nextFrame = () => act(() => new Promise<void>(done => requestAnimationFrame(() => done())));
function show(session: ReturnType<typeof createWorkbookSession>) {
  const close = vi.fn(), focus = vi.fn();
  const rendered = render(<GoToDialogContent onClose={close} returnFocusToGrid={focus} model={{
    viewModel: getWorkbookGoToReadModel(session.snapshot()),
    actions: {dispatchCommand: command => executeWorkbookGoToCommand(session, command)},
  }} />);
  return {ui: within(rendered.container), close, focus};
}
it("navigates the replacement session from an actual dialog named-target button", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "name.setRange", name: "Destination", sheetId: "sheet-1", start: {row: 3, col: 4}, end: {row: 3, col: 4}});
  const {ui, close, focus} = show(session), before = session.snapshot();
  fireEvent.click(ui.getByRole("button", {name: "Destination"}));
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 4});
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  expect(close).toHaveBeenCalledTimes(1); await nextFrame(); expect(focus).toHaveBeenCalledTimes(1);
  session.dispose();
});
it("submits special selection to the replacement session and presents calculation limits without closing", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 1}}, () => {});
  session.beginEdit("keep"); const before = session.snapshot(), {ui, close, focus} = show(session);
  fireEvent.click(ui.getByRole("button", {name: "Special..."}));
  fireEvent.click(ui.getByRole("radio", {name: "Blanks"}));
  fireEvent.click(within(ui.getByRole("dialog", {name: "Go To Special"})).getByRole("button", {name: "OK"}));
  expect(ui.getByText(/selection exceeds the calculation limit/)).toBeTruthy();
  expect(session.snapshot()).toBe(before); expect(close).not.toHaveBeenCalled(); await nextFrame(); expect(focus).not.toHaveBeenCalled();
  session.dispose();
});
it("keeps the current wrapper connected across session replacement", async () => {
  const first = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const second = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const close = vi.fn(), focus = vi.fn();
  const view = render(<WorkbookGoToDialog session={first} onClose={close} returnFocusToGrid={focus} displayLanguage="en" />);
  try {
    const ui = within(view.container);
    await act(async () => {await first.execute({kind: "name.setRange", name: "First", sheetId: "sheet-1", start: {row: 1, col: 1}, end: {row: 1, col: 1}});});
    expect(ui.getByRole("button", {name: "First"})).toBeTruthy();
    await act(async () => {await second.execute({kind: "name.setRange", name: "Second", sheetId: "sheet-1", start: {row: 2, col: 2}, end: {row: 2, col: 2}});});
    view.rerender(<WorkbookGoToDialog session={second} onClose={close} returnFocusToGrid={focus} displayLanguage="en" />);
    expect(ui.queryByRole("button", {name: "First"})).toBeNull();
    expect(ui.getByRole("button", {name: "Second"})).toBeTruthy();
    const beforeFirst = first.snapshot(), beforeSecond = second.snapshot();
    fireEvent.change(ui.getByRole("textbox", {name: "Reference"}), {target: {value: "C4"}});
    fireEvent.click(ui.getByRole("button", {name: "OK"}));
    expect(first.snapshot()).toBe(beforeFirst);
    expect(second.snapshot().selection.activeCell).toEqual({row: 3, col: 2});
    expect(second.snapshot().workbook).toBe(beforeSecond.workbook);
    expect(second.snapshot().history).toBe(beforeSecond.history);
    expect(close).toHaveBeenCalledTimes(1); await nextFrame(); expect(focus).toHaveBeenCalledTimes(1);
  } finally {view.unmount(); first.dispose(); second.dispose();}
});
it("closes Go To Special alone on Escape, back to its opener, and keeps both open on a backdrop press", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const {ui, close, focus} = show(session);
  await nextFrame();
  const goTo = ui.getByRole("dialog", {name: "Go To"});
  expect(document.activeElement).toBe(ui.getByRole("textbox", {name: "Reference"}));
  const special = ui.getByRole("button", {name: "Special..."});
  special.focus(); fireEvent.click(special);
  await nextFrame();
  const specialDialog = ui.getByRole("dialog", {name: "Go To Special"});
  expect(specialDialog.contains(document.activeElement)).toBe(true);
  fireEvent.mouseDown(specialDialog.parentElement!); fireEvent.mouseDown(goTo.parentElement!);
  expect(ui.getAllByRole("dialog").map(dialog => dialog.getAttribute("aria-label"))).toEqual(["Go To", "Go To Special"]);
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(ui.getAllByRole("dialog").map(dialog => dialog.getAttribute("aria-label"))).toEqual(["Go To"]);
  await nextFrame();
  expect(document.activeElement).toBe(special);
  expect(close).not.toHaveBeenCalled();
  fireEvent.keyDown(special, {key: "Escape"});
  expect(close).toHaveBeenCalledTimes(1);
  await nextFrame();
  expect(focus).toHaveBeenCalledTimes(1);
  session.dispose();
});
