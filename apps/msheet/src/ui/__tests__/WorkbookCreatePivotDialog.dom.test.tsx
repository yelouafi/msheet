// @vitest-environment jsdom
import {runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Pivot creation must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {WorkbookCreatePivotDialog} from "../WorkbookCreatePivotDialog";
import {StrictMode} from "react";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 18}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  return session;
}
it.each([false, true])("creates a report from the toolbar with automatic fields %s", async automatic => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = await fixture(), controller = new WorkbookInteractionController(session, () => {}), onError = vi.fn();
  const view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller} onError={onError}
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} /></StrictMode>);
  runAppMenuCommand(view.container, "insert-pivot-table");
  const dialog = within(await view.findByRole("dialog", {name: "Create PivotTable"}));
  if (automatic) fireEvent.click(dialog.getByRole("checkbox", {name: "Place fields automatically"}));
  fireEvent.click(dialog.getByRole("button", {name: "Create"}));
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  await waitFor(() => expect(view.getByTestId("workbook-pivot-panel")).toBeTruthy());
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures).toHaveLength(automatic ? 1 : 0);
  expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  fireEvent.click(view.getByRole("button", {name: "Undo"}));
  await waitFor(() => expect(session.snapshot().activeSheetId).toBe("sheet-1"));
  expect(session.snapshot().workbook.sheets).toHaveLength(1);
  expect(onError).not.toHaveBeenCalled(); view.unmount(); controller.dispose(); session.dispose();
});
it("keeps a rejected destination open and retries at a valid anchor", async () => {
  const session = await fixture(), onClose = vi.fn(), focus = vi.fn();
  const view = render(<WorkbookCreatePivotDialog session={session} onClose={onClose} returnFocusToGrid={focus} />);
  const dialog = within(await view.findByRole("dialog"));
  fireEvent.change(dialog.getByRole("combobox", {name: "Destination"}), {target: {value: "existingSheet"}});
  fireEvent.click(dialog.getByRole("checkbox", {name: "Place fields automatically"}));
  fireEvent.click(dialog.getByRole("button", {name: "Create"}));
  await waitFor(() => expect(dialog.getByRole("alert")).toBeTruthy());
  expect(onClose).not.toHaveBeenCalled(); expect(session.snapshot().workbook.pivotReports()).toEqual([]);
  fireEvent.change(dialog.getByRole("textbox", {name: "Location"}), {target: {value: "F8"}});
  fireEvent.click(dialog.getByRole("button", {name: "Create"}));
  await waitFor(() => expect(onClose).toHaveBeenCalledTimes(1));
  expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 5});
  view.unmount(); session.dispose();
});
it("marks the dialog busy and holds focus on it while the creation is pending", async () => {
  const session = await fixture(), onClose = vi.fn();
  let release!: () => void, result: Promise<unknown> | undefined;
  const barrier = new Promise<void>(resolve => {release = resolve;});
  const held = {...session, execute: (command: Parameters<typeof session.execute>[0]) => {const run = barrier.then(() => session.execute(command)); result = run; return run;}};
  const view = render(<WorkbookCreatePivotDialog session={held} onClose={onClose} returnFocusToGrid={() => {}} />);
  try {
    const dialog = await view.findByRole("dialog");
    fireEvent.click(within(dialog).getByRole("button", {name: "Create"}));
    await waitFor(() => expect(dialog.getAttribute("aria-busy")).toBe("true"));
    expect(document.activeElement).toBe(dialog);
    expect(fireEvent.keyDown(dialog, {key: "Tab"})).toBe(false);
    expect(document.activeElement).toBe(dialog);
    await act(async () => {release(); await result;});
    await waitFor(() => expect(onClose).toHaveBeenCalledTimes(1));
    expect(session.snapshot().workbook.pivotReports()).toHaveLength(1);
  } finally {release(); await result; view.unmount(); session.dispose();}
});
it("requires reopening when the captured workbook changes", async () => {
  const session = await fixture(), onClose = vi.fn();
  const view = render(<WorkbookCreatePivotDialog session={session} onClose={onClose} returnFocusToGrid={() => {}} />);
  const dialog = within(await view.findByRole("dialog"));
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});});
  fireEvent.click(dialog.getByRole("button", {name: "Create"}));
  await waitFor(() => expect(dialog.getByRole("alert").textContent).toContain("Close and reopen"));
  expect(session.snapshot().workbook.sheets).toHaveLength(1); expect(onClose).not.toHaveBeenCalled();
  fireEvent.keyDown(view.getByRole("dialog"), {key: "Escape"}); expect(onClose).toHaveBeenCalledTimes(1);
  view.unmount(); session.dispose();
});
