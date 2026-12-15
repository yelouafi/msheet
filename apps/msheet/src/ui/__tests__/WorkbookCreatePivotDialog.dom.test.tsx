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
it.each(["Recommended", "Empty"])("creates a report from the toolbar with the %s layout", async layout => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = await fixture(), controller = new WorkbookInteractionController(session, () => {}), onError = vi.fn();
  const view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller} onError={onError}
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} /></StrictMode>);
  runAppMenuCommand(view.container, "insert-pivot-table");
  const dialog = within(await view.findByRole("dialog", {name: "Create PivotTable"}));
  // Recommended is the default; the source line shows what it summarizes.
  expect((dialog.getByRole("radio", {name: "Recommended"}) as HTMLInputElement).checked).toBe(true);
  expect((dialog.getByRole("radio", {name: "Empty"}) as HTMLInputElement).checked).toBe(false);
  expect(dialog.getByText("Fields: 2 · Rows: 2")).toBeTruthy();
  if (layout === "Empty") fireEvent.click(dialog.getByRole("radio", {name: "Empty"}));
  fireEvent.click(dialog.getByRole("button", {name: "Create"}));
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  await waitFor(() => expect(view.getByTestId("workbook-pivot-panel")).toBeTruthy());
  // Two rows: Month (2 distinct) exceeds min(50, 2 / 2) and stays out of Rows; Sales is summed.
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition).toMatchObject(layout === "Empty"
    ? {rowFieldIds: [], measures: []} : {rowFieldIds: [], measures: [{sourceFieldId: "field-2", caption: "Sum of Sales", summarizeBy: "sum"}]});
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
it("hides the source counts for a typed source and creates the recommended layout from it", async () => {
  const session = await fixture();
  await session.pasteText("Region\tProduct\tAmount\n" + Array.from({length: 8}, (_, i) => `${["East", "West"][i % 2]}\t${["Pens", "Ink", "Paper"][i % 3]}\t${i + 0.5}`).join("\n"));
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  const view = render(<WorkbookCreatePivotDialog session={session} onClose={() => {}} returnFocusToGrid={() => {}} />);
  const dialog = within(await view.findByRole("dialog"));
  expect(dialog.getByText("Fields: 3 · Rows: 8")).toBeTruthy();
  fireEvent.change(dialog.getByTestId("workbook-pivot-insert-source"), {target: {value: "A1:C5"}});
  expect(dialog.queryByText(/^Fields:/)).toBeNull();
  fireEvent.click(dialog.getByRole("button", {name: "Create"}));
  await waitFor(() => expect(session.snapshot().workbook.pivotReports()).toHaveLength(1));
  // Four rows: Region (2 distinct) fits min(50, 4 / 2), Product (3) does not.
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition).toMatchObject({rowFieldIds: ["field-1"],
    measures: [{sourceFieldId: "field-3", caption: "Sum of Amount", summarizeBy: "sum"}]});
  view.unmount(); session.dispose();
});

it.each(["source", "destination"])("retains a rejected whole pivot %s draft with the localized reason", async field => {
  const session = await fixture();
  const before = session.snapshot().workbook.document();
  const view = render(<WorkbookCreatePivotDialog session={session} displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
  try {
    await view.findByRole("dialog");
    if (field === "destination") fireEvent.change(view.getByRole("combobox", {name: "Destination"}), {target: {value: "existingSheet"}});
    const input = view.getByTestId(field === "source" ? "workbook-pivot-insert-source" : "workbook-pivot-insert-anchor") as HTMLInputElement;
    fireEvent.change(input, {target: {value: "C:C"}});
    fireEvent.click(view.getByRole("button", {name: "Create"}));
    await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Entire rows or columns are not supported here yet."));
    expect(input.value).toBe("C:C");
    expect(view.getByRole("dialog")).toBeTruthy();
    expect(session.snapshot().workbook.pivotReports()).toHaveLength(0);
    expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {view.unmount(); session.dispose();}
});
