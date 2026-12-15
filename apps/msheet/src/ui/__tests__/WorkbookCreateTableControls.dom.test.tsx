// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, type WorkbookCreateTableResult} from "@msheet/session";
import {CreateTableLauncher as WorkbookCreateTableControls} from "./popover-test-host";
afterEach(cleanup);
it("creates a table from the current region and undoes it without losing cell data", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("Name\tAmount\nA\t2\nB\t3"); session.goTo("A1");
  const view = render(<WorkbookCreateTableControls session={session} displayLanguage="en" onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Create table"}));
  expect((view.getByTestId("workbook-create-table-range") as HTMLInputElement).value).toBe("=$A$1:$B$3");
  fireEvent.submit(view.getByRole("dialog"));
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(1);
  await act(async () => {await session.undo();});
  expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(0);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.input).toBe("2");
  view.unmount(); session.dispose();
});
it("retains an invalid range for correction and disables creation during editing", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<WorkbookCreateTableControls session={session} displayLanguage="en" onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Create table"}));
  fireEvent.change(view.getByTestId("workbook-create-table-range"), {target: {value: "not a range"}});
  fireEvent.submit(view.getByRole("dialog"));
  await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
  expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(0);
  fireEvent.change(view.getByTestId("workbook-create-table-range"), {target: {value: "D1:E3"}});
  fireEvent.click(view.getByRole("checkbox"));
  fireEvent.submit(view.getByRole("dialog"));
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(1);
  act(() => session.beginEdit()); expect((view.getByRole("button", {name: "Create table"}) as HTMLButtonElement).disabled).toBe(true);
  view.unmount(); session.dispose();
});
it("submits once and ignores completion after Escape", async () => {
  const real = createWorkbookSession({}, () => {}), focus = vi.fn();
  let settle!: (result: WorkbookCreateTableResult) => void;
  const pending = new Promise<WorkbookCreateTableResult>(resolve => {settle = resolve;}), create = vi.fn(() => pending);
  const session = {...real, createTableFromReference: create};
  const view = render(<WorkbookCreateTableControls session={session} displayLanguage="en" onError={() => {}} returnFocusToGrid={focus} />);
  fireEvent.click(view.getByRole("button", {name: "Create table"}));
  fireEvent.submit(view.getByRole("dialog")); fireEvent.submit(view.getByRole("dialog")); expect(create).toHaveBeenCalledTimes(1);
  fireEvent.keyDown(document, {key: "Escape"}); expect(view.queryByRole("dialog")).toBeNull();
  await act(async () => {settle({ok: true}); await pending;});
  await waitFor(() => expect(focus).toHaveBeenCalledTimes(1));
  view.unmount(); real.dispose();
});
// The workspace opens Create table in its one modal slot (WorkbookWorkspace.surfaces.dom.test.tsx).

it.each([
  ["en", "Entire rows or columns are not supported here yet."],
  ["fr", "Les lignes ou colonnes entières ne sont pas encore prises en charge ici."],
] as const)("shows the localized whole-axis rejection in %s and retains the draft", async (displayLanguage, message) => {
  const session = createWorkbookSession({rows: 10, cols: 30}, () => {});
  const view = render(<WorkbookCreateTableControls session={session} displayLanguage={displayLanguage} onError={() => {}} returnFocusToGrid={() => {}} />);
  try {
    fireEvent.click(view.getByRole("button"));
    fireEvent.change(view.getByTestId("workbook-create-table-range"), {target: {value: "C:C"}});
    fireEvent.submit(view.getByRole("dialog"));
    await waitFor(() => expect(view.getByRole("alert").textContent).toBe(message));
    expect((view.getByTestId("workbook-create-table-range") as HTMLInputElement).value).toBe("C:C");
    expect(Object.keys(session.snapshot().workbook.tables)).toEqual([]);
  } finally {view.unmount(); session.dispose();}
});
