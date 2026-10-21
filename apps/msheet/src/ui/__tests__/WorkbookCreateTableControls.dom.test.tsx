// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, type WorkbookCreateTableResult} from "@msheet/session";
import {WorkbookCreateTableControls} from "../WorkbookCreateTableControls";
import {SurfaceModalHostProvider} from "../surface-modal-host";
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
it("opens through the workspace modal slot instead of its own state", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("Name\tAmount\nA\t2");
  const opened: unknown[] = [];
  const host = {modal: {id: "createTable" as const}, standalone: false, open: (modal: unknown) => {opened.push(modal);}, close: () => {}};
  const view = render(<SurfaceModalHostProvider value={host}>
    <WorkbookCreateTableControls session={session} displayLanguage="en" onError={() => {}} returnFocusToGrid={() => {}} />
  </SurfaceModalHostProvider>);
  fireEvent.click(view.getByRole("button", {name: "Create table"}));
  expect(opened).toEqual([{id: "createTable"}]);
  // The workspace renders the slot's dialog; the toolbar control does not render a second one.
  expect(view.queryAllByRole("dialog")).toHaveLength(0);
  view.unmount(); session.dispose();
});
