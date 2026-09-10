// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Name editing must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session";
import {WorkbookIdentityHeader} from "../WorkbookIdentityHeader";
afterEach(cleanup);
it("renames through session, rejects sheet conflicts, cancels drafts and follows undo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, settings: {workbookName: "Book1"}}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "5"}]});
  await session.execute({kind: "name.setRange", name: "Rate", sheetId: "sheet-1", start: {row: 0, col: 0}});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "=Book1!Rate"}]});
  const onError = vi.fn(), view = render(<WorkbookIdentityHeader session={session} displayLanguage="en" onError={onError} />);
  const edit = (name: string, key = "Enter") => {
    fireEvent.click(view.getByTestId("workbook-name"));
    const input = view.getByTestId("workbook-name-input");
    fireEvent.change(input, {target: {value: name}}); fireEvent.keyDown(input, {key});
  };
  edit("Book2");
  await waitFor(() => expect(view.getByTestId("workbook-name").textContent).toBe("Book2"));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})).toMatchObject({input: "=Book2!Rate", value: {kind: "number", value: 5}});
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})).toMatchObject({input: "=Book1!Rate", value: {kind: "number", value: 5}});
  expect(view.getByTestId("workbook-name").textContent).toBe("Book1");
  edit("Uncommitted", "Escape");
  expect(view.getByTestId("workbook-name").textContent).toBe("Book1");
  edit("Sheet1");
  await waitFor(() => expect(view.getByRole("alert").textContent).toContain("conflicts"));
  expect(session.snapshot().workbook.settings.workbookName).toBe("Book1");
  fireEvent.change(view.getByTestId("workbook-name-input"), {target: {value: " Budget "}});
  fireEvent.blur(view.getByTestId("workbook-name-input"));
  await waitFor(() => expect(view.getByTestId("workbook-name").textContent).toBe("Budget"));
  expect(onError).not.toHaveBeenCalled(); view.unmount(); session.dispose();
});
it("shows a localized untitled name and discards an untouched file-name draft", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const view = render(<WorkbookIdentityHeader session={session} displayLanguage="en" onError={() => {}} />);
  expect(view.getByTestId("workbook-name").textContent).toBe("Untitled spreadsheet");
  view.rerender(<WorkbookIdentityHeader session={session} workbookName="Imported" displayLanguage="en" onError={() => {}} />);
  fireEvent.click(view.getByTestId("workbook-name")); fireEvent.blur(view.getByTestId("workbook-name-input"));
  expect(view.getByTestId("workbook-name").textContent).toBe("Imported");
  expect(session.snapshot().workbook.settings.workbookName).toBeNull(); view.unmount(); session.dispose();
});
