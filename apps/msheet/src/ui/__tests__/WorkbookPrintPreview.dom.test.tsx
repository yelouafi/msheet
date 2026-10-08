// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement print preview must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookPrintPreview} from "../WorkbookPrintPreview";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
it("blocks printing an oversized preview and recovers when the scope is reduced", async () => {
  const session = createWorkbookSession({rows: 200_000, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "First"}, {row: 150_000, col: 0, input: "Last"}]});
  const print = vi.spyOn(window, "print").mockImplementation(() => {});
  const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} />);
  expect(view.getByRole("alert").textContent).toContain("row/column limit");
  expect((view.getByTestId("print-browser-button") as HTMLButtonElement).disabled).toBe(true);
  expect(view.queryByTestId("print-preview-page")).toBeNull();
  fireEvent.change(view.getByTestId("print-scope"), {target: {value: "selection"}});
  await waitFor(() => expect(view.queryByRole("alert")).toBeNull());
  expect(view.getByTestId("print-cell-text").textContent).toBe("First");
  fireEvent.click(view.getByTestId("print-browser-button")); expect(print).toHaveBeenCalledTimes(1);
  view.unmount(); session.dispose();
});
it("reports invalid settings without changing the committed preview", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} displayLanguage="en" />);
  fireEvent.change(view.getByTestId("print-scaling"), {target: {value: "percentage"}});
  const percentage = await view.findByRole("spinbutton", {name: "%"});
  await waitFor(() => expect(view.getByTestId("print-preview").getAttribute("aria-busy")).toBe("false"));
  const before = session.snapshot().workbook.document();
  fireEvent.change(percentage, {target: {value: "500"}});
  await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect((view.getByTestId("print-browser-button") as HTMLButtonElement).disabled).toBe(true);
  fireEvent.change(percentage, {target: {value: "80"}});
  await waitFor(() => expect(view.queryByRole("alert")).toBeNull());
  expect(session.snapshot().workbook.sheet("sheet-1").printSettings?.scaling).toEqual({kind: "percentage", percentage: 80});
  view.unmount(); session.dispose();
});
