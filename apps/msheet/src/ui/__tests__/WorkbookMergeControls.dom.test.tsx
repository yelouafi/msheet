// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession, getWorkbookToolbarMergeReadModel} from "@msheet/session";
import {WorkbookMergeControls} from "../WorkbookMergeControls";
afterEach(cleanup);
it("requires confirmation to discard content and undo restores it", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("1\t2");
  const view = render(<WorkbookMergeControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Merge cells"}));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("2");
  fireEvent.click(within(view.getByRole("dialog")).getByRole("button", {name: "Cancel"}));
  expect(view.queryByRole("dialog")).toBeNull(); expect(getWorkbookToolbarMergeReadModel(session.snapshot()).hasMerge).toBe(false);
  fireEvent.click(view.getByRole("button", {name: "Merge cells"}));
  fireEvent.click(view.getByRole("button", {name: "Merge and discard contents"}));
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull()); expect(getWorkbookToolbarMergeReadModel(session.snapshot()).hasMerge).toBe(true);
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("2");
  view.unmount(); session.dispose();
});
it("rejects a stale confirmation without discarding newer cell content", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("1\t2");
  const view = render(<WorkbookMergeControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Merge cells"}));
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "newer"}]});});
  fireEvent.click(view.getByRole("button", {name: "Merge and discard contents"}));
  await waitFor(() => expect(view.getByRole("alert")).toBeDefined());
  expect(getWorkbookToolbarMergeReadModel(session.snapshot()).hasMerge).toBe(false);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("newer"); view.unmount(); session.dispose();
});
it("merges without a prompt when nothing is discarded and exposes unmerge", async () => {
  const session = createWorkbookSession({}, () => {}); session.goTo("A1:B2");
  const view = render(<WorkbookMergeControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.change(view.getByRole("combobox", {name: "Merge options"}), {target: {value: "horizontal"}});
  await waitFor(() => expect(view.getByRole("button", {name: "Split merged cells in selection"})).toBeDefined());
  expect(view.queryByRole("dialog")).toBeNull();
  fireEvent.click(view.getByRole("button", {name: "Split merged cells in selection"}));
  await waitFor(() => expect(getWorkbookToolbarMergeReadModel(session.snapshot()).hasMerge).toBe(false));
  view.unmount(); session.dispose();
});
