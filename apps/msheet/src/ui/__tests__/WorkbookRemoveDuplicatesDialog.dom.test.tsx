// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement dialog must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookRemoveDuplicatesDialog} from "../WorkbookRemoveDuplicatesDialog";
afterEach(cleanup);
it("selects comparison columns, reports committed counts, and returns browser focus on close", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {}), onClose = vi.fn(), focus = vi.fn();
  try {
    await session.pasteText("Name\tQty\nTea\t2\ntea\t3"); session.goTo("A1");
    const view = render(<WorkbookRemoveDuplicatesDialog session={session} displayLanguage="en" onClose={onClose} returnFocusToGrid={focus} />);
    const dialog = within(view.getByRole("dialog"));
    expect(document.activeElement).toBe(dialog.getByRole("checkbox", {name: "My data has headers"}));
    fireEvent.click(dialog.getByRole("checkbox", {name: "Qty"}));
    fireEvent.click(dialog.getByRole("button", {name: "OK"}));
    await waitFor(() => expect(dialog.getByRole("status").textContent).toBe("Duplicate rows removed: 1. Unique rows remaining: 1."));
    expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})).toBeUndefined();
    fireEvent.click(dialog.getByRole("button", {name: "OK"}));
    expect(onClose).toHaveBeenCalledOnce(); expect(focus).toHaveBeenCalledOnce();
  } finally {session.dispose();}
});
it("keeps a captured source across navigation and disables a draft after workbook changes", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  try {
    await session.pasteText("Name\nx\nx"); session.goTo("A1");
    const view = render(<WorkbookRemoveDuplicatesDialog session={session} displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
    act(() => {session.goTo("D5");});
    expect(view.getByText(/Remove duplicate rows from A1:A3/)).toBeTruthy();
    await act(async () => {await session.execute({kind: "cells.edit", sheetId: "sheet-1", row: 5, col: 3, input: "changed"});});
    expect(view.getByRole("alert").textContent).toContain("The workbook changed");
    expect((view.getByRole("button", {name: "OK"}) as HTMLButtonElement).disabled).toBe(true);
  } finally {session.dispose();}
});
