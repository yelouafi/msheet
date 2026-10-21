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
    // The kit ModalDialog moves initial focus, and returns it, on the next frame.
    await waitFor(() => expect(document.activeElement).toBe(dialog.getByRole("checkbox", {name: "My data has headers"})));
    fireEvent.click(dialog.getByRole("checkbox", {name: "Qty"}));
    fireEvent.click(dialog.getByRole("button", {name: "OK"}));
    await waitFor(() => expect(dialog.getByRole("status").textContent).toBe("Duplicate rows removed: 1. Unique rows remaining: 1."));
    expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})).toBeUndefined();
    fireEvent.click(dialog.getByRole("button", {name: "OK"}));
    expect(onClose).toHaveBeenCalledOnce(); await waitFor(() => expect(focus).toHaveBeenCalledOnce());
  } finally {session.dispose();}
});
it("marks the dialog busy and holds focus on it while the removal is pending", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  let release!: () => void, result: Promise<unknown> | undefined;
  const barrier = new Promise<void>(resolve => {release = resolve;});
  const held = {...session, execute: (command: Parameters<typeof session.execute>[0]) => {const run = barrier.then(() => session.execute(command)); result = run; return run;}};
  try {
    await session.pasteText("Name\nx\nx"); session.goTo("A1");
    const view = render(<WorkbookRemoveDuplicatesDialog session={held} displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
    const dialog = view.getByRole("dialog");
    fireEvent.click(within(dialog).getByRole("button", {name: "OK"}));
    await waitFor(() => expect(dialog.getAttribute("aria-busy")).toBe("true"));
    expect(document.activeElement).toBe(dialog);
    expect(fireEvent.keyDown(dialog, {key: "Tab", shiftKey: true})).toBe(false);
    expect(document.activeElement).toBe(dialog);
    await act(async () => {release(); await result;});
    await waitFor(() => expect(within(dialog).getByRole("status").textContent).toBe("Duplicate rows removed: 1. Unique rows remaining: 1."));
    expect(dialog.getAttribute("aria-busy")).toBeNull();
  } finally {release(); await result; session.dispose();}
});
it("closes the read-only result on a backdrop press, returning focus without changing the workbook", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {}), onClose = vi.fn(), focus = vi.fn();
  try {
    await session.pasteText("Name\nx\nx"); session.goTo("A1");
    const view = render(<WorkbookRemoveDuplicatesDialog session={session} displayLanguage="en" onClose={onClose} returnFocusToGrid={focus} />);
    const dialog = view.getByRole("dialog");
    fireEvent.mouseDown(dialog.parentElement!);
    expect(onClose).not.toHaveBeenCalled();
    fireEvent.click(within(dialog).getByRole("button", {name: "OK"}));
    await waitFor(() => expect(within(dialog).getByRole("status")).toBeTruthy());
    const after = session.snapshot().workbook;
    expect(dialog.parentElement!.hasAttribute("data-modal-backdrop")).toBe(true);
    fireEvent.mouseDown(dialog.parentElement!);
    expect(onClose).toHaveBeenCalledOnce();
    await waitFor(() => expect(focus).toHaveBeenCalledOnce());
    expect(session.snapshot().workbook).toBe(after);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})).toBeUndefined();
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
