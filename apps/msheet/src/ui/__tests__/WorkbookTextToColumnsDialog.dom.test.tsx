// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookTextToColumnsDialog} from "../WorkbookTextToColumnsDialog";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
it("previews output, requires overwrite permission, and commits a split through the dialog", async () => {
  const session = createWorkbookSession({}, () => {}), close = vi.fn(), focus = vi.fn();
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: 'Tea,"Rabat, Morocco",12'}, {row: 0, col: 1, input: "keep"}]});
  const view = render(<WorkbookTextToColumnsDialog session={session} displayLanguage="en" onClose={close} returnFocusToGrid={focus} />);
  try {
    expect(view.getByTestId("text-to-columns-preview").textContent).toContain("Rabat, Morocco");
    expect(view.getByTestId("text-to-columns-output-range").textContent).toBe("Sheet1!A1:C1");
    expect((view.getByTestId("text-to-columns-apply") as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(view.getByTestId("text-to-columns-allow-overwrite"));
    fireEvent.click(view.getByTestId("text-to-columns-apply"));
    await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
    expect(focus).toHaveBeenCalledTimes(1);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toBe("Rabat, Morocco");
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toBe("keep");
  } finally {view.unmount(); session.dispose();}
});
it("retains the dialog and workbook when validation rejects output, then allows a valid destination", async () => {
  const session = createWorkbookSession({}, () => {}), close = vi.fn();
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Tea,Maybe"}]});
  await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}], allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}});
  const before = session.snapshot().workbook;
  const view = render(<WorkbookTextToColumnsDialog session={session} displayLanguage="en" onClose={close} returnFocusToGrid={() => {}} />);
  try {
    fireEvent.click(view.getByTestId("text-to-columns-apply"));
    await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
    expect(close).not.toHaveBeenCalled(); expect(session.snapshot().workbook).toBe(before);
    fireEvent.change(view.getByTestId("text-to-columns-destination-anchor"), {target: {value: "D3"}});
    fireEvent.click(view.getByTestId("text-to-columns-apply"));
    await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
    expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 4})?.value).toBe("Maybe");
  } finally {view.unmount(); session.dispose();}
});
it("ignores a late command failure after the dialog was dismissed", async () => {
  const session = createWorkbookSession({}, () => {}), close = vi.fn(), focus = vi.fn();
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Tea,12"}]});
  let finish!: () => void;
  const host = {...session, execute: vi.fn(() => new Promise<Awaited<ReturnType<typeof session.execute>>>(resolve => {
    finish = () => resolve({status: "rejected", code: "canceled", message: "Canceled"});
  }))};
  const view = render(<WorkbookTextToColumnsDialog session={host} displayLanguage="en" onClose={close} returnFocusToGrid={focus} />);
  try {
    fireEvent.click(view.getByTestId("text-to-columns-apply"));
    fireEvent.keyDown(document, {key: "Escape"});
    await act(async () => {finish();});
    // The kit ModalDialog returns focus on the next frame.
    expect(close).toHaveBeenCalledTimes(1); await waitFor(() => expect(focus).toHaveBeenCalledTimes(1));
    expect(view.queryByRole("alert")).toBeNull();
  } finally {view.unmount(); session.dispose();}
});
