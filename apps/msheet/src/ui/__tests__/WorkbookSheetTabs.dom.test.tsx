// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookSheetTabs} from "../WorkbookSheetTabs";
afterEach(cleanup);
it("creates one sheet for repeated clicks, switches sheets, and preserves selections", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.goTo("C3"); const onOutcome = vi.fn(), onError = vi.fn();
  const view = render(<WorkbookSheetTabs session={session} displayLanguage="en" onOutcome={onOutcome} onError={onError} />);
  const add = view.getByRole("button", {name: "Add sheet"});
  fireEvent.click(add); fireEvent.click(add);
  await waitFor(() => expect(view.getAllByRole("tab")).toHaveLength(2));
  expect(onOutcome).toHaveBeenCalledOnce(); expect(view.getByRole("tab", {name: "Sheet2"}).getAttribute("aria-selected")).toBe("true");
  fireEvent.click(view.getByRole("tab", {name: "Sheet1"}));
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
  const first = view.getByRole("tab", {name: "Sheet1"}); act(() => first.focus()); fireEvent.keyDown(first, {key: "ArrowRight"});
  expect(document.activeElement).toBe(view.getByRole("tab", {name: "Sheet2"}));
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  await act(async () => {await session.undo();});
  expect(view.getAllByRole("tab")).toHaveLength(1); expect(session.snapshot().activeSheetId).toBe("sheet-1");
  expect(onError).not.toHaveBeenCalled(); view.unmount(); session.dispose();
});
it("omits hidden sheets and preserves an active formula draft when switching sheets", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.createSheet("Other"); await session.createSheet("Hidden");
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-3", visibility: "hidden"});
  session.activateSheet("sheet-1"); session.beginEdit("=1+");
  const view = render(<WorkbookSheetTabs session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} />);
  expect(view.queryByRole("tab", {name: "Hidden"})).toBeNull();
  expect((view.getByRole("button", {name: "Add sheet"}) as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(view.getByRole("tab", {name: "Other"}));
  expect(session.snapshot().editing?.input).toBe("=1+"); expect(session.snapshot().editing?.sheetId).toBe("sheet-1");
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  view.unmount(); session.dispose();
});
