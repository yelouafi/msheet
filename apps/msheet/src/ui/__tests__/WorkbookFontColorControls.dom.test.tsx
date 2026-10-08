// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookFontColorControls} from "../WorkbookFontColorControls";
afterEach(cleanup);
it("applies only the submitted field across a range, clears it, and supports undo", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("1\t2");
  session.goTo("A1"); await session.formatSelection({textColor: "#0000ff"}); session.goTo("A1:B1");
  const view = render(<WorkbookFontColorControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} />);
  view.container.querySelector("details")!.open = true;
  fireEvent.change(view.getByRole("textbox", {name: "Font size"}), {target: {value: "18"}});
  fireEvent.click(view.getByRole("button", {name: "Apply: Font size"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.fontSize).toBe(18));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.textColor).toBe("#0000ff");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.textColor).toBeUndefined();
  fireEvent.change(view.getByRole("textbox", {name: "Background color"}), {target: {value: "#ff0000"}});
  fireEvent.click(view.getByRole("button", {name: "Apply: Background color"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.bgColor).toBe("#ff0000"));
  fireEvent.change(view.getByRole("textbox", {name: "Background color"}), {target: {value: ""}});
  fireEvent.click(view.getByRole("button", {name: "Apply: Background color"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.bgColor).toBeUndefined());
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.bgColor).toBe("#ff0000");
  view.unmount(); session.dispose();
});
it("retains invalid drafts without changing the workbook", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<WorkbookFontColorControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} />);
  view.container.querySelector("details")!.open = true;
  const before = session.snapshot().workbook, input = view.getByRole("textbox", {name: "Text color"});
  fireEvent.change(input, {target: {value: "invalid-color"}}); fireEvent.click(view.getByRole("button", {name: "Apply: Text color"}));
  await waitFor(() => expect(view.getByRole("alert")).toBeDefined()); expect((input as HTMLInputElement).value).toBe("invalid-color");
  expect(session.snapshot().workbook).toBe(before); view.unmount(); session.dispose();
});

it("keeps a rejected custom color visible without remembering or applying it", async () => {
  const session = createWorkbookSession({}, () => {}), before = session.snapshot().workbook;
  let submitted = 0;
  const rejected = {...session, execute: async () => {submitted++; return {status: "rejected" as const, code: "stale", message: "The selection changed."};}};
  const view = render(<WorkbookFontColorControls session={rejected} displayLanguage="en" onOutcome={() => {}} onError={() => {throw Error("Expected rejection is handled by the picker");}} />);
  fireEvent.click(view.getByRole("button", {name: "Text color"}));
  const input = await view.findByTestId("text-color-more-input");
  fireEvent.change(input, {target: {value: "#123456"}});
  await waitFor(() => expect(view.getAllByRole("alert").some(alert => alert.textContent === "The selection changed.")).toBe(true));
  expect(view.getByRole("menu", {name: "Text color options"})).toBeTruthy();
  expect(submitted).toBe(1); expect(session.snapshot().workbook).toBe(before);
  expect(session.snapshot().workbook.customColors).toEqual([]); view.unmount(); session.dispose();
});
