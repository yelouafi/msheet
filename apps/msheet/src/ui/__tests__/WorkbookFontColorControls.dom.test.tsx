// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookFontColorControls} from "../WorkbookFontColorControls";
afterEach(cleanup);
it("applies only the submitted field across a range, clears it, and supports undo", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("1\t2");
  session.goTo("A1"); await session.formatSelection({textColor: "#0000ff"}); session.goTo("A1:B1");
  const view = render(<WorkbookFontColorControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} />);
  fireEvent.click(view.getByTestId("workbook-font-color-controls-trigger"));
  fireEvent.change(view.getByRole("combobox", {name: "Font family"}), {target: {value: "Georgia, serif"}});
  fireEvent.click(view.getByRole("button", {name: "Apply: Font family"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.fontFamily).toBe("Georgia, serif"));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.textColor).toBe("#0000ff");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.textColor).toBeUndefined();
  // Applying a field closes the popover; it is reopened for the next one.
  await waitFor(() => expect(view.getByTestId("workbook-font-color-controls-trigger").getAttribute("aria-expanded")).toBe("false"));
  fireEvent.click(view.getByTestId("workbook-font-color-controls-trigger"));
  fireEvent.change(view.getByRole("textbox", {name: "Background color"}), {target: {value: "#ff0000"}});
  fireEvent.click(view.getByRole("button", {name: "Apply: Background color"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.bgColor).toBe("#ff0000"));
  await waitFor(() => expect(view.getByTestId("workbook-font-color-controls-trigger").getAttribute("aria-expanded")).toBe("false"));
  fireEvent.click(view.getByTestId("workbook-font-color-controls-trigger"));
  fireEvent.change(view.getByRole("textbox", {name: "Background color"}), {target: {value: ""}});
  fireEvent.click(view.getByRole("button", {name: "Apply: Background color"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.bgColor).toBeUndefined());
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.bgColor).toBe("#ff0000");
  view.unmount(); session.dispose();
});
it("retains invalid drafts without changing the workbook", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<WorkbookFontColorControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} />);
  fireEvent.click(view.getByTestId("workbook-font-color-controls-trigger"));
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

it("closes after applying a field and returns focus to the grid, leaving Escape to it", async () => {
  const session = createWorkbookSession({}, () => {}), returnFocusToGrid = vi.fn();
  const view = render(<WorkbookFontColorControls session={session} displayLanguage="en" returnFocusToGrid={returnFocusToGrid} onOutcome={() => {}} onError={() => {}} />);
  const trigger = view.getByTestId("workbook-font-color-controls-trigger");
  fireEvent.click(trigger);
  fireEvent.change(view.getByRole("combobox", {name: "Font family"}), {target: {value: "Georgia, serif"}});
  fireEvent.click(view.getByRole("button", {name: "Apply: Font family"}));
  // The popover closes once the value has applied.
  await waitFor(() => expect(trigger.getAttribute("aria-expanded")).toBe("false")); expect(view.queryByRole("dialog")).toBeNull();
  expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
  // No popover scope is left to take Escape: it reaches the page unhandled.
  expect(fireEvent.keyDown(document.body, {key: "Escape"})).toBe(true);
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.fontFamily).toBe("Georgia, serif"));
  view.unmount(); session.dispose();
});

it("keeps the popover open with the rejected draft focused, then closes once a corrected value applies", async () => {
  const session = createWorkbookSession({}, () => {}), returnFocusToGrid = vi.fn();
  const view = render(<WorkbookFontColorControls session={session} displayLanguage="en" returnFocusToGrid={returnFocusToGrid} onOutcome={() => {}} onError={() => {}} />);
  const trigger = view.getByTestId("workbook-font-color-controls-trigger");
  fireEvent.click(trigger);
  const input = view.getByRole("textbox", {name: "Text color"});
  fireEvent.change(input, {target: {value: "invalid-color"}}); fireEvent.click(view.getByRole("button", {name: "Apply: Text color"}));
  await waitFor(() => expect(view.getByRole("alert")).toBeDefined());
  expect(trigger.getAttribute("aria-expanded")).toBe("true");
  expect(input.closest("[hidden]")).toBeNull(); expect((input as HTMLInputElement).value).toBe("invalid-color");
  await waitFor(() => expect(document.activeElement).toBe(input));
  expect(returnFocusToGrid).not.toHaveBeenCalled();
  fireEvent.change(input, {target: {value: "#00ff00"}}); fireEvent.click(view.getByRole("button", {name: "Apply: Text color"}));
  await waitFor(() => expect(trigger.getAttribute("aria-expanded")).toBe("false"));
  expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.textColor).toBe("#00ff00");
  view.unmount(); session.dispose();
});
