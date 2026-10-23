// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement sheet navigation must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session";
import {WorkbookSheetTabs} from "../WorkbookSheetTabs";
afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); vi.useRealTimers();});
it("lists visible sheets with colors, navigates by keyboard and restores each sheet selection", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.goTo("C3"); await session.createSheet("Other"); session.goTo("D4"); await session.createSheet("Hidden");
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-3", visibility: "hidden"});
  await session.execute({kind: "sheet.setTabColor", sheetId: "sheet-1", color: "#ffffff"}); session.activateSheet("sheet-2");
  const view = render(<WorkbookSheetTabs session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} />);
  const trigger = view.getByRole("button", {name: "All sheets"}); fireEvent.click(trigger);
  const menu = within(view.getByRole("menu", {name: "All sheets"}));
  expect(menu.queryByRole("menuitemradio", {name: "Hidden"})).toBeNull();
  expect(document.activeElement).toBe(menu.getByRole("menuitemradio", {name: "Other"}));
  const first = menu.getByRole("menuitemradio", {name: "Sheet1"});
  expect(within(first).getByTestId("all-sheets-tab-color-marker").className).toContain("border-fg-muted");
  fireEvent.keyDown(document.activeElement!, {key: "Home"}); expect(document.activeElement).toBe(first);
  fireEvent.keyDown(first, {key: "Enter"});
  await waitFor(() => expect(document.activeElement).toBe(view.getByRole("tab", {name: "Sheet1"})));
  expect(session.snapshot().activeSheetId).toBe("sheet-1"); expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
  fireEvent.click(trigger); fireEvent.keyDown(view.getByRole("menu", {name: "All sheets"}), {key: "Escape"});
  // The popover menu returns focus to its button on the next frame.
  expect(view.queryByRole("menu")).toBeNull(); await waitFor(() => expect(document.activeElement).toBe(trigger));
  view.unmount(); session.dispose();
});
it("updates overflow controls from DOM measurements and scrolls without changing the active sheet", async () => {
  let resize = () => {};
  vi.stubGlobal("ResizeObserver", class {constructor(callback: () => void) {resize = callback;} observe() {} disconnect() {}});
  const session = createWorkbookSession({}, () => {});
  const view = render(<WorkbookSheetTabs session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} />);
  const list = view.getByRole("tablist");
  Object.defineProperties(list, {clientWidth: {configurable: true, value: 100}, scrollWidth: {configurable: true, value: 600}});
  list.scrollBy = vi.fn(); act(resize);
  const left = view.getByRole("button", {name: "Scroll sheet tabs left"}), right = view.getByRole("button", {name: "Scroll sheet tabs right"});
  expect(left.hasAttribute("disabled")).toBe(true); expect(right.hasAttribute("disabled")).toBe(false);
  fireEvent.click(right); expect(list.scrollBy).toHaveBeenCalledWith({left: 220, behavior: "smooth"});
  list.scrollLeft = 500; fireEvent.scroll(list);
  expect(left.hasAttribute("disabled")).toBe(false); expect(right.hasAttribute("disabled")).toBe(true);
  fireEvent.click(left); expect(list.scrollBy).toHaveBeenLastCalledWith({left: -220, behavior: "smooth"});
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  view.unmount(); session.dispose();
});
