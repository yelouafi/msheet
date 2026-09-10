// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookFormattingToolbar} from "../WorkbookFormattingToolbar";
afterEach(cleanup);
it("selects a font family, steps size and restores formatting through undo", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("Text"); const before = session.snapshot().workbook.document();
  const view = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByTestId("workbook-font-color-controls").querySelector("summary")!);
  fireEvent.change(view.getByRole("combobox", {name: "Font family"}), {target: {value: "Georgia, serif"}});
  fireEvent.click(view.getByRole("button", {name: "Apply: Font family"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.fontFamily).toBe("Georgia, serif"));
  fireEvent.click(view.getByRole("button", {name: "Increase font size"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format).toMatchObject({fontFamily: "Georgia, serif", fontSize: 14}));
  fireEvent.change(view.getByRole("combobox", {name: "Font family"}), {target: {value: ""}});
  fireEvent.click(view.getByRole("button", {name: "Apply: Font family"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.fontFamily).toBeUndefined());
  await act(async () => {await session.undo(); await session.undo(); await session.undo();});
  expect(session.snapshot().workbook.document()).toEqual(before); view.unmount(); session.dispose();
});
it("formats the selected range and updates pressed state across undo", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("1\t2"); session.goTo("A1:B1");
  const focus = vi.fn(), onOutcome = vi.fn();
  const view = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={onOutcome} onError={() => {}} returnFocusToGrid={focus} />);
  fireEvent.click(view.getByRole("button", {name: "Bold (Ctrl+B)"}));
  await waitFor(() => expect(view.getByRole("button", {name: "Bold (Ctrl+B)"}).getAttribute("aria-pressed")).toBe("true"));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.bold).toBe(true);
  fireEvent.click(view.getByRole("button", {name: "Align Center"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.align).toBe("center"));
  fireEvent.change(view.getByRole("combobox", {name: "Text wrapping"}), {target: {value: "wrap"}});
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.wrapStyle).toBe("wrap"));
  await act(async () => {await session.undo(); await session.undo(); await session.undo();});
  expect(view.getByRole("button", {name: "Bold (Ctrl+B)"}).getAttribute("aria-pressed")).toBe("false");
  expect(focus).toHaveBeenCalledTimes(3); expect(onOutcome).toHaveBeenCalledTimes(3);
  view.unmount(); session.dispose();
});
it("disables formatting during editing and applies numeric shortcuts without changing values", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("0.25");
  const view = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Percent format"}));
  await waitFor(() => expect(view.getByRole("button", {name: "Percent format"}).getAttribute("aria-pressed")).toBe("true"));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 0.25});
  act(() => session.beginEdit());
  expect(view.getAllByRole("button").every(button => button.matches(":disabled"))).toBe(true);
  expect(view.getAllByRole("combobox").every(select => select.matches(":disabled"))).toBe(true);
  view.unmount(); session.dispose();
});

it("applies and clears borders on the selected range with undo", async () => {
  const session = createWorkbookSession({}, () => {}); session.goTo("A1:B2");
  const view = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  const borders = view.getByRole("combobox", {name: "Borders"});
  fireEvent.change(borders, {target: {value: "outer"}});
  await waitFor(() => expect(Object.keys(session.snapshot().workbook.sheet("sheet-1").borderEdges ?? {}).length).toBeGreaterThan(0));
  const edges = session.snapshot().workbook.sheet("sheet-1").borderEdges;
  fireEvent.change(borders, {target: {value: "none"}});
  await waitFor(() => expect(Object.keys(session.snapshot().workbook.sheet("sheet-1").borderEdges ?? {})).toHaveLength(0));
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.sheet("sheet-1").borderEdges).toEqual(edges);
  expect((borders as HTMLSelectElement).value).toBe(""); view.unmount(); session.dispose();
});
it("clears content and formatting independently and restores both through undo", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("1\t2");
  await session.formatSelection({bold: true, bgColor: "#ffff00"});
  const view = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  const clear = view.getByRole("combobox", {name: "Clear options"});
  fireEvent.change(clear, {target: {value: "content"}});
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe(""));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.bold).toBe(true);
  await act(async () => {await session.undo();});
  fireEvent.change(clear, {target: {value: "formatting"}});
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format).toBeUndefined());
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("2");
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.format?.bgColor).toBe("#ffff00");
  view.unmount(); session.dispose();
});
it("starts a menu-selected formula preview without publishing workbook changes", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("10\n20"); session.goTo("A3");
  const before = session.snapshot().workbook.document();
  const view = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "AutoSum options"}));
  fireEvent.click(view.getByRole("menuitem", {name: "Average"}));
  expect(session.snapshot().editing?.input).toBe("=AVERAGE(A1:A2)");
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(view.getByRole("button", {name: "AutoSum options"}).matches(":disabled")).toBe(true);
  expect(view.queryByRole("menu")).toBeNull();
  view.unmount(); session.dispose();
});
