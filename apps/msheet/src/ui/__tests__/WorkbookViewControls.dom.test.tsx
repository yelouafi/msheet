// @vitest-environment jsdom
import {toolbarTools} from "./workbook-toolbar-test-helpers";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";

afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.removeItem("msheet-ui-settings"); localStorage.removeItem("msheet-split-pane-preferences");});
async function mount(wrap?: (session: Parameters<typeof WorkbookWorkspace>[0]["session"]) => Parameters<typeof WorkbookWorkspace>[0]["session"]) {
  vi.stubGlobal("PointerEvent", class extends MouseEvent {readonly pointerId: number; constructor(type: string, init: PointerEventInit = {}) {super(type, init); this.pointerId = init.pointerId ?? 1;}});
  const fillText = vi.fn();
  const context = new Proxy({fillText, measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]});
  const view = render(<WorkbookWorkspace session={wrap ? wrap(session) : session} controller={controller} displayLanguage="en" onError={() => {}}
    viewport={{width: 700, height: 300, scrollLeft: 0, scrollTop: 0}} />);
  return {view, session, fillText, dispose() {view.unmount(); controller.dispose(); session.dispose();}};
}
/** The open view popover, reopened when an applied option closed it. */
function viewOptions(host: Awaited<ReturnType<typeof mount>>) {
  const trigger = toolbarTools(host.view.container).getByTestId("workbook-view-controls-trigger");
  if (trigger.getAttribute("aria-expanded") !== "true") fireEvent.click(trigger);
  return within(host.view.getByRole("dialog", {name: "View"}));
}
it("toggles formula bar and formula display without changing workbook or history", async () => {
  const host = await mount();
  try {
    const before = host.session.snapshot();
    fireEvent.click(host.view.getByTestId("workbook-view-controls-trigger"));
    expect(host.view.getByRole("textbox", {name: "Formula bar"})).toBeTruthy();
    fireEvent.click(viewOptions(host).getByRole("checkbox", {name: "Formula bar"}));
    expect(host.view.queryByRole("textbox", {name: "Formula bar"})).toBeNull();
    fireEvent.click(viewOptions(host).getByRole("checkbox", {name: "Show formulas"}));
    await waitFor(() => expect(host.fillText.mock.calls.some(args => args[0] === "=1+2")).toBe(true));
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    expect(host.session.snapshot().history).toEqual(before.history);
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings")!)).toMatchObject({showFormulaBar: false, showFormulas: true});
  } finally {host.dispose();}
});
it("loads persisted visibility, bounds zoom, and disables visibility changes during editing", async () => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: "fr", showHeadings: false, showFormulaBar: false, showFormulas: true}));
  const host = await mount();
  try {
    fireEvent.click(host.view.getByTestId("workbook-view-controls-trigger"));
    expect((toolbarTools(host.view.container).getByRole("checkbox", {name: "Headings"}) as HTMLInputElement).checked).toBe(false);
    expect(host.view.queryByRole("textbox", {name: "Formula bar"})).toBeNull();
    fireEvent.change(within(host.view.getByTestId("workbook-view-controls")).getByRole("slider", {name: "Sheet zoom"}), {target: {value: "200"}});
    expect((within(host.view.getByTestId("workbook-view-controls")).getByRole("button", {name: "Zoom in"}) as HTMLButtonElement).disabled).toBe(true);
    expect(within(host.view.getByTestId("workbook-view-controls")).getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("200%");
    fireEvent.click(within(host.view.getByTestId("workbook-view-controls")).getByRole("button", {name: "Reset zoom to 100%"}));
    expect((within(host.view.getByTestId("workbook-view-controls")).getByRole("slider", {name: "Sheet zoom"}) as HTMLInputElement).value).toBe("100");
    await act(async () => {host.session.beginEdit("draft");});
    for (const name of ["Formula bar", "Show formulas", "Headings"]) expect((toolbarTools(host.view.container).getByRole("checkbox", {name}) as HTMLInputElement).disabled).toBe(true);
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings")!)).toMatchObject({displayLanguage: "fr", showHeadings: false});
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings")!)).not.toHaveProperty("zoom");
  } finally {host.dispose();}
});

it("unfreezes before splitting, drags a divider, persists it and removes it on freeze", async () => {
  const host = await mount();
  try {
    await act(async () => {await host.session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 0});});
    fireEvent.click(host.view.getByTestId("workbook-view-controls-trigger"));
    fireEvent.click(toolbarTools(host.view.container).getByRole("checkbox", {name: "Split vertically"}));
    const bar = await host.view.findByTestId("grid-vertical-split-bar");
    expect(host.session.snapshot().workbook.sheet("sheet-1").frozenRows).toBe(0);
    const selection = host.session.snapshot().selection, start = parseFloat(bar.style.left);
    const root = host.view.getByTestId("workbook-grid");
    fireEvent.pointerDown(bar, {button: 0, clientX: start + 3, clientY: 150});
    fireEvent.pointerMove(root, {clientX: start + 60, clientY: 150});
    fireEvent.pointerUp(root, {clientX: start + 60, clientY: 150});
    await waitFor(() => expect(parseFloat(host.view.getByTestId("grid-vertical-split-bar").style.left)).toBeGreaterThan(start));
    expect(host.session.snapshot().selection).toBe(selection);
    const saved = JSON.parse(localStorage.getItem("msheet-split-pane-preferences")!);
    expect(saved["sheet-1"].verticalRatio).toBeGreaterThan(0.5);
    fireEvent.keyDown(bar, {key: "ArrowLeft"});
    expect(parseFloat(bar.style.left)).toBeLessThan(start + 60);
    await act(async () => {await host.session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 0, cols: 1});});
    await waitFor(() => expect(host.view.queryByTestId("grid-vertical-split-bar")).toBeNull());
    // Pressing the split bar closed the view popover; reopen it to read the checkbox.
    fireEvent.click(host.view.getByTestId("workbook-view-controls-trigger"));
    expect((toolbarTools(host.view.container).getByRole("checkbox", {name: "Split vertically"}) as HTMLInputElement).checked).toBe(false);
  } finally {host.dispose();}
});

it("does not apply a delayed split after the user switches sheets", async () => {
  let finish: (() => void) | undefined;
  const host = await mount(session => ({...session, execute: async command => {
    const result = await session.execute(command);
    if (command.kind === "sheet.setFreeze" && command.rows === 0 && command.cols === 0) await new Promise<void>(resolve => {finish = resolve;});
    return result;
  }}));
  try {
    await act(async () => {await host.session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 0});});
    fireEvent.click(host.view.getByTestId("workbook-view-controls-trigger"));
    fireEvent.click(toolbarTools(host.view.container).getByRole("checkbox", {name: "Split vertically"}));
    await waitFor(() => expect(finish).toBeDefined());
    await act(async () => {await host.session.createSheet("Other");});
    await act(async () => {finish!();});
    expect(host.view.queryByTestId("grid-vertical-split-bar")).toBeNull();
    await act(async () => {host.session.activateSheet("sheet-1");});
    expect(host.view.queryByTestId("grid-vertical-split-bar")).toBeNull();
  } finally {host.dispose();}
});

it("paints page numbers in break preview and persists page modes without changing workbook history", async () => {
  const host = await mount();
  try {
    await act(async () => {await host.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 9, col: 3, input: "End"}]});});
    const before = host.session.snapshot();
    fireEvent.click(host.view.getByTestId("workbook-view-controls-trigger"));
    fireEvent.click(toolbarTools(host.view.container).getByRole("radio", {name: "Page Break Preview"}));
    await waitFor(() => expect(host.fillText.mock.calls.some(args => args[0] === "Page 1")).toBe(true));
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    expect(host.session.snapshot().history).toEqual(before.history);
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings")!).worksheetViewMode).toBe("page-break-preview");
    host.fillText.mockClear();
    fireEvent.click(viewOptions(host).getByRole("radio", {name: "Page Layout"}));
    expect(host.fillText.mock.calls.some(args => args[0] === "Page 1")).toBe(false);
    fireEvent.click(viewOptions(host).getByRole("radio", {name: "Normal"}));
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings")!).worksheetViewMode).toBe("normal");
    await act(async () => {host.session.beginEdit("draft");});
    const radio = viewOptions(host).getByRole("radio", {name: "Page Layout"}); radio.focus(); fireEvent.click(radio);
    expect(document.activeElement).toBe(host.view.getByRole("textbox", {name: "Cell editor"}));
    expect(host.session.snapshot().editing?.input).toBe("draft");
  } finally {host.dispose();}
});

it("keeps workbook shortcuts available from the grid while the view popover is open", async () => {
  const host = await mount();
  try {
    fireEvent.click(toolbarTools(host.view.container).getByTestId("workbook-view-controls-trigger"));
    expect(host.view.getByRole("dialog", {name: "View"})).toBeTruthy();
    const grid = host.view.getByTestId("workbook-grid");
    act(() => grid.focus()); fireEvent.keyDown(grid, {key: "/", altKey: true});
    expect(host.view.getByRole("dialog", {name: "Command finder"})).toBeTruthy();
  } finally {host.dispose();}
});
it("closes on Escape and returns focus to the sheet, not to its trigger", async () => {
  const host = await mount();
  try {
    const trigger = toolbarTools(host.view.container).getByTestId("workbook-view-controls-trigger");
    act(() => trigger.focus()); fireEvent.click(trigger);
    const headings = within(host.view.getByRole("dialog", {name: "View"})).getByRole("checkbox", {name: "Headings"});
    act(() => headings.focus());
    fireEvent.keyDown(headings, {key: "Escape"});
    expect(trigger.getAttribute("aria-expanded")).toBe("false");
    await waitFor(() => expect(document.activeElement).toBe(host.view.getByTestId("workbook-grid")));
  } finally {host.dispose();}
});

it("closes after applying a page mode while editing, so Escape then cancels the edit", async () => {
  const host = await mount();
  try {
    await act(async () => {host.session.beginEdit("draft");});
    const editor = host.view.getByRole("textbox", {name: "Cell editor"});
    viewOptions(host).getByRole("radio", {name: "Page Layout"}).click();
    expect(host.view.queryByRole("dialog", {name: "View"})).toBeNull();
    expect(document.activeElement).toBe(editor);
    fireEvent.keyDown(editor, {key: "Escape"});
    await waitFor(() => expect(host.session.snapshot().editing).toBeNull());
  } finally {host.dispose();}
});
