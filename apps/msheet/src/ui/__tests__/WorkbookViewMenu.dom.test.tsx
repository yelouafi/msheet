// @vitest-environment jsdom
import {appMenuItem, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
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
// View options are View menu commands (the toolbar has no view popover): View > Show, Split, View mode and Zoom.
/** Closes the open menu bar menu from its trigger, which leaves focus where it was. */
const closeMenu = (host: Awaited<ReturnType<typeof mount>>) =>
  fireEvent.click(host.view.container.querySelector<HTMLElement>('[aria-controls^="app-menu-"][aria-expanded="true"]')!);
const checked = (host: Awaited<ReturnType<typeof mount>>, id: string) => {
  const value = appMenuItem(host.view.container, id).getAttribute("aria-checked");
  closeMenu(host);
  return value;
};
const disabled = (host: Awaited<ReturnType<typeof mount>>, id: string) => {
  const value = (appMenuItem(host.view.container, id) as HTMLButtonElement).disabled;
  closeMenu(host);
  return value;
};
/** Runs a View menu command and lets it settle (the menu runs one command at a time). */
const run = async (host: Awaited<ReturnType<typeof mount>>, id: string) => {runAppMenuCommand(host.view.container, id); await act(async () => {});};
const zoomLabel = (host: Awaited<ReturnType<typeof mount>>) => within(host.view.getByTestId("status-bar")).getByRole("button", {name: "Reset zoom to 100%"}).textContent;
it("toggles formula bar and formula display without changing workbook or history", async () => {
  const host = await mount();
  try {
    const before = host.session.snapshot();
    expect(host.view.getByRole("textbox", {name: "Formula bar"})).toBeTruthy();
    await run(host, "view-formula-bar");
    expect(host.view.queryByRole("textbox", {name: "Formula bar"})).toBeNull();
    expect(checked(host, "view-formula-bar")).toBe("false");
    await run(host, "view-formulas");
    await waitFor(() => expect(host.fillText.mock.calls.some(args => args[0] === "=1+2")).toBe(true));
    expect(checked(host, "view-formulas")).toBe("true");
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    expect(host.session.snapshot().history).toEqual(before.history);
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings")!)).toMatchObject({showFormulaBar: false, showFormulas: true});
  } finally {host.dispose();}
});
it("loads persisted visibility, bounds zoom, and disables visibility changes during editing", async () => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: "fr", showHeadings: false, showFormulaBar: false, showFormulas: true}));
  const host = await mount();
  try {
    expect(checked(host, "view-headings")).toBe("false");
    expect(host.view.queryByRole("textbox", {name: "Formula bar"})).toBeNull();
    for (let step = 0; step < 40 && !disabled(host, "zoom-in"); step++) await run(host, "zoom-in");
    expect(disabled(host, "zoom-in")).toBe(true);
    expect(zoomLabel(host)).toBe("400%");
    await act(async () => {await host.session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 10});});
    expect(disabled(host, "zoom-out")).toBe(true); expect(disabled(host, "zoom-in")).toBe(false);
    expect(zoomLabel(host)).toBe("10%");
    await run(host, "zoom-reset");
    expect(disabled(host, "zoom-reset")).toBe(true);
    expect(zoomLabel(host)).toBe("100%");
    await act(async () => {host.session.beginEdit("draft");});
    for (const id of ["view-formula-bar", "view-formulas", "view-headings"]) expect(disabled(host, id)).toBe(true);
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings")!)).toMatchObject({displayLanguage: "fr", showHeadings: false});
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings")!)).not.toHaveProperty("zoom");
  } finally {host.dispose();}
});
it("unfreezes before splitting, drags a divider, persists it and removes it on freeze", async () => {
  const host = await mount();
  try {
    await act(async () => {await host.session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 0});});
    await run(host, "split-vertically");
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
    expect(checked(host, "split-vertically")).toBe("false");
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
    runAppMenuCommand(host.view.container, "split-vertically");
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
    await run(host, "view-page-break-preview");
    await waitFor(() => expect(host.fillText.mock.calls.some(args => args[0] === "Page 1")).toBe(true));
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    expect(host.session.snapshot().history).toEqual(before.history);
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings")!).worksheetViewMode).toBe("page-break-preview");
    host.fillText.mockClear();
    await run(host, "view-page-layout");
    expect(host.fillText.mock.calls.some(args => args[0] === "Page 1")).toBe(false);
    await run(host, "view-normal");
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings")!).worksheetViewMode).toBe("normal");
    await act(async () => {host.session.beginEdit("draft");});
    await run(host, "view-page-layout");
    expect(document.activeElement).toBe(host.view.getByRole("textbox", {name: "Cell editor"}));
    expect(host.session.snapshot().editing?.input).toBe("draft");
  } finally {host.dispose();}
});

it("returns focus to the sheet after a View command, and to the editor while editing so Escape then cancels the edit", async () => {
  const host = await mount();
  try {
    await run(host, "view-headings");
    expect(checked(host, "view-headings")).toBe("false");
    await waitFor(() => expect(document.activeElement).toBe(host.view.getByTestId("workbook-grid")));
    await act(async () => {host.session.beginEdit("draft");});
    const editor = host.view.getByRole("textbox", {name: "Cell editor"});
    await run(host, "view-page-layout");
    expect(host.view.queryByRole("menu", {name: "View"})).toBeNull();
    expect(document.activeElement).toBe(editor);
    fireEvent.keyDown(editor, {key: "Escape"});
    await waitFor(() => expect(host.session.snapshot().editing).toBeNull());
  } finally {host.dispose();}
});
