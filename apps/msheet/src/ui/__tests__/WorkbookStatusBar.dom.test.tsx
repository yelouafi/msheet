// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Status summaries must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks(); localStorage.clear();});

async function mount(locale = "en-US", wrap: (session: ReturnType<typeof createWorkbookSession>) => ReturnType<typeof createWorkbookSession> = session => session) {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10, settings: {locale}}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("10\n20\nNorth");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}]});
  const props = {session: wrap(session), controller, displayLanguage: "en" as const, onError: vi.fn(), viewport: {width: 800, height: 400, scrollLeft: 0, scrollTop: 0}};
  const view = render(<WorkbookWorkspace {...props} />);
  return {session, controller, props, view, dispose() {view.unmount(); controller.dispose(); session.dispose();}};
}
it("mounts live summaries, saves picker preferences, restores focus and updates editing state", async () => {
  const host = await mount();
  try {
    const bar = within(host.view.getByTestId("status-bar"));
    expect(bar.getByText("Count nonblank: 3")).toBeTruthy();
    expect(bar.getByText("Average: 15")).toBeTruthy();
    const primary = bar.getByTestId("status-primary-summary");
    expect(primary.textContent).toBe("Sum: 30");
    fireEvent.click(primary);
    expect(bar.getAllByRole("menuitemradio")).toHaveLength(6);
    expect(bar.getAllByRole("menuitemcheckbox")).toHaveLength(6);
    fireEvent.keyDown(bar.getByRole("menu"), {key: "Escape"});
    // The kit popover menu returns focus to its trigger on the next frame.
    expect(bar.queryByRole("menu")).toBeNull(); await waitFor(() => expect(document.activeElement).toBe(primary));
    fireEvent.click(primary); fireEvent.click(bar.getByRole("menuitemradio", {name: "Maximum: 20"}));
    fireEvent.click(primary); fireEvent.click(bar.getByRole("menuitemcheckbox", {name: "Average"}));
    expect(bar.queryByText("Average: 15")).toBeNull();
    // Toggling a shown summary keeps the picker open; choosing the primary one closed it.
    expect(bar.getByRole("menuitemcheckbox", {name: "Average"}).getAttribute("aria-checked")).toBe("false");
    expect(JSON.parse(localStorage.getItem("msheet-status-bar-preferences")!)).toEqual({primarySummary: "maximum", visibleSummaries: ["countNonBlank", "sum", "maximum"]});
    host.view.unmount(); const remount = render(<WorkbookWorkspace {...host.props} />);
    expect(remount.getByTestId("status-primary-summary").textContent).toBe("Maximum: 20");
    await act(async () => {host.session.beginEdit("99");});
    expect(within(remount.getByTestId("status-bar")).getByRole("status").textContent).toBe("Edit");
    await act(async () => {await host.session.commitEdit();});
    expect(remount.getByTestId("status-primary-summary").textContent).toBe("Maximum: 99");
    remount.unmount(); expect(host.props.onError).not.toHaveBeenCalled();
  } finally {host.dispose();}
});
it("uses workbook locale and shared display formats while zoom commits without changing history", async () => {
  const host = await mount("fr-FR");
  try {
    await act(async () => {await host.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "0,125"}, {row: 1, col: 0, input: "0,375"}]});});
    const bar = within(host.view.getByTestId("status-bar"));
    expect(bar.getByTestId("status-primary-summary").textContent).toBe("Sum: 0,5");
    await act(async () => {await host.session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [0, 1].map(row => ({row, col: 0, format: {displayFormat: "0.00%"}}))});});
    expect(bar.getByTestId("status-primary-summary").textContent).toBe("Sum: 50,00%");
    expect(bar.getByText("Average: 25,00%")).toBeTruthy();
    const before = host.session.snapshot();
    await act(async () => {fireEvent.click(bar.getByRole("button", {name: "Zoom in"}));});
    expect(bar.getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("110%");
    expect(document.activeElement).toBe(host.view.getByTestId("workbook-grid"));
    const beforeDocument = before.workbook.document();
    expect(host.session.snapshot().workbook.document()).toEqual({...beforeDocument, sheets: {...beforeDocument.sheets,
      "sheet-1": {...beforeDocument.sheets["sheet-1"], zoom: 110}}});
    expect(host.session.snapshot().workbook.revision).toBe(before.workbook.revision + 1);
    expect(host.session.snapshot().history).toEqual(before.history);
  } finally {host.dispose();}
});

it("shows each sheet zoom and descriptor availability at 10, 100 and 400", async () => {
  const host = await mount();
  try {
    let bar = within(host.view.getByTestId("status-bar"));
    const reset = () => bar.getByRole<HTMLButtonElement>("button", {name: "Reset zoom to 100%"});
    expect(reset().disabled).toBe(true);
    await act(async () => {await host.session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 400});});
    expect(reset().textContent).toBe("400%");
    expect(bar.getByRole<HTMLButtonElement>("button", {name: "Zoom in"}).disabled).toBe(true);
    expect(bar.getByRole<HTMLButtonElement>("button", {name: "Zoom out"}).disabled).toBe(false);
    await act(async () => {await host.session.createSheet("Other"); host.session.activateSheet("sheet-2");});
    bar = within(host.view.getByTestId("status-bar"));
    expect(host.view.getAllByRole("tab")).toHaveLength(2);
    expect(reset().textContent).toBe("100%");
    await act(async () => {await host.session.execute({kind: "sheet.setZoom", sheetId: host.session.snapshot().activeSheetId, zoom: 10});});
    expect(reset().textContent).toBe("10%");
    expect(bar.getByRole<HTMLButtonElement>("button", {name: "Zoom out"}).disabled).toBe(true);
    expect(bar.getByRole<HTMLButtonElement>("button", {name: "Zoom in"}).disabled).toBe(false);
    fireEvent.click(host.view.getByRole("tab", {name: /Sheet1/}));
    bar = within(host.view.getByTestId("status-bar"));
    expect(reset().textContent).toBe("400%");
    const saved = JSON.parse(localStorage.getItem("msheet-ui-settings")!);
    expect(saved.zoom).toBeUndefined(); expect(saved.zoomPercent).toBeUndefined();
  } finally {host.dispose();}
});
it("drafts slider drags, commits once on release, maps endpoints and midpoint, and steps keyboard by ten", async () => {
  vi.stubGlobal("PointerEvent", class extends MouseEvent {readonly pointerId: number; constructor(type: string, init: PointerEventInit = {}) {super(type, init); this.pointerId = init.pointerId ?? 1;}});
  const host = await mount();
  try {
    const bar = within(host.view.getByTestId("status-bar")), slider = bar.getByRole<HTMLInputElement>("slider", {name: "Sheet zoom"});
    const percent = () => bar.getByRole("button", {name: "Reset zoom to 100%"}).textContent;
    const before = host.session.snapshot();
    expect(slider.min).toBe("0"); expect(slider.max).toBe("600"); expect(slider.value).toBe("300");
    expect(slider.getAttribute("aria-valuemin")).toBe("10"); expect(slider.getAttribute("aria-valuemax")).toBe("400");
    fireEvent.pointerDown(slider, {button: 0, pointerId: 1});
    fireEvent.change(slider, {target: {value: "0"}}); expect(percent()).toBe("10%");
    expect(slider.getAttribute("aria-valuenow")).toBe("10"); expect(slider.getAttribute("aria-valuetext")).toBe("10%");
    fireEvent.change(slider, {target: {value: "300"}}); expect(percent()).toBe("100%");
    fireEvent.change(slider, {target: {value: "600"}}); expect(percent()).toBe("400%");
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    await act(async () => {fireEvent.pointerUp(slider, {pointerId: 1});});
    expect(host.session.snapshot().workbook.revision).toBe(before.workbook.revision + 1);
    expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(400);
    expect(host.session.snapshot().history).toEqual(before.history);
    await act(async () => {fireEvent.keyDown(slider, {key: "ArrowLeft"});});
    expect(percent()).toBe("390%"); expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(390);
    await act(async () => {fireEvent.keyDown(slider, {key: "ArrowRight"});}); expect(percent()).toBe("400%");
    await act(async () => {fireEvent.change(slider, {target: {value: "0"}});});
    expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(10);
    await act(async () => {fireEvent.change(slider, {target: {value: "300"}});});
    expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(100);
    await act(async () => {await host.session.undo();});
    expect(percent()).toBe("100%"); expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBeUndefined();
  } finally {host.dispose(); vi.unstubAllGlobals();}
});
it("waits for published sheet zoom without an optimistic app copy", async () => {
  let finish: (() => Promise<unknown>) | undefined;
  const host = await mount("en-US", session => ({...session, execute: command => command.kind === "session.stepZoom"
    ? new Promise(resolve => {finish = async () => {const result = await session.execute(command); resolve(result);};})
    : session.execute(command)}));
  try {
    const bar = within(host.view.getByTestId("status-bar")), before = host.session.snapshot();
    fireEvent.click(bar.getByRole("button", {name: "Zoom in"}));
    expect(finish).toBeDefined();
    expect(bar.getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("100%");
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    await act(async () => {await finish!();});
    expect(bar.getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("110%");
    expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(110);
  } finally {host.dispose();}
});
it("applies two zoom-in clicks before React renders both committed steps", async () => {
  const host = await mount();
  try {
    const button = host.view.getByRole("button", {name: "Zoom in"}), before = host.session.snapshot();
    await act(async () => {fireEvent.click(button); fireEvent.click(button);});
    expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(120);
    expect(host.view.getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("120%");
    expect(host.session.snapshot().workbook.revision).toBe(before.workbook.revision + 2);
    expect(host.session.snapshot().history).toEqual(before.history);
  } finally {host.dispose();}
});

it("keeps slider focus and selection through two normally routed keyboard steps", async () => {
  const host = await mount(), user = userEvent.setup();
  try {
    const slider = host.view.getByRole("slider", {name: "Sheet zoom"}), before = host.session.snapshot();
    slider.focus();
    await user.keyboard("{ArrowRight}{ArrowRight}");
    expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(120);
    expect(document.activeElement).toBe(slider);
    expect(host.session.snapshot().selection).toEqual(before.selection);
  } finally {host.dispose();}
});
it("keeps the summary picker open across sheet switches and discards only the slider drag draft", async () => {
  vi.stubGlobal("PointerEvent", class extends MouseEvent {readonly pointerId = 9;});
  const host = await mount();
  try {
    await act(async () => {
      await host.session.createSheet("Other");
      await host.session.pasteText("5\n6");
      host.session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}]});
      host.session.activateSheet("sheet-1");
    });
    const slider = host.view.getByRole("slider", {name: "Sheet zoom"});
    fireEvent.click(host.view.getByTestId("status-primary-summary"));
    expect(host.view.getAllByRole("menuitemradio")).toHaveLength(6);
    await act(async () => {host.session.activateSheet("sheet-2");});
    expect(host.view.getAllByRole("menuitemradio")).toHaveLength(6);
    expect(host.view.getByRole("slider", {name: "Sheet zoom"})).toBe(slider);
    await act(async () => {host.session.activateSheet("sheet-1");});
    fireEvent.keyDown(host.view.getByRole("menu"), {key: "Escape"});
    fireEvent.pointerDown(slider, {button: 0, pointerId: 9});
    fireEvent.change(slider, {target: {value: "500"}});
    expect(host.view.getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("300%");
    const before = host.session.snapshot();
    await act(async () => {host.session.activateSheet("sheet-2");});
    expect(host.view.getByRole("slider", {name: "Sheet zoom"})).toBe(slider);
    expect(slider.getAttribute("aria-valuenow")).toBe("100");
    await act(async () => {fireEvent.pointerUp(slider, {pointerId: 9});});
    expect(host.session.snapshot().workbook.revision).toBe(before.workbook.revision);
    expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(100);
    expect(host.session.snapshot().workbook.sheet("sheet-2").zoom).toBe(100);
    await act(async () => {host.session.activateSheet("sheet-1");});
    expect(host.view.getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("100%");
  } finally {host.dispose(); vi.unstubAllGlobals();}
});
it.each(["Escape", "lostpointercapture"])("discards a slider draft on %s", async interrupt => {
  vi.stubGlobal("PointerEvent", class extends MouseEvent {readonly pointerId = 7;});
  const host = await mount();
  try {
    const slider = host.view.getByRole("slider", {name: "Sheet zoom"}), before = host.session.snapshot();
    fireEvent.pointerDown(slider, {button: 0, pointerId: 7});
    fireEvent.change(slider, {target: {value: "500"}});
    expect(host.view.getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("300%");
    if (interrupt === "Escape") fireEvent.keyDown(slider, {key: "Escape"});
    fireEvent.lostPointerCapture(slider, {pointerId: 7});
    await act(async () => {fireEvent.pointerUp(slider, {pointerId: 7});});
    expect(host.view.getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("100%");
    expect(host.session.snapshot().workbook.revision).toBe(before.workbook.revision);
    expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(100);
  } finally {host.dispose(); vi.unstubAllGlobals();}
});
it.each([["250", 85], ["325", 125]])("preserves slider intermediate precision at raw %s", async (raw, percent) => {
  vi.stubGlobal("PointerEvent", class extends MouseEvent {readonly pointerId = 8;});
  const host = await mount();
  try {
    const slider = host.view.getByRole("slider", {name: "Sheet zoom"}), before = host.session.snapshot();
    fireEvent.pointerDown(slider, {button: 0, pointerId: 8});
    fireEvent.change(slider, {target: {value: raw}});
    expect(slider.getAttribute("aria-valuenow")).toBe(String(percent));
    expect(host.view.getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe(`${percent}%`);
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    await act(async () => {fireEvent.pointerUp(slider, {pointerId: 8});});
    expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(percent);
    expect(host.session.snapshot().workbook.revision).toBe(before.workbook.revision + 1);
  } finally {host.dispose(); vi.unstubAllGlobals();}
});
