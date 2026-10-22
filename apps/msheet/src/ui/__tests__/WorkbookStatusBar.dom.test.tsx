// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Status summaries must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks(); localStorage.clear();});

async function mount(locale = "en-US") {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10, settings: {locale}}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("10\n20\nNorth");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}]});
  const props = {session, controller, displayLanguage: "en" as const, onError: vi.fn(), viewport: {width: 800, height: 400, scrollLeft: 0, scrollTop: 0}};
  const view = render(<WorkbookWorkspace {...props} />);
  return {session, controller, props, view, dispose() {view.unmount(); controller.dispose(); session.dispose();}};
}
it("mounts live summaries, saves picker preferences, restores focus and updates editing state", async () => {
  const host = await mount();
  try {
    const bar = within(host.view.getByTestId("status-bar"));
    expect(bar.getByText("Count Nonblank: 3")).toBeTruthy();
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
it("uses workbook locale and shared display formats while zoom stays a view preference", async () => {
  const host = await mount("fr-FR");
  try {
    await act(async () => {await host.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "0,125"}, {row: 1, col: 0, input: "0,375"}]});});
    const bar = within(host.view.getByTestId("status-bar"));
    expect(bar.getByTestId("status-primary-summary").textContent).toBe("Sum: 0,5");
    await act(async () => {await host.session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [0, 1].map(row => ({row, col: 0, format: {displayFormat: "0.00%"}}))});});
    expect(bar.getByTestId("status-primary-summary").textContent).toBe("Sum: 50,00%");
    expect(bar.getByText("Average: 25,00%")).toBeTruthy();
    const before = host.session.snapshot();
    fireEvent.click(bar.getByRole("button", {name: "Zoom in"}));
    expect(bar.getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("110%");
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    expect(host.session.snapshot().history).toEqual(before.history);
  } finally {host.dispose();}
});
