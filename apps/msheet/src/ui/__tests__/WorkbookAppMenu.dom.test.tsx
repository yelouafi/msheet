// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {SUBMENU_HOVER_DELAY_MS} from "../kit/Menu";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Application menus must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks(); localStorage.clear();});
async function mount(displayLanguage: "en" | "fr" = "en") {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("10\n20");
  const onError = vi.fn(), onNewWorkbook = vi.fn();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={onError} onNewWorkbook={onNewWorkbook}
    viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  return {session, view, onError, onNewWorkbook, dispose() {view.unmount(); controller.dispose(); session.dispose();}};
}
it("navigates the six application menus and dispatches nested row insertion with exact undo", async () => {
  const host = await mount();
  try {
    const bar = within(host.view.getByRole("menubar", {name: "Application menus"}));
    const triggers = ["File", "Edit", "View", "Insert", "Format", "Data"].map(name => bar.getByRole("menuitem", {name}));
    triggers[0].focus(); fireEvent.keyDown(triggers[0], {key: "ArrowRight"}); expect(document.activeElement).toBe(triggers[1]);
    fireEvent.keyDown(triggers[1], {key: "ArrowDown"});
    await waitFor(() => expect(document.activeElement).toBe(within(bar.getByRole("menu", {name: "Edit"})).getByRole("menuitem", {name: /Undo/})));
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    await waitFor(() => {expect(bar.queryByRole("menu")).toBeNull(); expect(document.activeElement).toBe(triggers[1]);});
    const before = host.session.snapshot().workbook.document();
    fireEvent.click(triggers[3]); fireEvent.click(within(bar.getByRole("menu", {name: "Insert"})).getByRole("menuitem", {name: "Rows"}), {detail: 1});
    const rows = within(await host.view.findByRole("menu", {name: "Rows"}));
    fireEvent.click(rows.getByRole("menuitem", {name: "Insert rows above"}));
    await waitFor(() => expect(host.session.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})?.input).toBe("10"));
    expect(host.view.queryByRole("menu")).toBeNull(); expect(document.activeElement).toBe(host.view.getByTestId("workbook-grid"));
    fireEvent.click(triggers[1]); fireEvent.click(within(bar.getByRole("menu", {name: "Edit"})).getByRole("menuitem", {name: /Undo/}));
    await waitFor(() => expect(host.session.snapshot().workbook.document()).toEqual(before));
    expect(host.onError).not.toHaveBeenCalled();
  } finally {host.dispose();}
});
it("uses current command availability, view checkmarks and host dialogs", async () => {
  const host = await mount();
  try {
    const bar = within(host.view.getByRole("menubar"));
    fireEvent.click(bar.getByRole("menuitem", {name: "File"}));
    fireEvent.click(within(bar.getByRole("menu", {name: "File"})).getByRole("menuitem", {name: /New workbook/}));
    expect(host.onNewWorkbook).toHaveBeenCalledOnce();
    fireEvent.click(bar.getByRole("menuitem", {name: "View"}));
    fireEvent.click(within(bar.getByRole("menu", {name: "View"})).getByRole("menuitem", {name: "Show"}), {detail: 1});
    const formulas = within(await host.view.findByRole("menu", {name: "Show"})).getByRole("menuitemcheckbox", {name: "Formula bar"});
    expect(formulas.getAttribute("aria-checked")).toBe("true"); fireEvent.click(formulas);
    expect(host.view.queryByRole("textbox", {name: "Formula bar"})).toBeNull();
    fireEvent.click(bar.getByRole("menuitem", {name: "View"}));
    fireEvent.click(within(bar.getByRole("menu", {name: "View"})).getByRole("menuitem", {name: "Show"}), {detail: 1});
    expect(within(await host.view.findByRole("menu", {name: "Show"})).getByRole("menuitemcheckbox", {name: "Formula bar"}).getAttribute("aria-checked")).toBe("false");
    fireEvent.click(bar.getByRole("menuitem", {name: "Edit"}));
    fireEvent.click(within(bar.getByRole("menu", {name: "Edit"})).getByRole("menuitem", {name: "Find and select"}), {detail: 1});
    fireEvent.click(within(await host.view.findByRole("menu", {name: "Find and select"})).getByRole("menuitem", {name: /^Find/}));
    expect(host.view.getByRole("dialog")).toBeTruthy();
    fireEvent.keyDown(host.view.getByRole("dialog"), {key: "Escape"});
    await act(async () => {host.session.beginEdit("draft");});
    fireEvent.click(bar.getByRole("menuitem", {name: "Insert"}));
    expect(within(bar.getByRole("menu", {name: "Insert"})).getByRole("menuitem", {name: /^Table…/}).matches(":disabled")).toBe(true);
    expect(host.onError).not.toHaveBeenCalled();
  } finally {host.dispose();}
});
it("traverses replacement toolbar buttons while leaving formatting inputs in control of their keys", async () => {
  const host = await mount();
  try {
    const toolbar = within(host.view.getByRole("toolbar", {name: "Spreadsheet toolbar"}));
    const undo = toolbar.getByRole("button", {name: "Undo"});
    undo.focus(); fireEvent.keyDown(undo, {key: "ArrowRight"});
    expect(document.activeElement).toBe(toolbar.getByRole("button", {name: "Copy"}));
    fireEvent.keyDown(document.activeElement!, {key: "Home"});
    expect(document.activeElement).toBe(undo);
    const formatting = toolbar;
    const bold = formatting.getByRole("button", {name: "Bold (Ctrl+B)"}); bold.focus();
    fireEvent.keyDown(bold, {key: "ArrowRight"}); expect(document.activeElement).toBe(formatting.getByRole("button", {name: "Italic (Ctrl+I)"}));
    const wrapping = formatting.getByRole("combobox", {name: "Font family"}); wrapping.focus();
    fireEvent.keyDown(wrapping, {key: "Home"}); expect(document.activeElement).toBe(wrapping);
    expect(host.onError).not.toHaveBeenCalled();
  } finally {host.dispose();}
});
it("waits for lazy commands and focuses keyboard-opened and already-open menus without an animation frame", async () => {
  const host = await mount();
  try {
    vi.spyOn(window, "requestAnimationFrame").mockReturnValue(1);
    const bar = within(host.view.getByRole("menubar", {name: "Application menus"}));
    const edit = bar.getByRole("menuitem", {name: "Edit"});
    act(() => edit.focus()); fireEvent.keyDown(edit, {key: "ArrowDown"});
    const undo = within(bar.getByRole("menu", {name: "Edit"})).getByRole("menuitem", {name: /Undo/});
    expect(document.activeElement).toBe(undo);
    act(() => edit.focus()); fireEvent.keyDown(edit, {key: "ArrowDown"});
    expect(document.activeElement).toBe(undo);
    expect(host.onError).not.toHaveBeenCalled();
  } finally {host.dispose();}
});
it("opens the same session-owned color-theme editor from Format and command finder, retaining one localized availability reason", async () => {
  const host = await mount();
  try {
    const before = host.session.snapshot();
    fireEvent.click(host.view.getByRole("menuitem", {name: "Format"}));
    fireEvent.click(host.view.getByRole("menuitem", {name: "Workbook color themes…"}));
    const dialog = await host.view.findByRole("dialog", {name: "Workbook color themes"});
    expect(within(dialog).getAllByRole("textbox")).toHaveLength(12);
    fireEvent.change(within(dialog).getByLabelText("Accent 1"), {target: {value: "#123456"}});
    fireEvent.keyDown(dialog, {key: "Escape"});
    await waitFor(() => expect(host.view.queryByRole("dialog", {name: "Workbook color themes"})).toBeNull());
    expect(host.session.snapshot().workbook).toBe(before.workbook); expect(host.session.snapshot().history).toEqual(before.history);
    const grid = host.view.getByTestId("workbook-grid"); grid.focus(); fireEvent.keyDown(grid, {key: "/", altKey: true});
    const input = await host.view.findByTestId("command-finder-input"); fireEvent.change(input, {target: {value: "Workbook color themes"}});
    const options = within(host.view.getByRole("listbox")).getAllByRole("option"); expect(options).toHaveLength(1);
    fireEvent.click(options[0]);
    await host.view.findByRole("dialog", {name: "Workbook color themes"});
    fireEvent.click(host.view.getByRole("button", {name: "Cancel"}));
    await act(async () => {await host.session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {
      formatCells: false, formatRows: false, formatColumns: false, insertRows: false, insertColumns: false, deleteRows: false, deleteColumns: false,
      insertHyperlinks: false, sort: false, autoFilter: false, pivotTables: false, editObjects: false,
      selectLockedCells: true, selectUnlockedCells: true, editScenarios: false,
    }}});});
    fireEvent.click(host.view.getByRole("menuitem", {name: "Format"}));
    const entry = host.view.getByRole("menuitem", {name: "Workbook color themes…"}) as HTMLButtonElement;
    expect(entry.disabled).toBe(true); expect(entry.title).toBe("Unprotect sheets that disallow cell formatting to change workbook colors.");
  } finally {host.dispose();}
});
it("opens a submenu with a real mouse click and closes it when focus moves to the next submenu trigger", async () => {
  const host = await mount(), user = userEvent.setup();
  try {
    const bar = within(host.view.getByRole("menubar", {name: "Application menus"}));
    await user.click(bar.getByRole("menuitem", {name: "Format"}));
    await user.click(within(bar.getByRole("menu", {name: "Format"})).getByRole("menuitem", {name: "Alignment"}));
    expect(bar.getByRole("menu", {name: "Alignment"})).toBeTruthy();
    fireEvent.pointerDown(document.body);
    await user.click(bar.getByRole("menuitem", {name: "View"}));
    const viewMenu = within(bar.getByRole("menu", {name: "View"}));
    const show = viewMenu.getByRole("menuitem", {name: "Show"}), freeze = viewMenu.getByRole("menuitem", {name: "Freeze"});
    fireEvent.mouseEnter(show); act(() => show.focus());
    expect(bar.getByRole("menu", {name: "Show"})).toBeTruthy();
    fireEvent.keyDown(show, {key: "ArrowDown"});
    expect(document.activeElement).toBe(freeze);
    expect(bar.queryByRole("menu", {name: "Show"})).toBeNull();
    expect(freeze.getAttribute("aria-expanded")).toBe("false");
  } finally {host.dispose();}
});
it("shows why Edit > Fill items are unavailable on a single cell", async () => {
  const host = await mount();
  try {
    act(() => {host.session.goTo("A1");});
    const bar = within(host.view.getByRole("menubar", {name: "Application menus"}));
    fireEvent.click(bar.getByRole("menuitem", {name: "Edit"}));
    fireEvent.click(within(bar.getByRole("menu", {name: "Edit"})).getByRole("menuitem", {name: "Fill"}), {detail: 1});
    const fill = within(bar.getByRole("menu", {name: "Fill"}));
    const down = fill.getByRole("menuitem", {name: /^Fill down/}) as HTMLButtonElement;
    expect([down.disabled, down.title]).toEqual([true, "Select the cells to fill, including the source cell."]);
  } finally {host.dispose();}
});
it("keeps an open submenu whose trigger receives focus while the pointer has queued a switch", async () => {
  const host = await mount();
  try {
    vi.useFakeTimers();
    const bar = within(host.view.getByRole("menubar", {name: "Application menus"}));
    fireEvent.click(bar.getByRole("menuitem", {name: "View"}));
    const viewMenu = within(bar.getByRole("menu", {name: "View"}));
    const mode = viewMenu.getByRole("menuitem", {name: "View mode"}), show = viewMenu.getByRole("menuitem", {name: "Show"});
    fireEvent.mouseEnter(mode);
    expect(mode.getAttribute("aria-expanded")).toBe("true");
    fireEvent.mouseEnter(show);
    act(() => mode.focus());
    act(() => {vi.advanceTimersByTime(SUBMENU_HOVER_DELAY_MS * 2);});
    expect([mode.getAttribute("aria-expanded"), show.getAttribute("aria-expanded")]).toEqual(["true", "false"]);
    expect(bar.queryByRole("menu", {name: "Show"})).toBeNull();
  } finally {vi.useRealTimers(); host.dispose();}
});
it.each([
  ["en", "Application menus", "Edit", "Fill", "Select the cells to fill, including the source cell."],
  ["fr", "Menus de l’application", "Édition", "Recopier", "Sélectionnez les cellules à recopier, y compris la cellule source."],
] as const)("shows why Edit > Fill > Series is unavailable on a single cell (%s)", async (language, menubar, edit, fill, singleCell) => {
  const host = await mount(language);
  try {
    act(() => {host.session.goTo("A1");});
    const bar = within(host.view.getByRole("menubar", {name: menubar}));
    fireEvent.click(bar.getByRole("menuitem", {name: edit}));
    fireEvent.click(within(bar.getByRole("menu", {name: edit})).getByRole("menuitem", {name: fill}), {detail: 1});
    const series = within(bar.getByRole("menu", {name: fill})).getAllByRole("menuitem").filter(item => item.getAttribute("data-command-id") === "fill-series");
    expect(series).toHaveLength(1);
    expect([(series[0] as HTMLButtonElement).disabled, series[0].title]).toEqual([true, singleCell]);
  } finally {host.dispose();}
});
