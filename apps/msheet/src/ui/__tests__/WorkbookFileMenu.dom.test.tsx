// @vitest-environment jsdom
// File menu (New · Open… · Open recent ▸ · Workbooks… | Save · Save as… · Make a copy | Import CSV/TSV… | Page setup · Print… |
// Settings…), the Save as… dialog and Make a copy (Open recent: WorkbookFileMenu.open-recent.dom.test.tsx), with host callbacks standing in for the browser library (the mounted host:
// WorkbookWorkspace.files.dom.test.tsx).
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, beforeAll, expect, it, vi} from "vitest";
import type {ComponentProps} from "react";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {WorkbookLibraryConflict} from "../../browser-persistence/workbook-library";
import {WorkbookLibrarySaveError} from "../../browser-persistence/workbook-library-host";
import {appMenuItem, runAppMenuCommand, runFinderCommand} from "./workbook-toolbar-test-helpers";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("File menu tests must not load the legacy store.");});

// user-event and the kit radio group walk radios with CSS.escape, which jsdom does not provide.
beforeAll(() => {
  if (typeof window.CSS?.escape !== "function") Object.defineProperty(window, "CSS", {configurable: true, writable: true,
    value: {...window.CSS, escape: (value: string) => value.replace(/["\\]/g, match => `\\${match}`)}});
});
afterEach(() => {cleanup(); vi.restoreAllMocks(); localStorage.clear();});

const emptyLibrary = {activeId: "active", list: async () => [], open: async () => {}, rename: async () => {}, duplicate: async () => {},
  remove: async () => {}, download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}};
type Props = Partial<ComponentProps<typeof WorkbookWorkspace>>;

async function mount(props: Props = {}, setup?: (session: WorkbookSession) => unknown) {
  mockGridLayout();
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Name\tValue\nTea\t3");
  await setup?.(session);
  const host = {onNewWorkbook: vi.fn(), onSave: vi.fn(async () => true), onSaveCopy: vi.fn(async (_name?: string) => {}),
    onDownloadXlsx: vi.fn(async (_name?: string) => {}), onOpenFile: vi.fn(async () => {}), onMakeCopy: vi.fn(async () => {})};
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}} {...host}
    library={emptyLibrary} onDisplayLanguageChange={() => {}} workbookName="Budget" viewport={{width: 1200, height: 600, scrollLeft: 0, scrollTop: 0}} {...props} />);
  return {view, session, ...host, dispose: () => act(async () => {view.unmount(); controller.dispose(); session.dispose();})};
}

/** The File menu's rows in order: "—" for a separator, else the label, a submenu's "▸" and the shortcut. */
function fileMenuRows(container: HTMLElement) {
  fireEvent.click(container.querySelector<HTMLElement>('[aria-controls="app-menu-file"]')!);
  const menu = container.querySelector<HTMLElement>("#app-menu-file")!;
  const rows = Array.from(menu.querySelectorAll<HTMLElement>(":scope > [role=separator], :scope > [role^=menuitem], :scope > [role=group] > [role^=menuitem]"))
    .map(row => row.getAttribute("role") === "separator" ? "—" : [row.querySelector(":scope > span.flex-1")?.textContent ?? row.textContent,
      row.getAttribute("aria-haspopup") ? "▸" : null, row.querySelector("kbd")?.textContent ?? null].filter(Boolean).join(" "));
  fireEvent.click(container.querySelector<HTMLElement>('[aria-controls="app-menu-file"]')!);
  return rows;
}
const saveAsDialog = () => within(document.body).findByRole("dialog", {name: "Save a copy to your computer"});
const openSaveAs = async (container: HTMLElement) => {runAppMenuCommand(container, "file-save-as"); return within(await saveAsDialog());};
const dialogCount = () => within(document.body).queryAllByRole("dialog").length;

/** Whether the command finder offers each command enabled (it closes again afterwards). */
async function finderEnabled(container: HTMLElement, ids: readonly string[]) {
  const states: [string, boolean][] = [];
  for (const id of ids) {
    fireEvent.click(within(container).getByTestId("workbook-command-finder-open"));
    const finder = await waitFor(() => within(document.body).getByTestId("command-finder-layer"));
    const input = within(finder).getByTestId("command-finder-input");
    fireEvent.change(input, {target: {value: id.replaceAll("-", " ")}});
    states.push([id, !finder.querySelector<HTMLButtonElement>(`[role="option"][data-command-id="${id}"]`)!.disabled]);
    fireEvent.keyDown(input, {key: "Escape"});
    await waitFor(() => expect(within(document.body).queryByTestId("command-finder-layer")).toBeNull());
  }
  return states;
}

/** Records anchor downloads (name, blob type and text) instead of letting jsdom navigate. */
function recordDownloads() {
  const blobs = new Map<string, Blob>(), downloads: {name: string; type: string; blob: Blob}[] = [];
  vi.spyOn(URL, "createObjectURL").mockImplementation(blob => {const url = `blob:${blobs.size}`; blobs.set(url, blob as Blob); return url;});
  vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
  vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function(this: HTMLAnchorElement) {
    const blob = blobs.get(this.href)!; downloads.push({name: this.download, type: blob.type, blob});
  });
  return downloads;
}

it.each([
  ["en", ["New workbook Ctrl+N", "Open… Ctrl+O", "Open recent ▸", "Workbooks…", "—", "Save Ctrl+S", "Save as… Ctrl+Shift+S", "Make a copy", "—",
    "Import CSV/TSV…", "—", "Page setup ▸", "Print… Ctrl+P", "—", "Settings…"]],
  ["fr", ["Nouveau classeur Ctrl+N", "Ouvrir… Ctrl+O", "Classeurs récents ▸", "Classeurs…", "—", "Enregistrer Ctrl+S", "Enregistrer sous… Ctrl+Shift+S", "Créer une copie", "—",
    "Importer CSV/TSV…", "—", "Mise en page ▸", "Imprimer… Ctrl+P", "—", "Paramètres…"]],
] as const)("lists the %s File menu in order, without Save a copy or the Download submenu", async (language, expected) => {
  const host = await mount({displayLanguage: language});
  try {
    expect(fileMenuRows(host.view.container)).toEqual(expected);
    fireEvent.click(host.view.container.querySelector<HTMLElement>('[aria-controls="app-menu-file"]')!);
    for (const id of ["file-save-copy", "file-download-xlsx", "file-export-csv", "file-export-tsv"])
      expect([id, document.querySelector(`[data-command-id="${id}"]`)]).toEqual([id, null]);
    expect(host.view.queryByTestId("app-menu-submenu-file-download")).toBeNull();
  } finally {await host.dispose();}
});

it("keeps Save a copy, Download as XLSX and Export CSV/TSV runnable from the command finder", async () => {
  const host = await mount(), downloads = recordDownloads();
  try {
    expect(await runFinderCommand(host.view.container, "file-save-copy")).toMatch(/^Save a copy/);
    await waitFor(() => expect(host.onSaveCopy.mock.calls).toEqual([[]]));
    expect(await runFinderCommand(host.view.container, "file-download-xlsx")).toMatch(/^Download as XLSX/);
    await waitFor(() => expect(host.onDownloadXlsx.mock.calls).toEqual([[]]));
    await runFinderCommand(host.view.container, "file-export-csv");
    await runFinderCommand(host.view.container, "file-export-tsv");
    expect(downloads.map(({name, type}) => [name, type])).toEqual([["Sheet1.csv", "text/csv;charset=utf-8"], ["Sheet1.tsv", "text/tab-separated-values;charset=utf-8"]]);
  } finally {await host.dispose();}
});

it("opens Save as from Shift+mod+S and the menu, but neither while a cell is being edited", async () => {
  const host = await mount();
  try {
    const grid = host.view.getByTestId("workbook-grid");
    act(() => grid.focus());
    expect(fireEvent.keyDown(grid, {key: "S", metaKey: true, shiftKey: true})).toBe(false);
    const dialog = await saveAsDialog();
    expect(within(dialog).getByText("Downloads a file. The workbook saved in this browser is not changed.")).toBeTruthy();
    fireEvent.keyDown(dialog, {key: "Escape"});
    await waitFor(() => expect(dialogCount()).toBe(0));
    await waitFor(() => expect(document.activeElement).toBe(grid));
    act(() => {host.session.beginEdit("draft");});
    fireEvent.keyDown(document, {key: "S", ctrlKey: true, shiftKey: true});
    await act(async () => {});
    expect(dialogCount()).toBe(0);
    for (const id of ["file-save-as", "file-make-copy"]) {
      expect([id, (appMenuItem(host.view.container, id) as HTMLButtonElement).disabled]).toEqual([id, true]);
      fireEvent.click(host.view.container.querySelector<HTMLElement>('[aria-controls="app-menu-file"]')!);
    }
    expect(host.onSaveCopy).not.toHaveBeenCalled(); expect(host.onMakeCopy).not.toHaveBeenCalled();
  } finally {await host.dispose();}
});

it.each([
  ["an XLSX file", "Plan.xlsx", "Excel workbook (.xlsx)", ".xlsx"],
  ["an XLSX file in capitals", "PLAN.XLSX", "Excel workbook (.xlsx)", ".xlsx"],
  ["a native file", "Plan.msheet", "msheet workbook (.msheet)", ".msheet"],
  ["no file", null, "msheet workbook (.msheet)", ".msheet"],
] as const)("defaults Save as for a workbook opened from %s to its format, named after the workbook", async (_name, workbookFileName, checked, extension) => {
  const host = await mount({workbookFileName});
  try {
    const dialog = await openSaveAs(host.view.container);
    const radios = dialog.getAllByRole("radio") as HTMLInputElement[];
    expect(radios.map(radio => [radio.labels?.[0]?.textContent, radio.checked])).toEqual(["Excel workbook (.xlsx)", "msheet workbook (.msheet)",
      "CSV, current sheet (.csv)", "TSV, current sheet (.tsv)"].map(label => [label, label === checked]));
    expect(radios.map(radio => document.getElementById(radio.getAttribute("aria-describedby")!)!.textContent)).toEqual([
      "Opens in Excel. Unsupported features are listed after the download.", "Keeps everything. Reopen it here with File > Open.",
      "Values of the current sheet only.", "Values of the current sheet only, separated by tabs."]);
    expect((dialog.getByRole("textbox", {name: "File name"}) as HTMLInputElement).value).toBe("Budget");
    expect(dialog.getByTestId("workbook-save-as-extension").textContent).toBe(extension);
  } finally {await host.dispose();}
});

it.each([
  ["Excel workbook (.xlsx)", "xlsx"], ["msheet workbook (.msheet)", "msheet"],
] as const)("downloads %s through the host under the typed, sanitized name, then closes and returns focus to the grid", async (format, kind) => {
  const host = await mount();
  try {
    const dialog = await openSaveAs(host.view.container), before = host.session.snapshot();
    fireEvent.click(dialog.getByRole("radio", {name: format}));
    expect(dialog.getByTestId("workbook-save-as-extension").textContent).toBe(`.${kind}`);
    fireEvent.change(dialog.getByRole("textbox", {name: "File name"}), {target: {value: ` Q1/Q2: "draft" <v*2>? \\ | `}});
    fireEvent.click(dialog.getByRole("button", {name: "Download"}));
    await waitFor(() => expect(dialogCount()).toBe(0));
    expect((kind === "xlsx" ? host.onDownloadXlsx : host.onSaveCopy).mock.calls).toEqual([["Q1_Q2_ _draft_ _v_2__ _ _"]]);
    expect((kind === "xlsx" ? host.onSaveCopy : host.onDownloadXlsx)).not.toHaveBeenCalled();
    await waitFor(() => expect(document.activeElement).toBe(host.view.getByTestId("workbook-grid")));
    // A download changes neither the workbook nor its history.
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    expect(host.session.snapshot().history).toEqual(before.history);
  } finally {await host.dispose();}
});

it("does not repeat the chosen format's extension when the typed name already ends with it, in any case", async () => {
  const host = await mount(), downloads = recordDownloads();
  try {
    for (const [format, typed] of [["Excel workbook (.xlsx)", "Budget.XLSX"], ["msheet workbook (.msheet)", "Budget.msheet"], ["CSV, current sheet (.csv)", " Prices.Csv "]] as const) {
      const dialog = await openSaveAs(host.view.container);
      fireEvent.click(dialog.getByRole("radio", {name: format}));
      fireEvent.change(dialog.getByRole("textbox", {name: "File name"}), {target: {value: typed}});
      fireEvent.click(dialog.getByRole("button", {name: "Download"}));
      await waitFor(() => expect(dialogCount()).toBe(0));
    }
    expect(host.onDownloadXlsx.mock.calls).toEqual([["Budget"]]);
    expect(host.onSaveCopy.mock.calls).toEqual([["Budget"]]);
    expect(downloads.map(({name}) => name)).toEqual(["Prices.csv"]);
  } finally {await host.dispose();}
});

it.each([
  ["CSV, current sheet (.csv)", "csv", "text/csv;charset=utf-8", "Name,Value\nTea,3"],
  ["TSV, current sheet (.tsv)", "tsv", "text/tab-separated-values;charset=utf-8", "Name\tValue\nTea\t3"],
] as const)("downloads %s under the typed name and reports it", async (format, extension, type, text) => {
  const host = await mount(), downloads = recordDownloads();
  try {
    const dialog = await openSaveAs(host.view.container);
    fireEvent.click(dialog.getByRole("radio", {name: format}));
    fireEvent.change(dialog.getByRole("textbox", {name: "File name"}), {target: {value: "Prices"}});
    fireEvent.click(dialog.getByRole("button", {name: "Download"}));
    await waitFor(() => expect(dialogCount()).toBe(0));
    expect(downloads.map(({name, type}) => [name, type])).toEqual([[`Prices.${extension}`, type]]);
    expect(await downloads[0]!.blob.text()).toBe(text);
    expect(host.view.getByTestId("workbook-file-downloaded").textContent).toBe(`Downloaded Prices.${extension}`);
    expect(host.onSaveCopy).not.toHaveBeenCalled(); expect(host.onDownloadXlsx).not.toHaveBeenCalled();
  } finally {await host.dispose();}
});

it("disables Download for an empty or blank name and downloads nothing on Escape or Cancel", async () => {
  const host = await mount();
  try {
    let dialog = await openSaveAs(host.view.container);
    const download = dialog.getByRole("button", {name: "Download"}) as HTMLButtonElement;
    for (const value of ["", "   "]) {
      fireEvent.change(dialog.getByRole("textbox", {name: "File name"}), {target: {value}});
      expect([value, download.disabled]).toEqual([value, true]);
      fireEvent.submit(download.closest("form")!);
    }
    fireEvent.change(dialog.getByRole("textbox", {name: "File name"}), {target: {value: "x"}});
    expect(download.disabled).toBe(false);
    fireEvent.keyDown(dialog.getByRole("textbox", {name: "File name"}), {key: "Escape"});
    await waitFor(() => expect(dialogCount()).toBe(0));
    dialog = await openSaveAs(host.view.container);
    fireEvent.click(dialog.getByRole("button", {name: "Cancel"}));
    await waitFor(() => expect(dialogCount()).toBe(0));
    expect(host.onSaveCopy).not.toHaveBeenCalled(); expect(host.onDownloadXlsx).not.toHaveBeenCalled();
  } finally {await host.dispose();}
});

it("runs one download at a time and keeps the dialog open with the error after a failure, then retries", async () => {
  let fail!: (error: Error) => void;
  const host = await mount();
  host.onSaveCopy.mockImplementationOnce(() => new Promise<void>((_, reject) => {fail = reject;}));
  try {
    const dialog = await openSaveAs(host.view.container);
    const download = dialog.getByRole("button", {name: "Download"}) as HTMLButtonElement;
    fireEvent.click(download); fireEvent.submit(download.closest("form")!);
    await waitFor(() => expect(download.textContent).toBe("Downloading…"));
    expect(download.disabled).toBe(true);
    // Escape does not close it while the download runs.
    fireEvent.keyDown(dialog.getByRole("textbox", {name: "File name"}), {key: "Escape"});
    expect(dialogCount()).toBe(1);
    await act(async () => {fail(new Error("blocked"));});
    expect(dialog.getByRole("alert").textContent).toBe("Could not save a copy. Please try again.");
    expect(dialogCount()).toBe(1); expect(download.disabled).toBe(false);
    expect(host.onSaveCopy).toHaveBeenCalledOnce();
    fireEvent.click(download);
    await waitFor(() => expect(dialogCount()).toBe(0));
    expect(host.onSaveCopy.mock.calls).toEqual([["Budget"], ["Budget"]]);
  } finally {await host.dispose();}
});

it("keeps the dialog open with the export error when the CSV download fails", async () => {
  const host = await mount(), downloads = recordDownloads();
  try {
    const dialog = await openSaveAs(host.view.container);
    fireEvent.click(dialog.getByRole("radio", {name: "CSV, current sheet (.csv)"}));
    vi.mocked(URL.createObjectURL).mockImplementationOnce(() => {throw new Error("quota");});
    fireEvent.click(dialog.getByRole("button", {name: "Download"}));
    // The dialog words every format's failure alike (the finder's direct export keeps its own wording).
    expect((await dialog.findByRole("alert")).textContent).toBe("Could not save a copy. Please try again.");
    expect(dialogCount()).toBe(1); expect(downloads).toEqual([]);
    expect(host.view.queryByTestId("workbook-file-downloaded")).toBeNull();
  } finally {await host.dispose();}
});

it("runs Make a copy from the File menu once at a time", async () => {
  let finish!: () => void;
  const host = await mount();
  host.onMakeCopy.mockImplementationOnce(() => new Promise<void>(resolve => {finish = resolve;}));
  try {
    runAppMenuCommand(host.view.container, "file-make-copy");
    expect(host.onMakeCopy).toHaveBeenCalledOnce();
    await waitFor(() => expect((appMenuItem(host.view.container, "file-make-copy") as HTMLButtonElement).disabled).toBe(true));
    fireEvent.click(host.view.container.querySelector<HTMLElement>('[aria-controls="app-menu-file"]')!);
    await act(async () => {finish();});
    expect((appMenuItem(host.view.container, "file-make-copy") as HTMLButtonElement).disabled).toBe(false);
    expect(host.onMakeCopy).toHaveBeenCalledOnce();
    expect(host.view.queryByRole("alert")).toBeNull();
  } finally {await host.dispose();}
});

it.each([
  ["a failed save", new WorkbookLibrarySaveError(), "Could not save this workbook. Retry saving or download a copy before switching."],
  ["a change in another tab", new WorkbookLibraryConflict(), "This workbook changed or was deleted in another tab. Download your copy before reopening it."],
] as const)("shows Make a copy failing after %s as an error row worded as in the library", async (_name, failure, text) => {
  const host = await mount({onMakeCopy: vi.fn(async () => {throw failure;})});
  try {
    runAppMenuCommand(host.view.container, "file-make-copy");
    const error = await host.view.findByTestId("workbook-make-copy-error");
    expect(error.textContent).toContain(text);
    expect(host.view.getByTestId("workbook-message-area").dataset.tier).toBe("error");
  } finally {await host.dispose();}
});

it("names the new copy in a self-dismissing information row", async () => {
  const host = await mount({fileNotice: {fileName: "Budget (copy)", operation: "copy", diagnostics: []}});
  try {
    const row = host.view.getByTestId("workbook-copy-made");
    expect(row.textContent).toContain("Now editing “Budget (copy)”, a copy saved in this browser.");
    expect(host.view.getByTestId("workbook-message-area").dataset.tier).toBe("info");
  } finally {await host.dispose();}
});

it.each([
  ["CSV, current sheet (.csv)", "csv", "Region,Total\nNorth,7"],
  ["TSV, current sheet (.tsv)", "tsv", "Region\tTotal\nNorth\t7"],
] as const)("Save as %s exports the active sheet, not the first", async (format, extension, text) => {
  const host = await mount({}, async session => {
    expect((await session.createSheet("Second")).status).toBe("committed");
    const second = session.snapshot().workbook.sheets.find(sheet => sheet.name === "Second")!.id;
    expect((await session.execute({kind: "cells.write", sheetId: second, writes: [
      {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Total"}, {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "7"}]})).status).toBe("committed");
    session.activateSheet(second);
  }), downloads = recordDownloads();
  try {
    expect(host.session.snapshot().workbook.sheets.map(sheet => sheet.name)).toEqual(["Sheet1", "Second"]);
    const dialog = await openSaveAs(host.view.container);
    fireEvent.click(dialog.getByRole("radio", {name: format}));
    fireEvent.click(dialog.getByRole("button", {name: "Download"}));
    await waitFor(() => expect(dialogCount()).toBe(0));
    expect(downloads.map(download => download.name)).toEqual([`Budget.${extension}`]);
    expect(await downloads[0]!.blob.text()).toBe(text);
  } finally {await host.dispose();}
});

it("runs one download at a time across the finder and the Save as dialog", async () => {
  let finish!: () => void;
  const host = await mount(), downloads = recordDownloads();
  host.onSaveCopy.mockImplementationOnce(() => new Promise<void>(resolve => {finish = resolve;}));
  try {
    await runFinderCommand(host.view.container, "file-save-copy");
    expect(host.onSaveCopy).toHaveBeenCalledOnce();
    const dialog = await openSaveAs(host.view.container);
    const download = dialog.getByRole("button", {name: "Download"}) as HTMLButtonElement;
    for (const format of ["Excel workbook (.xlsx)", "CSV, current sheet (.csv)"]) {
      fireEvent.click(dialog.getByRole("radio", {name: format}));
      expect([format, download.disabled]).toEqual([format, true]);
      fireEvent.submit(download.closest("form")!);
    }
    await act(async () => {});
    expect(host.onDownloadXlsx).not.toHaveBeenCalled(); expect(downloads).toEqual([]); expect(dialogCount()).toBe(1);
    // A held Download is not a failure.
    expect(dialog.queryByRole("alert")).toBeNull();
    fireEvent.keyDown(dialog.getByRole("textbox", {name: "File name"}), {key: "Escape"});
    await waitFor(() => expect(dialogCount()).toBe(0));
    // The finder's other downloads wait too.
    expect(await finderEnabled(host.view.container, ["file-download-xlsx", "file-export-csv", "file-export-tsv", "file-save-copy"]))
      .toEqual([["file-download-xlsx", false], ["file-export-csv", false], ["file-export-tsv", false], ["file-save-copy", false]]);
    expect(host.onSaveCopy).toHaveBeenCalledOnce(); expect(downloads).toEqual([]);
    await act(async () => {finish();});
    const again = await openSaveAs(host.view.container);
    fireEvent.click(again.getByRole("radio", {name: "Excel workbook (.xlsx)"}));
    fireEvent.click(again.getByRole("button", {name: "Download"}));
    await waitFor(() => expect(dialogCount()).toBe(0));
    expect(host.onDownloadXlsx.mock.calls).toEqual([["Budget"]]);
  } finally {await host.dispose();}
});

it("reports a CSV picked through Open that finished reading while another dialog was open, importing nothing", async () => {
  let read!: (text: string) => void;
  const host = await mount();
  try {
    const before = host.session.snapshot().workbook;
    const file = new File(["ignored"], "sales.csv", {type: "text/csv"});
    Object.defineProperty(file, "text", {value: () => new Promise<string>(resolve => {read = resolve;})});
    fireEvent.change(host.view.getByTestId("workbook-open-file"), {target: {files: [file]}});
    const dialog = await openSaveAs(host.view.container);
    await act(async () => {read("Item,Qty\nTea,3");});
    const row = await host.view.findByTestId("delimited-text-import-error");
    expect(row.textContent).toContain("“sales.csv” was not imported because another dialog was open. Open it again.");
    expect(host.view.getByTestId("workbook-message-area").dataset.tier).toBe("error");
    // The open dialog stays; nothing was imported.
    expect(dialog.getByRole("textbox", {name: "File name"})).toBeTruthy(); expect(dialogCount()).toBe(1);
    expect(host.session.snapshot().workbook).toBe(before);
    expect(host.view.queryByTestId("delimited-import-dialog")).toBeNull();
  } finally {await host.dispose();}
});

it.each([
  ["copy", {fileName: "Budget (copy)", operation: "copy", diagnostics: []}, "workbook-copy-made"],
  ["download", {fileName: "Budget.msheet", operation: "save", diagnostics: []}, "workbook-file-downloaded"],
] as const)("dismisses the %s information row by itself, without moving focus", async (_name, fileNotice, testId) => {
  vi.useFakeTimers({shouldAdvanceTime: true});
  const host = await mount({fileNotice});
  try {
    const grid = host.view.getByTestId("workbook-grid");
    act(() => grid.focus());
    expect(host.view.getByTestId(testId)).toBeTruthy();
    act(() => {vi.advanceTimersByTime(4_000);});
    expect(host.view.getByTestId(testId)).toBeTruthy();
    act(() => {vi.advanceTimersByTime(1_500);});
    expect(host.view.queryByTestId(testId)).toBeNull();
    expect(document.activeElement).toBe(grid);
  } finally {await host.dispose(); vi.useRealTimers();}
});

it("gives Workbooks… a library icon distinct from Open…", async () => {
  const host = await mount();
  try {
    fireEvent.click(host.view.container.querySelector<HTMLElement>('[aria-controls="app-menu-file"]')!);
    const icons = (id: string) => Array.from(document.querySelector(`[data-command-id="${id}"]`)!.querySelectorAll("svg")).map(svg => svg.getAttribute("class"));
    expect([icons("file-open-workbook"), icons("file-workbooks")]).toEqual([
      ["tabler-icon tabler-icon-folder-open pointer-events-none shrink-0"], ["tabler-icon tabler-icon-books pointer-events-none shrink-0"]]);
  } finally {await host.dispose();}
});

