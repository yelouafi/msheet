// @vitest-environment jsdom
import {formulaCell, formulaResultFixture, legacyResultCells} from "../../../../../packages/workbook-xlsx/src/__tests__/fixtures/formula-result-ooxml";
import {gzipNativeTestFile} from "../../../../../packages/msheet-format/src/__tests__/helpers/native-test-file";
import {installIndexedDb} from "../../browser-persistence/__tests__/indexeddb-test-storage";
import {appMenuItem, runAppMenuCommand, runFinderCommand} from "./workbook-toolbar-test-helpers";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, fireEvent, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createRoot} from "react-dom/client";
import type {ComponentProps, ReactElement} from "react";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {IndexedDbWorkbookLibrary, WorkbookLibraryConflict} from "../../browser-persistence/workbook-library";
import {activeStoredWorkbook, seedLibrary} from "../../__tests__/workbook-library-test-storage";
import {mountWorkbookWorkspace} from "../../mount-workbook-workspace";
import type {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current file tests must not load the legacy store.");});

describe("current workspace files and hyperlinks", () => {
  let props: ComponentProps<typeof WorkbookWorkspace>, dispose: (() => void) | undefined, element: HTMLDivElement;
  beforeEach(async () => {
    localStorage.clear(); mockGridLayout();
    vi.stubGlobal("ResizeObserver", class {observe() {} disconnect() {} unobserve() {}});
    vi.stubGlobal("Worker", undefined); installIndexedDb();
    const encoder = new TextEncoder();
    vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
    const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    const seed = await native.export(runtime.snapshot().document()); runtime.dispose();
    await seedLibrary(seed.bytes);
  });
  afterEach(async () => {await act(async () => {dispose?.();}); dispose = undefined; element?.remove(); vi.useRealTimers(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});
  const mount = async () => {
    element = document.createElement("div"); document.body.appendChild(element);
    const root = createRoot(element), render = root.render.bind(root);
    vi.spyOn(root, "render").mockImplementation(tree => {
      props = (tree as ReactElement<{children: ReactElement<{children: ReactElement<typeof props>}>}>).props.children.props.children.props;
      render(tree);
    });
    await act(async () => {dispose = await mountWorkbookWorkspace(root);});
    return {container: element};
  };
  const snapshot = () => props.session.snapshot();
  const sheetId = () => snapshot().activeSheetId;
  const cell = (row: number, col: number) => snapshot().workbook.cell(sheetId(), {row, col});
  const execute = async (command: WorkbookCommand) => expect((await props.session.execute(command)).status).toBe("committed");
  const setCellInput = (row: number, col: number, input: string) => execute({kind: "cells.write", sheetId: sheetId(), writes: [{row, col, input}]});
  const setDisplayLanguage = (language: "fr") => props.onDisplayLanguageChange!(language);
  const native = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  const xlsx = new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  const openAppSubmenu = (container: HTMLElement, parent: string, child: string) => {
    fireEvent.click(within(container).getByRole("menuitem", {name: parent}));
    fireEvent.click(within(container).getByRole("menuitem", {name: child}), {detail: 1});
    return within(document.body).getByRole("menu", {name: child});
  };
  const rightClickCell = (container: HTMLElement, row: number, col: number) => {
    fireEvent.contextMenu(within(container).getByTestId("workbook-grid"), {clientX: 60 + col * 100, clientY: 34 + row * 24});
  };
  it("shows cached formula differences in workbook-file-warnings when opening XLSX", async () => {
    // B4 repairs C4/C13. Keep a genuinely unverified formula with a wrong
    // cache so this test still covers both warning kinds and their persistence.
    const cells = legacyResultCells + `<row r="14">${formulaCell("C14", 'LEN("abc")', "9")}</row>`;
    const bytes = await formulaResultFixture([{name: "S", cells}]);
    const {container} = await mount();
    fireEvent.change(within(container).getByTestId("workbook-open-file"), {
      target: {files: [new File([Uint8Array.from(bytes).buffer], "Legacy results.xlsx", {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      })]},
    });
    await waitFor(() => expect(within(container).getByTestId("workbook-file-warnings").textContent).toContain(
      "S: 1 formula(s) compute differently than the results saved in the file (for example C14). msheet shows its own results.",
    ));
    expect(within(container).getByTestId("workbook-file-warnings").querySelectorAll("li")).toHaveLength(2);
    expect(within(container).getByTestId("workbook-file-warnings").textContent).toContain(
      "S: 1 legacy cell formula(s) use unverified implicit-intersection contexts (for example C14); formulas were retained unchanged and may calculate differently.",
    );
    expect(cell(3, 2)?.value).toEqual({kind: "number", value: 15});
    expect(cell(12, 2)?.value).toEqual({kind: "error", type: "#VALUE!"});
    expect(cell(13, 2)?.value).toEqual({kind: "number", value: 3});
    expect(cell(11, 2)?.input).toBe("=SUM(@(B1:B5)*2)");
    expect(cell(11, 2)?.value).toEqual({kind: "error", type: "#VALUE!"});
    // Loss diagnostics stay in the message area through later edits and a later clean Save a copy (the host replaces
    // its notice with an empty one) until the user dismisses them.
    await act(async () => {await setCellInput(0, 0, "after");});
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
    const {createObjectURL, revokeObjectURL} = URL;
    Object.defineProperty(URL, "createObjectURL", {configurable: true, value: () => "blob:copy"});
    Object.defineProperty(URL, "revokeObjectURL", {configurable: true, value: () => {}});
    const warningNotice = props.fileNotice;
    try {await act(async () => {await props.onSaveCopy!();});}
    finally {
      Object.defineProperty(URL, "createObjectURL", {configurable: true, value: createObjectURL});
      Object.defineProperty(URL, "revokeObjectURL", {configurable: true, value: revokeObjectURL});
    }
    expect(props.fileNotice).not.toBe(warningNotice);
    expect(props.fileNotice?.diagnostics).toEqual([]);
    expect(within(container).getByTestId("workbook-file-warnings").querySelectorAll("li")).toHaveLength(2);
    const warnings = within(container).getByTestId("workbook-file-warnings");
    expect(within(container).getByTestId("workbook-message-area").dataset.tier).toBe("warning");
    expect(within(container).getByTestId("workbook-message-layer").contains(within(container).getByTestId("workbook-message-area"))).toBe(true);
    fireEvent.click(within(warnings).getByRole("button", {name: "Dismiss notification"}));
    expect(within(container).queryByTestId("workbook-file-warnings")).toBeNull();
    // The clean Save a copy's information row waited behind the warnings.
    expect(within(container).getByTestId("workbook-message-area").dataset.tier).toBe("info");
    expect(within(container).getByTestId("workbook-file-downloaded").textContent).toBe("Downloaded Legacy results.msheet");
    expect(cell(0, 0)?.input).toBe("after");
  });

  it("shows workbook identity and persists an edited document name across host reloads", async () => {
    const user = userEvent.setup();
    const {container} = await mount();
    expect(within(container).getByTestId("workbook-name").textContent).toBe("Untitled spreadsheet");
    expect(within(container).getByText("Saved in this browser")).toBeTruthy();
    const before = snapshot(), previousSession = props.session;
    await user.click(within(container).getByTestId("workbook-name"));
    const input = within(container).getByTestId("workbook-name-input");
    await user.clear(input);
    await user.type(input, "Q3 Planning{Enter}");
    await waitFor(() => expect(within(container).getByTestId("workbook-name").textContent).toBe("Q3 Planning"));
    expect(snapshot().workbook.settings.workbookName).toBe("Q3 Planning");
    expect(snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(snapshot().selection).toEqual(before.selection);
    await waitFor(async () => expect((await activeStoredWorkbook()).entry.name).toBe("Q3 Planning"));
    const renamed = snapshot().workbook.document();
    await waitFor(async () => {
      const raw = (await activeStoredWorkbook()).document;
      expect((await native.import(raw)).document).toEqual(renamed);
      expect(within(container).getByText("Saved in this browser")).toBeTruthy();
    });
    await act(async () => {dispose!();});
    dispose = undefined; element.remove();
    const reopened = await mount();
    expect(props.session).not.toBe(previousSession);
    expect(within(reopened.container).getByTestId("workbook-name").textContent).toBe("Q3 Planning");
    expect(within(reopened.container).getByText("Saved in this browser")).toBeTruthy();
    expect(snapshot().workbook.document()).toEqual(renamed);
    expect(snapshot().history.undoDepth).toBe(0);
    await waitFor(async () => expect((await activeStoredWorkbook()).entry.name).toBe("Q3 Planning"));
  });

  it("restores persisted formulas with the host formula preset and recalculates dependencies", async () => {
    const {container} = await mount();
    await act(async () => {
      await setCellInput(0, 0, "2");
      await setCellInput(0, 1, "=SUM(A1,1)");
    });
    expect(cell(0, 1)?.value).toEqual({kind: "number", value: 3});
    const saved = snapshot().workbook.document(), previous = props.session;
    await waitFor(async () => {
      expect((await native.import((await activeStoredWorkbook()).document)).document).toEqual(saved);
      expect(within(container).getByText("Saved in this browser")).toBeTruthy();
    });
    await act(async () => {dispose!();});
    dispose = undefined; element.remove();
    await mount();
    expect(props.session).not.toBe(previous);
    expect(snapshot().workbook.document()).toEqual(saved);
    expect(snapshot().history.undoDepth).toBe(0);
    expect(cell(0, 1)).toMatchObject({input: "=SUM(A1,1)", value: {kind: "number", value: 3}});
    await act(async () => {await setCellInput(0, 0, "7");});
    expect(cell(0, 1)?.value).toEqual({kind: "number", value: 8});
    await act(async () => {await props.session.undo();});
    expect(snapshot().workbook.document()).toEqual(saved);
  });

  it("restores persisted tables from IndexedDB on host reload", async () => {
    const {container} = await mount();
    await act(async () => {
      await setCellInput(0, 0, "Product"); await setCellInput(0, 1, "Qty");
      await setCellInput(1, 0, "Tea"); await setCellInput(1, 1, "3");
      await execute({kind: "table.create", sheetId: sheetId(), name: "Table1", start: {row: 0, col: 0}, end: {row: 1, col: 1}});
      await setCellInput(3, 0, "=SUM(Table1[Qty])");
    });
    const saved = snapshot().workbook.document(), table = Object.values(snapshot().workbook.tables)[0]!;
    expect(table).toMatchObject({name: "Table1", sheetId: sheetId(), range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}},
      columns: [{name: "Product", index: 0}, {name: "Qty", index: 1}]});
    expect(cell(3, 0)?.value).toEqual({kind: "number", value: 3});
    await waitFor(async () => {
      expect((await native.import((await activeStoredWorkbook()).document)).document).toEqual(saved);
      expect(within(container).getByText("Saved in this browser")).toBeTruthy();
    });
    await act(async () => {dispose!();});
    dispose = undefined; element.remove();
    await mount();
    expect(Object.values(snapshot().workbook.tables)).toEqual([table]);
    expect(snapshot().workbook.document()).toEqual(saved);
    expect(snapshot().history.undoDepth).toBe(0);
    await act(async () => {await setCellInput(1, 1, "9");});
    expect(cell(3, 0)?.value).toEqual({kind: "number", value: 9});
    await act(async () => {await props.session.undo();});
    expect(snapshot().workbook.document()).toEqual(saved);
  });

  it("uses separate split view preferences when creating a new workbook", async () => {
    const user = userEvent.setup(), {container} = await mount();
    const oldSession = props.session, oldId = props.workbookId!;
    await act(async () => {await setCellInput(0, 0, "old workbook");});
    const menu = openAppSubmenu(container, "View", "Split");
    await user.click(within(menu).getByRole("menuitemcheckbox", {name: "Split vertically"}));
    expect(within(container).getByTestId("grid-vertical-split-bar")).toBeTruthy();
    expect(JSON.parse(localStorage.getItem(`msheet-split-pane-preferences:${props.workbookId}`)!)[sheetId()].verticalRatio).toBe(0.5);
    await user.click(within(container).getByRole("menuitem", {name: "File"}));
    await user.click(within(container).getByRole("menuitem", {name: /^New workbook/}));
    await waitFor(() => {
      expect(props.session).not.toBe(oldSession);
      expect(within(container).queryByTestId("grid-vertical-split-bar")).toBeNull();
      expect(within(container).queryByTestId("grid-horizontal-split-bar")).toBeNull();
    });
    expect(JSON.parse(localStorage.getItem(`msheet-split-pane-preferences:${props.workbookId}`)!)).toEqual({});
    expect(cell(0, 0)).toBeUndefined();
    expect(snapshot().history.undoDepth).toBe(0);
    expect(snapshot().selection.activeCell).toEqual({row: 0, col: 0});
    const blank = snapshot().workbook.document();
    await waitFor(async () => {
      expect((await native.import((await activeStoredWorkbook()).document)).document).toEqual(blank);
    });
    await act(async () => {await props.library!.open(oldId);});
    expect(within(container).getByTestId("grid-vertical-split-bar")).toBeTruthy();
    expect(cell(0, 0)?.input).toBe("old workbook");
  });

  it("imports CSV files through the File menu and reports invalid delimited text", async () => {
    const user = userEvent.setup();
    const { container } = await mount();
    const input = within(container).getByTestId("delimited-text-file-input") as HTMLInputElement;
    const extraRows = Array.from({ length: 18 }, (_, rowOffset) =>
      Array.from({ length: 11 }, (_, colOffset) => `R${rowOffset + 4}C${colOffset + 1}`).join(",")
    ).join("\n");
    const csvFile = new File([
      `Name,Note\n\"Ada\",\"hello, \"\"world\"\"\"\nLinus,\"line 1\nline 2\"\n${extraRows}`,
    ], "sales.csv", { type: "text/csv" });

    const pick = vi.spyOn(input, "click").mockImplementation(() => {});
    const importItem = appMenuItem(container, "file-import-delimited");
    expect(importItem.textContent).toBe("Import CSV/TSV…");
    await user.click(importItem);
    expect(pick).toHaveBeenCalledTimes(1);
    expect(within(container).queryByRole("menu", { name: "File" })).toBeNull();

    fireEvent.change(input, { target: { files: [csvFile] } });
    await waitFor(() => expect(within(container).getByRole("dialog", {name: "Import CSV/TSV"})).toBeTruthy());
    const preview = within(container).getByTestId("delimited-import-dialog");
    expect(preview.closest("[hidden]")).toBeNull();
    // Import says where the file goes, as when Open… leads here.
    expect(within(preview).getByTestId("delimited-import-destination").textContent).toBe("“sales” will be added as a new sheet in this workbook.");
    expect(snapshot().workbook.sheets).toHaveLength(1);
    await user.click(within(preview).getByRole("button", {name: "Import"}));

    await waitFor(() => {
      const state = snapshot();
      expect(state.workbook.sheet(state.activeSheetId).name).toBe("sales");
      expect(cell(0, 0)?.input).toBe("Name");
      expect(cell(1, 1)?.input).toBe("hello, \"world\"");
      expect(cell(2, 1)?.input).toBe("line 1\nline 2");
      expect(state.workbook.sheet(state.activeSheetId)).toMatchObject({rows: 21, columns: 11});
      expect(cell(20, 10)?.input).toBe("R21C11");
    });

    const invalidFile = new File(["\"unterminated"], "broken.csv", { type: "text/csv" });
    fireEvent.change(input, { target: { files: [invalidFile] } });

    await waitFor(() => {
      expect(within(container).getByTestId("delimited-text-import-error").textContent)
        .toBe("Invalid delimited text.");
    });
    // The import error is an error notice in the one message area, dismissed explicitly.
    const area = within(container).getByTestId("workbook-message-area");
    expect(area.dataset.tier).toBe("error");
    expect(within(area).getByRole("alert").textContent).toBe("Invalid delimited text.");
    fireEvent.click(within(area).getByRole("button", {name: "Dismiss notification"}));
    expect(within(container).queryByTestId("delimited-text-import-error")).toBeNull();
  });

  it("exports the active sheet as CSV or TSV downloads using displayed values", async () => {
    const objectUrls = new Map<string, Blob>();
    const originalCreateObjectUrl = URL.createObjectURL;
    const originalRevokeObjectUrl = URL.revokeObjectURL;
    const createObjectURL = vi.fn((blob: Blob) => {
      const url = `blob:test-${objectUrls.size}`;
      objectUrls.set(url, blob);
      return url;
    });
    const revokeObjectURL = vi.fn();
    Object.defineProperty(URL, "createObjectURL", {
      configurable: true,
      value: createObjectURL,
    });
    Object.defineProperty(URL, "revokeObjectURL", {
      configurable: true,
      value: revokeObjectURL,
    });
    const clickedDownloads: Array<{ download: string; href: string }> = [];
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function click(
      this: HTMLAnchorElement,
    ) {
      clickedDownloads.push({
        download: this.download,
        href: this.href,
      });
    });

    try {
      const { container } = await mount();

      await act(async () => {
        await setCellInput(0, 0, "10");
        await setCellInput(0, 1, "=A1*2");
        await setCellInput(1, 0, "hello, \"world\"");
      });

      // Export CSV/TSV are command finder entries (File > Save as… offers them in the menu bar).
      await runFinderCommand(container, "file-export-csv");
      await runFinderCommand(container, "file-export-tsv");

      expect(clickedDownloads).toEqual([
        { download: "Sheet1.csv", href: "blob:test-0" },
        { download: "Sheet1.tsv", href: "blob:test-1" },
      ]);
      const csvBlob = objectUrls.get("blob:test-0");
      const tsvBlob = objectUrls.get("blob:test-1");
      expect(csvBlob).toBeInstanceOf(Blob);
      expect(tsvBlob).toBeInstanceOf(Blob);
      await expect(csvBlob!.text()).resolves.toBe(
        "10,20\n\"hello, \"\"world\"\"\",",
      );
      await expect(tsvBlob!.text()).resolves.toBe(
        "10\t20\n\"hello, \"\"world\"\"\"\t",
      );
      expect(revokeObjectURL).toHaveBeenCalledWith("blob:test-0");
      expect(revokeObjectURL).toHaveBeenCalledWith("blob:test-1");
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreateObjectUrl,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevokeObjectUrl,
      });
    }
  });

  it("keeps an edit whose autosave failed in a separate saved copy when the library's Save as new workbook is chosen", async () => {
    const {container} = await mount(), repository = new IndexedDbWorkbookLibrary(indexedDB), originalId = props.workbookId!;
    const save = vi.spyOn(IndexedDbWorkbookLibrary.prototype, "save").mockRejectedValue(new Error("Quota exceeded"));
    await act(async () => {await setCellInput(0, 0, "Unsaved edit");});
    fireEvent.click(within(container).getByRole("menuitem", {name: "File"}));
    fireEvent.click(within(container).getByRole("menuitem", {name: "Workbooks…"}));
    const dialog = await within(document.body).findByRole("dialog", {name: "Workbooks"});
    await waitFor(() => expect((within(dialog).getByRole("button", {name: "New workbook"}) as HTMLButtonElement).disabled).toBe(false));
    fireEvent.click(within(dialog).getByRole("button", {name: "New workbook"}));
    const alert = await within(dialog).findByRole("alert");
    expect(alert.querySelector("p")!.textContent).toBe("Could not save this workbook. Retry saving or download a copy before switching.");
    save.mockRestore();
    fireEvent.click(within(alert).getByRole("button", {name: "Save as new workbook"}));
    await waitFor(() => expect(props.workbookId).not.toBe(originalId));
    const copyId = props.workbookId!;
    await waitFor(async () => expect(await repository.active()).toBe(copyId));
    const entries = await repository.list();
    expect(entries.map(entry => entry.id).sort()).toEqual([originalId, copyId].sort());
    const a1 = async (id: string) => (await native.import((await repository.get(id)).document)).document.sheets["sheet-1"].cells
      .find(stored => stored.row === 0 && stored.col === 0)?.data.content ?? null;
    expect(await a1(copyId)).toMatchObject({kind: "literal", input: "Unsaved edit"});
    expect(await a1(originalId)).toBeNull();
    expect(cell(0, 0)?.input).toBe("Unsaved edit");
  });

  it("downloads an inactive library record as a byte-exact native Blob through mounted controls", async () => {
    const {container} = await mount(), activeId = props.workbookId, activeSession = props.session;
    const repository = new IndexedDbWorkbookLibrary(indexedDB);
    const inactive = await repository.create(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]), "Opaque");
    const blobs: Blob[] = [], downloads: {fileName: string; href: string}[] = [];
    vi.spyOn(URL, "createObjectURL").mockImplementation(blob => {blobs.push(blob as Blob); return "blob:opaque-native";});
    vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function(this: HTMLAnchorElement) {
      downloads.push({fileName: this.download, href: this.href});
    });
    fireEvent.click(within(container).getByRole("menuitem", {name: "File"}));
    fireEvent.click(within(container).getByRole("menuitem", {name: "Workbooks…"}));
    await waitFor(() => expect(within(container).getAllByTestId("library-entry")).toHaveLength(2));
    const row = within(container).getAllByTestId("library-entry").find(row => row.getAttribute("data-workbook-id") === inactive.entry.id)!;
    expect(within(row).getByRole("button", {name: "Open"}).hasAttribute("disabled")).toBe(false);
    fireEvent.click(within(row).getByRole("button", {name: "More actions for Opaque"}));
    fireEvent.click(within(await within(document.body).findByRole("menu", {name: "More actions for Opaque"})).getByRole("menuitem", {name: "Download"}));
    await waitFor(() => expect(downloads).toEqual([{fileName: "Opaque.msheet", href: "blob:opaque-native"}]));
    expect(blobs).toHaveLength(1);
    expect(Array.from(new Uint8Array(await blobs[0].arrayBuffer()))).toEqual([0x1f, 0x8b, 0xff, 0x00]);
    expect(props.workbookId).toBe(activeId);
    expect(props.session).toBe(activeSession);
    expect(await repository.active()).toBe(activeId);
    expect(await repository.list()).toHaveLength(2);
    expect((await repository.get(inactive.entry.id)).document).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
  });

  it("downloads, creates, and reopens native workbooks without persisting display language", async () => {
    const objectUrls = new Map<string, Blob>();
    const originalCreateObjectUrl = URL.createObjectURL;
    const originalRevokeObjectUrl = URL.revokeObjectURL;
    Object.defineProperty(URL, "createObjectURL", {
      configurable: true,
      value: vi.fn((blob: Blob) => {
        const url = `blob:native-${objectUrls.size}`;
        objectUrls.set(url, blob);
        return url;
      }),
    });
    Object.defineProperty(URL, "revokeObjectURL", {
      configurable: true,
      value: vi.fn(),
    });
    const clickedDownloads: Array<{ download: string; href: string }> = [];
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function click(
      this: HTMLAnchorElement,
    ) {
      clickedDownloads.push({ download: this.download, href: this.href });
    });

    try {
      const user = userEvent.setup();
      const { container } = await mount();

      await act(async () => {
        await setCellInput(0, 0, "Native value");
        await setCellInput(0, 1, "=1+2");
      });
      await runFinderCommand(container, "file-save-copy");

      await waitFor(() => expect(clickedDownloads).toEqual([
        { download: "Untitled spreadsheet.msheet", href: "blob:native-0" },
      ]));
      const exportedBlob = objectUrls.get("blob:native-0")!;
      const exported = await native.import(new Uint8Array(await exportedBlob.arrayBuffer()));
      const exportedSheetId = exported.document.sheetOrder[0]!;
      expect(exported.document.sheets[exportedSheetId]!.cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content).toMatchObject({kind: "literal", input: "Native value"});

      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^New workbook/ }));
      await waitFor(() => expect(cell(0, 0)).toBeUndefined());
      expect(within(container).getByTestId("workbook-name").textContent).toBe("Untitled spreadsheet");

      act(() => setDisplayLanguage("fr"));
      expect(await runFinderCommand(container, "file-save-copy")).toMatch(/^Enregistrer une copie/);
      await waitFor(() => expect(clickedDownloads[1]?.download).toBe("Feuille de calcul sans titre.msheet"));
      fireEvent.change(within(container).getByTestId("workbook-open-file"), {
        target: {
          files: [new File([exportedBlob], "Quarterly plan.msheet", {
            type: "application/vnd.msheet",
          })],
        },
      });

      await waitFor(() => {
        expect(cell(0, 0)?.input).toBe("Native value");
        expect(props.displayLanguage).toBe("fr");
        expect(within(container).getByTestId("workbook-name").textContent).toBe("Quarterly plan");
      });
      expect((await activeStoredWorkbook()).entry.fileName).toBe("Quarterly plan.msheet");
      await waitFor(async () => {
        const saved = await native.import((await activeStoredWorkbook()).document);
        expect(saved.document.sheets[saved.document.sheetOrder[0]!]!.cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content)
          .toMatchObject({kind: "literal", input: "Native value"});
      });
      const recovery = (await native.import((await activeStoredWorkbook()).document)).document;
      expect(recovery.sheets[recovery.sheetOrder[0]!]!.cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content).toMatchObject({kind: "literal", input: "Native value"});
      expect(JSON.stringify(recovery)).not.toContain("displayLanguage");
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreateObjectUrl,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevokeObjectUrl,
      });
    }
  });

  it("keeps the current workbook and identity when a native file is malformed", async () => {
    const { container } = await mount();
    const input = within(container).getByTestId("workbook-open-file") as HTMLInputElement;
    await act(async () => {await setCellInput(0, 0, "Keep me");});
    const identity = props.session;

    fireEvent.change(input, {
      target: {
        files: [new File([await gzipNativeTestFile("{")], "broken.msheet", { type: "application/vnd.msheet" })],
      },
    });

    await waitFor(() => {
      expect(within(container).getByText(
        "broken.msheet could not be opened: the file is not valid JSON.",
      )).toBeTruthy();
    });
    expect(props.session).toBe(identity);
    expect(cell(0, 0)?.input).toBe("Keep me");
    expect((await activeStoredWorkbook()).entry.fileName).toBeNull();
  });

  it("downloads and safely reopens the XLSX workbook-semantics baseline", async () => {
    const objectUrls = new Map<string, Blob>();
    const originalCreateObjectUrl = URL.createObjectURL;
    const originalRevokeObjectUrl = URL.revokeObjectURL;
    Object.defineProperty(URL, "createObjectURL", {
      configurable: true,
      value: vi.fn((blob: Blob) => {
        const url = `blob:xlsx-${objectUrls.size}`;
        objectUrls.set(url, blob);
        return url;
      }),
    });
    Object.defineProperty(URL, "revokeObjectURL", {
      configurable: true,
      value: vi.fn(),
    });
    const clickedDownloads: Array<{ download: string; href: string }> = [];
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function click(
      this: HTMLAnchorElement,
    ) {
      clickedDownloads.push({ download: this.download, href: this.href });
    });

    try {
      const user = userEvent.setup();
      const { container } = await mount();
      await act(async () => {
        await setCellInput(0, 0, "XLSX value");
        await setCellInput(0, 1, "=1+2");
        await setCellInput(1, 0, "Keep");
        await setCellInput(2, 0, "Drop");
        const id = sheetId();
        await execute({kind: "sheet.setTabColor", sheetId: id, color: "#7c3aed"});
        await execute({kind: "name.setRange", name: "ExportedName", sheetId: id, start: {row: 0, col: 0}, end: {row: 0, col: 1}});
        await execute({kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {wrapStyle: "clip"}}]});
        await execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, criteria: {0: {type: "equals", value: "Keep"}}});
        await execute({kind: "outline.create", sheetId: id, axis: "row", start: 3, end: 4, collapsed: true});
        await execute({kind: "outline.create", sheetId: id, axis: "column", start: 2, end: 3, collapsed: false});
      });

      expect(await runFinderCommand(container, "file-download-xlsx")).toMatch(/^Download as XLSX/);
      await waitFor(() => expect(clickedDownloads).toEqual([
        { download: "Untitled spreadsheet.xlsx", href: "blob:xlsx-0" },
      ]));
      await waitFor(() => {
        expect(within(container).getByText(
          "Downloaded Untitled spreadsheet.xlsx (1 compatibility warning)",
        )).toBeTruthy();
      });
      const warningDetails = within(container).getByTestId("workbook-file-warnings");
      await user.click(within(warningDetails).getByText("Downloaded Untitled spreadsheet.xlsx (1 compatibility warning)"));
      expect(within(warningDetails).getByText(
        "Sheet1: Clip text behavior is exported as ordinary unwrapped text.",
      )).toBeTruthy();

      const exportedBlob = objectUrls.get("blob:xlsx-0")!;
      expect(exportedBlob.type).toBe(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
      const parsed = await xlsx.import(new Uint8Array(await exportedBlob.arrayBuffer()));
      const exportedSheetId = parsed.document.sheetOrder[0]!;
      expect(parsed.document.sheets[exportedSheetId]!.cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content).toMatchObject({kind: "literal", input: "XLSX value"});
      expect(parsed.document.namedRanges?.EXPORTEDNAME).toMatchObject({
        name: "ExportedName",
        sheetId: exportedSheetId,
      });
      expect(parsed.document.sheets[exportedSheetId]!.filters?.default).toMatchObject({
        criteria: { 0: { type: "equals", value: "Keep" } },
      });
      expect(parsed.document.sheets[exportedSheetId]!.rowGroups).toMatchObject([
        { start: 3, end: 4, collapsed: true },
      ]);
      expect(parsed.document.sheets[exportedSheetId]!.columnGroups).toMatchObject([
        { start: 2, end: 3, collapsed: false },
      ]);
      expect(parsed.document.sheets[exportedSheetId]!.tabColor).toBe("#7c3aed");

      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^New workbook/ }));
      await waitFor(() => expect(cell(0, 0)).toBeUndefined());
      fireEvent.change(within(container).getByTestId("workbook-open-file"), {
        target: {
          files: [new File([exportedBlob], "Quarterly plan.xlsx", {
            type: exportedBlob.type,
          })],
        },
      });

      await waitFor(() => {
        const current = snapshot();
        expect(cell(0, 0)?.input).toBe("XLSX value");
        expect(cell(0, 1)?.input).toBe("=1+2");
        expect(current.workbook.sheet(current.activeSheetId).filters.default).toMatchObject({
          criteria: { 0: { type: "equals", value: "Keep" } },
        });
        expect(current.workbook.sheet(current.activeSheetId).rowGroups).toMatchObject([
          { start: 3, end: 4, collapsed: true },
        ]);
        expect(current.workbook.sheet(current.activeSheetId).tabColor).toBe("#7c3aed");
        expect(within(container).getByTestId("workbook-name").textContent).toBe("Quarterly plan");
      });
      expect((await activeStoredWorkbook()).entry.fileName).toBe("Quarterly plan.xlsx");
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreateObjectUrl,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevokeObjectUrl,
      });
    }
  });

  it("keeps the current workbook when an XLSX file is malformed", async () => {
    const { container } = await mount();
    const input = within(container).getByTestId("workbook-open-file") as HTMLInputElement;
    await act(async () => {await setCellInput(0, 0, "Keep XLSX state");});
    const identity = props.session;

    fireEvent.change(input, {
      target: {
        files: [new File(["not a workbook"], "broken.xlsx", {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })],
      },
    });

    await waitFor(() => {
      expect(within(container).getByText(
        "broken.xlsx could not be opened: the file is not a valid XLSX workbook.",
      )).toBeTruthy();
    });
    expect(props.session).toBe(identity);
    expect(cell(0, 0)?.input)
      .toBe("Keep XLSX state");
  });

  /** Records anchor downloads (name and blob) instead of letting jsdom navigate. */
  const recordDownloads = () => {
    const blobs = new Map<string, Blob>(), downloads: {name: string; blob: Blob}[] = [];
    vi.spyOn(URL, "createObjectURL").mockImplementation(blob => {const url = `blob:${blobs.size}`; blobs.set(url, blob as Blob); return url;});
    vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function(this: HTMLAnchorElement) {downloads.push({name: this.download, blob: blobs.get(this.href)!});});
    return downloads;
  };
  const saveAs = async (container: HTMLElement, format: string, name: string) => {
    runAppMenuCommand(container, "file-save-as");
    const dialog = within(await within(document.body).findByRole("dialog", {name: "Save a copy to your computer"}));
    fireEvent.click(dialog.getByRole("radio", {name: format}));
    fireEvent.change(dialog.getByRole("textbox", {name: "File name"}), {target: {value: name}});
    fireEvent.click(dialog.getByRole("button", {name: "Download"}));
    await waitFor(() => expect(within(document.body).queryByRole("dialog")).toBeNull());
  };

  it("Save as downloads under the typed name and format without renaming or moving the browser workbook", async () => {
    const downloads = recordDownloads(), {container} = await mount(), repository = new IndexedDbWorkbookLibrary(indexedDB);
    await act(async () => {
      await setCellInput(0, 0, "Kept");
      await execute({kind: "workbook.setSettings", settings: {workbookName: "Budget"}});
      await execute({kind: "cells.format", sheetId: sheetId(), writes: [{row: 0, col: 0, format: {wrapStyle: "clip"}}]});
    });
    await waitFor(async () => expect((await activeStoredWorkbook()).entry.name).toBe("Budget"));
    const entries = await repository.list(), history = snapshot().history, workbook = snapshot().workbook, id = props.workbookId;
    expect(entries).toHaveLength(1);
    await saveAs(container, "Excel workbook (.xlsx)", "Quarter report");
    await waitFor(() => expect(downloads.map(download => download.name)).toEqual(["Quarter report.xlsx"]));
    expect(downloads[0]!.blob.type).toBe("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    expect((await xlsx.import(new Uint8Array(await downloads[0]!.blob.arrayBuffer()))).document.sheets["sheet-1"]!.cells
      .find(cell => cell.row === 0 && cell.col === 0)?.data.content).toMatchObject({input: "Kept"});
    const warnings = await within(container).findByTestId("workbook-file-warnings");
    expect(warnings.textContent).toContain("Downloaded Quarter report.xlsx (2 compatibility warnings)");
    fireEvent.click(within(warnings).getByRole("button", {name: "Dismiss notification"}));
    await saveAs(container, "msheet workbook (.msheet)", "Budget: final");
    await waitFor(() => expect(downloads.map(download => download.name)).toEqual(["Quarter report.xlsx", "Budget_ final.msheet"]));
    expect(downloads[1]!.blob.type).toBe("application/vnd.msheet");
    expect(within(container).getByTestId("workbook-file-downloaded").textContent).toBe("Downloaded Budget_ final.msheet");
    // The library entry, the workbook's name and its history are as before.
    expect(await repository.list()).toEqual(entries);
    expect([props.workbookId, snapshot().workbook, snapshot().history]).toEqual([id, workbook, history]);
    expect(within(container).getByTestId("workbook-name").textContent).toBe("Budget");
  });

  it("Open… hands a CSV file to the import preview, which adds a sheet to this workbook after confirmation only", async () => {
    const {container} = await mount(), repository = new IndexedDbWorkbookLibrary(indexedDB);
    const input = within(container).getByTestId("workbook-open-file") as HTMLInputElement;
    expect(input.accept).toBe(".msheet,.xlsx,.csv,.tsv,text/csv,text/tab-separated-values");
    const entries = await repository.list(), session = props.session, workbook = snapshot().workbook;
    expect(entries).toHaveLength(1);
    const pick = (name: string, text: string, type: string) => fireEvent.change(input, {target: {files: [new File([text], name, {type})]}});
    pick("sales.csv", "Item,Qty\nTea,3", "text/csv");
    let dialog = await within(container).findByRole("dialog", {name: "Import CSV/TSV"});
    expect(within(dialog).getByTestId("delimited-import-destination").textContent).toBe("“sales” will be added as a new sheet in this workbook.");
    fireEvent.click(within(dialog).getByRole("button", {name: "Cancel"}));
    await waitFor(() => expect(within(container).queryByRole("dialog")).toBeNull());
    expect(snapshot().workbook).toBe(workbook);
    // A .tsv picked through Open with a generic type is recognised by its extension.
    pick("stock.tsv", "Item\tQty\nTea\t3", "");
    dialog = await within(container).findByRole("dialog", {name: "Import CSV/TSV"});
    expect(within(dialog).getByTestId("delimited-import-destination").textContent).toBe("“stock” will be added as a new sheet in this workbook.");
    fireEvent.click(within(dialog).getByRole("button", {name: "Import"}));
    await waitFor(() => expect(snapshot().workbook.sheets.map(sheet => sheet.name)).toEqual(["Sheet1", "stock"]));
    expect(snapshot().workbook.sheet(snapshot().activeSheetId).name).toBe("stock");
    expect(cell(1, 1)?.input).toBe("3");
    expect(props.session).toBe(session);
    await waitFor(async () => expect((await repository.list()).map(entry => entry.id)).toEqual(entries.map(entry => entry.id)));
    expect(await repository.active()).toBe(entries[0]!.id);
  });

  /** A file drop on the grid as the browser fires it (jsdom has no DragEvent). */
  const dropFiles = (files: File[]) => {
    const event = new Event("drop", {bubbles: true, cancelable: true});
    Object.defineProperty(event, "dataTransfer", {value: {types: ["Files"], files, items: files.map(file => ({kind: "file", getAsFile: () => file}))}});
    act(() => {document.querySelector('[data-testid="workbook-grid"]')!.dispatchEvent(event);});
    return event.defaultPrevented;
  };
  const nativeFile = async (name: string, input: string) => {
    const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]})).toMatchObject({status: "committed"});
    const {bytes} = await native.export(runtime.snapshot().document()); runtime.dispose();
    return new File([new Uint8Array(bytes)], name, {type: "application/vnd.msheet"});
  };
  const messageText = (container: HTMLElement) => within(container).queryByTestId("workbook-message-text")?.textContent ?? null;
  /**
   * Information notices time out 5 s after they are first shown, by `Date.now()`. Drop tests freeze the clock (timers
   * stay real, so storage and `waitFor` run as usual) so a slow run under load cannot see a notice expire before it is
   * checked.
   */
  const freezeNoticeClock = () => {vi.useFakeTimers({toFake: ["Date"]});};

  it("opens the first supported dropped file like Open…, says so, and offers the reopen choice when it is dropped again", async () => {
    freezeNoticeClock();
    const {container} = await mount(), repository = new IndexedDbWorkbookLibrary(indexedDB);
    const plan = await nativeFile("Quarterly plan.msheet", "Dropped value");
    expect(dropFiles([new File(["x"], "notes.txt"), plan])).toBe(true);
    // The notice arrives with the opened workbook's props, possibly a render after its name: wait for all three.
    await waitFor(() => {
      expect(cell(0, 0)?.input).toBe("Dropped value");
      expect(within(container).getByTestId("workbook-name").textContent).toBe("Quarterly plan");
      expect(messageText(container)).toBe("You are editing a copy saved in this browser. The original file “Quarterly plan.msheet” is not changed. Opened “Quarterly plan.msheet”. 1 other dropped file was not opened.");
    });
    expect((await activeStoredWorkbook()).entry.fileName).toBe("Quarterly plan.msheet");
    await waitFor(async () => expect(await repository.list()).toHaveLength(2));
    // The same file dropped again: the saved copy is offered, as after Open….
    await act(async () => {await setCellInput(0, 0, "Edited");});
    dropFiles([plan]);
    const dialog = await within(container).findByRole("dialog", {name: "Open workbook"});
    expect(dialog.textContent).toContain("“Quarterly plan.msheet” is already saved in this browser");
    fireEvent.click(within(dialog).getByRole("button", {name: "Cancel"}));
    await waitFor(() => expect(within(container).queryByRole("dialog")).toBeNull());
    expect(cell(0, 0)?.input).toBe("Edited");
    expect(await repository.list()).toHaveLength(2);
  });

  it("dropping a file saved as another workbook and choosing Open saved copy switches to it, focuses its grid and counts the drop", async () => {
    freezeNoticeClock();
    const {container} = await mount();
    const plan = await nativeFile("Quarterly plan.msheet", "Dropped value");
    dropFiles([plan]);
    await waitFor(() => expect(cell(0, 0)?.input).toBe("Dropped value"));
    const planId = props.workbookId;
    await act(async () => {await props.onNewWorkbook!();});
    await waitFor(() => expect(props.workbookId).not.toBe(planId));
    expect(cell(0, 0)).toBeUndefined();
    dropFiles([plan, new File(["x"], "notes.txt")]);
    const dialog = await within(container).findByRole("dialog", {name: "Open workbook"});
    fireEvent.click(within(dialog).getByRole("button", {name: "Open saved copy"}));
    await waitFor(() => expect(props.workbookId).toBe(planId));
    expect(cell(0, 0)?.input).toBe("Dropped value");
    await waitFor(() => {
      expect(document.activeElement).toBe(within(container).getByTestId("workbook-grid"));
      expect(messageText(container)).toBe("Opened “Quarterly plan.msheet”. 1 other dropped file was not opened.");
    });
  });

  it("opens a dropped XLSX with its loss warnings and the dropped-files count, and refuses a malformed one", async () => {
    const {container} = await mount();
    const cells = legacyResultCells + `<row r="14">${formulaCell("C14", 'LEN("abc")', "9")}</row>`;
    const bytes = await formulaResultFixture([{name: "S", cells}]);
    dropFiles([new File([Uint8Array.from(bytes).buffer], "Legacy results.xlsx"), new File(["x"], "notes.txt")]);
    const warnings = await within(container).findByTestId("workbook-file-warnings", {}, {timeout: 5000});
    expect(cell(3, 2)?.value).toEqual({kind: "number", value: 15});
    expect(cell(13, 2)?.value).toEqual({kind: "number", value: 3});
    expect(within(warnings).getByTestId("workbook-file-copy-notice").textContent)
      .toBe("You are editing a copy saved in this browser. The original file “Legacy results.xlsx” is not changed.");
    expect(within(warnings).getByTestId("workbook-drop-info").textContent).toBe("Opened “Legacy results.xlsx”. 1 other dropped file was not opened.");
    expect(warnings.querySelectorAll("li")).toHaveLength(2);
    const identity = props.session;
    dropFiles([new File(["not a workbook"], "broken.xlsx")]);
    await waitFor(() => expect(messageText(container)).toBe("broken.xlsx could not be opened: the file is not a valid XLSX workbook."));
    expect(props.session).toBe(identity);
    expect(cell(3, 2)?.value).toEqual({kind: "number", value: 15});
  });

  it("refuses a drop with no supported file and keeps the current workbook", async () => {
    const {container} = await mount(), repository = new IndexedDbWorkbookLibrary(indexedDB);
    await act(async () => {await setCellInput(0, 0, "Keep me");});
    const identity = props.session, workbook = snapshot().workbook;
    expect(dropFiles([new File(["x"], "notes.txt"), new File(["x"], "photo.png")])).toBe(true);
    expect(messageText(container)).toBe("notes.txt could not be opened: this file type is not supported. Open an .xlsx, .msheet, .csv or .tsv file.");
    await act(async () => {});
    expect(props.session).toBe(identity);
    expect(snapshot().workbook).toBe(workbook);
    expect(cell(0, 0)?.input).toBe("Keep me");
    expect(await repository.list()).toHaveLength(1);
  });

  it("Make a copy saves the current workbook as “<name> (copy)” in this browser and switches to it", async () => {
    const {container} = await mount(), repository = new IndexedDbWorkbookLibrary(indexedDB);
    await act(async () => {
      await setCellInput(0, 0, "Original");
      await execute({kind: "workbook.setSettings", settings: {workbookName: "Budget"}});
    });
    const original = props.workbookId!;
    runAppMenuCommand(container, "file-make-copy");
    await waitFor(() => expect(props.workbookId).not.toBe(original));
    const entries = await repository.list();
    expect(entries.map(entry => [entry.id === original, entry.name]).sort()).toEqual([[false, "Budget (copy)"], [true, "Budget"]]);
    expect(await repository.active()).toBe(props.workbookId);
    expect(cell(0, 0)?.input).toBe("Original");
    await waitFor(() => expect(within(container).getByTestId("workbook-copy-made").textContent)
      .toContain("Now editing “Budget (copy)”, a copy saved in this browser."));
    expect(within(container).getByTestId("workbook-name").textContent).toBe("Budget (copy)");
  });

  it("Make a copy from the command finder switches to the new copy and returns focus to the grid", async () => {
    const {container} = await mount(), repository = new IndexedDbWorkbookLibrary(indexedDB);
    await act(async () => {await execute({kind: "workbook.setSettings", settings: {workbookName: "Plan"}});});
    const original = props.workbookId!;
    expect(await runFinderCommand(container, "file-make-copy")).toMatch(/^Make a copy/);
    await waitFor(() => expect(props.workbookId).not.toBe(original));
    expect(await repository.active()).toBe(props.workbookId);
    expect((await repository.get(props.workbookId!)).entry.name).toBe("Plan (copy)");
    expect(await repository.list()).toHaveLength(2);
    await waitFor(() => expect(document.activeElement).toBe(within(container).getByTestId("workbook-grid")));
  });

  it("Make a copy that cannot switch to the copy reports it, removes the copy and keeps the original current", async () => {
    const {container} = await mount(), repository = new IndexedDbWorkbookLibrary(indexedDB);
    const original = props.workbookId, session = props.session, entries = await repository.list();
    expect(entries).toHaveLength(1);
    vi.spyOn(IndexedDbWorkbookLibrary.prototype, "setActive").mockRejectedValueOnce(new Error("Activation failed"));
    runAppMenuCommand(container, "file-make-copy");
    expect((await within(container).findByTestId("workbook-make-copy-error")).textContent).toContain("The operation failed. Please try again.");
    expect([props.workbookId, props.session]).toEqual([original, session]);
    expect(await repository.active()).toBe(original);
    expect(await repository.list()).toEqual(entries);
  });

  it("Save as defaults to XLSX for a workbook opened from an XLSX file, also after reopening it from the library", async () => {
    const {container} = await mount();
    const bytes = (await xlsx.export(snapshot().workbook.document())).bytes;
    fireEvent.change(within(container).getByTestId("workbook-open-file"), {target: {files: [new File([Uint8Array.from(bytes).buffer], "Forecast.xlsx")]}});
    await waitFor(() => expect(within(container).getByTestId("workbook-name").textContent).toBe("Forecast"));
    const imported = props.workbookId!;
    const defaults = async () => {
      runAppMenuCommand(container, "file-save-as");
      const dialog = within(await within(document.body).findByRole("dialog", {name: "Save a copy to your computer"}));
      const checked = (dialog.getAllByRole("radio") as HTMLInputElement[]).filter(radio => radio.checked).map(radio => radio.value);
      const result = [checked, dialog.getByTestId("workbook-save-as-extension").textContent];
      fireEvent.click(dialog.getByRole("button", {name: "Cancel"}));
      await waitFor(() => expect(within(document.body).queryByRole("dialog")).toBeNull());
      return result;
    };
    expect(await defaults()).toEqual([["xlsx"], ".xlsx"]);
    await act(async () => {await props.onNewWorkbook!();});
    await waitFor(() => expect(props.workbookId).not.toBe(imported));
    expect(await defaults()).toEqual([["msheet"], ".msheet"]);
    await act(async () => {await props.library!.open(imported);});
    await waitFor(() => expect(props.workbookId).toBe(imported));
    expect(await defaults()).toEqual([["xlsx"], ".xlsx"]);
  });

  /** Chooses the File > Open recent entry named `name` (its label and last saved time) once the list has loaded. */
  const chooseRecent = async (container: HTMLElement, name: RegExp) => {
    fireEvent.click(within(container).getByRole("menuitem", {name: "File"}));
    fireEvent.click(within(container).getByTestId("app-menu-submenu-file-open-recent"), {detail: 1});
    const menu = within(document.body).getByTestId("app-menu-submenu-file-open-recent-menu");
    fireEvent.click(await within(menu).findByRole("menuitem", {name}));
  };
  const storeWorkbook = async (name: string, input: string) => {
    const file = await nativeFile(`${name}.msheet`, input);
    return (await new IndexedDbWorkbookLibrary(indexedDB).create(new Uint8Array(await file.arrayBuffer()), name)).entry.id;
  };

  it("File > Open recent switches to the chosen workbook, focuses its grid and lists the previous one", async () => {
    const {container} = await mount(), repository = new IndexedDbWorkbookLibrary(indexedDB);
    await act(async () => {await setCellInput(0, 0, "First workbook");});
    const first = props.workbookId!, plan = await storeWorkbook("Quarterly plan", "Plan value");
    await chooseRecent(container, /^Quarterly plan /);
    await waitFor(() => expect(props.workbookId).toBe(plan));
    expect(cell(0, 0)?.input).toBe("Plan value");
    expect(await repository.active()).toBe(plan);
    await waitFor(() => expect(document.activeElement).toBe(within(container).getByTestId("workbook-grid")));
    await chooseRecent(container, /^Untitled spreadsheet /);
    await waitFor(() => expect(props.workbookId).toBe(first));
    expect(cell(0, 0)?.input).toBe("First workbook");
  });

  it("File > Open recent reports a library conflict as an error row and stays on the current workbook", async () => {
    const {container} = await mount();
    await storeWorkbook("Quarterly plan", "Plan value");
    const original = props.workbookId, session = props.session;
    vi.spyOn(IndexedDbWorkbookLibrary.prototype, "get").mockRejectedValueOnce(new WorkbookLibraryConflict());
    await chooseRecent(container, /^Quarterly plan /);
    expect((await within(container).findByTestId("workbook-open-recent-error")).textContent)
      .toContain("This workbook changed or was deleted in another tab. Download your copy before reopening it.");
    expect([props.workbookId, props.session]).toEqual([original, session]);
  });

  it("File > Open recent refuses a workbook that cannot be opened with a banner naming it, and keeps the current one", async () => {
    const {container} = await mount();
    await act(async () => {await setCellInput(0, 0, "Keep me");});
    await new IndexedDbWorkbookLibrary(indexedDB).create(new Uint8Array([1, 2, 3]), "Broken");
    const original = props.workbookId, session = props.session;
    await chooseRecent(container, /^Broken /);
    expect((await within(container).findByTestId("workbook-open-recent-refusal")).textContent)
      .toBe("Broken could not be opened: the file is damaged or is not an msheet workbook. Try the original or a backup copy.");
    expect([props.workbookId, props.session]).toEqual([original, session]);
    expect(cell(0, 0)?.input).toBe("Keep me");
  });

  it("Make a copy reports a library conflict as an error row and stays on the current workbook", async () => {
    const {container} = await mount(), repository = new IndexedDbWorkbookLibrary(indexedDB);
    const original = props.workbookId, session = props.session;
    const {WorkbookLibraryConflict} = await import("../../browser-persistence/workbook-library");
    vi.spyOn(IndexedDbWorkbookLibrary.prototype, "get").mockRejectedValueOnce(new WorkbookLibraryConflict());
    runAppMenuCommand(container, "file-make-copy");
    expect((await within(container).findByTestId("workbook-make-copy-error")).textContent)
      .toContain("This workbook changed or was deleted in another tab. Download your copy before reopening it.");
    expect([props.workbookId, props.session]).toEqual([original, session]);
    expect(await repository.list()).toHaveLength(1);
  });

  it("authors, edits, localizes, and safely activates hyperlinks from shared UI entry points", async () => {
    const user = userEvent.setup();
    const openWindow = vi.spyOn(window, "open").mockReturnValue(null);
    const { container } = await mount();

    await user.click(within(container).getByRole("menuitem", { name: "Insert" }));
    const insertMenu = within(container).getByRole("menu", { name: "Insert" });
    const insertLink = within(insertMenu).getByRole("menuitem", { name: /^Link/ });
    expect(insertLink.getAttribute("data-command-id")).toBe("insert-hyperlink");
    await user.click(insertLink);
    const dialog = await within(document.body).findByTestId("hyperlink-dialog");
    expect(within(dialog).getByRole("heading", { name: "Insert link" })).toBeTruthy();
    await user.type(within(dialog).getByTestId("hyperlink-display-text"), "Docs");
    await user.type(within(dialog).getByTestId("hyperlink-target"), "example.com/guide");
    await user.type(within(dialog).getByTestId("hyperlink-tooltip"), "Open guide");
    await user.click(within(dialog).getByTestId("hyperlink-save"));
    await waitFor(() => expect(within(document.body).queryByTestId("hyperlink-dialog")).toBeNull());

    
    expect(cell(0, 0)).toMatchObject({
      input: "Docs",
      hyperlink: {
        kind: "external",
        target: "https://example.com/guide",
        display: "Docs",
        tooltip: "Open guide",
      },
    });

    fireEvent.keyDown(within(container).getByTestId("workbook-grid"), { key: "k", ctrlKey: true });
    const shortcutDialog = await within(document.body).findByTestId("hyperlink-dialog");
    expect(within(shortcutDialog).getByRole("heading", { name: "Edit link" })).toBeTruthy();
    fireEvent.keyDown(document, { key: "Escape" });

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "open link");
    const openLinkCommand = within(finder).getByRole("option", { name: /Open link/ });
    expect(openLinkCommand.getAttribute("data-command-id")).toBe("activate-hyperlink");
    fireEvent.keyDown(within(finder).getByTestId("command-finder-input"), { key: "Escape" });

    rightClickCell(container, 0, 0);
    const contextMenu = await within(document.body).findByTestId("workbook-context-menu");
    await user.click(within(contextMenu).getByTestId("workbook-context-hyperlink.open"));
    expect(openWindow).toHaveBeenCalledWith(
      "https://example.com/guide",
      "_blank",
      "noopener,noreferrer",
    );

    act(() => setDisplayLanguage("fr"));
    fireEvent.keyDown(within(container).getByTestId("workbook-grid"), { key: "k", ctrlKey: true });
    const frenchDialog = await within(document.body).findByTestId("hyperlink-dialog");
    expect(within(frenchDialog).getByRole("heading", { name: "Modifier le lien" })).toBeTruthy();
    await user.selectOptions(within(frenchDialog).getByTestId("hyperlink-target-kind"), "email");
    await user.clear(within(frenchDialog).getByTestId("hyperlink-display-text"));
    await user.type(within(frenchDialog).getByTestId("hyperlink-display-text"), "Assistance");
    await user.type(within(frenchDialog).getByTestId("hyperlink-target"), "help@example.com");
    await user.click(within(frenchDialog).getByTestId("hyperlink-save"));
    expect(cell(0, 0)).toMatchObject({
      input: "Assistance",
      hyperlink: { kind: "external", target: "mailto:help@example.com" },
    });
  });
});
