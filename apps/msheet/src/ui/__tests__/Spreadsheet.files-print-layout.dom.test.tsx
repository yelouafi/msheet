// @vitest-environment jsdom

import { describe, expect, it, vi } from "vitest";
import { act, fireEvent, render, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { Spreadsheet } from "../Spreadsheet";
import { parseNativeWorkbook, parseXlsxWorkbook } from "../spreadsheet-file-formats";
import { getSpreadsheetRuntime } from "../../store/spreadsheet-runtime";
import { getSpreadsheetStoreDebugSnapshot } from "../../../tests/spreadsheet-store-debug";
import { getCellData, setCellInput } from "../../test-utils/spreadsheet-test-commands";
import type { PersistedState } from "@msheet/workbook";
import { setDisplayLanguage } from "../../store/display-language-model";
import {
  installSpreadsheetDomTestSetup,
  openAppSubmenu,
  rightClickCell,
} from "./spreadsheet-dom-test-harness";

describe("Spreadsheet DOM interactions: files print layout", () => {
  installSpreadsheetDomTestSetup();
  it("imports CSV files through the toolbar and reports invalid delimited text", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const input = within(container).getByTestId("delimited-text-file-input") as HTMLInputElement;
    const extraRows = Array.from({ length: 18 }, (_, rowOffset) =>
      Array.from({ length: 11 }, (_, colOffset) => `R${rowOffset + 4}C${colOffset + 1}`).join(",")
    ).join("\n");
    const csvFile = new File([
      `Name,Note\n\"Ada\",\"hello, \"\"world\"\"\"\nLinus,\"line 1\nline 2\"\n${extraRows}`,
    ], "sales.csv", { type: "text/csv" });

    await user.click(within(container).getByRole("button", { name: "CSV/TSV import/export" }));
    expect(within(container).getByRole("menu", { name: "CSV/TSV options" })).toBeDefined();
    await user.click(within(container).getByRole("menuitem", { name: "Import CSV/TSV" }));
    expect(within(container).queryByTestId("delimited-text-menu")).toBeNull();

    fireEvent.change(input, { target: { files: [csvFile] } });

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(state.sheets[state.activeSheetId]?.name).toBe("sales");
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Name");
      expect(getCellData(state.activeSheetId, 1, 1)?.input).toBe("hello, \"world\"");
      expect(getCellData(state.activeSheetId, 2, 1)?.input).toBe("line 1\nline 2");
      expect(state.config).toEqual({ rows: 21, cols: 11 });
      expect(getCellData(state.activeSheetId, 20, 10)?.input).toBe("R21C11");
    });

    const invalidFile = new File(["\"unterminated"], "broken.csv", { type: "text/csv" });
    fireEvent.change(input, { target: { files: [invalidFile] } });

    await waitFor(() => {
      expect(within(container).getByTestId("delimited-text-import-error").textContent)
        .toBe("Invalid delimited text.");
    });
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
      const user = userEvent.setup();
      const { container } = render(<Spreadsheet />);

      act(() => {
        setCellInput(0, 0, "10");
        setCellInput(0, 1, "=A1*2");
        setCellInput(1, 0, "hello, \"world\"");
      });

      await user.click(within(container).getByRole("button", { name: "CSV/TSV import/export" }));
      await user.click(within(container).getByRole("menuitem", { name: "Export CSV" }));
      await user.click(within(container).getByRole("button", { name: "CSV/TSV import/export" }));
      await user.click(within(container).getByRole("menuitem", { name: "Export TSV" }));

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
      const { container } = render(<Spreadsheet />);
      const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;

      act(() => {
        setCellInput(0, 0, "Native value");
        setCellInput(0, 1, "=1+2");
      });
      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^Save a Copy/ }));

      expect(clickedDownloads).toEqual([
        { download: "Untitled spreadsheet.msheet", href: "blob:native-0" },
      ]);
      const exportedText = await objectUrls.get("blob:native-0")!.text();
      const exported = parseNativeWorkbook(exportedText);
      const exportedSheetId = exported.state.sheetOrder[0]!;
      expect(exported.state.sheets[exportedSheetId]!.cells["0,0"]?.input).toBe("Native value");

      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^New workbook/ }));
      expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)).toBeUndefined();
      expect(within(container).getByTestId("workbook-name").textContent).toBe("Untitled spreadsheet");

      act(() => setDisplayLanguage("fr"));
      fireEvent.change(input, {
        target: {
          files: [new File([exportedText], "Quarterly plan.msheet", {
            type: "application/vnd.msheet+json",
          })],
        },
      });

      await waitFor(() => {
        const snapshot = getSpreadsheetStoreDebugSnapshot();
        expect(getCellData(snapshot.activeSheetId, 0, 0)?.input).toBe("Native value");
        expect(snapshot.displayLanguage).toBe("fr");
        expect(within(container).getByTestId("workbook-name").textContent).toBe("Quarterly plan");
      });
      expect(localStorage.getItem("msheet-workbook-file-name")).toBe("Quarterly plan.msheet");
      const recovery = JSON.parse(localStorage.getItem("msheet-data") ?? "null") as PersistedState;
      expect(recovery.sheets[recovery.sheetOrder[0]!]!.cells["0,0"]?.input).toBe("Native value");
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
    const { container } = render(<Spreadsheet />);
    const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;
    act(() => setCellInput(0, 0, "Keep me"));
    const runtimeId = getSpreadsheetRuntime().id;

    fireEvent.change(input, {
      target: {
        files: [new File(["{"], "broken.msheet", { type: "application/vnd.msheet+json" })],
      },
    });

    await waitFor(() => {
      expect(within(container).getByText(
        "Could not open workbook: The file is not valid JSON.",
      )).toBeTruthy();
    });
    expect(getSpreadsheetRuntime().id).toBe(runtimeId);
    expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)?.input).toBe("Keep me");
    expect(localStorage.getItem("msheet-workbook-file-name")).toBeNull();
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
      const { container } = render(<Spreadsheet />);
      const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;
      act(() => {
        setCellInput(0, 0, "XLSX value");
        setCellInput(0, 1, "=1+2");
        setCellInput(1, 0, "Keep");
        setCellInput(2, 0, "Drop");
        const { engine, session } = getSpreadsheetRuntime();
        const sheetId = session.getState().activeSheetId;
        engine.setSheetTabColor(sheetId, "#7c3aed");
        engine.defineNamedRange("ExportedName", {
          sheetId,
          start: { row: 0, col: 0 },
          end: { row: 0, col: 1 },
        });
        engine.formatCells(
          sheetId,
          [{ row: 0, col: 0 }],
          { wrapStyle: "clip" },
        );
        engine.applyRangeFilter(sheetId, {
          topLeft: { row: 0, col: 0 },
          bottomRight: { row: 2, col: 1 },
        }, { 0: { type: "equals", value: "Keep" } });
        engine.groupRows(sheetId, 3, 2);
        engine.groupColumns(sheetId, 2, 2);
        engine.setOutlineGroupCollapsed(
          sheetId,
          "row",
          engine.getOutlineGroups(sheetId, "row")[0]!.id,
          true,
        );
      });

      const downloadMenu = openAppSubmenu(container, "File", "Download");
      await user.click(within(downloadMenu).getByRole("menuitem", { name: "Download as XLSX" }));
      await waitFor(() => expect(clickedDownloads).toEqual([
        { download: "Untitled spreadsheet.xlsx", href: "blob:xlsx-0" },
      ]));
      await waitFor(() => {
        expect(within(container).getByText(
          "Downloaded Untitled spreadsheet.xlsx (1 compatibility warning(s))",
        )).toBeTruthy();
      });
      const warningDetails = within(container).getByTestId("xlsx-warning-details");
      await user.click(within(warningDetails).getByText("Compatibility details (1)"));
      expect(within(warningDetails).getByText(
        "Sheet1: Clip text behavior is exported as ordinary unwrapped text.",
      )).toBeTruthy();

      const exportedBlob = objectUrls.get("blob:xlsx-0")!;
      expect(exportedBlob.type).toBe(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
      const parsed = await parseXlsxWorkbook(await exportedBlob.arrayBuffer());
      const exportedSheetId = parsed.state.sheetOrder[0]!;
      expect(parsed.state.sheets[exportedSheetId]!.cells["0,0"]?.input).toBe("XLSX value");
      expect(parsed.state.namedRanges?.EXPORTEDNAME).toMatchObject({
        name: "ExportedName",
        sheetId: exportedSheetId,
      });
      expect(parsed.state.sheets[exportedSheetId]!.filters).toMatchObject({
        criteria: { 0: { type: "equals", value: "Keep" } },
      });
      expect(parsed.state.sheets[exportedSheetId]!.rowGroups).toMatchObject([
        { start: 3, end: 4, collapsed: true },
      ]);
      expect(parsed.state.sheets[exportedSheetId]!.columnGroups).toMatchObject([
        { start: 2, end: 3, collapsed: false },
      ]);
      expect(parsed.state.sheets[exportedSheetId]!.tabColor).toBe("#7c3aed");

      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^New workbook/ }));
      fireEvent.change(input, {
        target: {
          files: [new File([exportedBlob], "Quarterly plan.xlsx", {
            type: exportedBlob.type,
          })],
        },
      });

      await waitFor(() => {
        const snapshot = getSpreadsheetStoreDebugSnapshot();
        expect(getCellData(snapshot.activeSheetId, 0, 0)?.input).toBe("XLSX value");
        expect(getCellData(snapshot.activeSheetId, 0, 1)?.input).toBe("=1+2");
        expect(snapshot.sheets[snapshot.activeSheetId]!.filters).toMatchObject({
          criteria: { 0: { type: "equals", value: "Keep" } },
        });
        expect(snapshot.sheets[snapshot.activeSheetId]!.rowGroups).toMatchObject([
          { start: 3, end: 4, collapsed: true },
        ]);
        expect(snapshot.sheets[snapshot.activeSheetId]!.tabColor).toBe("#7c3aed");
        expect(within(container).getByTestId("workbook-name").textContent).toBe("Quarterly plan");
      });
      expect(localStorage.getItem("msheet-workbook-file-name")).toBe("Quarterly plan.xlsx");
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
    const { container } = render(<Spreadsheet />);
    const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;
    act(() => setCellInput(0, 0, "Keep XLSX state"));
    const runtimeId = getSpreadsheetRuntime().id;

    fireEvent.change(input, {
      target: {
        files: [new File(["not a workbook"], "broken.xlsx", {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })],
      },
    });

    await waitFor(() => {
      expect(within(container).getByText(
        "Could not open XLSX workbook: The file is not a valid XLSX workbook.",
      )).toBeTruthy();
    });
    expect(getSpreadsheetRuntime().id).toBe(runtimeId);
    expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)?.input)
      .toBe("Keep XLSX state");
  });

  it("authors, edits, localizes, and safely activates hyperlinks from shared UI entry points", async () => {
    const user = userEvent.setup();
    const openWindow = vi.spyOn(window, "open").mockReturnValue(null);
    const { container } = render(<Spreadsheet />);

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

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Docs",
      hyperlink: {
        kind: "external",
        target: "https://example.com/guide",
        display: "Docs",
        tooltip: "Open guide",
      },
    });

    fireEvent.keyDown(document, { key: "k", ctrlKey: true });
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
    const contextMenu = within(document.body).getByTestId("grid-context-menu");
    await user.click(within(contextMenu).getByTestId("grid-context-menu-activate-hyperlink"));
    expect(openWindow).toHaveBeenCalledWith(
      "https://example.com/guide",
      "_blank",
      "noopener,noreferrer",
    );

    act(() => setDisplayLanguage("fr"));
    fireEvent.keyDown(document, { key: "k", ctrlKey: true });
    const frenchDialog = await within(document.body).findByTestId("hyperlink-dialog");
    expect(within(frenchDialog).getByRole("heading", { name: "Modifier le lien" })).toBeTruthy();
    await user.selectOptions(within(frenchDialog).getByTestId("hyperlink-target-kind"), "email");
    await user.clear(within(frenchDialog).getByTestId("hyperlink-display-text"));
    await user.type(within(frenchDialog).getByTestId("hyperlink-display-text"), "Assistance");
    await user.type(within(frenchDialog).getByTestId("hyperlink-target"), "help@example.com");
    await user.click(within(frenchDialog).getByTestId("hyperlink-save"));
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Assistance",
      hyperlink: { kind: "external", target: "mailto:help@example.com" },
    });
  });
});
