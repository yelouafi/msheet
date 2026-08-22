// @vitest-environment jsdom

import { describe, expect, it, vi } from "vitest";
import { act, fireEvent, render, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { Spreadsheet } from "../Spreadsheet";
import { resetSpreadsheetStore } from "../../store/spreadsheet-store";
import { getSpreadsheetRuntime } from "../../store/spreadsheet-runtime";
import { getSpreadsheetStoreDebugSnapshot } from "../../../tests/spreadsheet-store-debug";
import { copy as copyClipboard, getActiveSheet, getCellData, redo, undo, setActiveCell, setCellInput, setSettings, setSelection, startEditing } from "../../test-utils/spreadsheet-test-commands";
import { DISPLAY_FORMAT_PERCENT_VALUE } from "@msheet/session";
import { unwrapCellValue } from "../../test-utils/cell-values";
import { setDisplayLanguage } from "../../store/display-language-model";
import { getShowFormulaBar } from "../formula-bar-visibility-model";
import { getShowFormulas } from "../show-formulas-model";
import { getShowHeadings } from "../worksheet-headings-visibility-model";
import { getWorksheetViewMode } from "../worksheet-view-mode-model";
import { getLatestUiFeedback } from "../../ui-feedback";
import {
  addSheet,
  clickCellWithChrome,
  createAutomaticPivot,
  createCanvasOperationView,
  defineNamedRange,
  findLastCanvasTextOperation,
  formatSelectedCells,
  getColumnHeaderCanvas,
  getCurrentCanvasTextOperations,
  getFormulaBarInput,
  getGrid,
  getGridCanvas,
  getListCondition,
  installSpreadsheetDomTestSetup,
  mockGridLayout,
  openAppSubmenu,
  rightClickCell,
  setActiveSheet,
} from "./spreadsheet-dom-test-harness";

describe("Spreadsheet DOM interactions: shell validation", () => {
  installSpreadsheetDomTestSetup();
it("uses the renderer viewport instead of DOM scroll/header shell elements", () => {
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    expect(grid.className).toContain("overflow-hidden");
    expect(within(container).getByTestId("grid-viewport-canvas")).toBeInstanceOf(HTMLCanvasElement);
    expect(within(container).queryByTestId("grid-scroll-sizer")).toBeNull();
    expect(within(container).queryByTestId("column-header-row")).toBeNull();
    expect(within(container).queryByTestId("row-header-column")).toBeNull();
    expect(within(container).queryByTestId("corner-header-hitbox")).toBeNull();
  });

  it("shows spreadsheet-style selection summaries in the status bar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "10");
      setCellInput(1, 0, "20");
      setCellInput(2, 0, "North");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    const statusBar = within(container).getByTestId("status-bar");
    await waitFor(() => {
      expect(statusBar.textContent).toContain("Count Nonblank: 3");
      expect(statusBar.textContent).toContain("Average: 15");
      expect(statusBar.textContent).toContain("Sum: 30");
    });

    const trigger = within(statusBar).getByTestId("status-primary-summary");
    await user.click(trigger);
    const picker = within(statusBar).getByRole("menu", { name: "Choose primary calculation" });
    expect(within(picker).getAllByRole("menuitemradio")).toHaveLength(6);
    expect(within(picker).getAllByRole("menuitemcheckbox")).toHaveLength(6);
    expect(within(picker).getByRole("menuitemradio", { name: "Minimum: 10" })).toBeTruthy();
    expect(within(picker).getByRole("menuitemradio", { name: "Maximum: 20" })).toBeTruthy();

    await user.keyboard("{Escape}");
    expect(within(statusBar).queryByRole("menu", { name: "Choose primary calculation" }))
      .toBeNull();
    expect(document.activeElement).toBe(trigger);
  });

  it("configures and persists the primary and visible status summaries", async () => {
    const user = userEvent.setup();
    const firstRender = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "10");
      setCellInput(1, 0, "20");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    const statusBar = within(firstRender.container).getByTestId("status-bar");
    const primary = within(statusBar).getByTestId("status-primary-summary");
    await waitFor(() => expect(primary.textContent).toBe("Sum: 30"));
    await user.click(primary);
    await user.click(within(statusBar).getByRole("menuitemradio", { name: "Maximum: 20" }));
    expect(primary.textContent).toBe("Maximum: 20");

    await user.click(primary);
    await user.click(within(statusBar).getByRole("menuitemcheckbox", { name: "Average" }));
    expect(within(statusBar).queryByText("Average: 15")).toBeNull();
    expect(JSON.parse(localStorage.getItem("msheet-status-bar-preferences") ?? "null"))
      .toEqual({
        primarySummary: "maximum",
        visibleSummaries: ["countNonBlank", "sum", "maximum"],
      });

    firstRender.unmount();
    const secondRender = render(<Spreadsheet />);
    await waitFor(() => {
      expect(within(secondRender.container).getByTestId("status-primary-summary").textContent)
        .toBe("Maximum: 20");
    });
  });

  it("formats status summaries with the spreadsheet locale", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, locale: "fr-FR" });
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "1234,5");
      setCellInput(1, 0, "1000");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await waitFor(() => {
      expect(within(container).getByTestId("status-primary-summary").textContent)
        .toBe(`Sum: ${new Intl.NumberFormat("fr-FR").format(2234.5)}`);
    });
  });

  it("formats status aggregates with a shared workbook number format", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "0.125");
      setCellInput(1, 0, "0.375");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ displayFormat: "0.00%" });
    });

    const statusBar = within(container).getByTestId("status-bar");
    await waitFor(() => {
      expect(within(statusBar).getByTestId("status-primary-summary").textContent)
        .toBe("Sum: 50.00%");
      expect(statusBar.textContent).toContain("Average: 25.00%");
      expect(statusBar.textContent).toContain("Count Nonblank: 2");
    });
  });

  it("zooms the renderer from status-bar controls", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const statusBar = within(container).getByTestId("status-bar");

    expect(within(statusBar).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
      .toBe("100%");
    await user.click(within(statusBar).getByRole("button", { name: "Zoom in" }));

    await waitFor(() => {
      expect(within(statusBar).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
        .toBe("110%");
      expect(Number.parseFloat(within(container).getByTestId("grid-interaction-layer").style.top))
        .toBeCloseTo(26.4);
      expect(Number.parseFloat(within(container).getByTestId("grid-interaction-layer").style.left))
        .toBeCloseTo(55);
    });

    await user.click(within(statusBar).getByRole("button", { name: "Reset zoom to 100%" }));
    await waitFor(() => {
      expect(within(container).getByTestId("grid-interaction-layer").style.top).toBe("24px");
    });
  });

  it("exposes toolbar groups and keyboard arrow navigation", async () => {
    const { container } = render(<Spreadsheet />);
    const toolbar = within(container).getByRole("toolbar", { name: "Spreadsheet toolbar" });
    expect(within(toolbar).getByRole("group", { name: "History and clipboard" })).toBeTruthy();
    expect(within(toolbar).getByRole("group", { name: "Number and font" })).toBeTruthy();

    const undoButton = within(toolbar).getByRole("button", { name: "Undo (Ctrl+Z)" });
    undoButton.focus();
    fireEvent.keyDown(undoButton, { key: "ArrowRight" });
    expect(within(toolbar).getByRole("button", { name: "Redo (Ctrl+Shift+Z)" }))
      .toBe(document.activeElement);
  });

  it("progressively condenses the toolbar from measured content width", async () => {
    let notifyResize = () => {};
    class ToolbarResizeObserver {
      private readonly callback: ResizeObserverCallback;

      constructor(callback: ResizeObserverCallback) {
        this.callback = callback;
        notifyResize = () => this.callback([], this as unknown as ResizeObserver);
      }

      observe() {}
      unobserve() {}
      disconnect() {}
    }
    vi.stubGlobal("ResizeObserver", ToolbarResizeObserver);

    const { container } = render(<Spreadsheet />);
    const toolbar = within(container).getByRole("toolbar", { name: "Spreadsheet toolbar" });
    const content = within(toolbar).getByTestId("toolbar-content");
    let availableWidth = 1_400;

    Object.defineProperties(content, {
      clientWidth: {
        configurable: true,
        get: () => availableWidth,
      },
      scrollWidth: {
        configurable: true,
        get: () => {
          switch (toolbar.getAttribute("data-layout-mode")) {
            case "full":
              return 1_900;
            case "compact":
              return 980;
            default:
              return 700;
          }
        },
      },
    });

    act(() => notifyResize());
    await waitFor(() => expect(toolbar.getAttribute("data-layout-mode")).toBe("compact"));
    expect(within(toolbar).getByRole("button", { name: "Search commands (Alt+/)" }))
      .toBeTruthy();

    availableWidth = 760;
    act(() => notifyResize());
    await waitFor(() => expect(toolbar.getAttribute("data-layout-mode")).toBe("condensed"));
    expect(within(toolbar).queryByRole("button", { name: /Current font/ })).toBeNull();
    expect(within(toolbar).getByRole("button", { name: "More tools" })).toBeTruthy();

    availableWidth = 2_000;
    act(() => notifyResize());
    await waitFor(() => expect(toolbar.getAttribute("data-layout-mode")).toBe("full"));
  });

  it("exposes desktop application menus with keyboard navigation", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const menubar = within(container).getByRole("menubar", { name: "Application menus" });
    const triggers = ["File", "Edit", "View", "Insert", "Format", "Data"].map((name) => (
      within(menubar).getByRole("menuitem", { name })
    ));
    expect(triggers).toHaveLength(6);

    triggers[0]?.focus();
    fireEvent.keyDown(triggers[0]!, { key: "ArrowRight" });
    expect(triggers[1]).toBe(document.activeElement);
    fireEvent.keyDown(triggers[1]!, { key: "ArrowDown" });

    const editMenu = within(menubar).getByRole("menu", { name: "Edit" });
    const undoCommand = within(editMenu).getByRole("menuitem", { name: /Undo/ });
    expect(undoCommand).toBe(document.activeElement);
    expect(undoCommand.querySelector('[data-menu-icon-kind="icon"] svg')).toBeTruthy();
    fireEvent.keyDown(document.activeElement!, { key: "Escape" });
    await waitFor(() => {
      expect(within(menubar).queryByRole("menu", { name: "Edit" })).toBeNull();
      expect(triggers[1]).toBe(document.activeElement);
    });

    await user.click(triggers[3]!);
    const insertMenu = within(menubar).getByRole("menu", { name: "Insert" });
    const rowsSubmenu = within(insertMenu).getByRole("menuitem", { name: "Rows" });
    expect(rowsSubmenu.querySelector('[data-menu-icon-kind="icon"] svg')).toBeTruthy();
    await user.click(rowsSubmenu);
    const rowsMenu = within(document.body).getByRole("menu", { name: "Rows" });
    expect(
      within(rowsMenu).getByRole("menuitem", { name: "Insert rows above" })
        .getAttribute("data-command-id"),
    ).toBe("insert-rows-above");
  });

  it("groups formatting commands into focused submenus backed by toolbar commands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    act(() => {
      setCellInput(0, 0, "0.25");
      setActiveCell({ row: 0, col: 0 });
    });

    const numberMenu = openAppSubmenu(container, "Format", "Number");
    expect(within(numberMenu).getByRole("menuitemradio", { name: "Automatic" })
      .querySelector('[data-menu-icon-kind="check"] svg')).toBeTruthy();
    const percent = within(numberMenu).getByRole("menuitemradio", { name: "Percent" });
    expect(percent.getAttribute("data-command-id")).toBe("format-number-percent");
    await user.click(percent);
    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)?.format?.displayFormat)
        .toBe(DISPLAY_FORMAT_PERCENT_VALUE);
    });

    const fontSizeMenu = openAppSubmenu(container, "Format", "Font size");
    const size18 = within(fontSizeMenu).getByRole("menuitemradio", { name: "18" });
    expect(size18.getAttribute("data-command-id")).toBe("format-font-size-18");
    expect(size18.querySelector('[data-menu-icon-kind="empty"]')?.childElementCount).toBe(0);
    await user.click(size18);
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.format?.fontSize).toBe(18));

    const alignmentMenu = openAppSubmenu(container, "Format", "Alignment");
    await user.click(within(alignmentMenu).getByRole("menuitemcheckbox", {
      name: "Align Center",
    }));
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.format?.align).toBe("center"));

    const wrappingMenu = openAppSubmenu(container, "Format", "Text wrapping");
    await user.click(within(wrappingMenu).getByRole("menuitemcheckbox", { name: "Wrap" }));
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.format?.wrapStyle).toBe("wrap"));
  });

  it("shares the named-range manager across Data, command finder, dialog commands, and history", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    act(() => setSelection({ row: 1, col: 1 }, { row: 2, col: 2 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    const dataMenu = within(container).getByRole("menu", { name: "Data" });
    const managerCommand = within(dataMenu).getByRole("menuitem", {
      name: "Named Range Manager",
    });
    expect(managerCommand.getAttribute("data-command-id")).toBe("named-range-manager");
    await user.click(managerCommand);

    let dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    const nameInput = within(dialog).getByTestId("named-range-name") as HTMLInputElement;
    const referenceInput = within(dialog).getByTestId("named-range-reference") as HTMLInputElement;
    const scopeInput = within(dialog).getByTestId("named-range-scope") as HTMLSelectElement;
    const commentInput = within(dialog).getByTestId("named-range-comment") as HTMLTextAreaElement;
    expect(referenceInput.value).toBe("='Sheet1'!$B$2:$C$3");
    expect(scopeInput.disabled).toBe(false);
    await user.type(nameInput, "LocalBlock");
    await user.type(commentInput, "Planning block");
    await user.selectOptions(
      within(dialog).getByTestId("named-range-scope"),
      `worksheet:${sheetId}`,
    );
    await user.click(within(dialog).getByTestId("named-range-save"));

    await waitFor(() => {
      expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items[0]).toMatchObject({
        name: "LocalBlock",
        reference: "='Sheet1'!$B$2:$C$3",
        scope: { kind: "worksheet", sheetId },
        comment: "Planning block",
      });
      expect(within(dialog).getByText("LocalBlock")).toBeTruthy();
      expect(scopeInput.disabled).toBe(true);
    });

    await user.clear(referenceInput);
    await user.type(referenceInput, "='Sheet1'!$D$4");
    await user.click(within(dialog).getByTestId("named-range-save"));
    await waitFor(() => {
      expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items[0]?.reference)
        .toBe("='Sheet1'!$D$4");
    });

    await user.click(within(dialog).getByTestId("named-range-navigate"));
    await waitFor(() => {
      expect(getSpreadsheetRuntime().session.getState().selection.activeCell)
        .toEqual({ row: 3, col: 3 });
      expect(within(document.body).queryByRole("dialog", { name: "Named Range Manager" }))
        .toBeNull();
    });

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "named range manager");
    const finderCommand = within(finder).getByRole("option", { name: /Named Range Manager/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("named-range-manager");
    await user.click(finderCommand);
    dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    await user.click(within(dialog).getByRole("button", { name: "Delete" }));
    expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items).toEqual([]);

    act(() => undo());
    expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items[0]?.name)
      .toBe("LocalBlock");
    act(() => redo());
    expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items).toEqual([]);
  });

  it("audits, filters, sorts, and batch-deletes defined and table names", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;
    act(() => {
      runtime.engine.setCellInput(sheetId, 0, 0, "Region");
      runtime.engine.setCellInput(sheetId, 1, 0, "East");
      runtime.engine.createTableFromRange(sheetId, {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 1, col: 0 },
      }, { name: "SalesTable" });
      runtime.engine.defineNamedFormula("TaxRate", {
        refersTo: "=0.2",
        baseSheetId: sheetId,
        comment: "FY26 planning rate",
      });
      runtime.engine.defineNamedRange("FirstName", {
        sheetId,
        start: { row: 0, col: 0 },
      });
      runtime.engine.defineNamedRange("SecondName", {
        sheetId,
        start: { row: 1, col: 0 },
      });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", {
      name: "Named Range Manager",
    }));
    const dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    const filter = within(dialog).getByTestId("named-range-filter");

    await user.selectOptions(filter, "tables");
    expect(within(dialog).getAllByTestId("named-range-row")).toHaveLength(1);
    await user.click(within(dialog).getByTestId("named-range-row"));
    expect(within(dialog).getByText(
      "You can rename this table here; its range is managed from the table tools.",
    )).toBeTruthy();
    expect((within(dialog).getByTestId("named-range-value") as HTMLInputElement).value)
      .toBe("{...}");
    expect((within(dialog).getByTestId("named-range-name") as HTMLInputElement).disabled)
      .toBe(false);
    expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).disabled)
      .toBe(true);
    await user.clear(within(dialog).getByTestId("named-range-name"));
    await user.type(within(dialog).getByTestId("named-range-name"), "RevenueTable");
    await user.click(within(dialog).getByTestId("named-range-save"));
    expect(runtime.engine.getTable("RevenueTable")?.name).toBe("RevenueTable");

    await user.selectOptions(filter, "defined");
    const rows = within(dialog).getAllByTestId("named-range-row");
    const taxRow = rows.find((row) => row.textContent?.includes("TaxRate"));
    expect(taxRow).toBeTruthy();
    await user.click(taxRow!);
    expect((within(dialog).getByTestId("named-range-value") as HTMLInputElement).value).toBe("0.2");
    expect((within(dialog).getByTestId("named-range-comment") as HTMLTextAreaElement).value)
      .toBe("FY26 planning rate");
    await user.click(within(dialog).getByRole("button", { name: "Value" }));

    const definedRows = within(dialog).getAllByTestId("named-range-row");
    const firstRow = definedRows.find((row) => row.textContent?.includes("FirstName"));
    const secondRow = definedRows.find((row) => row.textContent?.includes("SecondName"));
    await user.click(firstRow!);
    const firstCheckbox = within(firstRow!.parentElement!).getByRole("checkbox");
    await user.click(firstCheckbox);
    expect((within(dialog).getByRole("button", { name: "Delete" }) as HTMLButtonElement).disabled)
      .toBe(true);
    expect(runtime.engine.getNamedRange("FirstName")).toBeTruthy();
    await user.click(firstCheckbox);
    await user.click(within(secondRow!.parentElement!).getByRole("checkbox"));
    await user.click(within(dialog).getByRole("button", { name: "Delete" }));
    expect(runtime.engine.getNamedRange("FirstName")).toBeUndefined();
    expect(runtime.engine.getNamedRange("SecondName")).toBeUndefined();
  });

  it("drafts a cross-sheet named-range reference until Done and restores on Done, Cancel, or Escape", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const originalSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    let sourceSheetId = "";
    act(() => {
      addSheet();
      sourceSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
      setActiveSheet(originalSheetId);
      setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", {
      name: "Named Range Manager",
    }));

    const dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    await user.click(within(dialog).getByTestId("named-range-reference-pick"));
    expect(within(dialog).getByTestId("named-range-reference").getAttribute("data-picking"))
      .toBe("true");
    expect(within(dialog).getByText(
      "Select a cell or range on any sheet, then choose OK.",
    )).toBeTruthy();

    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 3, col: 3 }, { row: 4, col: 4 });
    });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$D$4:$E$5");
    });
    act(() => {
      setActiveSheet(originalSheetId);
      setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet1'!$B$2:$C$3");
    });
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 3, col: 3 }, { row: 4, col: 4 });
    });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$D$4:$E$5");
    });
    fireEvent.mouseUp(document.body);
    expect(within(dialog).getByTestId("named-range-reference").getAttribute("data-picking"))
      .toBe("true");
    expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(sourceSheetId);

    await user.click(within(dialog).getByTestId("named-range-reference-done"));

    await waitFor(() => {
      expect(within(dialog).getByTestId("named-range-reference").getAttribute("data-picking"))
        .toBe("false");
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$D$4:$E$5");
      expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(originalSheetId);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell)
        .toEqual({ row: 1, col: 1 });
    });

    await user.click(within(dialog).getByTestId("named-range-reference-pick"));
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 5, col: 5 }, { row: 6, col: 6 });
    });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$F$6:$G$7");
    });
    await user.click(within(dialog).getByTestId("named-range-reference-cancel"));
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$D$4:$E$5");
      expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(originalSheetId);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell)
        .toEqual({ row: 1, col: 1 });
    });

    await user.click(within(dialog).getByTestId("named-range-reference-pick"));
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 7, col: 7 }, { row: 7, col: 7 });
    });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$H$8");
    });
    fireEvent.keyDown(document, { key: "Escape" });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$D$4:$E$5");
      expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(originalSheetId);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell)
        .toEqual({ row: 1, col: 1 });
    });

    await user.type(within(dialog).getByTestId("named-range-name"), "PickedBlock");
    await user.click(within(dialog).getByTestId("named-range-save"));
    expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items[0]).toMatchObject({
      name: "PickedBlock",
      reference: "='Sheet2'!$D$4:$E$5",
    });
  });

  it("restores the pre-pick selection when the named-range manager unmounts", async () => {
    const user = userEvent.setup();
    const { container, unmount } = render(<Spreadsheet />);
    const originalSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    let sourceSheetId = "";
    act(() => {
      addSheet();
      sourceSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
      setActiveSheet(originalSheetId);
      setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", {
      name: "Named Range Manager",
    }));
    const dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    await user.click(within(dialog).getByTestId("named-range-reference-pick"));
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 4, col: 4 }, { row: 5, col: 5 });
    });

    unmount();

    expect(getSpreadsheetRuntime().session.getState()).toMatchObject({
      activeSheetId: originalSheetId,
      selection: {
        activeCell: { row: 1, col: 1 },
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 2 } }],
      },
    });
  });

  it("renders named-range validation errors in the active display language", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", {
      name: "Named Range Manager",
    }));
    const dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });

    act(() => setDisplayLanguage("fr"));
    await user.type(within(dialog).getByTestId("named-range-name"), "RC");
    await user.click(within(dialog).getByTestId("named-range-save"));

    await waitFor(() => {
      expect(within(dialog).getByTestId("named-range-error").textContent)
        .toContain("Utilisez un nom commençant par une lettre");
      expect(within(dialog).getByTestId("named-range-name").getAttribute("aria-invalid"))
        .toBe("true");
    });
  });

  it("keeps generated named ranges inspectable while disabling mutation controls", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();

    act(() => {
      [
        ["Region", "Sales"],
        ["East", "20"],
        ["West", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => setCellInput(rowIndex, colIndex, value));
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      const region = runtime.engine.getPivotTableResultState(created.pivotTable.id)?.region;
      if (!region) throw new Error("Expected a generated PivotTable region");
      runtime.session.selection.setRange(region.range.start, region.range.end);
      if (!runtime.session.goTo.defineNamedRange("PivotReport")) {
        throw new Error("Expected generated named-range creation");
      }
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", {
      name: "Named Range Manager",
    }));
    const dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    const nameInput = within(dialog).getByTestId("named-range-name") as HTMLInputElement;
    const scopeInput = within(dialog).getByTestId("named-range-scope") as HTMLSelectElement;
    const referenceInput = within(dialog).getByTestId("named-range-reference") as HTMLInputElement;
    const referencePickButton = within(dialog).getByTestId("named-range-reference-pick") as HTMLButtonElement;
    const deleteButton = within(dialog).getByRole("button", { name: "Delete" }) as HTMLButtonElement;
    const saveButton = within(dialog).getByTestId("named-range-save") as HTMLButtonElement;
    const navigateButton = within(dialog).getByTestId("named-range-navigate") as HTMLButtonElement;

    expect(nameInput.value).toBe("PivotReport");
    expect(nameInput.disabled).toBe(true);
    expect(scopeInput.disabled).toBe(true);
    expect(referenceInput.disabled).toBe(true);
    expect(referencePickButton.disabled).toBe(true);
    expect(referencePickButton.getAttribute("aria-pressed")).toBe("false");
    expect(referenceInput.parentElement?.className).toContain("bg-gray-100");
    expect(referenceInput.parentElement?.className).not.toContain("bg-white");
    expect(deleteButton.disabled).toBe(true);
    expect(saveButton.disabled).toBe(true);
    expect(navigateButton.disabled).toBe(false);
    expect(within(dialog).getByText(
      "This name is managed by a generated report and cannot be edited here.",
    )).toBeTruthy();
  });

  it("shares editable formula suggestions across menu and toolbar entry points", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      setCellInput(0, 0, "10");
      setCellInput(1, 0, "20");
      setActiveCell({ row: 2, col: 0 });
    });
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;

    fireEvent.keyDown(document, { key: "≠", code: "Equal", altKey: true });
    let editor = await within(grid).findByRole("textbox", { name: "Cell editor" }) as HTMLTextAreaElement;
    expect(editor.value).toBe("=SUM(A1:A2)");
    fireEvent.keyDown(editor, { key: "Escape" });
    await waitFor(() => expect(within(grid).queryByRole("textbox", { name: "Cell editor" })).toBeNull());

    await user.click(within(container).getByRole("menuitem", { name: "Insert" }));
    const insertMenu = within(container).getByRole("menu", { name: "Insert" });
    await user.click(within(insertMenu).getByRole("menuitem", { name: "Function" }));
    const functionMenu = within(document.body).getByRole("menu", { name: "Function" });
    const countCommand = within(functionMenu).getByRole("menuitem", { name: "Count" });
    expect(countCommand.getAttribute("data-command-id")).toBe("formula-suggestion-count");
    expect(within(functionMenu).getByRole("menuitem", { name: /AutoSum/ }).textContent)
      .toContain("Alt+=");
    await user.click(countCommand);

    editor = await within(grid).findByRole("textbox", { name: "Cell editor" }) as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.value).toBe("=COUNT(A1:A2)");
      expect(getFormulaBarInput(container).value).toBe("=COUNT(A1:A2)");
      expect(document.activeElement).toBe(editor);
    });
    expect(getCellData(sheetId, 2, 0)).toBeUndefined();
    fireEvent.keyDown(editor, { key: "Escape" });
    await waitFor(() => expect(within(grid).queryByRole("textbox", { name: "Cell editor" })).toBeNull());
    expect(getSpreadsheetRuntime().session.getState().selection.activeCell)
      .toEqual({ row: 2, col: 0 });

    const autoSum = within(container).getByRole("button", { name: "AutoSum (Alt+=)" });
    expect(autoSum.getAttribute("data-command-id")).toBe("formula-suggestion-sum");
    const optionsTrigger = within(container).getByRole("button", { name: "AutoSum options" });
    await user.click(optionsTrigger);
    let suggestionMenu = within(container).getByTestId("toolbar-formula-suggestion-menu");
    await waitFor(() => {
      expect(within(suggestionMenu).getByRole("menuitem", { name: "AutoSum" }))
        .toBe(document.activeElement);
    });
    fireEvent.keyDown(document.activeElement!, { key: "End" });
    expect(within(suggestionMenu).getByRole("menuitem", { name: "Max" }))
      .toBe(document.activeElement);
    fireEvent.keyDown(document.activeElement!, { key: "Home" });
    expect(within(suggestionMenu).getByRole("menuitem", { name: "AutoSum" }))
      .toBe(document.activeElement);
    fireEvent.keyDown(document.activeElement!, { key: "Escape" });
    await waitFor(() => {
      expect(within(container).queryByTestId("toolbar-formula-suggestion-menu")).toBeNull();
      expect(optionsTrigger).toBe(document.activeElement);
    });

    fireEvent.keyDown(optionsTrigger, { key: "ArrowDown" });
    suggestionMenu = await within(container).findByTestId("toolbar-formula-suggestion-menu");
    await waitFor(() => {
      expect(within(suggestionMenu).getByRole("menuitem", { name: "AutoSum" }))
        .toBe(document.activeElement);
    });
    fireEvent.keyDown(document.activeElement!, { key: "ArrowDown" });
    expect(within(suggestionMenu).getByRole("menuitem", { name: "Average" }))
      .toBe(document.activeElement);
    fireEvent.keyDown(document.activeElement!, { key: "Enter" });

    editor = await within(grid).findByRole("textbox", { name: "Cell editor" }) as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.value).toBe("=AVERAGE(A1:A2)");
      expect(document.activeElement).toBe(editor);
    });

    const formulaBar = getFormulaBarInput(container);
    await user.click(formulaBar);
    fireEvent.change(formulaBar, {
      target: {
        value: "=MAX(A1:A2)",
        selectionStart: 11,
        selectionEnd: 11,
      },
    });
    await waitFor(() => expect(editor.value).toBe("=MAX(A1:A2)"));
    fireEvent.keyDown(formulaBar, { key: "Enter" });

    await waitFor(() => {
      expect(within(grid).queryByRole("textbox", { name: "Cell editor" })).toBeNull();
      expect(getCellData(sheetId, 2, 0)).toMatchObject({
        input: "=MAX(A1:A2)",
        value: { kind: "number", value: 20 },
      });
    });

    act(() => undo());
    expect(getCellData(sheetId, 2, 0)).toBeUndefined();
    act(() => redo());
    expect(getCellData(sheetId, 2, 0)?.input).toBe("=MAX(A1:A2)");
  });

  it("shares fill commands across shortcuts, menus, command finder, dialog, and context menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;

    expect(fireEvent.keyDown(grid, { key: "d", ctrlKey: true })).toBe(false);
    expect(fireEvent.keyDown(grid, { key: "r", ctrlKey: true })).toBe(false);

    act(() => {
      setCellInput(0, 0, "5");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });
    fireEvent.keyDown(grid, { key: "d", ctrlKey: true });
    await waitFor(() => expect(unwrapCellValue(getCellData(sheetId, 2, 0)?.value ?? null)).toBe(5));

    act(() => {
      setCellInput(0, 1, "7");
      setSelection({ row: 0, col: 1 }, { row: 0, col: 3 });
    });
    fireEvent.keyDown(grid, { key: "r", ctrlKey: true });
    await waitFor(() => expect(unwrapCellValue(getCellData(sheetId, 0, 3)?.value ?? null)).toBe(7));

    await user.click(within(container).getByRole("menuitem", { name: "Edit" }));
    let editMenu = within(container).getByRole("menu", { name: "Edit" });
    await user.click(within(editMenu).getByRole("menuitem", { name: "Fill" }));
    const fillMenu = within(document.body).getByRole("menu", { name: "Fill" });
    const fillDown = within(fillMenu).getByRole("menuitem", { name: /Fill down/ });
    expect(fillDown.getAttribute("data-command-id")).toBe("fill-down");
    expect(fillDown.textContent).toContain("Ctrl+D");
    expect(within(fillMenu).getByRole("menuitem", { name: /Fill right/ }).textContent)
      .toContain("Ctrl+R");
    await user.keyboard("{Escape}");

    act(() => {
      setCellInput(0, 1, "1");
      setCellInput(0, 2, "");
      setCellInput(0, 3, "");
      setSelection({ row: 0, col: 1 }, { row: 0, col: 3 });
    });
    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "fill series");
    const fillSeriesOption = within(finder).getByRole("option", { name: /Fill series/ });
    expect(fillSeriesOption.getAttribute("data-command-id")).toBe("fill-series");
    await user.click(fillSeriesOption);

    const dialog = within(document.body).getByRole("dialog", { name: "Fill series" });
    expect(within(dialog).getByTestId("fill-series-selection").textContent).toBe("B1:D1");
    expect((within(dialog).getByTestId("fill-series-direction") as HTMLSelectElement).value)
      .toBe("right");
    const stepInput = within(dialog).getByTestId("fill-series-step");
    const stopInput = within(dialog).getByTestId("fill-series-stop");
    await user.clear(stepInput);
    await user.type(stepInput, "2");
    await user.type(stopInput, "4");
    await user.click(within(dialog).getByRole("button", { name: "Fill" }));
    await waitFor(() => expect(within(document.body).queryByRole("dialog", { name: "Fill series" })).toBeNull());
    expect(unwrapCellValue(getCellData(sheetId, 0, 2)?.value ?? null)).toBe(3);
    expect(getCellData(sheetId, 0, 3)).toBeUndefined();

    act(() => {
      setCellInput(4, 0, "Context");
      setSelection({ row: 4, col: 0 }, { row: 6, col: 0 });
    });
    rightClickCell(container, 5, 0);
    const contextMenu = within(document.body).getByRole("menu", { name: "Cell actions" });
    const contextFillDown = within(contextMenu).getByRole("menuitem", { name: "Fill down" });
    expect(contextFillDown.getAttribute("data-command-id")).toBe("fill-down");
    await user.click(contextFillDown);
    await waitFor(() => {
      expect(unwrapCellValue(getCellData(sheetId, 6, 0)?.value ?? null)).toBe("Context");
    });
  });

  it("shares insert and delete cell commands across menus, command finder, dialogs, and context menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "10");
      setCellInput(1, 0, "20");
      setCellInput(0, 2, "=A1");
      setActiveCell({ row: 0, col: 0 });
    });

    const cellsMenu = openAppSubmenu(container, "Insert", "Cells");
    const insertCells = within(cellsMenu).getByRole("menuitem", { name: "Insert cells…" });
    expect(insertCells.getAttribute("data-command-id")).toBe("insert-cells");
    await user.click(insertCells);

    let dialog = within(document.body).getByRole("dialog", { name: "Insert cells" });
    expect(within(dialog).queryByText(/Selection:/)).toBeNull();
    expect(within(dialog).queryByText(/Insert blank cells/)).toBeNull();
    expect(within(dialog).getByRole("radio", { name: "Entire row" })).toBeTruthy();
    expect(within(dialog).getByRole("radio", { name: "Entire column" })).toBeTruthy();
    await user.click(within(dialog).getByRole("radio", { name: "Shift cells down" }));
    await user.click(within(dialog).getByRole("button", { name: "Insert" }));

    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)).toBeUndefined();
      expect(unwrapCellValue(getCellData(sheetId, 1, 0)?.value ?? null)).toBe(10);
      expect(getCellData(sheetId, 0, 2)?.input).toBe("=A2");
    });

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "delete cells");
    const deleteCells = within(finder).getByRole("option", { name: /^Delete cells…/ });
    expect(deleteCells.getAttribute("data-command-id")).toBe("delete-cells");
    await user.click(deleteCells);

    dialog = within(document.body).getByRole("dialog", { name: "Delete cells" });
    expect(within(dialog).getByRole("radio", { name: "Entire row" })).toBeTruthy();
    expect(within(dialog).getByRole("radio", { name: "Entire column" })).toBeTruthy();
    await user.click(within(dialog).getByRole("radio", { name: "Shift cells up" }));
    await user.click(within(dialog).getByRole("button", { name: "Delete" }));
    await waitFor(() => {
      expect(unwrapCellValue(getCellData(sheetId, 0, 0)?.value ?? null)).toBe(10);
      expect(getCellData(sheetId, 0, 2)?.input).toBe("=A1");
    });

    rightClickCell(container, 0, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    const shiftDown = within(menu).getByRole("menuitem", {
      name: "Insert cells, shift down",
    });
    expect(shiftDown.getAttribute("data-command-id")).toBe("insert-cells-shift-down");
    await user.click(shiftDown);
    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)).toBeUndefined();
      expect(unwrapCellValue(getCellData(sheetId, 1, 0)?.value ?? null)).toBe(10);
    });
  });

  it.each([
    { shift: "up", source: { row: 4, col: 3 }, label: "Delete cells, shift up" },
    { shift: "left", source: { row: 3, col: 4 }, label: "Delete cells, shift left" },
  ] as const)(
    "runs rich Delete Cells Shift $shift from the context menu with exact history and clipboard isolation",
    async ({ label, source }) => {
      const user = userEvent.setup();
      resetSpreadsheetStore({ persistence: null, rows: 12, cols: 12, displayLanguage: "en" });
      mockGridLayout();
      const { container } = render(<Spreadsheet />);
      const runtime = getSpreadsheetRuntime();
      const sheetId = runtime.session.getState().activeSheetId;
      const target = { row: 3, col: 3 };

      act(() => {
        expect(runtime.engine.writeCells([{
          kind: "input",
          sheetId,
          row: 0,
          col: 0,
          input: "clipboard sentinel",
        }, {
          kind: "input",
          sheetId,
          ...target,
          input: "delete",
        }, {
          kind: "input",
          sheetId,
          ...source,
          input: "shifted",
          format: { bgColor: "#dbeafe", bold: true },
          hyperlink: { kind: "external", target: "https://example.test/delete-cells-dom" },
          note: { author: "Ada", text: "Shifted note" },
        }])).toEqual({ ok: true });
        setActiveCell({ row: 0, col: 0 });
        copyClipboard();
        setActiveCell(target);
      });
      const clipboardBefore = runtime.session.clipboard.getPayload();
      const selectionBefore = structuredClone(runtime.session.getState().selection);
      const documentBefore = runtime.engine.createDocumentSnapshot();
      expect(runtime.session.clipboard.getOverlayModel()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: true,
      });

      rightClickCell(container, target.row, target.col);
      const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
      const command = within(menu).getByRole("menuitem", { name: label });
      expect((command as HTMLButtonElement).disabled).toBe(false);
      await user.click(command);

      await waitFor(() => {
        expect(getCellData(sheetId, target.row, target.col)).toMatchObject({
          input: "shifted",
          format: { bgColor: "#dbeafe", bold: true },
          hyperlink: { kind: "external", target: "https://example.test/delete-cells-dom" },
          note: { author: "Ada", text: "Shifted note" },
        });
      });
      expect(runtime.session.getState().selection).toEqual(selectionBefore);
      expect(runtime.session.clipboard.getPayload()).toEqual(clipboardBefore);
      expect(runtime.session.clipboard.getOverlayModel()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: false,
      });
      expect(runtime.session.getState()).toMatchObject({
        undoStack: [expect.objectContaining({ kind: "snapshot" })],
        redoStack: [],
      });
      const documentAfter = runtime.engine.createDocumentSnapshot();

      act(() => undo());
      expect(runtime.engine.createDocumentSnapshot()).toEqual(documentBefore);
      expect(runtime.session.clipboard.getPayload()).toEqual(clipboardBefore);
      act(() => redo());
      expect(runtime.engine.createDocumentSnapshot()).toEqual(documentAfter);
      expect(runtime.session.clipboard.getPayload()).toEqual(clipboardBefore);
    },
  );

  it("keeps a guarded Delete Cells context menu and all session state intact", () => {
    resetSpreadsheetStore({ persistence: null, rows: 12, cols: 12, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;
    const deleteRange = {
      start: { row: 3, col: 3 },
      end: { row: 4, col: 4 },
    };

    act(() => {
      setCellInput(0, 0, "clipboard sentinel");
      setActiveCell({ row: 0, col: 0 });
      copyClipboard();
      expect(runtime.engine.mergeRange(sheetId, {
        topLeft: { row: 5, col: 2 },
        bottomRight: { row: 7, col: 3 },
      })).toMatchObject({ ok: true, changed: true });
      setSelection(deleteRange.start, deleteRange.end);
    });
    const documentBefore = runtime.engine.createDocumentSnapshot();
    const stateBefore = runtime.session.getState();
    const clipboardBefore = runtime.session.clipboard.getPayload();
    const overlayBefore = runtime.session.clipboard.getOverlayModel();
    const feedbackBefore = getLatestUiFeedback();

    rightClickCell(container, deleteRange.start.row, deleteRange.start.col);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    const command = within(menu).getByRole("menuitem", { name: "Delete cells, shift up" });
    expect((command as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(command);

    expect(within(document.body).getByRole("menu", { name: "Cell actions" })).toBe(menu);
    expect(runtime.engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(runtime.session.getState()).toMatchObject({
      historyHeadVersion: stateBefore.historyHeadVersion,
      selection: stateBefore.selection,
      undoStack: stateBefore.undoStack,
      redoStack: stateBefore.redoStack,
    });
    expect(runtime.session.clipboard.getPayload()).toEqual(clipboardBefore);
    expect(runtime.session.clipboard.getOverlayModel()).toEqual(overlayBefore);
    expect(getLatestUiFeedback()).toEqual(feedbackBefore);
  });

  it("shares the full paste special dialog across Edit, command finder, and context menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "2");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      copyClipboard();
      setCellInput(3, 3, "10");
      setCellInput(3, 4, "Keep");
      setActiveCell({ row: 3, col: 3 });
    });

    const pasteSpecialMenu = openAppSubmenu(container, "Edit", "Paste special");
    const editPasteSpecial = within(pasteSpecialMenu).getByRole("menuitem", {
      name: "More paste options…",
    });
    expect(editPasteSpecial.getAttribute("data-command-id")).toBe("paste-special");
    await user.click(editPasteSpecial);

    let dialog = within(document.body).getByRole("dialog", { name: "Paste special" });
    expect(within(dialog).getByText("Copy A1:A2 to D4:D5")).toBeTruthy();
    await user.click(within(dialog).getByRole("radio", { name: "Add" }));
    await user.click(within(dialog).getByRole("checkbox", { name: "Skip blanks" }));
    await user.click(within(dialog).getByRole("checkbox", { name: "Transpose" }));
    expect(within(dialog).getByText("Copy A1:A2 to D4:E4")).toBeTruthy();
    await user.click(within(dialog).getByRole("button", { name: "Paste" }));

    await waitFor(() => {
      expect(unwrapCellValue(getCellData(sheetId, 3, 3)?.value ?? null)).toBe(12);
      expect(getCellData(sheetId, 3, 4)?.input).toBe("Keep");
    });
    act(() => undo());
    expect(unwrapCellValue(getCellData(sheetId, 3, 3)?.value ?? null)).toBe(10);
    expect(getCellData(sheetId, 3, 4)?.input).toBe("Keep");
    act(() => redo());
    expect(unwrapCellValue(getCellData(sheetId, 3, 3)?.value ?? null)).toBe(12);

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "transpose");
    const finderPasteSpecial = within(finder).getByRole("option", { name: /^Paste special/ });
    expect(finderPasteSpecial.getAttribute("data-command-id")).toBe("paste-special");
    await user.click(finderPasteSpecial);
    dialog = within(document.body).getByRole("dialog", { name: "Paste special" });
    await user.click(within(dialog).getByRole("button", { name: "Cancel" }));

    rightClickCell(container, 5, 5);
    const contextMenu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.hover(within(contextMenu).getByRole("menuitem", { name: "Paste special" }));
    const submenu = await within(document.body).findByTestId("grid-context-menu-paste-special");
    fireEvent.click(within(submenu).getByTestId("grid-context-menu-paste-special-more-options"));
    expect(within(document.body).getByRole("dialog", { name: "Paste special" })).toBeTruthy();
  });

  it("keeps Insert/Delete Cells entry points enabled when a table blocks only directional shifts", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "Name");
      setCellInput(0, 1, "Value");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "2");
      expect(runtime.engine.createTableFromRange(sheetId, {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 1 },
      })).not.toBeNull();
      setActiveCell({ row: 0, col: 0 });
    });

    const cellsMenu = openAppSubmenu(container, "Insert", "Cells");
    const insertCells = within(cellsMenu).getByRole("menuitem", { name: "Insert cells…" });
    expect((insertCells as HTMLButtonElement).disabled).toBe(false);

    await user.click(insertCells);
    let dialog = within(document.body).getByRole("dialog", { name: "Insert cells" });
    expect((within(dialog).getByRole("radio", { name: "Entire row" }) as HTMLInputElement).checked)
      .toBe(true);
    await user.click(within(dialog).getByRole("button", { name: "Cancel" }));

    const deleteMenu = openAppSubmenu(container, "Edit", "Delete");
    const deleteCells = within(deleteMenu).getByRole("menuitem", { name: "Delete cells…" });
    expect((deleteCells as HTMLButtonElement).disabled).toBe(false);

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "delete cells");
    const finderDeleteCells = within(finder).getByRole("option", { name: /^Delete cells…/ });
    expect((finderDeleteCells as HTMLButtonElement).disabled).toBe(false);
    await user.click(finderDeleteCells);
    dialog = within(document.body).getByRole("dialog", { name: "Delete cells" });
    expect((within(dialog).getByRole("radio", { name: "Entire row" }) as HTMLInputElement).checked)
      .toBe(true);
  });

  it("disables Insert/Delete Cells entry points when a PivotTable protects every option", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      const region = runtime.engine.getPivotTableResultState(created.pivotTable.id)?.region;
      if (!region) throw new Error("Expected a generated PivotTable region");
      setActiveCell({
        row: region.range.start.row + 1,
        col: region.range.start.col + 1,
      });
    });

    const insertDialog = runtime.session.structural.getInsertCellsDialogReadModel();
    const deleteDialog = runtime.session.structural.getDeleteCellsDialogReadModel();
    expect(insertDialog.enabled).toBe(false);
    expect(deleteDialog.enabled).toBe(false);
    expect(insertDialog.options.every((option) => !option.enabled)).toBe(true);
    expect(deleteDialog.options.every((option) => !option.enabled)).toBe(true);

    const cellsMenu = openAppSubmenu(container, "Insert", "Cells");
    expect((within(cellsMenu).getByRole("menuitem", {
      name: "Insert cells…",
    }) as HTMLButtonElement).disabled).toBe(true);
    const deleteMenu = openAppSubmenu(container, "Edit", "Delete");
    expect((within(deleteMenu).getByRole("menuitem", {
      name: "Delete cells…",
    }) as HTMLButtonElement).disabled).toBe(true);

    fireEvent.keyDown(document, { key: "Escape" });
    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    const finderInput = within(finder).getByTestId("command-finder-input");
    await user.type(finderInput, "insert cells");
    expect((within(finder).getByRole("option", {
      name: /^Insert cells…/,
    }) as HTMLButtonElement).disabled).toBe(true);
    await user.clear(finderInput);
    await user.type(finderInput, "delete cells");
    expect((within(finder).getByRole("option", {
      name: /^Delete cells…/,
    }) as HTMLButtonElement).disabled).toBe(true);
  });

  it("opens and applies a literal-list data validation rule from the Data menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    const dataMenu = within(container).getByRole("menu", { name: "Data" });
    const validationCommand = within(dataMenu).getByRole("menuitem", {
      name: "Data validation",
    });
    expect(validationCommand.getAttribute("data-command-id")).toBe("data-validation");
    await user.click(validationCommand);

    const dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.type(within(dialog).getByTestId("data-validation-values-input"), "North\nSouth");
    await user.type(within(dialog).getByTestId("data-validation-error-message"), "Pick a region");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getDataValidationRules(session.getState().activeSheetId)).toMatchObject([
      {
        condition: { kind: "list", values: ["North", "South"] },
        errorMessage: { message: "Pick a region" },
        invalidBehavior: "reject",
      },
    ]);
    expect(within(container).queryByRole("dialog", { name: "Data validation" })).toBeNull();
  });

  it("previews and applies Text to Columns with destination and overwrite validation", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const { session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, 'Tea,"Rabat, Morocco",12');
      setCellInput(1, 0, "Coffee,Casablanca,8");
      setCellInput(2, 4, "keep");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    const toolbarCommand = within(container).getByTitle("Text to Columns");
    expect(toolbarCommand.getAttribute("data-command-id")).toBe("text-to-columns");
    expect((toolbarCommand as HTMLButtonElement).disabled).toBe(false);

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    const dataMenu = within(container).getByRole("menu", { name: "Data" });
    const menuCommand = within(dataMenu).getByRole("menuitem", { name: "Text to Columns" });
    expect(menuCommand.getAttribute("data-command-id")).toBe("text-to-columns");
    await user.click(menuCommand);

    const dialog = within(document.body).getByRole("dialog", { name: "Text to Columns" });
    expect(within(dialog).getByTestId("text-to-columns-preview").textContent)
      .toContain("Rabat, Morocco");
    expect(within(dialog).getByTestId("text-to-columns-output-range").textContent)
      .toContain("Sheet1!A1:C2");

    const anchor = within(dialog).getByTestId(
      "text-to-columns-destination-anchor",
    ) as HTMLInputElement;
    await user.clear(anchor);
    await user.type(anchor, "D3");
    await waitFor(() => {
      expect(within(dialog).getByTestId("text-to-columns-output-range").textContent)
        .toContain("Sheet1!D3:F4");
    });

    const apply = within(dialog).getByTestId("text-to-columns-apply") as HTMLButtonElement;
    const overwrite = await within(dialog).findByRole("checkbox");
    expect(apply.disabled).toBe(true);
    expect(overwrite.closest("label")?.textContent).toContain("Occupied destination cells: 1");
    await user.click(overwrite);
    expect(apply.disabled).toBe(false);
    await user.click(apply);

    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Text to Columns" })).toBeNull();
      expect(getCellData(sheetId, 0, 0)?.input).toBe('Tea,"Rabat, Morocco",12');
      expect(getCellData(sheetId, 2, 3)?.input).toBe("Tea");
      expect(getCellData(sheetId, 2, 4)?.input).toBe("Rabat, Morocco");
      expect(getCellData(sheetId, 2, 5)?.input).toBe("12");
      expect(session.getState().selection.ranges[0]).toEqual({
        start: { row: 2, col: 3 },
        end: { row: 3, col: 5 },
      });
    });

    act(() => undo());
    expect(getCellData(sheetId, 2, 3)).toBeUndefined();
    expect(getCellData(sheetId, 2, 4)?.input).toBe("keep");
    act(() => redo());
    expect(getCellData(sheetId, 2, 4)?.input).toBe("Rabat, Morocco");

    act(() => setSelection({ row: 0, col: 0 }, { row: 1, col: 0 }));
    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "text to columns");
    const finderCommand = within(finder).getByRole("option", { name: /^Text to Columns/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("text-to-columns");
    await user.click(finderCommand);
    expect(within(document.body).getByRole("dialog", { name: "Text to Columns" })).toBeTruthy();
    await user.click(within(document.body).getByRole("button", { name: "Cancel" }));
    await waitFor(() => {
      expect(within(document.body).getByTestId("grid-root")).toBe(document.activeElement);
    });
  });

  it("configures a checkbox validation rule and toggles it with click, Space, and undo", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    const dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "checkbox");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).toMatchObject({
      condition: { kind: "boolean" },
      presentation: { kind: "checkbox" },
    });

    let checkbox = within(container).getByRole("checkbox", { name: "Checkbox: Unchecked (blank value)" });
    expect(checkbox.getAttribute("aria-checked")).toBe("false");
    fireEvent.click(checkbox);
    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)?.input).toBe("TRUE");
      expect(within(container).getByRole("checkbox", { name: "Checkbox: Checked" })
        .getAttribute("aria-checked")).toBe("true");
    });

    act(() => undo());
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input ?? "").toBe(""));
    act(() => redo());
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("TRUE"));

    checkbox = within(container).getByRole("checkbox", { name: "Checkbox: Checked" });
    fireEvent.click(checkbox);
    checkbox.focus();
    await user.keyboard(" ");
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("TRUE"));
    act(() => undo());
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("FALSE"));

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByRole("checkbox", { name: "Case à cocher: Décochée" }))
        .toBeTruthy();
    });

    act(() => {
      session.dataValidation.applyCheckboxRule({
        ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
        allowBlank: true,
      });
      session.selection.setActiveCell({ row: 0, col: 0 });
    });
    const inactiveCheckbox = within(container).getByTestId("data-validation-checkbox-2-0");
    fireEvent.click(inactiveCheckbox);
    await waitFor(() => {
      expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
      expect(getCellData(sheetId, 2, 0)?.input).toBe("TRUE");
    });

    act(() => {
      session.editor.startEditing("maybe");
      expect(session.editor.commitEdit()).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Saisissez TRUE ou FALSE.");
    });
    act(() => setDisplayLanguage("en"));
  });

  it("keeps an authored boolean validation message verbatim across localization", async () => {
    const { container } = render(<Spreadsheet />);
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;

    act(() => {
      engine.addBooleanDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        errorMessage: { message: "Enter TRUE or FALSE." },
      });
      setDisplayLanguage("fr");
      session.editor.startEditing("maybe");
      expect(session.editor.commitEdit()).toBe(false);
    });

    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter TRUE or FALSE.");
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .not.toContain("Saisissez TRUE ou FALSE.");
    });
    act(() => setDisplayLanguage("en"));
  });

  it("configures locale-aware decimal validation and enforces editor, formula-bar, and values-only paste writes", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSettings({
        locale: "fr-FR",
        decimalSeparator: ",",
        thousandsSeparator: " ",
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    const dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "decimal");
    await user.selectOptions(within(dialog).getByTestId("data-validation-numeric-operator"), "between");
    const operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    const operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "1,5");
    await user.clear(operand2);
    await user.type(operand2, "2,5");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition).toEqual({
      kind: "number",
      mode: "decimal",
      operator: "between",
      operand: { kind: "literal", value: 1.5 },
      operand2: { kind: "literal", value: 2.5 },
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    const reopened = within(container).getByRole("dialog", { name: "Data validation" });
    expect((within(reopened).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("1,5");
    expect((within(reopened).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("2,5");
    await user.click(within(reopened).getByRole("button", { name: "Cancel" }));

    const grid = getGrid(container);
    grid.focus();
    await user.keyboard("3,5{Enter}");
    await waitFor(() => {
      expect(within(grid).getByLabelText("Cell editor")).toBeTruthy();
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter a number that meets the validation rule.");
    });
    let editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await user.clear(editor);
    await user.type(editor, "2");
    await user.keyboard("{Enter}");
    expect(getCellData(sheetId, 0, 0)?.input).toBe("2");

    act(() => setActiveCell({ row: 1, col: 0 }));
    const formulaBar = getFormulaBarInput(container);
    await user.click(formulaBar);
    await user.type(formulaBar, "=1+1");
    await user.keyboard("{Enter}");
    expect(getCellData(sheetId, 1, 0)?.input).toBe("=1+1");

    act(() => setActiveCell({ row: 2, col: 0 }));
    await user.click(formulaBar);
    await user.type(formulaBar, "=1/2");
    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().editingCell).toEqual({ row: 2, col: 0 });
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter a number that meets the validation rule.");
    });
    act(() => {
      session.editor.cancelEdit();
      setCellInput(0, 1, "3");
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
      copyClipboard();
      setActiveCell({ row: 3, col: 0 });
    });
    await user.click(within(container).getByTitle("Paste special"));
    await user.click(within(container).getByRole("menuitem", { name: "Values" }));
    expect(getCellData(sheetId, 3, 0)).toBeUndefined();

    act(() => {
      setDisplayLanguage("fr");
      session.editor.startEditing("3,5");
      expect(session.editor.commitEdit()).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Saisissez un nombre qui respecte la règle de validation.");
    });
    act(() => setDisplayLanguage("en"));
  });

  it("authors formula-backed numeric validation operands from the dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setSelection({ row: 0, col: 0 }, { row: 1, col: 0 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    const dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "decimal");
    await user.click(within(dialog).getByTestId("data-validation-numeric-operand-pick"));
    expect(within(dialog).getByTestId("data-validation-numeric-operand").getAttribute("data-picking"))
      .toBe("true");
    act(() => setSelection({ row: 0, col: 1 }, { row: 0, col: 1 }));
    fireEvent.mouseUp(document.body);
    expect(within(dialog).getByTestId("data-validation-numeric-operand").getAttribute("data-picking"))
      .toBe("true");
    await user.click(within(dialog).getByTestId("data-validation-numeric-operand-done"));
    await waitFor(() => {
      expect((within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
        .toBe("=B1");
      expect(within(dialog).getByTestId("data-validation-numeric-operand").getAttribute("data-picking"))
        .toBe("false");
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
    });
    const operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    await user.type(operand, "*2");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=B1*2" },
        formulaAnchor: { row: 0, col: 0 },
      });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    expect((within(container).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("=B1*2");
  });

  it("configures and enforces custom-formula validation across app write paths", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setSelection({ row: 0, col: 0 }, { row: 3, col: 0 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    let dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(
      within(dialog).getByTestId("data-validation-source-kind"),
      "customFormula",
    );
    expect(within(dialog).getByText("Formula")).toBeTruthy();
    expect(within(dialog).getByTestId("data-validation-custom-formula").getAttribute("data-formula-only"))
      .toBe("true");
    await user.click(within(dialog).getByTestId("data-validation-custom-formula-pick"));
    act(() => setSelection({ row: 0, col: 1 }, { row: 0, col: 1 }));
    fireEvent.mouseUp(document.body);
    expect(within(dialog).getByTestId("data-validation-custom-formula").getAttribute("data-picking"))
      .toBe("true");
    await user.click(within(dialog).getByTestId("data-validation-custom-formula-done"));
    await waitFor(() => {
      expect((within(dialog).getByTestId("data-validation-custom-formula") as HTMLInputElement).value)
        .toBe("=B1");
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
    });
    const formula = within(dialog).getByTestId("data-validation-custom-formula") as HTMLInputElement;
    await user.clear(formula);
    await user.type(formula, "=AND(A1>0,A1<10)");
    await user.click(within(dialog).getByTestId("data-validation-allow-blank"));
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 0 })?.condition)
      .toEqual({
        kind: "customFormula",
        formula: "=AND(A1>0,A1<10)",
        formulaAnchor: { row: 0, col: 0 },
      });

    act(() => {
      session.editor.startEditing("11");
      expect(session.editor.commitEdit()).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter a value that satisfies the custom formula.");
    });
    act(() => {
      session.editor.setEditValue("5");
      expect(session.editor.commitEdit()).toBe(true);
      setActiveCell({ row: 1, col: 0 });
    });

    const formulaBar = getFormulaBarInput(container);
    await user.click(formulaBar);
    await user.type(formulaBar, "0");
    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().editingCell).toEqual({ row: 1, col: 0 });
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter a value that satisfies the custom formula.");
    });
    act(() => session.editor.cancelEdit());

    act(() => setActiveCell({ row: 2, col: 0 }));
    expect(session.clipboard.pasteText("-1")).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "customFormulaError" },
    });
    act(() => setActiveCell({ row: 0, col: 0 }));
    expect(session.toolbar.clearSelection()).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "customFormulaError" },
    });
    expect(getCellData(sheetId, 0, 0)?.input).toBe("5");

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByRole("menuitem", { name: "Données" })).toBeTruthy();
    });
    act(() => {
      session.selection.setActiveCell({ row: 3, col: 0 });
      session.editor.startEditing("10");
      expect(session.editor.commitEdit()).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Saisissez une valeur qui respecte la formule personnalisée.");
    });
    act(() => session.editor.cancelEdit());

    await user.click(within(container).getByRole("menuitem", { name: "Données" }));
    await user.click(within(container).getByRole("menuitem", { name: "Validation des données" }));
    dialog = within(container).getByRole("dialog", { name: "Validation des données" });
    expect((within(dialog).getByTestId("data-validation-custom-formula") as HTMLInputElement).value)
      .toBe("=AND(A1>0,A1<10)");
    expect(within(dialog).getByRole("option", { name: "Formule personnalisée" })).toBeTruthy();
    await user.click(within(dialog).getByRole("button", { name: "Annuler" }));
    act(() => setDisplayLanguage("en"));
  });

  it("configures text-length validation in English and French and validates calculated text", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setSelection({ row: 0, col: 0 }, { row: 0, col: 0 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    let dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "textLength");
    expect(within(dialog).getByText("Minimum length")).toBeTruthy();
    const operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    const operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "2");
    await user.clear(operand2);
    await user.type(operand2, "4");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition).toMatchObject({
      kind: "number",
      mode: "textLength",
      operator: "between",
      operand: { kind: "literal", value: 2 },
      operand2: { kind: "literal", value: 4 },
    });

    act(() => {
      session.editor.startEditing('="abc"');
      expect(session.editor.commitEdit()).toBe(true);
    });
    expect(getCellData(sheetId, 0, 0)?.input).toBe('="abc"');
    act(() => {
      session.editor.startEditing('="a"');
      expect(session.editor.commitEdit()).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter text with a valid length.");
    });

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Saisissez un texte dont la longueur respecte la règle de validation.");
    });

    act(() => session.editor.cancelEdit());
    await user.click(within(container).getByRole("menuitem", { name: "Données" }));
    await user.click(within(container).getByRole("menuitem", { name: "Validation des données" }));
    dialog = within(container).getByRole("dialog", { name: "Validation des données" });
    expect(within(dialog).getByText("Longueur minimale")).toBeTruthy();
    expect((within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("2");
    await user.click(within(dialog).getByRole("button", { name: "Annuler" }));
    act(() => setDisplayLanguage("en"));
  });

  it("configures and reopens date and time validation operands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setSelection({ row: 0, col: 0 }, { row: 0, col: 0 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    let dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "date");
    expect(within(dialog).getByText("Start date")).toBeTruthy();
    let operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    let operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "2026-08-01");
    await user.clear(operand2);
    await user.type(operand2, "2026-08-31");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({ kind: "number", mode: "date", operator: "between" });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    dialog = within(container).getByRole("dialog", { name: "Data validation" });
    expect((within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("8/1/2026");
    expect((within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("8/31/2026");
    await user.click(within(dialog).getByRole("button", { name: "Cancel" }));

    act(() => setActiveCell({ row: 1, col: 0 }));
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "time");
    expect(within(dialog).getByText("Start time")).toBeTruthy();
    operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "09:00:00");
    await user.clear(operand2);
    await user.type(operand2, "17:00:00");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })?.condition)
      .toMatchObject({ kind: "number", mode: "time", operator: "between" });
  });

  it("seeds missing second operands from an existing temporal rule's mode", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    act(() => {
      engine.addNumericDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        mode: "date",
        operator: "equal",
        operand: "2026-08-01",
      });
      setActiveCell({ row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    let dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(
      within(dialog).getByTestId("data-validation-numeric-operator"),
      "between",
    );
    expect((within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("9999-12-31");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({
        mode: "date",
        operator: "between",
        operand2: { kind: "literal", value: 2_958_465 },
      });

    act(() => {
      engine.addNumericDataValidationRule(sheetId, {
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
        mode: "time",
        operator: "lessThan",
        operand: "17:00:00",
      });
      setActiveCell({ row: 1, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(
      within(dialog).getByTestId("data-validation-numeric-operator"),
      "between",
    );
    expect((within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("23:59:59");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));
    const timeCondition = engine.getDataValidationRule(sheetId, { row: 1, col: 0 })?.condition;
    expect(timeCondition).toMatchObject({ mode: "time", operator: "between" });
    expect(timeCondition?.kind === "number" && timeCondition.operand2?.kind === "literal"
      ? timeCondition.operand2.value
      : null).toBeCloseTo(86_399 / 86_400);
  });

  it("configures range and named-range validation sources from the dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const targetSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    let sourceSheetId = "";

    act(() => {
      setCellInput(0, 4, "Open");
      setCellInput(1, 4, "Closed");
      addSheet();
      sourceSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
      setCellInput(0, 4, "Open");
      setCellInput(1, 4, "Closed");
      setActiveSheet(targetSheetId);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    let dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "range");
    await user.click(within(dialog).getByTestId("data-validation-source-range-pick"));
    expect(within(container).getByTestId("data-validation-source-range").getAttribute("data-picking"))
      .toBe("true");
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 0, col: 4 }, { row: 1, col: 4 });
    });
    fireEvent.mouseUp(document.body);
    expect(within(container).getByTestId("data-validation-source-range").getAttribute("data-picking"))
      .toBe("true");
    expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(sourceSheetId);
    await user.click(within(dialog).getByTestId("data-validation-source-range-done"));
    await waitFor(() => {
      expect((within(container).getByTestId("data-validation-source-range") as HTMLInputElement).value)
        .toBe("E1:E2");
      expect(within(container).getByTestId("data-validation-source-range").getAttribute("data-picking"))
        .toBe("false");
      expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(targetSheetId);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell)
        .toEqual({ row: 0, col: 0 });
    });
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    expect(getListCondition(engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 })).source)
      .toMatchObject({
        kind: "range",
        sheetId: sourceSheetId,
        range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
      });

    act(() => {
      setSelection({ row: 0, col: 4 }, { row: 1, col: 4 });
    });
    expect(defineNamedRange("Statuses")).toBe(true);
    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "namedRange");
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-named-range"), "Statuses");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));
    expect(getListCondition(engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 })).source)
      .toEqual({ kind: "namedRange", name: "Statuses" });
  });

  it("localizes a broken validation source in the dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 4, "Open");
      setCellInput(1, 4, "Closed");
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
        },
      });
      engine.deleteRows(sheetId, 0, 2);
      setSelection({ row: 3, col: 0 }, { row: 3, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    const dialog = within(container).getByRole("dialog", { name: "Data validation" });
    expect(dialog.textContent).toContain("The validation source range was deleted.");

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(dialog.textContent).toContain("La plage source de validation a été supprimée.");
      expect(dialog.textContent).not.toContain("The validation source range was deleted.");
    });
  });

  it("localizes broken validation-source feedback for rejected edits and clears", async () => {
    const { container } = render(<Spreadsheet />);
    const { engine, session } = getSpreadsheetRuntime();
    const targetSheetId = session.getState().activeSheetId;
    const sourceSheetId = engine.addSheet();

    act(() => {
      engine.setCellInput(targetSheetId, 0, 0, "Open");
      engine.setCellInput(sourceSheetId, 0, 0, "Open");
      engine.setCellInput(sourceSheetId, 1, 0, "Closed");
      engine.addListDataValidationRule(targetSheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        allowBlank: false,
        source: {
          kind: "range",
          sheetId: sourceSheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
        },
      });
      engine.deleteRows(sourceSheetId, 0, 2);
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.editor.startEditing("Open");
    });

    act(() => {
      expect(session.editor.commitEdit()).toBe(false);
    });
    expect(within(container).getByTestId("cell-editor-validation-error").textContent)
      .toContain("The validation source range was deleted.");

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("La plage source de validation a été supprimée.");
    });

    act(() => {
      session.editor.cancelEdit();
      expect(session.toolbar.clearSelection().ok).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("data-validation-feedback-message").textContent)
        .toContain("La plage source de validation a été supprimée.");
    });
  });

  it("shares command identities and execution between menus and the command finder", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    const zoomMenu = openAppSubmenu(container, "View", "Zoom");
    const menuZoomIn = within(zoomMenu).getByRole("menuitem", { name: "Zoom in" });
    expect(menuZoomIn.getAttribute("data-command-id")).toBe("zoom-in");
    await user.click(menuZoomIn);
    expect(within(container).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
      .toBe("110%");

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "zoom in");
    const finderZoomIn = within(finder).getByRole("option", { name: /Zoom in/ });
    expect(finderZoomIn.getAttribute("data-command-id")).toBe("zoom-in");
    await user.click(finderZoomIn);
    expect(within(container).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
      .toBe("120%");
  });

  it("toggles localized worksheet gridlines from the View menu and toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const toolbarButton = within(container).getByRole("button", { name: "Gridlines" });

    expect(toolbarButton.getAttribute("data-command-id")).toBe("view-gridlines");
    expect(toolbarButton.getAttribute("aria-pressed")).toBe("true");
    let showMenu = openAppSubmenu(container, "View", "Show");
    let gridlines = within(showMenu).getByRole("menuitemcheckbox", { name: "Gridlines" });
    expect(gridlines.getAttribute("aria-checked")).toBe("true");
    expect(gridlines.getAttribute("data-command-id")).toBe("view-gridlines");

    await user.click(gridlines);
    await waitFor(() => {
      expect(getActiveSheet().showGridlines).toBe(false);
      expect(toolbarButton.getAttribute("aria-pressed")).toBe("false");
    });

    showMenu = openAppSubmenu(container, "View", "Show");
    gridlines = within(showMenu).getByRole("menuitemcheckbox", { name: "Gridlines" });
    expect(gridlines.getAttribute("aria-checked")).toBe("false");
    await user.keyboard("{Escape}");

    act(() => getSpreadsheetRuntime().session.editor.startEditing());
    expect((toolbarButton as HTMLButtonElement).disabled).toBe(true);
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Gridlines" },
    ) as HTMLButtonElement).disabled).toBe(true);
    await user.keyboard("{Escape}");
    act(() => getSpreadsheetRuntime().session.editor.cancelEdit());

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect((within(container).getByRole(
        "button",
        { name: "Quadrillage" },
      ) as HTMLButtonElement).disabled).toBe(false);
    });
    const localizedShowMenu = openAppSubmenu(container, "Affichage", "Afficher");
    expect((within(localizedShowMenu).getByRole(
      "menuitemcheckbox",
      { name: "Quadrillage" },
    ) as HTMLButtonElement).disabled).toBe(false);
  });

  it("selects localized page-layout modes without changing workbook or edit state", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "page-view-preserved");
      setCellInput(19, 9, "extent");
      setActiveCell({ row: 0, col: 0 });
      runtime.engine.setWorksheetPrintSettings(sheetId, {
        manualColumnBreaks: [3],
        manualRowBreaks: [5],
      });
    });
    const selectionBefore = runtime.session.getState().selection;
    const undoDepthBefore = runtime.session.getState().undoStack.length;

    let viewModeMenu = openAppSubmenu(container, "View", "View mode");
    expect(within(viewModeMenu).getAllByRole("menuitemradio")).toHaveLength(3);
    expect(within(viewModeMenu).getByRole("menuitemradio", { name: "Normal" })
      .getAttribute("aria-checked")).toBe("true");
    await user.click(within(viewModeMenu).getByRole("menuitemradio", { name: "Page Layout" }));

    const pageView = within(container).getByTestId("grid-page-view");
    await waitFor(() => expect(pageView.getAttribute("data-page-view-mode")).toBe("page-layout"));
    expect(Number(pageView.getAttribute("data-page-count"))).toBeGreaterThan(1);
    expect(getWorksheetViewMode()).toBe("page-layout");
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "null"))
      .toMatchObject({ worksheetViewMode: "page-layout" });
    expect(runtime.session.getState().selection).toEqual(selectionBefore);
    expect(runtime.session.getState().undoStack).toHaveLength(undoDepthBefore);
    expect(getCellData(sheetId, 0, 0)?.input).toBe("page-view-preserved");

    act(() => startEditing("page-view-preserved"));
    const editor = await within(container).findByRole("textbox", { name: "Cell editor" });
    editor.focus();
    viewModeMenu = openAppSubmenu(container, "View", "View mode");
    await user.click(within(viewModeMenu).getByRole(
      "menuitemradio",
      { name: "Page Break Preview" },
    ));
    await waitFor(() => expect(pageView.getAttribute("data-page-view-mode"))
      .toBe("page-break-preview"));
    await waitFor(() => expect(document.activeElement).toBe(editor));
    expect(runtime.session.getState().editingCell).toEqual({ row: 0, col: 0 });
    expect(runtime.session.getState().editValue).toBe("page-view-preserved");
    expect(getCurrentCanvasTextOperations(getGridCanvas(container)).some(
      (operation) => operation.text.startsWith("Page "),
    )).toBe(true);

    act(() => runtime.session.editor.cancelEdit());
    act(() => setDisplayLanguage("fr"));
    const localizedViewModeMenu = openAppSubmenu(container, "Affichage", "Mode d’affichage");
    expect(within(localizedViewModeMenu).getByRole(
      "menuitemradio",
      { name: "Mise en page" },
    ).getAttribute("aria-checked")).toBe("false");
    expect(within(localizedViewModeMenu).getByRole(
      "menuitemradio",
      { name: "Aperçu des sauts de page" },
    ).getAttribute("aria-checked")).toBe("true");
  });

  it("toggles the formula bar from View without changing spreadsheet state", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = within(container).getByTestId("grid-root");
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "=1+2");
      setActiveCell({ row: 0, col: 0 });
    });
    await waitFor(() => expect(getFormulaBarInput(container).value).toBe("=1+2"));

    const selectionBefore = runtime.session.getState().selection;
    const undoDepthBefore = runtime.session.getState().undoStack.length;
    let showMenu = openAppSubmenu(container, "View", "Show");
    let formulaBarToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Formula bar" },
    ) as HTMLButtonElement;
    expect(formulaBarToggle.getAttribute("aria-checked")).toBe("true");

    await user.click(formulaBarToggle);
    await waitFor(() => expect(within(container).queryByTestId("formula-bar")).toBeNull());
    await waitFor(() => expect(document.activeElement).toBe(grid));
    expect(getShowFormulaBar()).toBe(false);
    expect(runtime.session.getState().selection).toEqual(selectionBefore);
    expect(runtime.session.getState().undoStack).toHaveLength(undoDepthBefore);
    expect(getCellData(sheetId, 0, 0)?.input).toBe("=1+2");
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "null"))
      .toMatchObject({ showFormulaBar: false });
    expect(localStorage.getItem("msheet-data")).toBeNull();

    showMenu = openAppSubmenu(container, "View", "Show");
    formulaBarToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Formula bar" },
    ) as HTMLButtonElement;
    expect(formulaBarToggle.getAttribute("aria-checked")).toBe("false");
    await user.click(formulaBarToggle);
    await waitFor(() => expect(getFormulaBarInput(container).value).toBe("=1+2"));
    expect(getShowFormulaBar()).toBe(true);
    expect(runtime.session.getState().selection).toEqual(selectionBefore);

    act(() => runtime.session.editor.startEditing("=1+2"));
    await waitFor(() => expect(runtime.session.getState().editingCell).not.toBeNull());
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Formula bar" },
    ) as HTMLButtonElement).disabled).toBe(true);
    await user.keyboard("{Escape}");
    act(() => runtime.session.editor.cancelEdit());

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByRole("menubar", {
        name: "Menus de l’application",
      })).toBeTruthy();
    });
    const localizedShowMenu = openAppSubmenu(container, "Affichage", "Afficher");
    expect(within(localizedShowMenu).getByRole(
      "menuitemcheckbox",
      { name: "Barre de formule" },
    ).getAttribute("aria-checked")).toBe("true");
  });

  it("toggles worksheet headings from View and updates canvas hit testing", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = within(container).getByTestId("grid-root");
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "heading-preserved");
      setActiveCell({ row: 0, col: 0 });
    });
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("heading-preserved"));
    expect(getCurrentCanvasTextOperations(getColumnHeaderCanvas(container)).length).toBeGreaterThan(0);

    let showMenu = openAppSubmenu(container, "View", "Show");
    let headingsToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Headings" },
    ) as HTMLButtonElement;
    expect(headingsToggle.getAttribute("aria-checked")).toBe("true");

    const selectionBefore = runtime.session.getState().selection;
    const undoDepthBefore = runtime.session.getState().undoStack.length;
    await user.click(headingsToggle);
    await waitFor(() => expect(getShowHeadings()).toBe(false));
    await waitFor(() => expect(getCurrentCanvasTextOperations(getColumnHeaderCanvas(container))).toHaveLength(0));
    await waitFor(() => expect(document.activeElement).toBe(grid));
    expect(runtime.session.getState().selection).toEqual(selectionBefore);
    expect(runtime.session.getState().undoStack).toHaveLength(undoDepthBefore);
    expect(getCellData(sheetId, 0, 0)?.input).toBe("heading-preserved");
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "null"))
      .toMatchObject({ showHeadings: false });
    expect(localStorage.getItem("msheet-data")).toBeNull();

    clickCellWithChrome(container, 0, 0, 0, 0);
    await waitFor(() => expect(runtime.session.getState().selection.ranges).toEqual([{
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }]));

    showMenu = openAppSubmenu(container, "View", "Show");
    headingsToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Headings" },
    ) as HTMLButtonElement;
    expect(headingsToggle.getAttribute("aria-checked")).toBe("false");
    await user.click(headingsToggle);
    await waitFor(() => expect(getShowHeadings()).toBe(true));
    await waitFor(() => expect(getCurrentCanvasTextOperations(getColumnHeaderCanvas(container)).length).toBeGreaterThan(0));

    act(() => runtime.session.editor.startEditing("heading-preserved"));
    await waitFor(() => expect(runtime.session.getState().editingCell).not.toBeNull());
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Headings" },
    ) as HTMLButtonElement).disabled).toBe(true);
    await user.keyboard("{Escape}");
    act(() => runtime.session.editor.cancelEdit());

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => expect(within(container).getByRole("menubar", {
      name: "Menus de l’application",
    })).toBeTruthy());
    const localizedShowMenu = openAppSubmenu(container, "Affichage", "Afficher");
    expect(within(localizedShowMenu).getByRole(
      "menuitemcheckbox",
      { name: "En-têtes" },
    ).getAttribute("aria-checked")).toBe("true");
  });

  it("toggles Show Formulas without changing stored values or selection", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = within(container).getByTestId("grid-root");
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;
    const surface = createCanvasOperationView(getGridCanvas(container), "surface");

    act(() => {
      setCellInput(0, 0, "=1+2");
      setActiveCell({ row: 0, col: 0 });
    });
    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)?.input).toBe("=1+2");
      expect(unwrapCellValue(getCellData(sheetId, 0, 0)?.value ?? null)).toBe(3);
      expect(findLastCanvasTextOperation(surface, "3")).toBeTruthy();
    });

    const selectionBefore = runtime.session.getState().selection;
    const undoDepthBefore = runtime.session.getState().undoStack.length;
    let showMenu = openAppSubmenu(container, "View", "Show");
    let formulasToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Show formulas" },
    ) as HTMLButtonElement;
    expect(formulasToggle.getAttribute("aria-checked")).toBe("false");

    await user.click(formulasToggle);
    await waitFor(() => expect(getShowFormulas()).toBe(true));
    await waitFor(() => expect(findLastCanvasTextOperation(surface, "=1+2")).toBeTruthy());
    await waitFor(() => expect(document.activeElement).toBe(grid));
    expect(runtime.session.getState().selection).toEqual(selectionBefore);
    expect(runtime.session.getState().undoStack).toHaveLength(undoDepthBefore);
    expect(getCellData(sheetId, 0, 0)?.input).toBe("=1+2");
    expect(unwrapCellValue(getCellData(sheetId, 0, 0)?.value ?? null)).toBe(3);
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "null"))
      .toMatchObject({ showFormulas: true });
    expect(localStorage.getItem("msheet-data")).toBeNull();

    showMenu = openAppSubmenu(container, "View", "Show");
    formulasToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Show formulas" },
    ) as HTMLButtonElement;
    expect(formulasToggle.getAttribute("aria-checked")).toBe("true");
    await user.click(formulasToggle);
    await waitFor(() => expect(getShowFormulas()).toBe(false));
    await waitFor(() => expect(findLastCanvasTextOperation(surface, "3")).toBeTruthy());

    act(() => runtime.session.editor.startEditing("=1+2"));
    await waitFor(() => expect(runtime.session.getState().editingCell).not.toBeNull());
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Show formulas" },
    ) as HTMLButtonElement).disabled).toBe(true);
    await user.keyboard("{Escape}");
    act(() => runtime.session.editor.cancelEdit());

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => expect(within(container).getByRole("menubar", {
      name: "Menus de l’application",
    })).toBeTruthy());
    const localizedShowMenu = openAppSubmenu(container, "Affichage", "Afficher");
    expect(within(localizedShowMenu).getByRole(
      "menuitemcheckbox",
      { name: "Afficher les formules" },
    ).getAttribute("aria-checked")).toBe("false");
  });

  it("shares specialized toolbar command identities with the command finder", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Formatted");
      formatSelectedCells({ bold: true, bgColor: "#ff00ff" });
    });

    await user.click(within(container).getByTestId("toolbar-clear-options"));
    const toolbarCommand = within(container).getByRole("menuitem", { name: "Clear formatting" });
    expect(toolbarCommand.getAttribute("data-command-id")).toBe("clear-formatting");
    await user.keyboard("{Escape}");

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "clear formatting");
    const finderCommand = within(finder).getByRole("option", { name: /Clear formatting/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("clear-formatting");
    await user.click(finderCommand);

    await waitFor(() => {
      expect(getActiveSheet().cells["0,0"]?.input).toBe("Formatted");
      expect(getActiveSheet().cells["0,0"]?.format).toBeUndefined();
    });
  });

  it("opens the command finder with Alt+/ and runs a searched command", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const dialog = within(document.body).getByRole("dialog", { name: "Command finder" });
    const input = within(dialog).getByTestId("command-finder-input");
    expect(input).toBe(document.activeElement);

    await user.type(input, "zoom in");
    await user.click(within(dialog).getByRole("option", { name: /Zoom in/ }));

    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Command finder" })).toBeNull();
      expect(within(container).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
        .toBe("110%");
    });
  });

  it("expands the formula bar and exposes explicit edit controls", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarContainer = within(container).getByTestId("formula-bar");

    expect(formulaBarContainer.style.height).toBe("28px");
    await user.click(within(container).getByRole("button", { name: "Expand formula bar" }));
    expect(formulaBarContainer.style.height).toBe("96px");

    await user.click(within(container).getByLabelText("Formula bar"));
    expect(within(container).getByRole("button", { name: "Accept edit" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Cancel edit" })).toBeTruthy();

    await user.click(within(container).getByRole("button", { name: "Collapse formula bar" }));
    expect(formulaBarContainer.style.height).toBe("28px");
  });

  it("shows workbook identity and persists an edited document name", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    expect(within(container).getByTestId("workbook-name").textContent)
      .toBe("Untitled spreadsheet");
    expect(within(container).getByTestId("workbook-save-state").textContent)
      .toContain("Saved locally");

    await user.click(within(container).getByTestId("workbook-name"));
    const input = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(input);
    await user.type(input, "Q3 Planning{Enter}");

    expect(within(container).getByTestId("workbook-name").textContent).toBe("Q3 Planning");
    expect(localStorage.getItem("msheet-workbook-name")).toBe("Q3 Planning");
  });

  it("keeps current-workbook-qualified formulas valid after a header rename", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("workbook-name"));
    let nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Book1{Enter}");
    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getWorkbookName()).toBe("Book1");
    });

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    act(() => {
      engine.setCellInput(sheetId, 0, 0, "5");
      expect(engine.defineNamedRange("Rate", {
        sheetId,
        start: { row: 0, col: 0 },
      })).toBe(true);
      engine.setCellInput(sheetId, 0, 1, "=Book1!Rate");
    });
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 1)?.value ?? null)).toBe(5);

    await user.click(within(container).getByTestId("workbook-name"));
    nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Book2{Enter}");

    await waitFor(() => {
      expect(engine.getWorkbookName()).toBe("Book2");
      expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("=Book2!Rate");
      expect(unwrapCellValue(engine.getCellData(sheetId, 0, 1)?.value ?? null)).toBe(5);
    });
  });

  it("rejects a header rename that matches a worksheet name", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("workbook-name"));
    let nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Book1{Enter}");
    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getWorkbookName()).toBe("Book1");
    });

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    act(() => {
      engine.setCellInput(sheetId, 0, 0, "5");
      engine.setCellInput(sheetId, 1, 0, "7");
      expect(engine.defineNamedRange("Rate", {
        sheetId,
        start: { row: 0, col: 0 },
      })).toBe(true);
      expect(engine.defineNamedRange("Rate", {
        sheetId,
        start: { row: 1, col: 0 },
        scope: { kind: "worksheet", sheetId },
      })).toBe(true);
      engine.setCellInput(sheetId, 0, 1, "=Book1!Rate");
    });

    await user.click(within(container).getByTestId("workbook-name"));
    nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Sheet1{Enter}");

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-name").textContent).toBe("Book1");
      expect(engine.getWorkbookName()).toBe("Book1");
      expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("=Book1!Rate");
      expect(unwrapCellValue(engine.getCellData(sheetId, 0, 1)?.value ?? null)).toBe(5);
    });
  });

  it("uses shared inspector collapse and expand behavior", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    expect(within(container).getByRole("complementary", { name: "Conditional formatting" }))
      .toBeTruthy();
    await user.click(within(container).getByRole("button", { name: "Collapse inspector" }));

    const rail = within(container).getByTestId("inspector-rail");
    expect(rail.className).toContain("w-9");
    expect(within(rail).getByRole("button", { name: "Expand inspector" })).toBeTruthy();

    await user.click(within(rail).getByRole("button", { name: "Expand inspector" }));
    expect(within(container).getByRole("complementary", { name: "Conditional formatting" }))
      .toBeTruthy();
  });

  it("splits chart editing into Setup and Customize tabs", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const setup = within(panel).getByRole("tab", { name: "Setup" });
    const customize = within(panel).getByRole("tab", { name: "Customize" });
    expect(setup.getAttribute("aria-selected")).toBe("true");
    expect(within(panel).getByTestId("chart-editor-title-input")).toBeTruthy();

    await user.click(customize);
    expect(customize.getAttribute("aria-selected")).toBe("true");
    expect(within(panel).getByTestId("chart-editor-title-toggle")).toBeTruthy();
  });

  it("announces sheet actions and exposes tab navigation affordances", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const tabList = within(container).getByRole("tablist", { name: "Worksheets" });
    expect(tabList.getAttribute("aria-describedby")).toBe("sheet-tabs-keyboard-hint");
    expect(within(container).getByRole("button", { name: "Scroll sheet tabs left" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Scroll sheet tabs right" })).toBeTruthy();

    await user.click(within(container).getByTestId("add-sheet-button"));
    expect(await within(document.body).findByText("Worksheet added")).toBeTruthy();

    const tabs = within(container).getAllByRole("tab");
    const activeTab = tabs[tabs.length - 1]!;
    fireEvent.contextMenu(activeTab, { clientX: 120, clientY: 300 });
    const menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByText("F2")).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: /Delete sheet/ }).className)
      .toContain("text-red-700");
  });

  it("opens and operates the sheet menu from the keyboard", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    await user.click(within(container).getByTestId("add-sheet-button"));

    const tabs = within(container).getAllByRole("tab");
    tabs[1]!.focus();
    fireEvent.keyDown(tabs[1]!, { key: "F10", shiftKey: true });
    const menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    const firstItem = within(menu).getByRole("menuitem", { name: "Move or copy…" });
    await waitFor(() => expect(document.activeElement).toBe(firstItem));

    await user.keyboard("{End}");
    const deleteItem = within(menu).getByRole("menuitem", { name: "Delete sheet" });
    expect(document.activeElement).toBe(deleteItem);
    await user.keyboard("{ArrowUp}");
    expect(document.activeElement).toBe(
      within(menu).getByRole("menuitem", { name: "Hide sheet" }),
    );
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(1);
      expect(within(container).getByRole("tab", { name: /Sheet1/ }))
        .toBe(document.activeElement);
    });
  });

  it("uses an accessible sheet menu and confirms destructive deletion", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("add-sheet-button"));
    const tabs = within(container).getAllByRole("tab");
    expect(tabs).toHaveLength(2);
    expect(tabs[1]?.getAttribute("aria-selected")).toBe("true");

    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    const menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Delete sheet" }));

    const dialog = within(document.body).getByRole("dialog", { name: "Delete worksheet?" });
    expect(dialog.textContent).toContain("Sheet2");
    expect(within(container).getAllByRole("tab")).toHaveLength(2);

    const cancelButton = within(dialog).getByRole("button", { name: "Cancel" });
    const deleteButton = within(dialog).getByRole("button", { name: "Delete sheet" });
    await waitFor(() => expect(document.activeElement).toBe(cancelButton));
    deleteButton.focus();
    await user.tab();
    expect(document.activeElement).toBe(cancelButton);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(deleteButton);

    await user.click(deleteButton);
    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(1);
    });
  });

  it("hides worksheets and restores them through the accessible Unhide dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("add-sheet-button"));
    let tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2"]);

    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Hide sheet" }));

    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(1);
    });
    tabs = within(container).getAllByRole("tab");
    expect(tabs[0]?.textContent).toBe("Sheet1");
    expect(tabs[0]?.getAttribute("aria-selected")).toBe("true");
    expect(await within(document.body).findByText("Hidden Sheet2")).toBeTruthy();

    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByRole("menuitem", { name: "Hide sheet" })
      .hasAttribute("disabled")).toBe(true);
    await user.click(within(menu).getByRole("menuitem", { name: "Unhide sheet…" }));

    const dialog = within(document.body).getByRole("dialog", { name: "Unhide worksheet" });
    const select = within(dialog).getByTestId("unhide-sheet-select");
    expect(document.activeElement).toBe(select);
    expect((select as HTMLSelectElement).value).toBe(getSpreadsheetRuntime()
      .engine.getState().sheetOrder[1]);
    const unhideButton = within(dialog).getByRole("button", { name: "Unhide" });
    unhideButton.focus();
    await user.tab();
    expect(document.activeElement).toBe(select);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(unhideButton);
    await user.click(within(dialog).getByRole("button", { name: "Unhide" }));

    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(2);
    });
    expect(within(container).getAllByRole("tab").map((tab) => tab.textContent))
      .toEqual(["Sheet1", "Sheet2"]);
    expect(await within(document.body).findByText("Unhidden Sheet2")).toBeTruthy();
  });

  it("sets and clears durable sheet tab colors through an accessible palette", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const sheetId = getActiveSheet().id;
    let tab = within(container).getByRole("tab", { name: /Sheet1/ });

    fireEvent.contextMenu(tab, { clientX: 120, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Tab color…" }));

    let dialog = within(document.body).getByRole("dialog", {
      name: "Worksheet tab color",
    });
    const noColor = within(dialog).getByRole("radio", { name: "No tab color" });
    await waitFor(() => expect(document.activeElement).toBe(noColor));
    expect(noColor.getAttribute("aria-checked")).toBe("true");
    expect(within(dialog).getByTestId("sheet-tab-color-custom")).toBeTruthy();
    const radios = within(dialog).getAllByRole("radio");
    expect(radios.filter((radio) => (radio as HTMLElement).tabIndex === 0))
      .toEqual([noColor]);

    await user.keyboard("{ArrowRight}");
    const firstSwatch = within(dialog).getAllByTestId("sheet-tab-color-swatch")[0]!;
    expect(firstSwatch.getAttribute("data-color")).toBe("#ffffff");
    expect(document.activeElement).toBe(firstSwatch);
    expect(firstSwatch.getAttribute("aria-checked")).toBe("true");
    expect(radios.filter((radio) => (radio as HTMLElement).tabIndex === 0))
      .toEqual([firstSwatch]);

    await user.keyboard("{End}");
    const swatches = within(dialog).getAllByTestId("sheet-tab-color-swatch");
    const lastSwatch = swatches[swatches.length - 1]!;
    expect(document.activeElement).toBe(lastSwatch);
    expect(lastSwatch.getAttribute("aria-checked")).toBe("true");
    await user.keyboard("{Home}");
    expect(document.activeElement).toBe(noColor);
    await user.keyboard("{ArrowLeft}");
    expect(document.activeElement).toBe(lastSwatch);
    await user.keyboard("{Home}{ArrowRight}");
    expect(document.activeElement).toBe(firstSwatch);

    await user.tab();
    expect(document.activeElement).toBe(within(dialog).getByTestId("sheet-tab-color-custom"));
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(firstSwatch);

    const color = "#ffffff";
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getSheetTabColor(sheetId)).toBe(color);
    });
    tab = within(container).getByRole("tab", { name: /Sheet1/ });
    const indicator = within(tab).getByTestId("sheet-tab-color-indicator");
    expect(indicator.getAttribute("data-color")).toBe("#ffffff");
    expect((indicator as HTMLElement).style.boxShadow).toContain("inset");
    expect(await within(document.body).findByText("Changed the tab color for Sheet1"))
      .toBeTruthy();

    await user.click(within(container).getByRole("button", { name: "All sheets" }));
    const allSheetsMenu = within(document.body).getByRole("menu", { name: "All sheets" });
    const whiteMarker = within(allSheetsMenu).getByTestId("all-sheets-tab-color-marker");
    expect(whiteMarker.getAttribute("data-color")).toBe("#ffffff");
    expect(whiteMarker.className).toContain("border-gray-500");
    await user.keyboard("{Escape}");

    act(() => undo());
    expect(getSpreadsheetRuntime().engine.getSheetTabColor(sheetId)).toBeUndefined();
    expect(within(tab).queryByTestId("sheet-tab-color-indicator")).toBeNull();
    act(() => redo());
    tab = within(container).getByRole("tab", { name: /Sheet1/ });
    expect(within(tab).getByTestId("sheet-tab-color-indicator").getAttribute("data-color"))
      .toBe("#ffffff");

    fireEvent.contextMenu(tab, { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Tab color…" }));
    dialog = within(document.body).getByRole("dialog", { name: "Worksheet tab color" });
    await user.click(within(dialog).getByRole("radio", { name: "No tab color" }));
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));
    expect(getSpreadsheetRuntime().engine.getSheetTabColor(sheetId)).toBeUndefined();
    expect(within(container).queryByTestId("sheet-tab-color-indicator")).toBeNull();
    expect(await within(document.body).findByText("Cleared the tab color for Sheet1"))
      .toBeTruthy();
  });

  it("reorders sheets through accessible commands and undo", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("add-sheet-button"));
    await user.click(within(container).getByTestId("add-sheet-button"));
    let tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2", "Sheet3"]);

    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByRole("menuitem", { name: "Move sheet left" })
      .hasAttribute("disabled")).toBe(false);
    expect(within(menu).getByRole("menuitem", { name: "Move sheet right" })
      .hasAttribute("disabled")).toBe(false);
    await user.click(within(menu).getByRole("menuitem", { name: "Move sheet left" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet2", "Sheet1", "Sheet3"]);
    expect(await within(document.body).findByText("Moved Sheet2")).toBeTruthy();

    act(() => undo());
    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2", "Sheet3"]);

    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByRole("menuitem", { name: "Move sheet left" })
      .hasAttribute("disabled")).toBe(true);
  });

  it("duplicates sheets and completes the accessible Move or Copy dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setCellInput(0, 0, "copied value"));
    await user.click(within(container).getByTestId("add-sheet-button"));

    let tabs = within(container).getAllByRole("tab");
    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Duplicate sheet" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual([
      "Sheet1",
      "Sheet1 (2)",
      "Sheet2",
    ]);
    expect(tabs[1]?.getAttribute("aria-selected")).toBe("true");
    expect(getCellData(getActiveSheet().id, 0, 0)?.input).toBe("copied value");
    expect(await within(document.body).findByText("Copied Sheet1")).toBeTruthy();

    act(() => undo());
    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2"]);

    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Move or copy…" }));
    let dialog = within(document.body).getByRole("dialog", { name: "Move or Copy" });
    const positionSelect = within(dialog).getByTestId("move-copy-sheet-position");
    expect(document.activeElement).toBe(positionSelect);
    const moveButton = within(dialog).getByRole("button", { name: "Move" });
    moveButton.focus();
    await user.tab();
    expect(document.activeElement).toBe(positionSelect);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(moveButton);
    await user.click(within(dialog).getByRole("button", { name: "Move" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet2", "Sheet1"]);

    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Move or copy…" }));
    dialog = within(document.body).getByRole("dialog", { name: "Move or Copy" });
    await user.selectOptions(
      within(dialog).getByTestId("move-copy-sheet-position"),
      "0",
    );
    await user.click(within(dialog).getByTestId("move-copy-sheet-copy"));
    await user.click(within(dialog).getByRole("button", { name: "Copy" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual([
      "Sheet1 (2)",
      "Sheet2",
      "Sheet1",
    ]);
    expect(tabs[0]?.getAttribute("aria-selected")).toBe("true");
  });

  it("reorders sheet tabs through pointer drag without activating the source sheet", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("add-sheet-button"));
    await user.click(within(container).getByTestId("add-sheet-button"));
    let tabs = within(container).getAllByRole("tab");
    await user.click(tabs[2]!);
    expect(tabs[2]!.getAttribute("aria-selected")).toBe("true");

    tabs.forEach((tab, index) => {
      vi.spyOn(tab, "getBoundingClientRect").mockReturnValue({
        bottom: 329,
        height: 29,
        left: 100 + index * 100,
        right: 180 + index * 100,
        top: 300,
        width: 80,
        x: 100 + index * 100,
        y: 300,
        toJSON: () => ({}),
      });
    });

    fireEvent.pointerDown(tabs[0]!, {
      button: 0,
      buttons: 1,
      clientX: 120,
      clientY: 315,
      isPrimary: true,
      pointerId: 44,
      pointerType: "mouse",
    });
    fireEvent.pointerMove(window, {
      button: 0,
      buttons: 1,
      clientX: 390,
      clientY: 315,
      isPrimary: true,
      pointerId: 44,
      pointerType: "mouse",
    });
    expect(within(container).getByTestId("sheet-tab-drop-indicator")).toBeTruthy();
    expect(tabs[0]!.getAttribute("data-dragging")).toBe("true");
    fireEvent.pointerUp(window, {
      button: 0,
      buttons: 0,
      clientX: 390,
      clientY: 315,
      isPrimary: true,
      pointerId: 44,
      pointerType: "mouse",
    });

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet2", "Sheet3", "Sheet1"]);
    expect(tabs[1]!.getAttribute("aria-selected")).toBe("true");
    expect(within(container).queryByTestId("sheet-tab-drop-indicator")).toBeNull();
  });
});
