// @vitest-environment jsdom
import {toolbarTools} from "./workbook-toolbar-test-helpers";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, DISPLAY_FORMAT_PERCENT_VALUE, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS, type CellCoord, type CellFormat} from "@msheet/core";
import {unwrapCellValue} from "../../test-utils/cell-values";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout, getSelectionCanvasFillRects, getGridCanvas, getCurrentCanvasTextOperations, createCanvasOperationView, findLastCanvasTextOperation} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current shell tests must not load the legacy store.");});
describe("current workspace shell and status summaries", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {localStorage.clear(); mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});
  const element = (displayLanguage: "en" | "fr" = "en") => <WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />;
  const mount = () => render(element());
  const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
  const setCellInput = (row: number, col: number, input: string) => execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]});
  const setSelection = (start: CellCoord, end: CellCoord) => session.select("sheet-1", {activeCell: start, ranges: [{start, end}]});
  const formatSelectedCells = (format: Partial<CellFormat>) => session.formatSelection(format);
  const openAppSubmenu = (container: HTMLElement, menu: string, submenu: string) => {
    fireEvent.click(within(container).getByRole("menuitem", {name: menu}));
    fireEvent.mouseEnter(within(container).getByRole("menuitem", {name: submenu}));
    return within(document.body).getByRole("menu", {name: submenu});
  };
  const clickPoint = (container: HTMLElement, clientX: number, clientY: number) => {
    const grid = within(container).getByTestId("workbook-grid"), point = {pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, clientX, clientY};
    fireEvent.pointerDown(grid, {...point, buttons: 1}); fireEvent.pointerUp(grid, {...point, buttons: 0});
  };
  it("toggles localized worksheet gridlines from the View menu and toolbar", async () => {
    const user = userEvent.setup(), view = mount(), {container} = view;
    const toolbar = toolbarTools(container).getByRole("checkbox", {name: "Gridlines"}) as HTMLInputElement;
    expect(toolbar.checked).toBe(true);
    const before = session.snapshot().workbook.document(), history = session.snapshot().history;
    let menu = openAppSubmenu(container, "View", "Show");
    const toggle = within(menu).getByRole("menuitemcheckbox", {name: "Gridlines"});
    expect(toggle.getAttribute("data-command-id")).toBe("view-gridlines");
    expect(toggle.getAttribute("aria-checked")).toBe("true");
    await user.click(toggle);
    await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").showGridlines).toBe(false));
    expect(toolbar.checked).toBe(false);
    menu = openAppSubmenu(container, "View", "Show");
    expect(within(menu).getByRole("menuitemcheckbox", {name: "Gridlines"}).getAttribute("aria-checked")).toBe("false");
    fireEvent.click(within(container).getByRole("menuitem", {name: "View"}));
    act(() => {session.beginEdit("draft");});
    expect(toolbar.disabled).toBe(true);
    menu = openAppSubmenu(container, "View", "Show");
    expect((within(menu).getByRole("menuitemcheckbox", {name: "Gridlines"}) as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(within(container).getByRole("menuitem", {name: "View"}));
    act(() => {session.cancelEdit();});
    view.rerender(element("fr"));
    const localized = within(container).getByRole("checkbox", {name: "Quadrillage"}) as HTMLInputElement;
    expect(localized.disabled).toBe(false);
    menu = openAppSubmenu(container, "Affichage", "Afficher");
    expect((within(menu).getByRole("menuitemcheckbox", {name: "Quadrillage"}) as HTMLButtonElement).disabled).toBe(false);
    fireEvent.click(within(container).getByRole("menuitem", {name: "Affichage"}));
    await user.click(localized);
    await waitFor(() => expect(localized.checked).toBe(true));
    const after = session.snapshot().workbook.document();
    // Each committed command captures a fresh evaluation context; this fixture has no formulas.
    expect({...after, results: {...after.results, evaluation: before.results.evaluation}}).toEqual(before);
    expect(session.snapshot().history.undoDepth).toBe(history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before);
  });

  it("selects localized page-layout modes without changing workbook or edit state", async () => {
    await setCellInput(0, 0, "page-view-preserved");
    await setCellInput(19, 9, "extent");
    await execute({kind: "sheet.setPrintSettings", sheetId: "sheet-1", settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS, manualColumnBreaks: [3], manualRowBreaks: [5]}});
    const user = userEvent.setup(), view = mount(), {container} = view;
    const before = session.snapshot();
    let menu = openAppSubmenu(container, "View", "View mode");
    expect(within(menu).getAllByRole("menuitemradio")).toHaveLength(3);
    expect(within(menu).getByRole("menuitemradio", {name: "Normal"}).getAttribute("aria-checked")).toBe("true");
    await user.click(within(menu).getByRole("menuitemradio", {name: "Page Layout"}));
    // The view options popover shows the same mode; it is opened to read it and closed again.
    const controls = within(toolbarTools(container).getByTestId("workbook-view-controls")), viewOptions = controls.getByTestId("workbook-view-controls-trigger");
    fireEvent.click(viewOptions);
    expect((controls.getByRole("radio", {name: "Page Layout"}) as HTMLInputElement).checked).toBe(true);
    fireEvent.click(viewOptions);
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "null")).toMatchObject({worksheetViewMode: "page-layout"});
    act(() => {session.beginEdit("unsaved page draft");});
    const editor = within(container).getByRole("textbox", {name: "Cell editor"});
    editor.focus();
    menu = openAppSubmenu(container, "View", "View mode");
    await user.click(within(menu).getByRole("menuitemradio", {name: "Page Break Preview"}));
    await waitFor(() => expect(document.activeElement).toBe(editor));
    expect((editor as HTMLTextAreaElement).value).toBe("unsaved page draft");
    expect(session.snapshot().editing?.cell).toEqual({row: 0, col: 0});
    await waitFor(() => expect(getCurrentCanvasTextOperations(getGridCanvas(container)).some(operation => operation.text.startsWith("Page "))).toBe(true));
    act(() => {session.cancelEdit();});
    view.rerender(element("fr"));
    menu = openAppSubmenu(container, "Affichage", "Mode d’affichage");
    expect(within(menu).getByRole("menuitemradio", {name: "Mise en page"}).getAttribute("aria-checked")).toBe("false");
    expect(within(menu).getByRole("menuitemradio", {name: "Aperçu des sauts de page"}).getAttribute("aria-checked")).toBe("true");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().selection).toEqual(before.selection);
  });

  it("toggles the formula bar from View without changing spreadsheet state", async () => {
    const user = userEvent.setup();
    const view = mount(), {container} = view;
    const grid = within(container).getByTestId("workbook-grid");
    const sheetId = session.snapshot().activeSheetId;

    await act(async () => {
      await setCellInput(0, 0, "=1+2");
      setSelection({row: 0, col: 0}, {row: 0, col: 0});
    });
    await waitFor(() => expect((within(container).getByRole("textbox", {name: "Formula bar"}) as HTMLTextAreaElement).value).toBe("=1+2"));

    const documentBefore = session.snapshot().workbook.document();
    const selectionBefore = session.snapshot().selection;
    const historyBefore = session.snapshot().history;
    let showMenu = openAppSubmenu(container, "View", "Show");
    let formulaBarToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Formula bar" },
    ) as HTMLButtonElement;
    expect(formulaBarToggle.getAttribute("aria-checked")).toBe("true");

    await user.click(formulaBarToggle);
    await waitFor(() => expect(within(container).queryByTestId("workbook-formula-bar")).toBeNull());
    await waitFor(() => expect(document.activeElement).toBe(grid));
    expect((JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "{}").showFormulaBar)).toBe(false);
    expect(session.snapshot().selection).toEqual(selectionBefore);
    expect(session.snapshot().history).toEqual(historyBefore);
    expect(session.snapshot().workbook.document()).toEqual(documentBefore);
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("=1+2");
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
    await waitFor(() => expect((within(container).getByRole("textbox", {name: "Formula bar"}) as HTMLTextAreaElement).value).toBe("=1+2"));
    expect((JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "{}").showFormulaBar)).toBe(true);
    expect(session.snapshot().selection).toEqual(selectionBefore);

    act(() => session.beginEdit("=1+2"));
    await waitFor(() => expect(session.snapshot().editing).not.toBeNull());
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Formula bar" },
    ) as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(within(container).getByRole("menuitem", {name: "View"}));
    act(() => session.cancelEdit());

    view.rerender(element("fr"));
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
    expect(session.snapshot().workbook.document()).toEqual(documentBefore);
    expect(session.snapshot().history).toEqual(historyBefore);
    expect(session.snapshot().selection).toEqual(selectionBefore);
  });

  it("toggles worksheet headings from View and updates canvas hit testing", async () => {
    const user = userEvent.setup();
    const view = mount(), {container} = view;
    const grid = within(container).getByTestId("workbook-grid");
    const sheetId = session.snapshot().activeSheetId;

    await act(async () => {
      await setCellInput(0, 0, "heading-preserved");
      setSelection({row: 0, col: 0}, {row: 0, col: 0});
    });
    await waitFor(() => expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("heading-preserved"));
    expect(getCurrentCanvasTextOperations(createCanvasOperationView(getGridCanvas(container), "surface")).some(operation => operation.text === "A")).toBe(true);

    let showMenu = openAppSubmenu(container, "View", "Show");
    let headingsToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Headings" },
    ) as HTMLButtonElement;
    expect(headingsToggle.getAttribute("aria-checked")).toBe("true");

    const documentBefore = session.snapshot().workbook.document();
    const selectionBefore = session.snapshot().selection;
    const historyBefore = session.snapshot().history;
    await user.click(headingsToggle);
    await waitFor(() => expect((JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "{}").showHeadings)).toBe(false));
    await waitFor(() => expect(getCurrentCanvasTextOperations(createCanvasOperationView(getGridCanvas(container), "surface")).some(operation => operation.text === "A")).toBe(false));
    await waitFor(() => expect(document.activeElement).toBe(grid));
    expect(session.snapshot().selection).toEqual(selectionBefore);
    expect(session.snapshot().history).toEqual(historyBefore);
    expect(session.snapshot().workbook.document()).toEqual(documentBefore);
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("heading-preserved");
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "null"))
      .toMatchObject({ showHeadings: false });
    expect(localStorage.getItem("msheet-data")).toBeNull();

    act(() => {setSelection({row: 1, col: 1}, {row: 1, col: 1});});
    clickPoint(container, 10, 6);
    await waitFor(() => expect(session.snapshot().selection.ranges).toEqual([{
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
    await waitFor(() => expect((JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "{}").showHeadings)).toBe(true));
    await waitFor(() => expect(getCurrentCanvasTextOperations(createCanvasOperationView(getGridCanvas(container), "surface")).some(operation => operation.text === "A")).toBe(true));

    act(() => session.beginEdit("heading-preserved"));
    await waitFor(() => expect(session.snapshot().editing).not.toBeNull());
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Headings" },
    ) as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(within(container).getByRole("menuitem", {name: "View"}));
    act(() => session.cancelEdit());

    view.rerender(element("fr"));
    await waitFor(() => expect(within(container).getByRole("menubar", {
      name: "Menus de l’application",
    })).toBeTruthy());
    const localizedShowMenu = openAppSubmenu(container, "Affichage", "Afficher");
    expect(within(localizedShowMenu).getByRole(
      "menuitemcheckbox",
      { name: "En-têtes" },
    ).getAttribute("aria-checked")).toBe("true");
    expect(session.snapshot().workbook.document()).toEqual(documentBefore);
    expect(session.snapshot().history).toEqual(historyBefore);
    expect(session.snapshot().selection).toEqual(selectionBefore);
  });

  it("toggles Show Formulas without changing stored values or selection", async () => {
    const user = userEvent.setup();
    const view = mount(), {container} = view;
    const grid = within(container).getByTestId("workbook-grid");
    const sheetId = session.snapshot().activeSheetId;
    const surface = createCanvasOperationView(getGridCanvas(container), "surface");

    await act(async () => {
      await setCellInput(0, 0, "=1+2");
      setSelection({row: 0, col: 0}, {row: 0, col: 0});
    });
    await waitFor(() => {
      expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("=1+2");
      expect(unwrapCellValue(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value ?? null)).toBe(3);
      expect(findLastCanvasTextOperation(surface, "3")).toBeTruthy();
    });

    const documentBefore = session.snapshot().workbook.document();
    const selectionBefore = session.snapshot().selection;
    const historyBefore = session.snapshot().history;
    let showMenu = openAppSubmenu(container, "View", "Show");
    let formulasToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Show formulas" },
    ) as HTMLButtonElement;
    expect(formulasToggle.getAttribute("aria-checked")).toBe("false");

    await user.click(formulasToggle);
    await waitFor(() => expect((JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "{}").showFormulas)).toBe(true));
    await waitFor(() => expect(findLastCanvasTextOperation(surface, "=1+2")).toBeTruthy());
    await waitFor(() => expect(document.activeElement).toBe(grid));
    expect(session.snapshot().selection).toEqual(selectionBefore);
    expect(session.snapshot().history).toEqual(historyBefore);
    expect(session.snapshot().workbook.document()).toEqual(documentBefore);
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("=1+2");
    expect(unwrapCellValue(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value ?? null)).toBe(3);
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
    await waitFor(() => expect((JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "{}").showFormulas)).toBe(false));
    await waitFor(() => expect(findLastCanvasTextOperation(surface, "3")).toBeTruthy());

    act(() => session.beginEdit("=1+2"));
    await waitFor(() => expect(session.snapshot().editing).not.toBeNull());
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Show formulas" },
    ) as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(within(container).getByRole("menuitem", {name: "View"}));
    act(() => session.cancelEdit());

    view.rerender(element("fr"));
    await waitFor(() => expect(within(container).getByRole("menubar", {
      name: "Menus de l’application",
    })).toBeTruthy());
    const localizedShowMenu = openAppSubmenu(container, "Affichage", "Afficher");
    expect(within(localizedShowMenu).getByRole(
      "menuitemcheckbox",
      { name: "Afficher les formules" },
    ).getAttribute("aria-checked")).toBe("false");
    expect(session.snapshot().workbook.document()).toEqual(documentBefore);
    expect(session.snapshot().history).toEqual(historyBefore);
    expect(session.snapshot().selection).toEqual(selectionBefore);
  });

it("uses the renderer viewport instead of DOM scroll/header shell elements", () => {
    const { container } = mount();
    const grid = within(container).getByTestId("workbook-grid-host");

    expect(grid.className).toContain("overflow-hidden");
    expect(within(container).getByTestId("grid-viewport-canvas")).toBeInstanceOf(HTMLCanvasElement);
    expect(within(container).queryByTestId("grid-scroll-sizer")).toBeNull();
    expect(within(container).queryByTestId("column-header-row")).toBeNull();
    expect(within(container).queryByTestId("row-header-column")).toBeNull();
    expect(within(container).queryByTestId("corner-header-hitbox")).toBeNull();
  });

  it("shows spreadsheet-style selection summaries in the status bar", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "10");
      await setCellInput(1, 0, "20");
      await setCellInput(2, 0, "North");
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
    const firstRender = mount();

    await act(async () => {
      await setCellInput(0, 0, "10");
      await setCellInput(1, 0, "20");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    const before = session.snapshot().workbook.document(), history = session.snapshot().history;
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
    const secondRender = mount();
    await waitFor(() => {
      expect(within(secondRender.container).getByTestId("status-primary-summary").textContent)
        .toBe("Maximum: 20");
    });
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().history).toEqual(history);
  });

  it("formats status summaries with the spreadsheet locale", async () => {
    await execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}});
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "1234,5");
      await setCellInput(1, 0, "1000");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await waitFor(() => {
      expect(within(container).getByTestId("status-primary-summary").textContent)
        .toBe(`Sum: ${new Intl.NumberFormat("fr-FR").format(2234.5)}`);
    });
  });

  it("formats status aggregates with a shared workbook number format", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "0.125");
      await setCellInput(1, 0, "0.375");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      await formatSelectedCells({ displayFormat: "0.00%" });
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
    const { container } = mount();
    const before = session.snapshot().workbook.document(), history = session.snapshot().history;
    const statusBar = within(container).getByTestId("status-bar");

    expect(within(statusBar).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
      .toBe("100%");
    await user.click(within(statusBar).getByRole("button", { name: "Zoom in" }));

    await waitFor(() => {
      expect(within(statusBar).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
        .toBe("110%");
      expect(getSelectionCanvasFillRects(container).some(rect => rect.fillStyle === "#2563eb" && Math.abs(rect.x - 54) < 0.01)).toBe(true);
    });

    // At 110%, header edges are (55,26.4) and A1 ends at (165,52.8).
    clickPoint(container, 160, 51);
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
    await user.click(within(statusBar).getByRole("button", { name: "Reset zoom to 100%" }));
    await waitFor(() => {
      expect(within(statusBar).getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe("100%");
      expect(getSelectionCanvasFillRects(container).some(rect => rect.fillStyle === "#2563eb" && rect.x === 49)).toBe(true);
    });
    clickPoint(container, 160, 51);
    expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().history).toEqual(history);
  });

  it("exposes toolbar groups and keyboard arrow navigation", async () => {
    await setCellInput(0, 0, "1"); await setCellInput(1, 0, "2"); await session.undo();
    const { container } = mount();
    const toolbar = within(container).getByRole("toolbar", { name: "Spreadsheet toolbar" });
    expect(within(toolbar).getByRole("group", { name: "History and clipboard" })).toBeTruthy();
    expect(within(container).getByRole("group", { name: "Number and font" })).toBeTruthy();

    const undoButton = within(toolbar).getByRole("button", { name: "Undo" });
    undoButton.focus();
    fireEvent.keyDown(undoButton, { key: "ArrowRight" });
    expect(within(toolbar).getByRole("button", { name: "Redo" }))
      .toBe(document.activeElement);
  });

  it("progressively condenses the toolbar from measured content width", async () => {
    const resizeCallbacks = new Set<() => void>();
    const notifyResize = () => {for (const callback of [...resizeCallbacks]) callback();};
    class ToolbarResizeObserver {
      private readonly notify: () => void;

      constructor(callback: ResizeObserverCallback) {
        this.notify = () => callback([], this as unknown as ResizeObserver);
        resizeCallbacks.add(this.notify);
      }

      observe() {}
      unobserve() {}
      disconnect() {resizeCallbacks.delete(this.notify);}
    }
    vi.stubGlobal("ResizeObserver", ToolbarResizeObserver);

    const { container } = mount();
    const toolbar = within(container).getByRole("toolbar", { name: "Spreadsheet toolbar" });
    const content = within(toolbar).getByTestId("workbook-command-toolbar-content");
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
    expect(within(toolbar).getByRole("button", { name: "Search commands" }))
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
    await setCellInput(0, 0, "1");
    const { container } = mount();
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
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;
    await act(async () => {
      await setCellInput(0, 0, "0.25");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    const numberMenu = openAppSubmenu(container, "Format", "Number");
    expect(within(numberMenu).getByRole("menuitemradio", { name: "Automatic" })
      .querySelector('[data-menu-icon-kind="check"] svg')).toBeTruthy();
    const percent = within(numberMenu).getByRole("menuitemradio", { name: "Percent" });
    expect(percent.getAttribute("data-command-id")).toBe("format-number-percent");
    await user.click(percent);
    await waitFor(() => {
      expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.format?.displayFormat)
        .toBe(DISPLAY_FORMAT_PERCENT_VALUE);
    });

    const fontSizeMenu = openAppSubmenu(container, "Format", "Font size");
    const size18 = within(fontSizeMenu).getByRole("menuitemradio", { name: "18" });
    expect(size18.getAttribute("data-command-id")).toBe("format-font-size-18");
    expect(size18.querySelector('[data-menu-icon-kind="empty"]')?.childElementCount).toBe(0);
    await user.click(size18);
    await waitFor(() => expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.format?.fontSize).toBe(18));

    const alignmentMenu = openAppSubmenu(container, "Format", "Alignment");
    await user.click(within(alignmentMenu).getByRole("menuitemcheckbox", {
      name: "Align Center",
    }));
    await waitFor(() => expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.format?.align).toBe("center"));

    const wrappingMenu = openAppSubmenu(container, "Format", "Text wrapping");
    await user.click(within(wrappingMenu).getByRole("menuitemcheckbox", { name: "Wrap" }));
    await waitFor(() => expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.format?.wrapStyle).toBe("wrap"));
  });


  it("keeps current-workbook-qualified formulas valid after a header rename", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await user.click(within(container).getByTestId("workbook-name"));
    let nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Book1{Enter}");
    await waitFor(() => {
      expect(session.snapshot().workbook.settings.workbookName).toBe("Book1");
    });

    const sheetId = session.snapshot().activeSheetId;
    await act(async () => {
      await setCellInput(0, 0, "5");
      await execute({kind: "name.setRange", name: "Rate",
        sheetId,
        start: { row: 0, col: 0 },
      });
      await setCellInput(0, 1, "=Book1!Rate");
    });
    expect(unwrapCellValue(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.value ?? null)).toBe(5);

    const before = session.snapshot();
    await user.click(within(container).getByTestId("workbook-name"));
    nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Book2{Enter}");

    await waitFor(() => {
      expect(session.snapshot().workbook.settings.workbookName).toBe("Book2");
      expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.input).toBe("=Book2!Rate");
      expect(unwrapCellValue(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.value ?? null)).toBe(5);
    });
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(within(container).getByTestId("workbook-name").textContent).toBe("Book1");
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(within(container).getByTestId("workbook-name").textContent).toBe("Book2");
  });

  it("rejects a header rename that matches a worksheet name", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await user.click(within(container).getByTestId("workbook-name"));
    let nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Book1{Enter}");
    await waitFor(() => {
      expect(session.snapshot().workbook.settings.workbookName).toBe("Book1");
    });

    const sheetId = session.snapshot().activeSheetId;
    await act(async () => {
      await setCellInput(0, 0, "5");
      await setCellInput(1, 0, "7");
      await execute({kind: "name.setRange", name: "Rate",
        sheetId,
        start: { row: 0, col: 0 },
      });
      await execute({kind: "name.setRange", name: "Rate",
        sheetId,
        start: { row: 1, col: 0 },
        scope: { kind: "worksheet", sheetId },
      });
      await setCellInput(0, 1, "=Book1!Rate");
    });

    const before = session.snapshot();
    await user.click(within(container).getByTestId("workbook-name"));
    nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Sheet1{Enter}");

    await waitFor(() => {
      expect(nameInput.getAttribute("aria-invalid")).toBe("true");
      expect(within(container).getByRole("alert").textContent).toBeTruthy();
      expect(session.snapshot().workbook.settings.workbookName).toBe("Book1");
      expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.input).toBe("=Book1!Rate");
      expect(unwrapCellValue(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.value ?? null)).toBe(5);
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.keyboard("{Escape}");
    expect(within(container).getByTestId("workbook-name").textContent).toBe("Book1");
  });


  it("expands the formula bar and exposes explicit edit controls", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const before = session.snapshot();
    const formulaBarContainer = within(container).getByTestId("workbook-formula-bar");

    expect(formulaBarContainer.style.height).toBe("32px");
    await user.click(within(container).getByRole("button", { name: "Expand formula bar" }));
    expect(formulaBarContainer.style.height).toBe("96px");

    await user.click(within(container).getByRole("textbox", {name: "Formula bar"}));
    expect(within(container).getByRole("button", { name: "Accept edit" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Cancel edit" })).toBeTruthy();

    await user.click(within(container).getByRole("button", { name: "Collapse formula bar" }));
    expect(formulaBarContainer.style.height).toBe("32px");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.type(within(container).getByRole("textbox", {name: "Formula bar"}), "42");
    await user.click(within(container).getByRole("button", {name: "Cancel edit"}));
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.click(within(container).getByRole("textbox", {name: "Formula bar"}));
    await user.type(within(container).getByRole("textbox", {name: "Formula bar"}), "42");
    await user.click(within(container).getByRole("button", {name: "Accept edit"}));
    await waitFor(() => expect(session.snapshot().editing).toBeNull());
    const after = session.snapshot();
    expect(after.workbook.cell(after.activeSheetId, {row: 0, col: 0})?.input).toBe("42");
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  });

  it("uses shared inspector collapse and expand behavior", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const before = session.snapshot();

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    expect(within(container).getByRole("complementary", { name: "Conditional formatting" }))
      .toBeTruthy();
    await user.click(within(container).getByRole("button", { name: "Collapse inspector" }));

    const rail = within(container).getByTestId("inspector-rail");
    expect(rail.style.width).toBe("36px");
    expect(within(rail).getByRole("button", { name: "Expand inspector" })).toBeTruthy();

    await user.click(within(rail).getByRole("button", { name: "Expand inspector" }));
    expect(within(container).getByRole("complementary", { name: "Conditional formatting" }))
      .toBeTruthy();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("splits chart editing into Setup and Customize tabs", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const before = session.snapshot();
    const setup = within(panel).getByRole("tab", { name: "Setup" });
    const customize = within(panel).getByRole("tab", { name: "Customize" });
    expect(setup.getAttribute("aria-selected")).toBe("true");
    expect(within(panel).getByTestId("chart-editor-title-input")).toBeTruthy();

    await user.click(customize);
    expect(customize.getAttribute("aria-selected")).toBe("true");
    expect(within(panel).getByTestId("chart-editor-title-toggle")).toBeTruthy();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });


});

