// @vitest-environment jsdom
import {appMenuItem, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {CellCoord} from "@msheet/core";
import {buildDateSerial} from "@msheet/core/temporal";
import {unwrapCellValue} from "../../test-utils/cell-values";
import type {DisplayLanguageSetting} from "../display-language";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout, getCurrentCanvasTextOperations, getGridCanvas, findLastCanvasTextOperation} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current settings tests must not load the legacy store.");});
describe("current workspace number formats and settings", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController, displayLanguage: DisplayLanguageSetting;
  let view: ReturnType<typeof render> | undefined;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); displayLanguage = "en"; view = undefined;
    session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError);
    controller = new WorkbookInteractionController(session, onError);
  });
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const element = () => <WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onDisplayLanguageChange={setDisplayLanguage} onError={onError}
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />;
  const mount = () => (view = render(element()));
  const setDisplayLanguage = (language: DisplayLanguageSetting) => {displayLanguage = language; view?.rerender(element());};
  const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
  const setCellInput = (row: number, col: number, input: string) => execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]});
  const setSettings = async (settings: Extract<WorkbookCommand, {kind: "workbook.setSettings"}>["settings"]) => expect((await session.execute({kind: "workbook.setSettings", settings})).status).not.toBe("rejected");
  const cell = (row: number, col: number) => session.snapshot().workbook.cell("sheet-1", {row, col});
  const setSelection = (start: CellCoord, end: CellCoord) => session.select("sheet-1", {activeCell: start, ranges: [{start, end}]});
  const getFormulaBarInput = (container: HTMLElement) => within(container).getByRole("textbox", {name: "Formula bar"}) as HTMLTextAreaElement;
  const clickCell = (container: HTMLElement, row: number, col: number) => {
    const grid = within(container).getByTestId("workbook-grid"), event = {pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, clientX: 60 + col * 100, clientY: 34 + row * 24};
    fireEvent.pointerDown(grid, {...event, buttons: 1}); fireEvent.pointerUp(grid, {...event, buttons: 0});
  };
  it("localizes cleanup labels without changing spreadsheet locale", async () => {
    await setSettings({locale: "en-US"});
    setDisplayLanguage("fr");
    const {container} = mount(), before = session.snapshot();
    fireEvent.click(within(container).getByRole("menuitem", {name: "Données"}));
    fireEvent.mouseEnter(within(container).getByRole("menuitem", {name: "Nettoyage des données"}));
    const menu = within(document.body).getByRole("menu", {name: "Nettoyage des données"});
    expect(within(menu).getByRole("menuitem", {name: "Supprimer les espaces superflus"}).getAttribute("data-command-id")).toBe("trim-whitespace");
    expect(session.snapshot().workbook.settings.locale).toBe("en-US");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("returns focus to the grid after closing modal dialogs", async () => {
    const user = userEvent.setup();
    mount();
    const grid = within(document.body).getByTestId("workbook-grid");

    const before = session.snapshot();
    fireEvent.keyDown(grid, { key: "t", ctrlKey: true });
    expect(within(document.body).getByRole("dialog", { name: "Create table" })).toBeTruthy();
    fireEvent.keyDown(document.activeElement!, { key: "Escape" });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Create table" })).toBeNull();
      expect(grid).toBe(document.activeElement);
    });

    fireEvent.keyDown(grid, { key: "F5" });
    expect(within(document.body).getByRole("dialog", { name: "Go to" })).toBeTruthy();
    fireEvent.keyDown(document.activeElement!, { key: "Escape" });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Go to" })).toBeNull();
      expect(grid).toBe(document.activeElement);
    });

    runAppMenuCommand(document.body, "settings");
    expect(within(document.body).getByRole("dialog", { name: "Global settings" })).toBeTruthy();
    fireEvent.keyDown(document.activeElement!, { key: "Escape" });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Global settings" })).toBeNull();
      expect(grid).toBe(document.activeElement);
    });

    await user.click(within(document.body).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(document.body).getByRole("complementary", { name: "Conditional formatting" });
    await waitFor(() => {
      expect(grid).toBe(document.activeElement);
    });
    await user.click(within(panel).getByRole("button", { name: "Close inspector" }));
    await waitFor(() => {
      expect(within(document.body).queryByRole("complementary", { name: "Conditional formatting" })).toBeNull();
      expect(grid).toBe(document.activeElement);
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("dismisses toolbar dropdowns when clicking outside", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));
    expect(within(container).getByRole("menu", { name: "Number format options" })).toBeTruthy();

    clickCell(container, 0, 0);

    expect(within(container).queryByRole("menu", { name: "Number format options" })).toBeNull();
  });

  it("applies display format presets from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "1000.12");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));

    const automaticOption = within(container).getByRole("menuitemradio", { name: /Automatic/ });
    expect(automaticOption.getAttribute("aria-checked")).toBe("true");

    await user.click(within(container).getByRole("menuitemradio", { name: /Scientific/ }));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "1.00E+03")).toBeDefined();
      expect(cell(0, 0)?.format?.displayFormat).toBe("0.00E+00");
      expect(within(container).getByRole("button", { name: "Number format: Scientific" })).toBeTruthy();
    });
  });

  it("renders display format menu previews with workbook formatting settings", async () => {
    await setSettings({locale: "en-US",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      thousandsSeparator: ".",
      currencySymbol: "€"});
    const user = userEvent.setup();
    const { container } = mount();

    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));

    const menuItems = within(container).getAllByRole("menuitemradio");
    const getMenuItemText = (label: string) => {
      const item = menuItems.find((button) => button.textContent?.replace("✓", "").trim().startsWith(label));
      expect(item).toBeDefined();
      return item?.textContent ?? "";
    };

    expect(getMenuItemText("Number")).toContain("1.000,12");
    expect(getMenuItemText("Percent")).toContain("10,12%");
    expect(getMenuItemText("Currency")).toContain("€1.000,12");
    expect(getMenuItemText("Date")).toContain("26/9/2008");
  });

  it("uses locale defaults for empty currency and whitespace grouping settings", async () => {
    await setSettings({locale: "fr-FR",
      currencySymbol: "",
      decimalSeparator: "",
      thousandsSeparator: ""});
    const user = userEvent.setup();
    const { container } = mount();

    runAppMenuCommand(container, "settings"); await act(async () => {});
    const dialog = within(container).getByRole("dialog", { name: "Global settings" });
    const currencyInput = within(dialog).getByLabelText("Default currency") as HTMLInputElement;
    const thousandsInput = within(dialog).getByLabelText("Thousands separator") as HTMLInputElement;

    expect(currencyInput.value).toBe("");
    expect(currencyInput.placeholder).toBe("€");
    expect(thousandsInput.value).toBe("");
    expect(thousandsInput.placeholder).toBe("Auto (currently space)");

    await user.click(within(dialog).getByRole("button", { name: "Cancel" }));
    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));

    const menuItems = within(container).getAllByRole("menuitemradio");
    const getMenuItemText = (label: string) => {
      const item = menuItems.find((button) => button.textContent?.replace("✓", "").trim().startsWith(label));
      expect(item).toBeDefined();
      return item?.textContent ?? "";
    };

    expect(getMenuItemText("Number")).toContain("1\u00a0000,12");
    expect(getMenuItemText("Currency")).toContain("€1\u00a0000,12");
  });

  it("applies quick percent format buttons from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "0.1012");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Percent format"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "10.12%")).toBeDefined();
      expect(cell(0, 0)?.format?.displayFormat).toBe("0.00%");
    });

    await user.click(within(container).getByTitle("Increase decimal places"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "10.120%")).toBeDefined();
      expect(cell(0, 0)?.format?.displayFormat).toBe("0.000%");
    });
  });

  it("applies date-time display formats from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "39717.665972222225");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));
    await user.click(within(container).getByRole("menuitemradio", { name: /Date time/ }));

    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "9/26/2008 3:59:00 PM")).toBeDefined();
      expect(cell(0, 0)?.format?.displayFormat).toBe("m/d/yyyy h:mm:ss AM/PM");
    });
  });

  it("applies a custom display format from the toolbar modal", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "1000.12");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));
    await user.click(within(container).getByRole("menuitem", { name: /Custom format/ }));

    const dialog = within(container).getByTestId("workbook-custom-number-format");
    expect(within(dialog).getByTestId("workbook-number-format-preview").textContent).toBe("1000.12");
    const input = within(dialog).getByLabelText("Format pattern");
    await user.clear(input);
    await user.type(input, "#,##0.0000");
    await waitFor(() => {
      expect(within(dialog).getByTestId("workbook-number-format-preview").textContent).toBe("1,000.1200");
    });
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "1,000.1200")).toBeDefined();
      expect(cell(0, 0)?.format?.displayFormat).toBe("#,##0.0000");
      expect(within(container).getByRole("button", { name: "Number format: Custom" })).toBeTruthy();
    });

    expect(within(container).queryByRole("dialog", {name: "Custom format"})).toBeNull();
  });

  it("shows invalid decimal separator rejection and keeps settings open", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const before = session.snapshot().workbook.settings;
    runAppMenuCommand(container, "settings"); await act(async () => {});
    const dialog = within(container).getByRole("dialog", {name:"Global settings"});
    const input = within(dialog).getByLabelText("Decimal separator");
    await user.clear(input); await user.type(input, "%");
    await user.click(within(dialog).getByRole("button", {name:"Apply"}));
    await waitFor(() => expect(within(dialog).getByRole("alert").textContent).toBe("Invalid decimal separator."));
    expect(within(container).getAllByRole("dialog", {name:"Global settings"})).toHaveLength(1);
    expect((input as HTMLInputElement).value).toBe("%");
    expect(session.snapshot().workbook.settings).toEqual(before);
  });

  it("updates global settings from the toolbar modal", async () => {
    await setSettings({locale: "en-US"});
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);
    const formulaBarInput = getFormulaBarInput(container);

    await act(async () => {
      await setCellInput(0, 0, "2/1/2024");
      await setCellInput(0, 1, "1.234,5");
      await setCellInput(0, 2, "=SUM(1,2)");
    });

    clickCell(container, 0, 0);
    runAppMenuCommand(container, "settings"); await act(async () => {});

    const dialog = within(container).getByRole("dialog", { name: "Global settings" });
    await user.selectOptions(within(dialog).getByLabelText("Locale"), "fr-FR");
    await user.clear(within(dialog).getByLabelText("Default currency"));
    await user.type(within(dialog).getByLabelText("Default currency"), "€");
    await user.clear(within(dialog).getByLabelText("Decimal separator"));
    await user.type(within(dialog).getByLabelText("Decimal separator"), ",");
    await user.clear(within(dialog).getByLabelText("Thousands separator"));
    await user.type(within(dialog).getByLabelText("Thousands separator"), ".");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    await waitFor(() => {
      const store = session.snapshot().workbook.settings;
      expect(store.locale).toBe("fr-FR");
      expect(store.functionLanguage).toBe("");
      expect(store.currencySymbol).toBe("€");
      expect(store.dateOrderPreference).toBe("browser");
      expect(store.decimalSeparator).toBe(",");
      expect(store.thousandsSeparator).toBe(".");
      expect(
        unwrapCellValue(
          cell(0, 0)?.value ?? null,
        ),
      ).toBe(buildDateSerial(2024, 2, 1));
      expect(
        unwrapCellValue(
          cell(0, 1)?.value ?? null,
        ),
      ).toBe("1.234,5");
      expect(getCurrentCanvasTextOperations(canvas).map(op => op.text)).toContain("01/02/2024");
      expect(findLastCanvasTextOperation(canvas, "1.234,5")).toBeDefined();
    });

    clickCell(container, 0, 2);
    await waitFor(() => {
      expect(formulaBarInput.value).toBe("=SOMME(1;2)");
    });

    expect(within(container).queryByRole("dialog", { name: "Global settings" })).toBeNull();
  });

  it("allows function language to stay English while spreadsheet locale switches to French", async () => {
    await setSettings({locale: "en-US"});
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);
    const formulaBarInput = getFormulaBarInput(container);

    await act(async () => {
      await setCellInput(0, 0, "2/1/2024");
      await setCellInput(0, 1, "TRUE");
      await setCellInput(0, 2, "=SUM(1,2)");
    });

    clickCell(container, 0, 0);
    runAppMenuCommand(container, "settings"); await act(async () => {});

    const dialog = within(container).getByRole("dialog", { name: "Global settings" });
    await user.selectOptions(within(dialog).getByLabelText("Locale"), "fr-FR");
    await user.selectOptions(within(dialog).getByLabelText("Function language"), "en");
    await user.clear(within(dialog).getByLabelText("Decimal separator"));
    await user.type(within(dialog).getByLabelText("Decimal separator"), ",");
    await user.clear(within(dialog).getByLabelText("Thousands separator"));
    await user.type(within(dialog).getByLabelText("Thousands separator"), ".");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    await waitFor(() => {
      const store = session.snapshot().workbook.settings;
      expect(store.locale).toBe("fr-FR");
      expect(store.functionLanguage).toBe("en");
      expect(getCurrentCanvasTextOperations(canvas).map(op => op.text)).toContain("01/02/2024");
    });

    clickCell(container, 0, 1);
    await waitFor(() => {
      expect(formulaBarInput.value).toBe("TRUE");
    });

    clickCell(container, 0, 2);
    await waitFor(() => {
      expect(formulaBarInput.value).toBe("=SUM(1;2)");
    });
  });

  it("updates display language from settings and localizes toolbar chrome", async () => {
    await setSettings({locale: "en-US"});
    const user = userEvent.setup();
    const { container } = mount();
    const before = session.snapshot().workbook.document(), undoDepth = session.snapshot().history.undoDepth;

    expect(within(container).queryByRole("button", { name: "Settings", hidden: true })).toBeNull();
    await user.click(within(container).getByRole("menuitem", {name: "Edit"}));
    expect(within(container).getByRole("menuitem", {name: /Copy/})).toBeTruthy();
    fireEvent.keyDown(document, {key: "Escape"});

    runAppMenuCommand(container, "settings"); await act(async () => {});

    let dialog = within(container).getByRole("dialog", { name: "Global settings" });
    await user.selectOptions(within(dialog).getByLabelText("Display language"), "fr");
    await waitFor(() => {
      expect(within(container).getByRole("dialog", { name: "Paramètres globaux" })).toBeTruthy();
    });

    dialog = within(container).getByRole("dialog", { name: "Paramètres globaux" });
    await user.click(within(dialog).getByRole("button", { name: "Appliquer" }));

    await waitFor(() => {
      expect(displayLanguage).toBe("fr");
      expect(within(container).getByRole("menuitem", { name: "Fichier" })).toBeTruthy();

      expect(within(container).getByLabelText("Police")).toBeTruthy();
      expect(within(container).getByRole("button", { name: "Format numérique : Automatique" })).toBeTruthy();
      expect(within(container).getByRole("button", { name: "Bordures" })).toBeTruthy();
    });

    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().history.undoDepth).toBe(undoDepth);
    await user.click(within(container).getByRole("menuitem", {name: "Édition"}));
    expect(within(container).getByRole("menuitem", {name: /Copier/})).toBeTruthy();
    fireEvent.keyDown(document, {key: "Escape"});
    expect(runAppMenuCommand(container, "text-style-options").textContent).toBe("Style du texte et des cellules");
    const textStyle = within(container).getByRole("dialog", {name: "Style du texte et des cellules"});
    expect(within(textStyle).getByLabelText("Police (Personnalisé)")).toBeTruthy();
    fireEvent.keyDown(within(textStyle).getByLabelText("Police (Personnalisé)"), {key: "Escape"});
    await waitFor(() => expect(within(container).queryByRole("dialog", {name: "Style du texte et des cellules"})).toBeNull());

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    const mergeMenu = within(appMenuItem(container, "merge-horizontal").closest<HTMLElement>('[role="menu"]')!);
    expect(within(container).getByTestId("app-menu-submenu-format-merge").textContent).toBe("Fusionner les cellules");
    expect(mergeMenu.getByRole("menuitem", { name: "Fusionner horizontalement" })).toBeTruthy();
    expect(mergeMenu.getByRole("menuitem", { name: "Fusionner verticalement" })).toBeTruthy();
    fireEvent.keyDown(document, { key: "Escape" });

    runAppMenuCommand(container, "settings"); await act(async () => {});
    dialog = within(container).getByRole("dialog", { name: "Paramètres globaux" });
    expect(within(dialog).getByLabelText("Langue d'affichage")).toBeTruthy();
    expect(within(dialog).getByLabelText("Langue des fonctions")).toBeTruthy();
  });

  it("uses the configured default currency for toolbar presets", async () => {
    await setSettings({locale: "en-US"});
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setSettings({ currencySymbol: "€" });
      await setCellInput(0, 0, "1000.12");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Currency format"));

    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "€1,000.12")).toBeDefined();
      expect(cell(0, 0)?.format?.displayFormat).toBe("\"€\"#,##0.00");
      expect(within(container).getByRole("button", { name: "Number format: Currency" })).toBeTruthy();
    });
  });




});
