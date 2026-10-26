// @vitest-environment jsdom
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {appMenuItem} from "./workbook-toolbar-test-helpers";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {CellCoord} from "@msheet/core";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current validation tests must not load the legacy store.");});
describe("current workspace validation", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController, displayLanguage: "en" | "fr";
  let view: ReturnType<typeof render> | undefined;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); displayLanguage = "en"; view = undefined; session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const element = () => <WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />;
  const mount = () => (view = render(element()));
  const setDisplayLanguage = (language: "en" | "fr") => {displayLanguage = language; view?.rerender(element());};
  const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
  const setSelection = (start: CellCoord, end: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: start, ranges: [{start, end}]});
  const getCellData = (sheetId: string, row: number, col: number) => session.snapshot().workbook.cell(sheetId, {row, col});
  const setActiveCell = (cell: CellCoord) => setSelection(cell, cell);
  const getFormulaBarInput = (container: HTMLElement) => within(container).getByRole("textbox", {name: "Formula bar"}) as HTMLTextAreaElement;
  const setCellInput = (row: number, col: number, input: string) => execute({kind: "cells.write", sheetId: session.snapshot().activeSheetId, writes: [{row, col, input}]});
  it("toggles checkbox values with Space and pointer intents as separate history entries", async () => {
    const sheetId = session.snapshot().activeSheetId;
    await execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {kind: "boolean"},
      presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject",
    }});
    const blank = session.snapshot(), {container} = mount();
    fireEvent.keyDown(within(container).getByTestId("workbook-grid"), {key: " "});
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.value).toBe(true));
    fireEvent.click(within(container).getByTestId("data-validation-checkbox-0-0"));
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.value).toBe(false));
    expect(session.snapshot().history.undoDepth).toBe(blank.history.undoDepth + 2);
    expect(controller.getState().cellSelectionPointerId).toBeNull();
    await act(async () => {await session.undo();}); expect(getCellData(sheetId, 0, 0)?.value).toBe(true);
    await act(async () => {await session.undo();}); expect(getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(session.snapshot().workbook.document()).toEqual(blank.workbook.document());
  });
  it("selects an inactive checkbox cell before toggling it", async () => {
    const sheetId = session.snapshot().activeSheetId;
    await execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}], condition: {kind: "boolean"},
      presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject",
    }});
    setSelection({row: 0, col: 0}, {row: 0, col: 0}); const {container} = mount();
    fireEvent.click(within(container).getByTestId("data-validation-checkbox-1-0"));
    await waitFor(() => expect(getCellData(sheetId, 1, 0)?.value).toBe(true));
    expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 0});
  });
  it("opens and applies a literal-list data validation rule from the Data menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    const dataMenu = within(container).getByRole("menu", { name: "Data" });
    const validationCommand = within(dataMenu).getByRole("menuitem", {
      name: "Data validation…",
    });
    expect(validationCommand.getAttribute("data-command-id")).toBe("data-validation");
    await user.click(validationCommand);

    const before = session.snapshot();
    const dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    expect(within(dialog).getByTestId("panel-target").textContent).toBe("Applies to A1 · Sheet1");
    // A new rule starts at "Any value"; a list source is chosen explicitly.
    expect((within(dialog).getByTestId("data-validation-source-kind") as HTMLSelectElement).value).toBe("any");
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "literal");
    await user.type(within(dialog).getByTestId("data-validation-values-input"), "North\nSouth");
    await user.click(within(dialog).getByRole("button", { name: "More options" }));
    await user.type(within(dialog).getByTestId("data-validation-error-message"), "Pick a region");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.click(within(dialog).getByRole("button", { name: "Save" }));

    expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId).dataValidationRules).toMatchObject([
      {
        condition: { kind: "list", source: {kind: "literal", values: ["North", "South"]} },
        errorMessage: { message: "Pick a region" },
        invalidBehavior: "reject",
      },
    ]);
    // The panel stays on its target with the saved rule and a clean draft.
    await waitFor(() => expect((within(dialog).getByRole("button", { name: "Save" }) as HTMLButtonElement).disabled).toBe(true));
    expect((within(dialog).getByTestId("data-validation-source-kind") as HTMLSelectElement).value).toBe("literal");
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  });

  it("configures a checkbox validation rule and toggles it with click, Space, and undo", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    const dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "checkbox");
    await user.click(within(dialog).getByRole("button", { name: "Save" }));

    const sheetId = session.snapshot().activeSheetId;
    expect(session.snapshot().workbook.dataValidation(sheetId, {row: 0, col: 0})?.rule).toMatchObject({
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

    await act(async () => {await session.undo();});
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input ?? "").toBe(""));
    await act(async () => {await session.redo();});
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("TRUE"));

    checkbox = within(container).getByRole("checkbox", { name: "Checkbox: Checked" });
    fireEvent.click(checkbox);
    checkbox.focus();
    await user.keyboard(" ");
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("TRUE"));
    await act(async () => {await session.undo();});
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("FALSE"));

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByRole("checkbox", { name: "Case à cocher: Décochée" }))
        .toBeTruthy();
    });

    await act(async () => {
      await execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}],
        condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject",
      }});
      setSelection({row: 0, col: 0}, {row: 0, col: 0});
    });
    const inactiveCheckbox = within(container).getByTestId("data-validation-checkbox-2-0");
    fireEvent.click(inactiveCheckbox);
    await waitFor(() => {
      expect(session.snapshot().selection.activeCell).toEqual({ row: 2, col: 0 });
      expect(getCellData(sheetId, 2, 0)?.input).toBe("TRUE");
    });

    await act(async () => {
      session.beginEdit("maybe");
      expect(await session.commitEdit()).toMatchObject({status: "rejected"});
    });
    await waitFor(() => {
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("Saisissez TRUE ou FALSE.");
    });
    act(() => setDisplayLanguage("en"));
  });

  it("keeps an authored boolean validation message verbatim across localization", async () => {
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;

    await act(async () => {
      await execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
        condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject",
        errorMessage: {message: "Enter TRUE or FALSE."},
      }});
      setDisplayLanguage("fr");
      session.beginEdit("maybe");
      expect(await session.commitEdit()).toMatchObject({status: "rejected"});
    });

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("Enter TRUE or FALSE.");
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .not.toContain("Saisissez TRUE ou FALSE.");
    });
    act(() => setDisplayLanguage("en"));
  });

  it("authors formula-backed numeric validation operands from the dialog", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    act(() => setSelection({ row: 0, col: 0 }, { row: 1, col: 0 }));
    const before = session.snapshot();

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    const dialog = await within(container).findByRole("complementary", { name: "Data validation" });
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
      expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
    });
    const operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    await user.type(operand, "*2");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.click(within(dialog).getByRole("button", { name: "Save" }));

    const sheetId = session.snapshot().activeSheetId;
    expect(session.snapshot().workbook.dataValidation(sheetId, {row: 1, col: 0})?.rule.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=B1*2" },
        formulaAnchor: { row: 0, col: 0 },
      });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    expect((within(container).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("=B1*2");
    await user.click(within(await within(container).findByRole("complementary", { name: "Data validation" })).getByRole("button", {name: "Cancel"}));
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  });

  it("configures and enforces custom-formula validation across app write paths", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    act(() => setSelection({ row: 0, col: 0 }, { row: 3, col: 0 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    let dialog = await within(container).findByRole("complementary", { name: "Data validation" });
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
      expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
    });
    const formula = within(dialog).getByTestId("data-validation-custom-formula") as HTMLInputElement;
    await user.clear(formula);
    await user.type(formula, "=AND(A1>0,A1<10)");
    await user.click(within(dialog).getByTestId("data-validation-allow-blank"));
    await user.click(within(dialog).getByRole("button", { name: "Save" }));

    const sheetId = session.snapshot().activeSheetId;
    expect(session.snapshot().workbook.dataValidation(sheetId, {row: 3, col: 0})?.rule.condition)
      .toEqual({
        kind: "customFormula",
        formula: "=AND(A1>0,A1<10)",
        formulaAnchor: { row: 0, col: 0 },
      });

    const authored = session.snapshot();
    await act(async () => {
      session.beginEdit("11");
      expect(await session.commitEdit()).toMatchObject({status: "rejected"});
    });
    await waitFor(() => {
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("Enter a value that satisfies the custom formula.");
    });
    expect(session.snapshot().workbook.document()).toEqual(authored.workbook.document());
    expect(session.snapshot().history).toEqual(authored.history);
    await act(async () => {
      session.setEditInput("5");
      expect(await session.commitEdit()).toMatchObject({status: "committed"});
      setActiveCell({ row: 1, col: 0 });
    });

    const accepted = session.snapshot();
    expect(accepted.history.undoDepth).toBe(authored.history.undoDepth + 1);
    const formulaBar = getFormulaBarInput(container);
    await user.click(formulaBar);
    await user.type(formulaBar, "0");
    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(session.snapshot().editing?.cell).toEqual({ row: 1, col: 0 });
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("Enter a value that satisfies the custom formula.");
    });
    act(() => session.cancelEdit());

    act(() => setActiveCell({ row: 2, col: 0 }));
    await act(async () => {expect(await session.pasteText("-1")).toMatchObject({status: "rejected", code: "dataValidation"});});
    act(() => setActiveCell({ row: 0, col: 0 }));
    await act(async () => {expect(await session.clearSelection("content")).toMatchObject({status: "rejected", code: "dataValidation"});});
    expect(getCellData(sheetId, 0, 0)?.input).toBe("5");

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByRole("menuitem", { name: "Données" })).toBeTruthy();
    });
    await act(async () => {
      setActiveCell({ row: 3, col: 0 });
      session.beginEdit("10");
      expect(await session.commitEdit()).toMatchObject({status: "rejected"});
    });
    await waitFor(() => {
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("Saisissez une valeur qui respecte la formule personnalisée.");
    });
    act(() => session.cancelEdit());

    await user.click(within(container).getByRole("menuitem", { name: "Données" }));
    await user.click(within(container).getByRole("menuitem", { name: "Validation des données…" }));
    dialog = await within(container).findByRole("complementary", { name: "Validation des données" });
    expect((within(dialog).getByTestId("data-validation-custom-formula") as HTMLInputElement).value)
      .toBe("=AND(A1>0,A1<10)");
    expect(within(dialog).getByRole("option", { name: "Formule personnalisée" })).toBeTruthy();
    await user.click(within(dialog).getByRole("button", { name: "Annuler" }));
    expect(session.snapshot().workbook.document()).toEqual(accepted.workbook.document());
    expect(session.snapshot().history).toEqual(accepted.history);
    act(() => setDisplayLanguage("en"));
  });

  it("configures text-length validation in English and French and validates calculated text", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    act(() => setSelection({ row: 0, col: 0 }, { row: 0, col: 0 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    let dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "textLength");
    expect(within(dialog).getByText("Minimum length")).toBeTruthy();
    const operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    const operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "2");
    await user.clear(operand2);
    await user.type(operand2, "4");
    await user.click(within(dialog).getByRole("button", { name: "Save" }));

    const sheetId = session.snapshot().activeSheetId;
    expect(session.snapshot().workbook.dataValidation(sheetId, {row: 0, col: 0})?.rule?.condition).toMatchObject({
      kind: "number",
      mode: "textLength",
      operator: "between",
      operand: { kind: "literal", value: 2 },
      operand2: { kind: "literal", value: 4 },
    });

    await act(async () => {
      session.beginEdit('="abc"');
      expect(await session.commitEdit()).toMatchObject({status: "committed"});
    });
    expect(getCellData(sheetId, 0, 0)?.input).toBe('="abc"');
    const accepted = session.snapshot();
    await act(async () => {
      session.beginEdit('="a"');
      expect(await session.commitEdit()).toMatchObject({status: "rejected"});
    });
    await waitFor(() => {
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("Enter text with a valid length.");
    });

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("Saisissez un texte dont la longueur respecte la règle de validation.");
    });

    act(() => session.cancelEdit());
    await user.click(within(container).getByRole("menuitem", { name: "Données" }));
    await user.click(within(container).getByRole("menuitem", { name: "Validation des données…" }));
    dialog = await within(container).findByRole("complementary", { name: "Validation des données" });
    expect(within(dialog).getByText("Longueur minimale")).toBeTruthy();
    expect((within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("2");
    await user.click(within(dialog).getByRole("button", { name: "Annuler" }));
    expect(session.snapshot().workbook.document()).toEqual(accepted.workbook.document());
    expect(session.snapshot().history).toEqual(accepted.history);
    act(() => setDisplayLanguage("en"));
  });

  it("configures and reopens date and time validation operands", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    act(() => setSelection({ row: 0, col: 0 }, { row: 0, col: 0 }));
    const before = session.snapshot();

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    let dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "date");
    expect(within(dialog).getByText("Start date")).toBeTruthy();
    let operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    let operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "2026-08-01");
    await user.clear(operand2);
    await user.type(operand2, "2026-08-31");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.click(within(dialog).getByRole("button", { name: "Save" }));

    const sheetId = session.snapshot().activeSheetId;
    expect(session.snapshot().workbook.dataValidation(sheetId, {row: 0, col: 0})?.rule?.condition)
      .toMatchObject({ kind: "number", mode: "date", operator: "between", operand: {kind: "literal", value: 46235}, operand2: {kind: "literal", value: 46265} });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    expect((within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("8/1/2026");
    expect((within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("8/31/2026");
    await user.click(within(dialog).getByRole("button", { name: "Cancel" }));

    const dated = session.snapshot();
    act(() => setActiveCell({ row: 1, col: 0 }));
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "time");
    expect(within(dialog).getByText("Start time")).toBeTruthy();
    operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "09:00:00");
    await user.clear(operand2);
    await user.type(operand2, "17:00:00");
    expect(session.snapshot().workbook.document()).toEqual(dated.workbook.document());
    expect(session.snapshot().history).toEqual(dated.history);
    await user.click(within(dialog).getByRole("button", { name: "Save" }));

    expect(session.snapshot().workbook.dataValidation(sheetId, {row: 1, col: 0})?.rule?.condition)
      .toMatchObject({ kind: "number", mode: "time", operator: "between", operand: {kind: "literal", value: 9 / 24}, operand2: {kind: "literal", value: 17 / 24} });
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 2);
    await user.click(within(container).getByRole("menuitem", {name: "Data"}));
    await user.click(within(container).getByRole("menuitem", {name: "Data validation…"}));
    dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    expect((within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value).toBe("9:00:00 AM");
    expect((within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value).toBe("5:00:00 PM");
    await user.click(within(dialog).getByRole("button", {name: "Cancel"}));
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().history).toEqual(after.history);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(dated.workbook.document());
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo(); await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  });

  it("seeds missing second operands from an existing temporal rule's mode", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;
    await act(async () => {
      await execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "number", mode: "date", operator: "equal", operand: {kind: "literal", value: 46235}},
      }});
      setActiveCell({ row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    let dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    await user.selectOptions(
      within(dialog).getByTestId("data-validation-numeric-operator"),
      "between",
    );
    expect((within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("9999-12-31");
    await user.click(within(dialog).getByRole("button", { name: "Save" }));
    expect(session.snapshot().workbook.dataValidation(sheetId, {row: 0, col: 0})?.rule?.condition)
      .toMatchObject({
        mode: "date",
        operator: "between",
        operand2: { kind: "literal", value: 2_958_465 },
      });

    await act(async () => {
      await execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "number", mode: "time", operator: "lessThan", operand: {kind: "literal", value: 17 / 24}},
      }});
      setActiveCell({ row: 1, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    await user.selectOptions(
      within(dialog).getByTestId("data-validation-numeric-operator"),
      "between",
    );
    expect((within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("23:59:59");
    await user.click(within(dialog).getByRole("button", { name: "Save" }));
    const timeCondition = session.snapshot().workbook.dataValidation(sheetId, {row: 1, col: 0})?.rule?.condition;
    expect(timeCondition).toMatchObject({ mode: "time", operator: "between" });
    expect(timeCondition?.kind === "number" && timeCondition.operand2?.kind === "literal"
      ? timeCondition.operand2.value
      : null).toBeCloseTo(86_399 / 86_400);
  });

  it("configures range and named-range validation sources from the dialog", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const targetSheetId = session.snapshot().activeSheetId;
    let sourceSheetId = "";

    await act(async () => {
      await setCellInput(0, 4, "Open");
      await setCellInput(1, 4, "Closed");
      await execute({kind: "sheet.create", name: "Source"});
      sourceSheetId = session.snapshot().workbook.sheets.find(sheet => sheet.name === "Source")!.id;
      session.activateSheet(sourceSheetId);
      await setCellInput(0, 4, "Open");
      await setCellInput(1, 4, "Closed");
      session.activateSheet(targetSheetId);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    const before = session.snapshot();
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    let dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "range");
    await user.click(within(dialog).getByTestId("data-validation-source-range-pick"));
    expect(within(container).getByTestId("data-validation-source-range").getAttribute("data-picking"))
      .toBe("true");
    await act(async () => {
      session.activateSheet(sourceSheetId);
      setSelection({ row: 0, col: 4 }, { row: 1, col: 4 });
    });
    fireEvent.mouseUp(document.body);
    expect(within(container).getByTestId("data-validation-source-range").getAttribute("data-picking"))
      .toBe("true");
    expect(session.snapshot().activeSheetId).toBe(sourceSheetId);
    await user.click(within(dialog).getByTestId("data-validation-source-range-done"));
    await waitFor(() => {
      expect((within(container).getByTestId("data-validation-source-range") as HTMLInputElement).value)
        .toBe("E1:E2");
      expect(within(container).getByTestId("data-validation-source-range").getAttribute("data-picking"))
        .toBe("false");
      expect(session.snapshot().activeSheetId).toBe(targetSheetId);
      expect(session.snapshot().selection.activeCell)
        .toEqual({ row: 0, col: 0 });
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.click(within(dialog).getByRole("button", { name: "Save" }));

    await waitFor(() => {
      expect((session.snapshot().workbook.dataValidation(targetSheetId, {row: 0, col: 0})?.rule.condition as {source: unknown}).source)
        .toEqual({
          kind: "range",
          sheetId: sourceSheetId,
          range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
        });
      expect((within(dialog).getByRole("button", { name: "Save" }) as HTMLButtonElement).disabled).toBe(true);
    });

    await act(async () => {
      setSelection({ row: 0, col: 4 }, { row: 1, col: 4 });
    });
    await act(async () => {expect(await session.commitNameBoxValue("Statuses")).toMatchObject({ok: true});});
    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    const ranged = session.snapshot();
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "namedRange");
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-named-range"), "Statuses");
    await user.click(within(dialog).getByRole("button", { name: "Save" }));
    await waitFor(() => {
      expect((session.snapshot().workbook.dataValidation(targetSheetId, {row: 0, col: 0})?.rule.condition as {source: unknown}).source)
        .toEqual({ kind: "namedRange", name: "Statuses" });
      expect((within(dialog).getByRole("button", { name: "Save" }) as HTMLButtonElement).disabled).toBe(true);
    });
    const named = session.snapshot();
    expect(named.history.undoDepth).toBe(ranged.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(ranged.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(named.workbook.document());
  });

  it("localizes a broken validation source in the dialog", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;

    await act(async () => {
      await setCellInput(0, 4, "Open");
      await setCellInput(1, 4, "Closed");
      await execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "list", source: {kind: "range", sheetId, range: {start: {row: 0, col: 4}, end: {row: 1, col: 4}}}},
      }});
      await execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 0, count: 2});
      setSelection({ row: 3, col: 0 }, { row: 3, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    const dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    expect(dialog.textContent).toContain("The validation source range was deleted.");

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(dialog.textContent).toContain("La plage source de validation a été supprimée.");
      expect(dialog.textContent).not.toContain("The validation source range was deleted.");
    });
  });

  it("localizes broken validation-source feedback for rejected edits and clears", async () => {
    const { container } = mount();
    const targetSheetId = session.snapshot().activeSheetId;
    await act(async () => {
      await execute({kind: "sheet.create", name: "Source"});
      const sourceSheetId = session.snapshot().workbook.sheets.find(sheet => sheet.name === "Source")!.id;
      session.activateSheet(sourceSheetId);
      await execute({kind: "cells.write", sheetId: targetSheetId, writes: [{row: 0, col: 0, input: "Open"}]});
      await execute({kind: "cells.write", sheetId: sourceSheetId, writes: [{row: 0, col: 0, input: "Open"}, {row: 1, col: 0, input: "Closed"}]});
      await execute({kind: "dataValidation.create", sheetId: targetSheetId, definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: false, invalidBehavior: "reject",
        condition: {kind: "list", source: {kind: "range", sheetId: sourceSheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}}},
      }});
      await execute({kind: "sheet.spliceAxis", sheetId: sourceSheetId, axis: "row", operation: "delete", index: 0, count: 2});
      session.activateSheet(targetSheetId);
      setActiveCell({row: 0, col: 0});
      session.beginEdit("Open");
    });

    const before = session.snapshot();
    await act(async () => {
      expect(await session.commitEdit()).toMatchObject({status: "rejected"});
    });
    expect(within(container).getByTestId("workbook-validation-feedback").textContent)
      .toContain("The validation source range was deleted.");

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("La plage source de validation a été supprimée.");
    });

    await act(async () => {
      session.cancelEdit();
      expect(await session.clearSelection("content")).toMatchObject({status: "rejected"});
    });
    await waitFor(() => {
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("La plage source de validation a été supprimée.");
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("configures locale-aware decimal validation and enforces editor, formula-bar, and values-only paste writes", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await execute({kind: "workbook.setSettings", settings: {
        locale: "fr-FR",
        decimalSeparator: ",",
        thousandsSeparator: " ",
      }});
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    const dialog = await within(container).findByRole("complementary", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "decimal");
    await user.selectOptions(within(dialog).getByTestId("data-validation-numeric-operator"), "between");
    const operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    const operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "1,5");
    await user.clear(operand2);
    await user.type(operand2, "2,5");
    await user.click(within(dialog).getByRole("button", { name: "Save" }));

    const sheetId = session.snapshot().activeSheetId;
    expect(session.snapshot().workbook.dataValidation(sheetId, {row: 0, col: 0})?.rule.condition).toEqual({
      kind: "number",
      mode: "decimal",
      operator: "between",
      operand: { kind: "literal", value: 1.5 },
      operand2: { kind: "literal", value: 2.5 },
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation…" }));
    const reopened = await within(container).findByRole("complementary", { name: "Data validation" });
    expect((within(reopened).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("1,5");
    expect((within(reopened).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("2,5");
    await user.click(within(reopened).getByRole("button", { name: "Cancel" }));

    const authored = session.snapshot();
    const grid = within(container).getByTestId("workbook-grid");
    grid.focus();
    await user.keyboard("3,5{Enter}");
    await waitFor(() => {
      expect(within(grid).getByLabelText("Cell editor")).toBeTruthy();
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("Enter a number that meets the validation rule.");
    });
    expect(session.snapshot().workbook.document()).toEqual(authored.workbook.document());
    expect(session.snapshot().history).toEqual(authored.history);
    const editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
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

    const accepted = session.snapshot();
    act(() => setActiveCell({ row: 2, col: 0 }));
    await user.click(formulaBar);
    await user.type(formulaBar, "=1/2");
    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(session.snapshot().editing?.cell).toEqual({ row: 2, col: 0 });
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("Enter a number that meets the validation rule.");
    });
    expect(session.snapshot().workbook.document()).toEqual(accepted.workbook.document());
    expect(session.snapshot().history).toEqual(accepted.history);
    await act(async () => {
      session.cancelEdit();
      await setCellInput(0, 1, "3");
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
      expect(session.copySelection().status).toBe("copied");
      setActiveCell({ row: 3, col: 0 });
    });
    const beforePaste = session.snapshot(), clipboard = session.exportClipboardDocuments();
    await user.click(appMenuItem(container, "paste-special-values"));
    expect(getCellData(sheetId, 3, 0)).toBeUndefined();

    await act(async () => {
      setDisplayLanguage("fr");
      session.beginEdit("3,5");
      expect(await session.commitEdit()).toMatchObject({status: "rejected"});
    });
    await waitFor(() => {
      expect(within(container).getByTestId("workbook-validation-feedback").textContent)
        .toContain("Saisissez un nombre qui respecte la règle de validation.");
    });
    expect(session.snapshot().workbook.document()).toEqual(beforePaste.workbook.document());
    expect(session.snapshot().history).toEqual(beforePaste.history);
    expect(session.exportClipboardDocuments()).toEqual(clipboard);
    act(() => setDisplayLanguage("en"));
  });

});
