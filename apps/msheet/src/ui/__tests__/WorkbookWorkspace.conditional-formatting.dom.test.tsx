// @vitest-environment jsdom
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, createWorkbookPivotInsertion, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {loadWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import {getWorkbookCellReadModel} from "@msheet/session/runtime";
import type {CellCoord, ConcreteCellFormat as CellFormat, ConditionalFormatCondition, SelectionRange} from "@msheet/core";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout, getGridCanvas, findLastCanvasFillRectIndex, findLastCanvasTextOperation, findLastCanvasFillIndex, expectFormulaReferenceCanvas} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current conditional-format tests must not load the legacy store.");});
import {Profiler} from "react";
import {WorkbookConditionalFormatPanel} from "../WorkbookConditionalFormatPanel";
import {DISPLAY_FORMAT_PERCENT_VALUE} from "@msheet/session/runtime";
import {buildDateSerial, localDateTimeSerial, captureEvaluationClock} from "@msheet/core/temporal";
import {chooseConditionalFormatDisplayFormat, chooseConditionalFormatFontFamily, chooseConditionalFormatRule, chooseConditionalFormatTextWrapping, resetConditionalFormatColor, setConditionalFormatColor} from "./conditional-format-dom-test-harness";
describe("current workspace conditional formatting interactions", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController, displayLanguage: "en" | "fr";
  const onError = vi.fn();
  beforeEach(() => {
    mockGridLayout(); displayLanguage = "en";
    session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError);
    controller = new WorkbookInteractionController(session, onError);
  });
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={onError}
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
  const setCellInput = (row: number, col: number, input: string) => execute({kind: "cells.write", sheetId: session.snapshot().activeSheetId, writes: [{row, col, input}]});
  const setSelection = (start: CellCoord, end: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: start, ranges: [{start, end}]});
  const setActiveCell = (cell: CellCoord) => setSelection(cell, cell);
  const addSelectionRange = (start: CellCoord, end: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: start, ranges: [...session.snapshot().selection.ranges, {start, end}]});
  const setSettings = (settings: Extract<WorkbookCommand, {kind: "workbook.setSettings"}>["settings"]) => execute({kind: "workbook.setSettings", settings});
  const getActiveSheet = () => {const snapshot = session.snapshot(), sheet = snapshot.workbook.sheet(snapshot.activeSheetId);
    return {...sheet, cells: Object.fromEntries(snapshot.workbook.document().sheets[snapshot.activeSheetId].cells.map(entry => [`${entry.row},${entry.col}`, entry.data]))};};
  const getEffectiveCellFormat = (_sheet: unknown, coord: CellCoord, _base?: unknown) => getWorkbookCellReadModel(session.snapshot(), coord).cell?.format;
  const defineNamedRange = async (name: string) => {const range = session.snapshot().selection.ranges[0]!;
    await execute({kind: "name.setRange", sheetId: session.snapshot().activeSheetId, name, start: range.start, end: range.end}); return true;};
  const addConditionalFormatRule = (condition: ConditionalFormatCondition, format: Partial<CellFormat>, ranges?: SelectionRange[], stopIfTrue?: boolean) => execute({kind: "conditionalFormat.create", position: "first", sheetId: session.snapshot().activeSheetId,
    definition: {condition, format, ranges: ranges ?? session.snapshot().selection.ranges, stopIfTrue}});
  const addGreaterThanConditionalFormatRule = (value: number, format: Partial<CellFormat>, ranges?: SelectionRange[], stopIfTrue?: boolean) => addConditionalFormatRule({type: "cellValue", operator: "greaterThan", value}, format, ranges, stopIfTrue);
  const dragCells = async (container: HTMLElement, startRow: number, startCol: number, endRow: number, endCol: number) => {
    const grid = within(container).getByTestId("workbook-grid"), event = {pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, buttons: 1};
    await act(async () => {fireEvent.pointerDown(grid, {...event, clientX: 60 + startCol * 100, clientY: 34 + startRow * 24});});
    await act(async () => {fireEvent.pointerMove(grid, {...event, clientX: 60 + endCol * 100, clientY: 34 + endRow * 24});});
    await act(async () => {fireEvent.pointerUp(grid, {...event, buttons: 0, clientX: 60 + endCol * 100, clientY: 34 + endRow * 24});});
  };
  const clickCell = (container: HTMLElement, row: number, col: number) => dragCells(container, row, col, row, col);
  const commitPick = () => act(async () => {fireEvent.keyDown(document.body, {key: "Enter"});});
it("keeps color and border controls next to font styling", () => {
    const { container } = mount();
    const toolbar = within(container).getByTestId("workbook-formatting-toolbar");
    const controls = ["Strikethrough", "Text color", "Background color", "Conditional formatting", "Borders", "Align left"];
    // The responsive toolbar can separate primary controls from overflow, but
    // the styling controls retain their group and logical order.
    const labels = Array.from(toolbar.querySelectorAll("button,select,summary[role=button]")).map(element => element.getAttribute("aria-label") ?? element.textContent ?? "")
      .filter(label => controls.includes(label));
    expect(labels).toEqual(controls);
  });

  it("creates a greater-than conditional format from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "4");
      await setCellInput(1, 0, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    expect(within(panel).queryByRole("textbox", { name: "Apply to range" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    expect(applyRange.value).toBe("A1:A2");
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#d7f4df",
    );
    await setConditionalFormatColor(
      user,
      panel,
      "Text color",
      "conditional-format-text-color-more-input",
      "#0b8043",
    );
    await user.click(within(panel).getByRole("button", { name: "Bold" }));
    await user.click(within(panel).getByRole("button", { name: "Underline" }));
    await user.click(within(panel).getByRole("checkbox", { name: "Stop if true" }));
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats).toHaveLength(1);
      expect(sheet.conditionalFormats?.[0]?.stopIfTrue).toBe(true);
      expect(sheet.conditionalFormats?.[0]?.format).toMatchObject({
        bgColor: "#d7f4df",
        textColor: "#0b8043",
        bold: true,
        underline: true,
      });
      expect(within(panel).getByText("Greater than 5")).toBeTruthy();
      expect(sheet.cells["1,0"]?.format).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)).toMatchObject({
        bgColor: "#d7f4df",
        textColor: "#0b8043",
        bold: true,
        underline: true,
      });
      expect(findLastCanvasFillRectIndex(canvas, "#d7f4df")).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasTextOperation(canvas, "8")?.fillStyle).toBe("#0b8043");
      expect(within(panel).queryByRole("textbox", { name: "Apply to range" })).toBeNull();
    });
  });

  it("creates a semantic conditional format for all values of a Pivot measure", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotTableId = "";

    await act(async () => {
      await session.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
      setSelection({row: 0, col: 0}, {row: 2, col: 2});
      const insertion = createWorkbookPivotInsertion(session), model = insertion.read();
      if (!model.enabled) throw Error("Expected valid Pivot source");
      expect((await insertion.submit({name: model.name, destination: {kind: "newSheet", name: model.newSheetName}, initialFieldPlacement: "automatic"})).status).toBe("committed");
      insertion.dispose(); pivotTableId = session.snapshot().workbook.pivotReports()[0].id;
      setActiveCell({ row: 1, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const scope = within(panel).getByRole("combobox", { name: "Apply rule to" });
    await user.selectOptions(scope, "pivotTableValues");
    expect((within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement).disabled)
      .toBe(true);
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const rule = getActiveSheet().conditionalFormats?.[0];
      expect(rule?.scope).toEqual({
        kind: "pivotTableValues",
        pivotTableId,
        measureId: "measure-2",
      });
      expect(rule?.ranges.length).toBeGreaterThan(0);
      expect(within(panel).getByText(/all Sum of Sales values/)).toBeTruthy();
    });
  });

  it("uses the active argument separator for conditional format multi-ranges", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setSettings({ locale: "fr-FR", decimalSeparator: "," });
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addSelectionRange({ row: 0, col: 2 }, { row: 0, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    expect(applyRange.value).toBe("A1; C1");

    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");
    await user.click(within(panel).getByRole("button", { name: "Bold" }));
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      expect(getActiveSheet().conditionalFormats?.[0]?.ranges).toEqual([
        { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
        { start: { row: 0, col: 2 }, end: { row: 0, col: 2 } },
      ]);
      expect(within(panel).getByText("Range A1; C1")).toBeTruthy();
    });
  });

  it("creates a bold-only conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "4");
      await setCellInput(1, 0, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");

    await resetConditionalFormatColor(user, panel, "Fill color");
    await resetConditionalFormatColor(user, panel, "Text color");
    const addRule = within(panel).getByRole("button", { name: "Add rule" }) as HTMLButtonElement;
    expect(addRule.disabled).toBe(true);
    expect(within(panel).getByText("Choose at least one style.")).toBeTruthy();

    await user.click(within(panel).getByRole("button", { name: "Bold" }));
    expect(addRule.disabled).toBe(false);
    await user.click(addRule);

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.format).toEqual({ bold: true });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bold).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)).toMatchObject({
        bold: true,
      });
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.textColor).toBeUndefined();
    });
  });

  it("creates conditional format number format and alignment output from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "4");
      await setCellInput(1, 0, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");

    await resetConditionalFormatColor(user, panel, "Fill color");
    await resetConditionalFormatColor(user, panel, "Text color");
    expect((within(panel).getByRole("button", { name: "Add rule" }) as HTMLButtonElement).disabled).toBe(true);

    await chooseConditionalFormatDisplayFormat(user, panel, "Percent");
    await user.click(within(panel).getByRole("button", { name: "Align right" }));
    await user.click(within(panel).getByRole("button", { name: "Align bottom" }));
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.format).toEqual({
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        align: "right",
        verticalAlign: "bottom",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.displayFormat).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)).toMatchObject({
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        align: "right",
        verticalAlign: "bottom",
      });
    });
  });

  it("creates conditional format font and wrapping output from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "4");
      await setCellInput(1, 0, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");

    await resetConditionalFormatColor(user, panel, "Fill color");
    await resetConditionalFormatColor(user, panel, "Text color");
    expect((within(panel).getByRole("button", { name: "Add rule" }) as HTMLButtonElement).disabled).toBe(true);

    await chooseConditionalFormatFontFamily(user, panel, "Georgia");
    const fontSize = within(panel).getByLabelText("Font size") as HTMLInputElement;
    await user.clear(fontSize);
    await user.type(fontSize, "18{enter}");
    await chooseConditionalFormatTextWrapping(user, panel, "Wrap");
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.format).toEqual({
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.fontFamily).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)).toMatchObject({
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
      });
    });
  });

  it("creates a comparison conditional format with a formula operand", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "3");
      await setCellInput(1, 0, "7");
      await setCellInput(0, 1, "4");
      await setCellInput(1, 1, "6");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    fireEvent.change(threshold, {
      target: { value: "=$B1" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=$B1" },
      });
      expect(within(panel).getByText("Greater than =$B1")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("validates formula operands before adding a conditional format rule", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "7");
      await setCellInput(0, 1, "5");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));

    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    const addButton = within(panel).getByRole("button", { name: "Add rule" }) as HTMLButtonElement;

    fireEvent.change(threshold, {
      target: { value: "=B1+" },
    });
    expect(addButton.disabled).toBe(true);
    expect(threshold.getAttribute("aria-invalid")).toBe("true");
    expect(within(panel).getByText("Enter a number or valid formula")).toBeTruthy();

    fireEvent.change(threshold, {
      target: { value: "=B1" },
    });
    await waitFor(() => {
      expect(addButton.disabled).toBe(false);
      expect(within(panel).queryByText("Enter a number or valid formula")).toBeNull();
    });
    await user.click(addButton);

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=B1" },
      });
      expect(within(panel).getByText("Greater than =B1")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("creates and edits a between conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "7");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Between");
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    const threshold2 = within(panel).getByRole("textbox", { name: "Second threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");
    await user.clear(threshold2);
    await user.type(threshold2, "10");
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "between",
        value: 5,
        value2: 10,
      });
      expect(within(panel).getByText("Between 5 and 10")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
    });

    await user.click(within(panel).getByRole("button", { name: "Edit rule Between 5 and 10" }));
    await chooseConditionalFormatRule(user, panel, "Less than or equal to");
    expect(within(panel).queryByRole("textbox", { name: "Second threshold" })).toBeNull();
    const editThreshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(editThreshold);
    await user.type(editThreshold, "6");
    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "lessThanOrEqual",
        value: 6,
      });
      expect(within(panel).getByText("Less than or equal to 6")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("shows conditional format rule families inline and scopes visible variants to the selected family", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));

    const chooser = within(panel).getByTestId("conditional-format-rule-chooser");
    const familyButton = within(chooser).getByTestId("conditional-format-rule-family-select");
    const optionButton = within(chooser).getByTestId("conditional-format-rule-option-select");

    await user.click(familyButton);
    const familyMenu = await within(document.body).findByTestId("conditional-format-rule-family-menu");
    expect(
      within(familyMenu).getAllByRole("menuitemradio").map((option) => option.textContent),
    ).toEqual([
      "Cell state",
      "Visual",
      "Top / bottom & average",
      "Numbers",
      "Text",
      "Dates",
      "Formula",
    ]);
    await user.click(within(familyMenu).getByRole("menuitemradio", { name: "Numbers" }));

    await user.click(optionButton);
    let optionMenu = await within(document.body).findByTestId("conditional-format-rule-option-menu");
    expect(within(optionMenu).getAllByRole("menuitemradio").map((option) => option.textContent)).toContain("Greater than");
    expect(within(optionMenu).queryByRole("menuitemradio", { name: "Date is" })).toBeNull();

    await user.click(familyButton);
    await user.click(within(await within(document.body).findByTestId("conditional-format-rule-family-menu")).getByRole("menuitemradio", { name: "Dates" }));
    await user.click(optionButton);
    optionMenu = await within(document.body).findByTestId("conditional-format-rule-option-menu");
    expect(within(optionMenu).getAllByRole("menuitemradio").map((option) => option.textContent)).toContain("Date is");
    expect(within(optionMenu).queryByRole("menuitemradio", { name: "Greater than" })).toBeNull();

    await user.click(familyButton);
    await user.click(within(await within(document.body).findByTestId("conditional-format-rule-family-menu")).getByRole("menuitemradio", { name: "Top / bottom & average" }));
    await user.click(optionButton);
    optionMenu = await within(document.body).findByTestId("conditional-format-rule-option-menu");
    expect(within(optionMenu).getAllByRole("menuitemradio").map((option) => option.textContent)).toContain("Above average");
    expect(within(optionMenu).getAllByRole("menuitemradio").map((option) => option.textContent)).toContain("Top values");
    expect(within(optionMenu).queryByRole("menuitemradio", { name: "Date is" })).toBeNull();

    await user.click(familyButton);
    await user.click(within(await within(document.body).findByTestId("conditional-format-rule-family-menu")).getByRole("menuitemradio", { name: "Formula" }));
    await user.click(optionButton);
    optionMenu = await within(document.body).findByTestId("conditional-format-rule-option-menu");
    expect(within(optionMenu).getAllByRole("menuitemradio").map((option) => option.textContent)).toEqual(["Custom formula is"]);
  });

  it("creates text and blank conditional formats from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Project Alpha");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Text contains");
    const textValue = within(panel).getByRole("textbox", { name: "Text" }) as HTMLInputElement;
    await user.type(textValue, "alpha");
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "text",
        operator: "contains",
        value: "alpha",
      });
      expect(within(panel).getByText("Text contains alpha")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBeUndefined();
    });

    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Is empty");
    expect(within(panel).queryByRole("textbox", { name: "Text" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "blank",
        operator: "blank",
      });
      expect(within(panel).getByText("Is empty")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("uses grid-picked references for text conditional format operands", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Project Alpha");
      await setCellInput(0, 1, "Alpha");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Text contains");

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    const textValue = within(panel).getByRole("textbox", { name: "Text" }) as HTMLInputElement;
    await user.click(textValue);
    await clickCell(container, 0, 1);
    await commitPick();

    await waitFor(() => {
      expect(textValue.value).toBe("=B1");
      expectFormulaReferenceCanvas(container);
    });
    expect(applyRange.value).toBe("A1");

    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "text",
        operator: "contains",
        value: { kind: "formula", formula: "=B1" },
      });
      expect(within(panel).getByText("Text contains =B1")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("uses named ranges when grid-picking conditional format operands", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "Project Alpha");
      await setCellInput(0, 1, "Alpha");
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
      expect(await defineNamedRange("Needle")).toBe(true);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Text contains");

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    const textValue = within(panel).getByRole("textbox", { name: "Text" }) as HTMLInputElement;
    await user.click(textValue);
    await clickCell(container, 0, 1);
    await commitPick();

    await waitFor(() => {
      expect(textValue.value).toBe("=Needle");
      expectFormulaReferenceCanvas(container);
    });
    expect(applyRange.value).toBe("A1");

    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "text",
        operator: "contains",
        value: { kind: "formula", formula: "=Needle" },
      });
      expect(findLastCanvasFillRectIndex(canvas, "#fce8e6")).toBeGreaterThanOrEqual(0);
    });
  });

  it("creates a between conditional format with formula operands", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "5");
      await setCellInput(1, 0, "9");
      await setCellInput(0, 1, "4");
      await setCellInput(1, 1, "6");
      await setCellInput(0, 2, "10");
      await setCellInput(1, 2, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Between");

    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    const threshold2 = within(panel).getByRole("textbox", { name: "Second threshold" }) as HTMLInputElement;
    fireEvent.change(threshold, {
      target: { value: "=B1" },
    });
    fireEvent.change(threshold2, {
      target: { value: "=C1" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "between",
        value: { kind: "formula", formula: "=B1" },
        value2: { kind: "formula", formula: "=C1" },
      });
    });
  });

  it("creates duplicate and unique value conditional formats from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Alpha");
      await setCellInput(1, 0, "alpha");
      await setCellInput(2, 0, "Beta");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Duplicate values");
    expect(within(panel).queryByRole("textbox", { name: "Threshold" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "duplicateValues",
        operator: "duplicate",
      });
      expect(within(panel).getByText("Duplicate values")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.bgColor).toBeUndefined();
    });

    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Unique values");
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#d7f4df",
    );
    await setConditionalFormatColor(
      user,
      panel,
      "Text color",
      "conditional-format-text-color-more-input",
      "#0b8043",
    );
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "duplicateValues",
        operator: "unique",
      });
      expect(within(panel).getByText("Unique values")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.textColor).toBe("#0b8043");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#d7f4df");
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.textColor).toBeUndefined();
    });
  });

  it("creates error and no-error conditional formats from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "=1/0");
      await setCellInput(1, 0, "Done");
      await setCellInput(2, 0, "=2+2");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Errors");
    expect(within(panel).queryByRole("textbox", { name: "Threshold" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "error",
        operator: "error",
      });
      expect(within(panel).getByText("Errors")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBeUndefined();
    });

    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "No errors");
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#d7f4df",
    );
    await setConditionalFormatColor(
      user,
      panel,
      "Text color",
      "conditional-format-text-color-more-input",
      "#0b8043",
    );
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "error",
        operator: "nonError",
      });
      expect(within(panel).getByText("No errors")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.textColor).toBe("#a50e0e");
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.textColor).toBe("#0b8043");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#d7f4df");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.textColor).toBe("#0b8043");
    });
  });

  it("creates a two-color scale conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "0");
      await setCellInput(1, 0, "50");
      await setCellInput(2, 0, "100");
      await setCellInput(3, 0, "Text");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Color scale");
    expect(within(panel).queryByLabelText("Fill color")).toBeNull();
    fireEvent.change(within(panel).getByLabelText("Min color"), {
      target: { value: "#000000" },
    });
    fireEvent.change(within(panel).getByLabelText("Max color"), {
      target: { value: "#ffffff" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "colorScale",
        minColor: "#000000",
        maxColor: "#ffffff",
      });
      expect(within(panel).getByText("Color scale")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#000000");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#808080");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#ffffff");
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("creates a two-color scale conditional format with formula stop values from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "0");
      await setCellInput(1, 0, "50");
      await setCellInput(2, 0, "100");
      await setCellInput(0, 1, "25");
      await setCellInput(0, 2, "75");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Color scale");
    fireEvent.change(within(panel).getByLabelText("Min value type"), {
      target: { value: "formula" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value type"), {
      target: { value: "formula" },
    });
    fireEvent.change(within(panel).getByLabelText("Min value"), {
      target: { value: "=B1" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value"), {
      target: { value: "=C1" },
    });
    fireEvent.change(within(panel).getByLabelText("Min color"), {
      target: { value: "#000000" },
    });
    fireEvent.change(within(panel).getByLabelText("Max color"), {
      target: { value: "#ffffff" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "colorScale",
        minColor: "#000000",
        min: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        maxColor: "#ffffff",
        max: { type: "formula", value: { kind: "formula", formula: "=C1" } },
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#000000");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#808080");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#ffffff");
    });
  });

  it("creates a two-color scale conditional format with percent stop values from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "0");
      await setCellInput(1, 0, "25");
      await setCellInput(2, 0, "50");
      await setCellInput(3, 0, "75");
      await setCellInput(4, 0, "100");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Color scale");
    fireEvent.change(within(panel).getByLabelText("Min value type"), {
      target: { value: "percent" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value type"), {
      target: { value: "percentile" },
    });
    fireEvent.change(within(panel).getByLabelText("Min value"), {
      target: { value: "25" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value"), {
      target: { value: "75" },
    });
    fireEvent.change(within(panel).getByLabelText("Min color"), {
      target: { value: "#000000" },
    });
    fireEvent.change(within(panel).getByLabelText("Max color"), {
      target: { value: "#ffffff" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "colorScale",
        minColor: "#000000",
        min: { type: "percent", value: 25 },
        maxColor: "#ffffff",
        max: { type: "percentile", value: 75 },
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#000000");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#808080");
      expect(getEffectiveCellFormat(sheet, { row: 4, col: 0 }, sheet.cells["4,0"]?.format)?.bgColor).toBe("#ffffff");
    });
  });

  it("creates a three-color scale conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "0");
      await setCellInput(1, 0, "25");
      await setCellInput(2, 0, "50");
      await setCellInput(3, 0, "75");
      await setCellInput(4, 0, "100");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Color scale");
    await user.click(within(panel).getByRole("button", { name: "3-color" }));
    fireEvent.change(within(panel).getByLabelText("Min color"), {
      target: { value: "#000000" },
    });
    fireEvent.change(within(panel).getByLabelText("Mid color"), {
      target: { value: "#ff0000" },
    });
    fireEvent.change(within(panel).getByLabelText("Max color"), {
      target: { value: "#ffffff" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "colorScale",
        minColor: "#000000",
        midColor: "#ff0000",
        maxColor: "#ffffff",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#000000");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#800000");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#ff0000");
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.bgColor).toBe("#ff8080");
      expect(getEffectiveCellFormat(sheet, { row: 4, col: 0 }, sheet.cells["4,0"]?.format)?.bgColor).toBe("#ffffff");
    });

    await user.click(within(panel).getByRole("button", { name: "Edit rule Color scale" }));
    expect(within(panel).getByRole("button", { name: "3-color" }).getAttribute("aria-pressed")).toBe("true");
    expect((within(panel).getByLabelText("Mid color") as HTMLInputElement).value).toBe("#ff0000");
  });

  it("creates a three-color scale conditional format with a formula midpoint from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "0");
      await setCellInput(1, 0, "25");
      await setCellInput(2, 0, "50");
      await setCellInput(3, 0, "75");
      await setCellInput(4, 0, "100");
      await setCellInput(0, 1, "25");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Color scale");
    await user.click(within(panel).getByRole("button", { name: "3-color" }));
    fireEvent.change(within(panel).getByLabelText("Midpoint value type"), {
      target: { value: "formula" },
    });
    fireEvent.change(within(panel).getByLabelText("Midpoint value"), {
      target: { value: "=B1" },
    });
    fireEvent.change(within(panel).getByLabelText("Min color"), {
      target: { value: "#000000" },
    });
    fireEvent.change(within(panel).getByLabelText("Mid color"), {
      target: { value: "#ff0000" },
    });
    fireEvent.change(within(panel).getByLabelText("Max color"), {
      target: { value: "#ffffff" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "colorScale",
        minColor: "#000000",
        midColor: "#ff0000",
        mid: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        maxColor: "#ffffff",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#000000");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#ff0000");
      expect(getEffectiveCellFormat(sheet, { row: 4, col: 0 }, sheet.cells["4,0"]?.format)?.bgColor).toBe("#ffffff");
    });
  });

  it("creates a data bar conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "0");
      await setCellInput(1, 0, "50");
      await setCellInput(2, 0, "100");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Data bar");
    fireEvent.change(within(panel).getByLabelText("Min value type"), {
      target: { value: "number" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value type"), {
      target: { value: "number" },
    });
    fireEvent.change(within(panel).getByLabelText("Min value"), {
      target: { value: "0" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value"), {
      target: { value: "100" },
    });
    fireEvent.change(within(panel).getByLabelText("Bar color"), {
      target: { value: "#4f86f7" },
    });
    await user.click(within(panel).getByLabelText("Show value"));
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      const canvas = getGridCanvas(container);
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "dataBar",
        color: "#4f86f7",
        min: { type: "number", value: 0 },
        max: { type: "number", value: 100 },
        showValue: false,
      });
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.dataBar).toEqual({
        color: "#4f86f7",
        ratio: 0.5,
        axisRatio: 0,
        axisColor: "#6b7280",
        direction: "positive",
        showValue: false,
      });
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.dataBar).toEqual({
        color: "#4f86f7",
        ratio: 1,
        axisRatio: 0,
        axisColor: "#6b7280",
        direction: "positive",
        showValue: false,
      });
      expect(findLastCanvasFillRectIndex(canvas, "#4f86f7")).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasTextOperation(canvas, "50")).toBeUndefined();
    });
  });

  it("creates, evaluates, and paints an icon-set conditional format", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "0");
      await setCellInput(1, 0, "50");
      await setCellInput(2, 0, "100");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Icon set");
    await user.click(within(panel).getByRole("button", { name: "Icon style" }));
    await user.click(within(panel).getByRole("menuitemradio", {
      name: "3 traffic lights (rimmed)",
    }));
    expect(within(panel).getByTestId("conditional-format-icon-condition-high").textContent)
      .toContain("when value is ≥");
    expect(within(panel).getByTestId("conditional-format-icon-condition-middle").textContent)
      .toContain("when < 67 and ≥");
    expect(within(panel).getByTestId("conditional-format-icon-condition-low").textContent)
      .toContain("when < 33");
    await user.click(within(panel).getByRole("checkbox", { name: "Reverse icon order" }));
    await user.click(within(panel).getByRole("checkbox", { name: "Show icon only" }));
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      const canvas = getGridCanvas(container);
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "iconSet",
        iconSet: "3TrafficLights2",
        thresholds: [
          { type: "percent", value: 33 },
          { type: "percent", value: 67 },
        ],
        reverse: true,
        showValue: false,
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 })?.iconSet).toEqual({
        iconSet: "3TrafficLights2",
        iconIndex: 2,
        showValue: false,
      });
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 })?.iconSet?.iconIndex).toBe(0);
      expect(findLastCanvasFillIndex(canvas, "#16a34a")).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasTextOperation(canvas, "100")).toBeUndefined();
      expect(within(panel).getByText("Icon set: 3 traffic lights (rimmed)")).toBeTruthy();
    });
  });

  it("supports roving focus and typeahead in the icon-set picker", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Icon set");

    const trigger = within(panel).getByRole("button", { name: "Icon style" });
    act(() => trigger.focus());
    await user.keyboard("{ArrowDown}");
    const menu = await within(panel).findByRole("menu", { name: "Icon style" });
    const coloredArrows = within(menu).getByRole("menuitemradio", { name: "3 colored arrows" });
    const grayArrows = within(menu).getByRole("menuitemradio", { name: "3 gray arrows" });
    const trafficLights = within(menu).getByRole("menuitemradio", {
      name: "3 traffic lights (unrimmed)",
    });
    const rimmedTrafficLights = within(menu).getByRole("menuitemradio", {
      name: "3 traffic lights (rimmed)",
    });

    await waitFor(() => expect(document.activeElement).toBe(coloredArrows));
    expect(coloredArrows.getAttribute("tabindex")).toBe("0");
    expect(grayArrows.getAttribute("tabindex")).toBe("-1");

    await user.keyboard("{ArrowDown}");
    await waitFor(() => {
      expect(document.activeElement).toBe(grayArrows);
      expect(grayArrows.getAttribute("tabindex")).toBe("0");
      expect(coloredArrows.getAttribute("tabindex")).toBe("-1");
    });
    await user.keyboard("{End}");
    await waitFor(() => expect(document.activeElement).toBe(rimmedTrafficLights));
    await user.keyboard("{Home}");
    await waitFor(() => expect(document.activeElement).toBe(coloredArrows));
    await user.keyboard("tr");
    await waitFor(() => expect(document.activeElement).toBe(trafficLights));
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(within(panel).queryByRole("menu", { name: "Icon style" })).toBeNull();
      expect(document.activeElement).toBe(trigger);
      expect(trigger.textContent).toContain("3 traffic lights (unrimmed)");
    });

    await user.keyboard("{ArrowDown}");
    await waitFor(() => expect(document.activeElement).toBe(
      within(panel).getByRole("menuitemradio", { name: "3 traffic lights (unrimmed)" }),
    ));
    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(panel).queryByRole("menu", { name: "Icon style" })).toBeNull();
      expect(document.activeElement).toBe(trigger);
    });
  });

  it("keeps an icon-set threshold type when its value comes from a formula reference", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "0");
      await setCellInput(1, 0, "50");
      await setCellInput(2, 0, "100");
      await setCellInput(0, 1, "67");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Icon set");

    const highCondition = within(panel).getByTestId("conditional-format-icon-condition-high");
    const highValue = within(highCondition).getByRole("textbox", {
      name: "High icon starts at",
    }) as HTMLInputElement;
    const highType = within(highCondition).getByRole("combobox", {
      name: "High threshold type",
    }) as HTMLSelectElement;
    await user.click(within(highCondition).getByRole("button", {
      name: "Select a formula reference from the sheet",
    }));
    await clickCell(container, 0, 1);
    await commitPick();

    await waitFor(() => {
      expect(highValue.value).toBe("=B1");
      expect(highType.value).toBe("percent");
      expect(within(panel).getByTestId("conditional-format-icon-condition-middle").textContent)
        .toContain("when < Formula and ≥");
      expectFormulaReferenceCanvas(container);
    });

    await user.click(within(panel).getByRole("button", { name: "Add rule" }));
    await waitFor(() => {
      expect(getActiveSheet().conditionalFormats?.[0]?.condition).toEqual({
        type: "iconSet",
        iconSet: "3Arrows",
        thresholds: [
          { type: "percent", value: 33 },
          { type: "percent", value: { kind: "formula", formula: "=B1" } },
        ],
      });
    });
  });

  it("creates a mixed-sign data bar conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "-100");
      await setCellInput(1, 0, "-50");
      await setCellInput(2, 0, "0");
      await setCellInput(3, 0, "50");
      await setCellInput(4, 0, "100");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Data bar");
    fireEvent.change(within(panel).getByLabelText("Bar color"), {
      target: { value: "#4f86f7" },
    });
    fireEvent.change(within(panel).getByLabelText("Negative color"), {
      target: { value: "#fbbc04" },
    });
    fireEvent.change(within(panel).getByLabelText("Axis color"), {
      target: { value: "#111827" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      const canvas = getGridCanvas(container);
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "dataBar",
        color: "#4f86f7",
        negativeColor: "#fbbc04",
        axisColor: "#111827",
      });
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.dataBar).toEqual({
        color: "#fbbc04",
        ratio: 0.5,
        axisRatio: 0.5,
        axisColor: "#111827",
        direction: "negative",
        showValue: true,
      });
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.dataBar).toEqual({
        color: "#4f86f7",
        ratio: 0.5,
        axisRatio: 0.5,
        axisColor: "#111827",
        direction: "positive",
        showValue: true,
      });
      expect(findLastCanvasFillRectIndex(canvas, "#fbbc04")).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasFillRectIndex(canvas, "#4f86f7")).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasFillRectIndex(canvas, "#111827")).toBeGreaterThanOrEqual(0);
    });
  });

  it("creates ranked value conditional formats from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "1");
      await setCellInput(1, 0, "2");
      await setCellInput(2, 0, "2");
      await setCellInput(3, 0, "3");
      await setCellInput(4, 0, "4");
      await setCellInput(5, 0, "Text");
      setSelection({ row: 0, col: 0 }, { row: 5, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Bottom values");
    await user.click(within(panel).getByRole("button", { name: "%" }));
    const valueInput = within(panel).getByRole("spinbutton", { name: "Value" });
    await user.clear(valueInput);
    await user.type(valueInput, "40");
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#d7f4df",
    );
    await setConditionalFormatColor(
      user,
      panel,
      "Text color",
      "conditional-format-text-color-more-input",
      "#0b8043",
    );
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "rankedValues",
        direction: "bottom",
        mode: "percent",
        value: 40,
      });
      expect(within(panel).getByText("Bottom 40%")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#d7f4df");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#d7f4df");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.textColor).toBe("#0b8043");
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 5, col: 0 }, sheet.cells["5,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("waits for custom color persistence before submitting a conditional-format rule", async () => {
    const execute = session.execute.bind(session);
    let release!: () => void;
    const held = new Promise<void>(resolve => {release = resolve;});
    session = {...session, execute: async command => {
      if (command.kind === "workbook.rememberColor") await held;
      return execute(command);
    }};
    const user = userEvent.setup(), {container} = mount();
    await user.click(within(container).getByRole("button", {name: "Conditional formatting"}));
    const panel = within(container).getByRole("complementary", {name: "Conditional formatting"});
    await user.click(within(panel).getByRole("button", {name: "New rule"}));
    await chooseConditionalFormatRule(user, panel, "Above average");
    let ready = false;
    const color = setConditionalFormatColor(user, panel, "Fill color", "conditional-format-fill-color-more-input", "#fff4cc")
      .then(() => {ready = true;});
    try {
      await waitFor(() => expect(panel.querySelector("fieldset")?.disabled).toBe(true));
      expect(ready).toBe(false);
      expect(getActiveSheet().conditionalFormats).toHaveLength(0);
    } finally {await act(async () => {release();});}
    await color;
    expect(panel.querySelector("fieldset")?.disabled).toBe(false);
    await user.click(within(panel).getByRole("button", {name: "Add rule"}));
    await waitFor(() => expect(getActiveSheet().conditionalFormats?.[0]).toMatchObject({
      condition: {type: "averageValues", operator: "aboveAverage"}, format: {bgColor: "#fff4cc"},
    }));
  });

  it("creates average value conditional formats from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "1");
      await setCellInput(1, 0, "2");
      await setCellInput(2, 0, "3");
      await setCellInput(3, 0, "4");
      await setCellInput(4, 0, "Text");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Above average");
    expect(within(panel).queryByRole("spinbutton", { name: "Value" })).toBeNull();
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#fff4cc",
    );
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "averageValues",
        operator: "aboveAverage",
      });
      expect(within(panel).getByText("Above average")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#fff4cc");
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.bgColor).toBe("#fff4cc");
      expect(getEffectiveCellFormat(sheet, { row: 4, col: 0 }, sheet.cells["4,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("creates a custom formula conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "4");
      await setCellInput(1, 0, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Custom formula is");
    const formula = within(panel).getByRole("textbox", { name: "Formula" }) as HTMLInputElement;
    const addButton = within(panel).getByRole("button", { name: "Add rule" }) as HTMLButtonElement;
    fireEvent.change(formula, {
      target: { value: "=A1>" },
    });
    expect(addButton.disabled).toBe(true);
    expect(formula.getAttribute("aria-invalid")).toBe("true");
    expect(within(panel).getByText("Enter a valid formula")).toBeTruthy();

    await user.clear(formula);
    await user.type(formula, "=A1>5");
    await user.click(addButton);

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "formula",
        formula: "=A1>5",
      });
      expect(within(panel).getByText("Formula =A1>5")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("localizes stored conditional format formula operands in the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setSettings({ locale: "fr-FR", functionLanguage: "en", decimalSeparator: "," });
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await addConditionalFormatRule(
        {
          type: "cellValue",
          operator: "greaterThan",
          value: { kind: "formula", formula: "=SUM(B1,C1)" },
        },
        { bgColor: "#fce8e6" },
      );
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    expect(within(panel).getByText("Greater than =SUM(B1;C1)")).toBeTruthy();

    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than =SUM(B1;C1)" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    expect(threshold.value).toBe("=SUM(B1;C1)");

    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      expect(getActiveSheet().conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=SUM(B1,C1)" },
      });
    });
  });

  it("localizes stored custom conditional formulas in the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setSettings({ locale: "fr-FR", functionLanguage: "en", decimalSeparator: "," });
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      await addConditionalFormatRule(
        {
          type: "formula",
          formula: "=SUM(A1,B1)>1.5",
        },
        { bgColor: "#fce8e6" },
      );
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    expect(within(panel).getByText("Formula =SUM(A1;B1)>1,5")).toBeTruthy();

    await user.click(within(panel).getByRole("button", { name: "Edit rule Formula =SUM(A1;B1)>1,5" }));
    const formula = within(panel).getByRole("textbox", { name: "Formula" }) as HTMLInputElement;
    expect(formula.value).toBe("=SUM(A1;B1)>1,5");

    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      expect(getActiveSheet().conditionalFormats?.[0]?.condition).toEqual({
        type: "formula",
        formula: "=SUM(A1,B1)>1.5",
      });
    });
  });

  it("replaces the active custom formula reference while grid-picking ranges", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Custom formula is");

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    const formula = within(panel).getByRole("textbox", { name: "Formula" }) as HTMLInputElement;
    await user.click(formula);
    formula.setSelectionRange(0, 0);
    fireEvent.select(formula);

    await dragCells(container, 0, 1, 1, 2);
    await waitFor(() => {
      expect(formula.value).toBe("=B1:C2");
    });
    expect(applyRange.value).toBe("A1");

    await dragCells(container, 0, 0, 1, 0);
    await waitFor(() => {
      expect(formula.value).toBe("=A1:A2");
    });
    await commitPick();
    await waitFor(() => {
      expect(formula.value).toBe("=A1:A2");
      expectFormulaReferenceCanvas(container);
    });
    expect(applyRange.value).toBe("A1");
  });

  it("creates a date conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "2026-04-28");
      await setCellInput(1, 0, "2026-04-29");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Date is");
    fireEvent.change(within(panel).getByLabelText("Date"), {
      target: { value: "2026-04-28" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "date",
        operator: "dateIs",
        value: buildDateSerial(2026, 4, 28),
      });
      expect(within(panel).getByText(/Date is/)).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("creates a relative date preset conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const today = new Date();
    const eightDaysAgo = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 8);
    const sixDaysAgo = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 6);

    await act(async () => {
      await setCellInput(0, 0, String(Math.floor(localDateTimeSerial(captureEvaluationClock(eightDaysAgo)))));
      await setCellInput(1, 0, String(Math.floor(localDateTimeSerial(captureEvaluationClock(sixDaysAgo)))));
      await setCellInput(2, 0, String(Math.floor(localDateTimeSerial(captureEvaluationClock(today)))));
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "In the last 7 days");
    expect(within(panel).queryByRole("textbox", { name: "Date" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "date",
        operator: "last7Days",
      });
      expect(within(panel).getByText("In the last 7 days")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("uses grid-picked references for date conditional format operands", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "2026-04-28");
      await setCellInput(0, 1, "2026-04-28");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Date is");

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    const dateValue = within(panel).getByRole("textbox", { name: "Date" }) as HTMLInputElement;
    await user.click(dateValue);
    await clickCell(container, 0, 1);
    await commitPick();

    await waitFor(() => {
      expect(dateValue.value).toBe("=B1");
      expectFormulaReferenceCanvas(container);
    });
    expect(applyRange.value).toBe("A1");

    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "date",
        operator: "dateIs",
        value: { kind: "formula", formula: "=B1" },
      });
      expect(within(panel).getByText("Date is =B1")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("keeps the conditional format panel passive during unrelated selection changes", async () => {
    let renderCount = 0;
    render(
      <Profiler
        id="conditional-format-panel"
        onRender={() => {
          renderCount += 1;
        }}
      >
        <WorkbookConditionalFormatPanel session={session} displayLanguage="en" onClose={() => {}} onError={onError} />
      </Profiler>,
    );

    const renderCountAfterMount = renderCount;
    await act(async () => {
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    });

    expect(renderCount).toBe(renderCountAfterMount);
  });

  it("filters conditional format rules by current selection or worksheet", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "9");
      await setCellInput(0, 1, "9");
      await addGreaterThanConditionalFormatRule(
        5,
        { bgColor: "#fce8e6" },
        [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      );
      await addGreaterThanConditionalFormatRule(
        7,
        { bgColor: "#d7f4df" },
        [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      );
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    const scope = within(panel).getByRole("combobox", { name: "Show formatting rules for" });

    expect(within(panel).getByText("Greater than 5")).toBeTruthy();
    expect(within(panel).getByText("Greater than 7")).toBeTruthy();

    await user.selectOptions(scope, "selection");
    expect(within(panel).getByText("Greater than 5")).toBeTruthy();
    expect(within(panel).queryByText("Greater than 7")).toBeNull();

    await act(async () => {
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    });

    await waitFor(() => {
      expect(within(panel).queryByText("Greater than 5")).toBeNull();
      expect(within(panel).getByText("Greater than 7")).toBeTruthy();
    });

    await user.selectOptions(scope, "worksheet");
    expect(within(panel).getByText("Greater than 5")).toBeTruthy();
    expect(within(panel).getByText("Greater than 7")).toBeTruthy();
  });

  it("routes grid selection to the focused conditional format field", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "9");
      await setCellInput(0, 1, "4");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
        textColor: "#a50e0e",
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    expect(applyRange.value).toBe("A1");
    expect(threshold.value).toBe("5");

    await clickCell(container, 0, 1);
    await waitFor(() => {
      expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    });
    expect(applyRange.value).toBe("A1");
    expect(threshold.value).toBe("5");

    await user.click(threshold);
    await clickCell(container, 0, 0);

    await waitFor(() => {
      expect(threshold.value).toBe("=A1");
    });
    expect(applyRange.value).toBe("A1");
    // The click on the grid started the pick before it moved the selection: the pick restores B1, not A1.
    expect(session.snapshot().referencePick?.prior.selection.activeCell).toEqual({ row: 0, col: 1 });

    // B1 was selected before the pick: once the pick has moved, coming back to it still picks it.
    await clickCell(container, 0, 1);
    await waitFor(() => {
      expect(threshold.value).toBe("=B1");
    });
    await commitPick();
    await waitFor(() => {
      expect(threshold.value).toBe("=B1");
      expectFormulaReferenceCanvas(container);
    });
    expect(applyRange.value).toBe("A1");
    expect(session.snapshot()).toMatchObject({ referencePick: null, selection: { activeCell: { row: 0, col: 1 } } });
  });

  it("picks the already-selected cell when the focused field's grid click lands on it", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    await act(async () => {setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });});
    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "0");
    await clickCell(container, 0, 0);
    await waitFor(() => expect(threshold.value).toBe("=A1"));
    await commitPick();
    expect(threshold.value).toBe("=A1");
    expect(session.snapshot()).toMatchObject({ referencePick: null, selection: { activeCell: { row: 0, col: 0 } } });
  });

  it("edits the apply range for a conditional format rule", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "9");
      await setCellInput(0, 1, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
        textColor: "#a50e0e",
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    expect(applyRange.value).toBe("A1");
    await user.click(applyRange);
    await clickCell(container, 0, 1);
    await waitFor(() => {
      expect(applyRange.value).toBe("B1");
    });
    await clickCell(container, 0, 0);
    await waitFor(() => {
      expect(applyRange.value).toBe("A1");
    });
    await commitPick();
    expect(applyRange.value).toBe("A1");
    await user.clear(applyRange);
    await user.type(applyRange, "A0");
    const saveButton = within(panel).getByRole("button", { name: "Save rule" }) as HTMLButtonElement;
    expect(saveButton.disabled).toBe(true);
    expect(within(panel).getByText("Enter a valid range")).toBeTruthy();

    await user.clear(applyRange);
    await user.type(applyRange, "B1");
    expect(saveButton.disabled).toBe(false);
    await user.click(saveButton);

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.ranges).toEqual([
        { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } },
      ]);
      expect(within(panel).getByText("Range B1")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 1 }, sheet.cells["0,1"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("edits, deletes, and reorders conditional format rules from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
        textColor: "#a50e0e",
        italic: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
      });
      await addGreaterThanConditionalFormatRule(3, {
        bgColor: "#d7f4df",
        textColor: "#0b8043",
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });

    expect(within(panel).getByText("Greater than 3")).toBeTruthy();
    expect(within(panel).getByText("Greater than 5")).toBeTruthy();
    expect(findLastCanvasFillRectIndex(canvas, "#d7f4df")).toBeGreaterThanOrEqual(0);

    await user.click(within(panel).getByRole("button", { name: "Move rule down Greater than 3" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.map((rule) => (
        rule.condition.type === "cellValue" ? rule.condition.value : null
      ))).toEqual([5, 3]);
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(findLastCanvasFillRectIndex(canvas, "#fce8e6")).toBeGreaterThanOrEqual(0);
    });

    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "10");
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#fff4cc",
    );
    await user.click(within(panel).getByRole("button", { name: "Underline" }));
    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.map((rule) => (
        rule.condition.type === "cellValue" ? rule.condition.value : null
      ))).toEqual([10, 3]);
      expect(sheet.conditionalFormats?.[0]?.format).toMatchObject({
        bgColor: "#fff4cc",
        textColor: "#a50e0e",
        italic: true,
        underline: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#d7f4df");
    });

    await user.click(within(panel).getByRole("button", { name: "Delete rule Greater than 3" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.map((rule) => (
        rule.condition.type === "cellValue" ? rule.condition.value : null
      ))).toEqual([10]);
      expect(within(panel).queryByText("Greater than 3")).toBeNull();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("clears conditional format rules from the selected range in the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "9");
      await setCellInput(0, 1, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
      });
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    expect(within(panel).getByText("Greater than 5")).toBeTruthy();

    await user.click(within(panel).getByRole("button", { name: "Rule actions" }));
    expect((within(panel).getByRole("menuitem", {
      name: "Clear rules from selected range",
    }) as HTMLButtonElement).disabled).toBe(true);
    fireEvent.keyDown(document, { key: "Escape" });

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    await user.click(within(panel).getByRole("button", { name: "Rule actions" }));
    await user.click(within(panel).getByRole("menuitem", { name: "Clear rules from selected range" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats ?? []).toEqual([]);
      expect(within(panel).getByText("No conditional format rules")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("confirms inline before clearing all conditional format rules from the side panel", async () => {
    const user = userEvent.setup();
    const confirm = vi.spyOn(window, "confirm");
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
      });
      await addGreaterThanConditionalFormatRule(3, {
        textColor: "#0b8043",
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    expect(within(panel).getByText("Greater than 5")).toBeTruthy();
    expect(within(panel).getByText("Greater than 3")).toBeTruthy();

    await user.click(within(panel).getByRole("button", { name: "Rule actions" }));
    await user.click(within(panel).getByRole("menuitem", { name: "Clear all rules on this sheet" }));
    // The confirmation is inline in the panel, never a browser modal.
    let confirmation = within(panel).getByRole("group", { name: "Clear all rules on this sheet" });
    expect(confirmation.textContent).toContain("Clear all conditional format rules on this sheet?");
    await user.click(within(confirmation).getByRole("button", { name: "Cancel" }));
    expect(within(panel).queryByRole("group", { name: "Clear all rules on this sheet" })).toBeNull();
    expect(getActiveSheet().conditionalFormats).toHaveLength(2);

    await user.click(within(panel).getByRole("button", { name: "Rule actions" }));
    await user.click(within(panel).getByRole("menuitem", { name: "Clear all rules on this sheet" }));
    confirmation = within(panel).getByRole("group", { name: "Clear all rules on this sheet" });
    await user.click(within(confirmation).getByRole("button", { name: "Clear all" }));
    expect(confirm).not.toHaveBeenCalled();

    await waitFor(() => {
      expect(getActiveSheet().conditionalFormats ?? []).toEqual([]);
      expect(within(panel).getByText("No conditional format rules")).toBeTruthy();
    });
  });

  it("preserves regular conditional format fields that the side panel does not edit", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await addGreaterThanConditionalFormatRule(5, {
        bold: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        align: "right",
        verticalAlign: "bottom",
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });

    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));
    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.format).toEqual({
        bold: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        align: "right",
        verticalAlign: "bottom",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)).toMatchObject({
        bold: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        align: "right",
        verticalAlign: "bottom",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.textColor).toBeUndefined();
    });
  });

  it("clears conditional format fill and text colors from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
        textColor: "#a50e0e",
        bold: true,
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));

    await resetConditionalFormatColor(user, panel, "Fill color");
    await resetConditionalFormatColor(user, panel, "Text color");
    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.format).toEqual({ bold: true });
      const effective = getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format);
      expect(effective?.bold).toBe(true);
      expect(effective?.bgColor).toBeUndefined();
      expect(effective?.textColor).toBeUndefined();
    });
  });

  it("duplicates conditional format rules and edits stop-if-true from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
        textColor: "#a50e0e",
      }, undefined, true);
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });

    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));
    const stopIfTrue = within(panel).getByRole("checkbox", { name: "Stop if true" }) as HTMLInputElement;
    expect(stopIfTrue.checked).toBe(true);
    await user.click(stopIfTrue);
    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.stopIfTrue).toBeUndefined();
    });

    await user.click(within(panel).getByRole("button", { name: "Duplicate rule Greater than 5" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats).toHaveLength(2);
      expect(sheet.conditionalFormats?.[0]?.id).not.toBe(sheet.conditionalFormats?.[1]?.id);
      expect(sheet.conditionalFormats?.[1]?.condition).toEqual(sheet.conditionalFormats?.[0]?.condition);
      expect(sheet.conditionalFormats?.[1]?.format).toEqual(sheet.conditionalFormats?.[0]?.format);
      expect(sheet.conditionalFormats?.[1]?.stopIfTrue).toBeUndefined();
    });
  });
  describe("shared style controls in the rule editor", () => {
    const ruleFormat = () => getActiveSheet().conditionalFormats?.[0]?.format;
    const effective = () => getEffectiveCellFormat(undefined, {row: 0, col: 0});
    /** A new "greater than 5" rule over A1 (holding 8) in the open panel. */
    const newRule = async (user: ReturnType<typeof userEvent.setup>, panel: ReturnType<typeof within>) => {
      await user.click(panel.getByRole("button", {name: "New rule"}));
      const threshold = panel.getByRole("textbox", {name: "Threshold"});
      await user.clear(threshold); await user.type(threshold, "5");
    };
    const typeSize = async (user: ReturnType<typeof userEvent.setup>, panel: ReturnType<typeof within>, text: string) => {
      const input = panel.getByLabelText("Font size"); await user.clear(input); await user.type(input, `${text}{enter}`);
    };
    const open = async (user: ReturnType<typeof userEvent.setup>, container: HTMLElement, format: Partial<CellFormat>) => {
      await act(async () => {await setCellInput(0, 0, "8"); setActiveCell({row: 0, col: 0}); await session.formatSelection(format);});
      await user.click(within(container).getByRole("button", {name: "Conditional formatting"}));
      return within(within(container).getByRole("complementary", {name: "Conditional formatting"}));
    };

    it("keeps an explicit default size as an override, and an empty size inherits the cell's", async () => {
      const user = userEvent.setup(), {container} = mount(), panel = await open(user, container, {fontSize: 20});
      const depth = session.snapshot().history.undoDepth;
      await newRule(user, panel); await typeSize(user, panel, "13");
      await user.click(panel.getByRole("button", {name: "Add rule"}));
      await waitFor(() => expect(ruleFormat()?.fontSize).toBe(13));
      expect(effective()?.fontSize).toBe(13);
      // Native save and reload keep the explicit 13.
      const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
      const reloaded = loadWorkbookSession((await adapter.import((await adapter.export(session.snapshot().workbook.document())).bytes)).document,
        {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError);
      if (reloaded.status !== "loaded") throw Error(reloaded.message);
      expect(reloaded.session.snapshot().workbook.sheet("sheet-1").conditionalFormats?.[0]?.format.fontSize).toBe(13);
      expect(getWorkbookCellReadModel(reloaded.session.snapshot(), {row: 0, col: 0}).cell?.format?.fontSize).toBe(13);
      reloaded.session.dispose();
      await act(async () => {await session.undo();});
      expect(session.snapshot().history.undoDepth).toBe(depth);
      expect(getActiveSheet().conditionalFormats ?? []).toHaveLength(0);
      expect(effective()?.fontSize).toBe(20);

      // Stepping down from 14 lands on an explicit 13.
      await newRule(user, panel); await typeSize(user, panel, "14");
      await user.click(panel.getByRole("button", {name: "Decrease font size"}));
      expect((panel.getByLabelText("Font size") as HTMLInputElement).value).toBe("13");
      await user.click(panel.getByRole("button", {name: "Add rule"}));
      await waitFor(() => expect(ruleFormat()?.fontSize).toBe(13));
      expect(effective()?.fontSize).toBe(13);
      await act(async () => {await session.undo();});

      // Clearing the size leaves the cell's own 20.
      await newRule(user, panel); await typeSize(user, panel, "13"); await typeSize(user, panel, "");
      await user.click(panel.getByRole("button", {name: "Add rule"}));
      await waitFor(() => expect(getActiveSheet().conditionalFormats ?? []).toHaveLength(1));
      expect(ruleFormat()).not.toHaveProperty("fontSize");
      expect(effective()?.fontSize).toBe(20);
    });

    it("lets Automatic wrapping inherit the cell's own wrap after choosing Clip", async () => {
      const user = userEvent.setup(), {container} = mount(), panel = await open(user, container, {wrapStyle: "wrap"});
      await newRule(user, panel);
      await chooseConditionalFormatTextWrapping(user, within(container).getByRole("complementary", {name: "Conditional formatting"}), "Clip");
      await chooseConditionalFormatTextWrapping(user, within(container).getByRole("complementary", {name: "Conditional formatting"}), "Automatic");
      await user.click(panel.getByRole("button", {name: "Add rule"}));
      await waitFor(() => expect(getActiveSheet().conditionalFormats ?? []).toHaveLength(1));
      expect(ruleFormat()).not.toHaveProperty("wrapStyle");
      expect(effective()?.wrapStyle).toBe("wrap");
    });

    it("toggles alignment overrides off when pressed again", async () => {
      const user = userEvent.setup(), {container} = mount(), panel = await open(user, container, {align: "right", verticalAlign: "top"});
      await newRule(user, panel);
      for (const name of ["Align center", "Align bottom"]) {
        await user.click(panel.getByRole("button", {name}));
        expect(panel.getByRole("button", {name}).getAttribute("aria-pressed")).toBe("true");
        await user.click(panel.getByRole("button", {name}));
        expect(panel.getByRole("button", {name}).getAttribute("aria-pressed")).toBe("false");
      }
      await user.click(panel.getByRole("button", {name: "Add rule"}));
      await waitFor(() => expect(getActiveSheet().conditionalFormats ?? []).toHaveLength(1));
      expect(ruleFormat()).not.toHaveProperty("align");
      expect(ruleFormat()).not.toHaveProperty("verticalAlign");
      expect(effective()).toMatchObject({align: "right", verticalAlign: "top"});
    });
  });
});
