// @vitest-environment jsdom
import {contextSubmenu, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {getWorkbookPivotReportFilterMenu, createWorkbookPivotInsertion, createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {unwrapCellValue} from "../../test-utils/cell-values";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
import {dragPivotField, openPivotItemEditor, runPivotItemMenuById} from "./pivot-field-list-test-helpers";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current Pivot tests must not load the legacy store.");});
describe("current workspace Pivot interactions", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const getCellData = (sheetId: string, row: number, col: number) => session.snapshot().workbook.cell(sheetId, {row, col});
  const rightClickCell = (container: HTMLElement, row: number, col: number) => fireEvent.contextMenu(within(container).getByTestId("workbook-grid"), {clientX: 60 + col * 100, clientY: 34 + row * 24});
  const seedAndCreate = async (container: HTMLElement, rows: string[][]) => {
    await act(async () => {expect((await session.pasteText(rows.map(row => row.join("\t")).join("\n")))?.status).toBe("committed");});
    // These fixtures need every field placed (numbers in Values, other fields in Rows): the session's automatic
    // placement. The dialog offers Recommended and Empty (WorkbookCreatePivotDialog tests); creation from the selection
    // opens the field panel the same way.
    expect(container).toBeTruthy();
    await act(async () => {
      const insertion = createWorkbookPivotInsertion(session), model = insertion.read();
      if (!model.enabled) throw new Error("Expected a PivotTable source");
      expect((await insertion.submit({name: model.name, initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).status).toBe("committed");
      insertion.dispose();
    });
    expect(session.snapshot().workbook.pivotReports()).toHaveLength(1);
  };
  const getPivotLayout = (pivotId: string) => {
    const range = session.snapshot().workbook.pivotReports().find(report => report.id === pivotId)!.range!;
    return {width: range.end.col - range.start.col + 1, height: range.end.row - range.start.row + 1};
  };
  const createLegacyFilterFixture = async () => {
    const user = userEvent.setup(), {container} = mount();
    await seedAndCreate(container, [["Region", "Sales"], ["East", "20"], ["West", "30"]]);
    const panel = within(container).getByTestId("workbook-pivot-panel");
    expect(panel).toBeTruthy();
    dragPivotField(container, "pivot-drag-field-field-1", "filters");
    const report = session.snapshot().workbook.pivotReports()[0]!;
    await waitFor(() => expect(session.snapshot().workbook.pivotEditor(report.id)!.report.definition.filters).toHaveLength(1));
    const filter = session.snapshot().workbook.pivotEditor(report.id)!.report.definition.filters[0]!;
    const anchor = within(container).getByTestId(`pivot-table-filter-anchor-${filter.id}`);
    return {user, container, report, filter, anchor};
  };
  it("routes PivotTable grid filter-menu intents through session targets", async () => {
    const {user, report, filter, anchor} = await createLegacyFilterFixture();
    const before = session.snapshot();
    expect(getWorkbookPivotReportFilterMenu(before, report.id, filter.id)?.fieldName).toBe("Region");
    await user.click(anchor);
    expect(await within(document.body).findByRole("dialog", {name: "Filter Region"})).toBeTruthy();
    expect(anchor.getAttribute("aria-expanded")).toBe("true");
    await user.click(anchor);
    expect(within(document.body).queryByRole("dialog", {name: "Filter Region"})).toBeNull();
    expect(getWorkbookPivotReportFilterMenu(session.snapshot(), report.id, "missing-filter")).toBeNull();
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  });
  it("clears a PivotTable grid filter target when grid context leaves the report", async () => {
    const {user, anchor, report} = await createLegacyFilterFixture(); await user.click(anchor);
    expect(await within(document.body).findByRole("dialog", {name: "Filter Region"})).toBeTruthy();
    await act(async () => {await session.selectCell(report.sheetId, report.range!.end);});
    expect(within(document.body).getByRole("dialog", {name: "Filter Region"})).toBeTruthy();
    await act(async () => {await session.selectCell(session.snapshot().activeSheetId, {row: 10, col: 9});});
    await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "Filter Region"})).toBeNull());
    expect(anchor.getAttribute("aria-expanded")).toBe("false");
  });
  it("validates measure names and preserves custom captions and formats across aggregation changes", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Sales"], ["East", "10"], ["East", "20"], ["West", "30"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const measure = () => session.snapshot().workbook.pivotEditor(report.id)!.report.definition.measures[0]!;
    const panel = within(container).getByTestId("workbook-pivot-panel");
    // Value field settings are a popover from the item menu; its fields apply live (one history entry each).
    expect(within(document.body).queryByTestId(`workbook-pivot-measure-${measure().id}`)).toBeNull();
    runPivotItemMenuById(container, measure().id, "Value field settings…");
    const settings = within(document.body).getByTestId(`workbook-pivot-measure-${measure().id}`);
    expect(settings.getAttribute("role")).toBe("dialog");
    const name = within(settings).getByRole("textbox", {name: "Custom name"});
    expect((name as HTMLInputElement).value).toBe("Sum of Sales");
    const before = session.snapshot();
    await user.clear(name); await user.keyboard("{Enter}");
    expect((await within(panel).findByRole("alert")).textContent).toBe("Enter a value-field name between 1 and 255 characters.");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.type(name, "Net Sales{Enter}");
    await waitFor(() => expect(measure().caption).toBe("Net Sales"));
    await user.click(within(settings).getByTestId(`workbook-pivot-measure-format-${measure().id}`));
    await user.click(within(within(document.body).getByRole("menu", {name: "Number format options"})).getByText("Currency", {exact: true}));
    await waitFor(() => expect(measure()).toMatchObject({caption: "Net Sales", displayFormat: "$#,##0.00"}));
    expect(within(panel).queryByRole("alert")).toBeNull();
    expect(getCellData(report.sheetId, 1, 1)?.format?.displayFormat).toBe("$#,##0.00");
    await waitFor(() => expect(settings.closest("fieldset")?.disabled).toBe(false));
    await user.click(within(settings).getByTestId(`workbook-pivot-measure-format-${measure().id}`));
    await user.click(within(within(document.body).getByRole("menu", {name: "Number format options"})).getByText("Custom format ...", {exact: true}));
    const format = await within(settings).findByRole("textbox", {name: "Custom format"});
    await user.clear(format); await user.type(format, "#,##0.000{Enter}");
    await waitFor(() => expect(measure().displayFormat).toBe("#,##0.000"));
    // The workbook publishes before the panel finishes its pending command.
    await waitFor(() => expect(settings.closest("fieldset")?.disabled).toBe(false));
    await user.selectOptions(within(settings).getByRole("combobox", {name: "Summarize Net Sales by"}), "average");
    expect(measure()).toMatchObject({caption: "Net Sales", summarizeBy: "average", displayFormat: "#,##0.000"});
    expect(within(panel).queryByText("Average of Sales")).toBeNull();
    expect(unwrapCellValue(getCellData(report.sheetId, 1, 1)?.value ?? null)).toBe(15);
    expect(getCellData(report.sheetId, 1, 1)?.format?.displayFormat).toBe("#,##0.000");
    // Caption, currency, custom code and aggregation: four live commits (the caption no longer shares an Apply).
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 4);
    const after = session.snapshot().workbook.document();
    await act(async () => {for (let index = 0; index < 4; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {for (let index = 0; index < 4; index++) await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  // Caption and format now commit separately (live fields), so the rejection is checked on the format field alone.
  it("rejects an oversized custom measure format inline without publishing, keeping its draft", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Sales"], ["East", "10"], ["West", "30"]]);
    const panel = within(container).getByTestId("workbook-pivot-panel");
    const before = session.snapshot();
    const report = before.workbook.pivotReports()[0]!;
    const measure = before.workbook.pivotEditor(report.id)!.report.definition.measures[0]!;
    expect(panel).toBeTruthy();
    runPivotItemMenuById(container, measure.id, "Value field settings…");
    const settings = within(document.body).getByTestId(`workbook-pivot-measure-${measure.id}`);
    await user.click(within(settings).getByTestId(`workbook-pivot-measure-format-${measure.id}`));
    await user.click(within(within(document.body).getByRole("menu", {name: "Number format options"})).getByText("Custom format ...", {exact: true}));
    const format = await within(settings).findByRole("textbox", {name: "Custom format"}) as HTMLInputElement;
    fireEvent.change(format, {target: {value: "x".repeat(256)}});
    fireEvent.keyDown(format, {key: "Enter"});
    expect((await within(panel).findByRole("alert")).textContent).toBe("Enter a number-format pattern no longer than 255 characters.");
    expect(format.value).toBe("x".repeat(256));
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("creates an empty PivotTable on a new worksheet and populates its field panel", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await act(async () => {expect((await session.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30"))?.status).toBe("committed");});
    const before = session.snapshot();
    runAppMenuCommand(container, "insert-pivot-table");
    const dialog = within(await within(document.body).findByRole("dialog", {name: "Create PivotTable"}));
    expect((dialog.getByTestId("workbook-pivot-insert-source") as HTMLInputElement).value).toBe("'Sheet1'!A1:C3");
    expect((dialog.getByRole("combobox", {name: "Destination"}) as HTMLSelectElement).value).toBe("newSheet");
    expect((dialog.getByRole("radio", {name: "Recommended"}) as HTMLInputElement).checked).toBe(true);
    for (const text of ["Region", "Units", "Sales", "Rows", "Values"]) expect(dialog.queryByText(text)).toBeNull();
    const create = dialog.getByRole("button", {name: "Create"});
    expect(document.activeElement).toBe(create);
    await user.click(dialog.getByRole("radio", {name: "Empty"}));
    await user.click(create);
    await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "Create PivotTable"})).toBeNull());
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const panel = within(container).getByTestId("workbook-pivot-panel");
    expect(session.snapshot().workbook.sheets).toHaveLength(before.workbook.sheets.length + 1);
    expect(report.sheetId).not.toBe(before.activeSheetId);
    expect(session.snapshot().activeSheetId).toBe(report.sheetId);
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
    expect(session.snapshot().workbook.pivotEditor(report.id)!.report.definition).toMatchObject({rowFieldIds: [], columnFieldIds: [], filters: [], measures: []});
    const empty = session.snapshot().workbook.document();
    // Checking a field places it by type: Region in Rows, the numbers in Values.
    for (const name of ["Region", "Units", "Sales"]) await user.click(within(panel).getByRole("checkbox", {name}));
    expect(unwrapCellValue(getCellData(report.sheetId, 0, 0)?.value ?? null)).toBe("Region");
    expect(unwrapCellValue(getCellData(report.sheetId, 1, 2)?.value ?? null)).toBe(20);
    expect((within(container).getByRole("textbox", {name: "Name box"}) as HTMLInputElement).value).toBe("A1");
    expect(within(container).getAllByTestId("pivot-table-outline-frame").length).toBeGreaterThan(0);
    expect(within(panel).getByText("Sum of Units")).toBeTruthy();
    expect(within(panel).getByText("Sum of Sales")).toBeTruthy();
    for (const name of ["Filters", "Columns", "Rows", "Values"]) expect(within(panel).getByRole("heading", {name})).toBeTruthy();
    act(() => session.select(report.sheetId, {activeCell: {row: 1, col: 2}, ranges: [{start: {row: 1, col: 2}, end: {row: 1, col: 2}}]}));
    expect((within(container).getByRole("textbox", {name: "Name box"}) as HTMLInputElement).value).toBe("C2");
    expect(within(container).getByTestId("pivot-table-field-header-anchor-0-0").getAttribute("aria-haspopup")).toBe("dialog");
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 4);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo(); await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(empty);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
    await act(async () => {for (let index = 0; index < 4; index++) await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("drags a row field into Columns and reorders Values with exact history", async () => {
    // Drag autoscroll reschedules frames; the grid harness otherwise runs them synchronously.
    vi.spyOn(window, "requestAnimationFrame").mockImplementation(callback => window.setTimeout(() => callback(performance.now()), 16));
    vi.spyOn(window, "cancelAnimationFrame").mockImplementation(id => window.clearTimeout(id));
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Units", "Sales"], ["East", "2", "25"], ["West", "3", "30"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const definition = () => session.snapshot().workbook.pivotEditor(report.id)!.report.definition;
    const fieldId = definition().rowFieldIds[0]!, [units, sales] = definition().measures;
    const panel = within(container).getByTestId("workbook-pivot-panel");
    const columns = within(panel).getByTestId("workbook-pivot-area-columns");
    const values = within(panel).getByTestId("workbook-pivot-area-values");
    const setRect = (element: Element, rect: DOMRect) => Object.defineProperty(element, "getBoundingClientRect", {configurable: true, value: () => rect});
    setRect(panel.querySelector("fieldset")!, new DOMRect(0, 0, 500, 500));
    for (const area of ["rows", "filters"]) setRect(within(panel).getByTestId(`workbook-pivot-area-${area}`), new DOMRect());
    setRect(columns, new DOMRect(100, 100, 200, 100));
    setRect(values, new DOMRect(100, 250, 200, 200));
    setRect(within(values).getByTestId(`workbook-pivot-item-${units!.id}`), new DOMRect(100, 270, 200, 50));
    setRect(within(values).getByTestId(`workbook-pivot-item-${sales!.id}`), new DOMRect(100, 350, 200, 50));
    const pointer = (target: HTMLElement | Window, type: string, x: number, y: number) => {
      const event = new Event(type, {bubbles: true, cancelable: true});
      Object.assign(event, {pointerId: 1, clientX: x, clientY: y, button: 0, isPrimary: true}); fireEvent(target, event);
    };
    const before = session.snapshot();
    pointer(within(panel).getByTestId(`pivot-drag-item-${fieldId}`), "pointerdown", 10, 10);
    pointer(window, "pointermove", 150, 120);
    expect(columns.dataset.pivotDropActive).toBe("true");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    pointer(window, "pointerup", 150, 120);
    await waitFor(() => expect(definition().columnFieldIds).toEqual([fieldId]));
    expect(definition().rowFieldIds).toEqual([]);
    expect(within(columns).getByText("Region")).toBeTruthy();
    expect(within(within(panel).getByTestId("workbook-pivot-area-rows")).queryByText("Region")).toBeNull();
    setRect(within(columns).getByTestId(`workbook-pivot-item-${fieldId}`), new DOMRect(100, 120, 200, 50));
    pointer(within(panel).getByTestId(`pivot-drag-item-${sales!.id}`), "pointerdown", 150, 370);
    pointer(window, "pointermove", 150, 260);
    expect(values.dataset.pivotDropActive).toBe("true");
    pointer(window, "pointerup", 150, 260);
    await waitFor(() => expect(definition().measures.map(measure => measure.id)).toEqual([sales!.id, units!.id]));
    expect(values.textContent!.indexOf("Sum of Sales")).toBeLessThan(values.textContent!.indexOf("Sum of Units"));
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    const reordered = session.snapshot().workbook.document();
    runPivotItemMenuById(container, units!.id, "Remove");
    await waitFor(() => expect(definition().measures.map(measure => measure.id)).toEqual([sales!.id]));
    expect(within(values).getByRole("button", {name: "Options for Sum of Sales"})).toBeTruthy();
    expect(within(values).queryByText("Sum of Units")).toBeNull();
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(reordered);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo(); await session.redo(); await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("rebinds reordered source columns by field identity and restores a deleted report", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const sourceSheetId = session.snapshot().activeSheetId;
    await seedAndCreate(container, [["Region", "Units", "Sales"], ["East", "2", "20"], ["West", "3", "30"]]);
    await act(async () => {expect((await session.execute({kind: "cells.write", sheetId: sourceSheetId,
      writes: [["Sales", "Region", "Units"], ["70", "East", "7"], ["80", "West", "8"]].flatMap((row, rowIndex) =>
        row.map((input, columnIndex) => ({row: rowIndex, col: columnIndex + 4, input})))})).status).toBe("committed");});
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const editor = () => session.snapshot().workbook.pivotEditor(report.id)!;
    const initialSource = editor().source;
    if (initialSource.kind !== "range") throw Error("Expected a range Pivot source.");
    const fieldIds = [...initialSource.fieldIds];
    const panel = within(container).getByTestId("workbook-pivot-panel");
    const source = within(panel).getByTestId("workbook-pivot-source");
    await user.click(within(source).getByText("Change PivotTable data source"));
    expect((within(source).getByRole("combobox", {name: "Source worksheet"}) as HTMLSelectElement).value).toBe(sourceSheetId);
    const range = within(source).getByRole("textbox", {name: "Source range"}) as HTMLInputElement;
    expect(range.value).toBe("A1:C3");
    const before = session.snapshot();
    await user.clear(range); await user.click(within(source).getByRole("button", {name: "Apply"}));
    expect(range.validity.valueMissing).toBe(true);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.type(range, "E1:G1");
    await user.click(within(source).getByRole("button", {name: "Apply"}));
    await waitFor(() => expect(within(panel).getByRole("alert").textContent).toBe("The new source is not compatible with this PivotTable. The previous source and report were kept."));
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.clear(range); await user.type(range, "E1:G3");
    await user.click(within(source).getByRole("button", {name: "Apply"}));
    await waitFor(() => expect(editor().source).toMatchObject({kind: "range", sheetId: sourceSheetId,
      range: {start: {row: 0, col: 4}, end: {row: 2, col: 6}}, fieldIds: [fieldIds[2], fieldIds[0], fieldIds[1]]}));
    expect(editor().report.definition).toEqual(before.workbook.pivotEditor(report.id)!.report.definition);
    expect(unwrapCellValue(getCellData(report.sheetId, 1, 1)?.value ?? null)).toBe(7);
    expect(unwrapCellValue(getCellData(report.sheetId, 1, 2)?.value ?? null)).toBe(70);
    expect(unwrapCellValue(getCellData(report.sheetId, 2, 2)?.value ?? null)).toBe(80);
    expect(within(panel).queryByRole("alert")).toBeNull();
    expect(range.value).toBe("E1:G3");
    const changed = session.snapshot().workbook.document();
    await user.click(within(panel).getByRole("button", {name: "Delete PivotTable"}));
    await waitFor(() => expect(within(container).queryByTestId("workbook-pivot-panel")).toBeNull());
    expect(session.snapshot().workbook.pivotReports()).toEqual([]);
    expect(getCellData(report.sheetId, 0, 0)).toBeUndefined();
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    const deleted = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(changed);
    expect(within(container).getByTestId("workbook-pivot-panel")).toBeTruthy();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo(); await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(deleted);
    expect(within(container).queryByTestId("workbook-pivot-panel")).toBeNull();
  });

  it("searches, applies and clears report filters while rejecting occupied expansion cells", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Sales"], ["East", "20"], ["West", "30"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const panel = within(container).getByTestId("workbook-pivot-panel");
    const definition = () => session.snapshot().workbook.pivotEditor(report.id)!.report.definition;
    dragPivotField(container, "pivot-drag-field-field-1", "filters");
    await waitFor(() => expect(definition().filters).toHaveLength(1));
    const filterId = definition().filters[0]!.id;
    const anchor = () => within(container).getByTestId(`pivot-table-filter-anchor-${filterId}`);
    const open = async () => {await user.click(anchor()); return within(await within(document.body).findByRole("dialog", {name: "Filter Region"}));};
    const before = session.snapshot();
    const fullRange = before.workbook.pivotReports()[0]!.range!;
    let popup = await open();
    const search = popup.getByRole("textbox", {name: "Search Region values"});
    await user.type(search, "West");
    expect(popup.getByRole("checkbox", {name: "West"})).toBeTruthy();
    expect(popup.queryByRole("checkbox", {name: "East"})).toBeNull();
    await user.clear(search);
    await user.click(popup.getByRole("checkbox", {name: "West"}));
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await user.click(popup.getByRole("button", {name: "Apply"}));
    await waitFor(() => expect(within(document.body).queryByTestId("pivot-table-filter-menu")).toBeNull());
    expect(anchor().dataset.filterActive).toBe("true");
    expect(document.activeElement).toBe(anchor());
    const filteredRange = session.snapshot().workbook.pivotReports()[0]!.range!;
    expect(filteredRange.end.row).toBeLessThan(fullRange.end.row);
    const writeBlock = async (input: string) => {
      await act(async () => {expect((await session.execute({kind: "cells.write", sheetId: report.sheetId,
        writes: [{row: fullRange.end.row, col: fullRange.start.col, input}]})).status).toBe("committed");});
    };
    await writeBlock("BLOCK");
    const blocked = session.snapshot();
    popup = await open();
    await user.click(popup.getByRole("button", {name: "Clear filter"}));
    await waitFor(() => expect(popup.getByRole("alert").textContent).toBe("The PivotTable field layout could not be updated."));
    expect(session.snapshot().workbook.document()).toEqual(blocked.workbook.document());
    expect(session.snapshot().history).toEqual(blocked.history);
    expect((popup.getByRole("checkbox", {name: "West"}) as HTMLInputElement).checked).toBe(false);
    await user.click(popup.getByRole("button", {name: "Cancel"}));
    expect(within(document.body).queryByTestId("pivot-table-filter-menu")).toBeNull();
    await writeBlock("");
    popup = await open();
    expect((popup.getByRole("checkbox", {name: "East"}) as HTMLInputElement).checked).toBe(true);
    expect((popup.getByRole("checkbox", {name: "West"}) as HTMLInputElement).checked).toBe(false);
    await user.click(popup.getByRole("button", {name: "Cancel"}));
    // The field list has no filter editor of its own: its link opens this same grid menu.
    expect(within(panel).queryByTestId(`workbook-pivot-filter-${filterId}`)).toBeNull();
    await user.click(within(within(panel).getByTestId("workbook-pivot-area-filters")).getByRole("button", {name: "Filter Region in the grid"}));
    popup = within(await within(document.body).findByRole("dialog", {name: "Filter Region"}));
    expect((popup.getByRole("checkbox", {name: "West"}) as HTMLInputElement).checked).toBe(false);
    await user.click(popup.getByRole("button", {name: "Clear filter"}));
    await waitFor(() => expect(within(document.body).queryByTestId("pivot-table-filter-menu")).toBeNull());
    expect(anchor().dataset.filterActive).toBe("false");
    expect(session.snapshot().workbook.pivotReports()[0]!.range).toEqual(fullRange);
    runPivotItemMenuById(within(panel).getByTestId("workbook-pivot-area-filters"), filterId, "Remove");
    await waitFor(() => expect(definition().filters).toEqual([]));
    expect(within(container).queryByTestId(`pivot-table-filter-anchor-${filterId}`)).toBeNull();
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 5);
    const after = session.snapshot().workbook.document();
    await act(async () => {for (let index = 0; index < 5; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {for (let index = 0; index < 5; index++) await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("opens a row field's grid filter menu from the field list link", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Units", "Sales"], ["East", "2", "25"], ["West", "3", "30"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!, before = session.snapshot();
    act(() => session.select(report.sheetId, {activeCell: {row: 2, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 2, col: 2}}]}));
    const panel = within(container).getByTestId("workbook-pivot-panel");
    await user.click(within(within(panel).getByTestId("workbook-pivot-area-rows")).getByRole("button", {name: "Filter Region in the grid"}));
    const menu = within(await within(document.body).findByTestId("pivot-table-grid-field-menu"));
    expect((menu.getByRole("checkbox", {name: "East"}) as HTMLInputElement).checked).toBe(true);
    expect(within(container).getByTestId("pivot-table-field-header-anchor-0-0").getAttribute("aria-expanded")).toBe("true");
    // The link selects the header cell that owns the menu and changes nothing else.
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
  });
  it("sorts and filters Pivot headers with contained secondary-dialog focus", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Units", "Sales"], ["East", "2", "25"], ["West", "3", "30"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const definition = () => session.snapshot().workbook.pivotEditor(report.id)!.report.definition;
    const fieldId = definition().rowFieldIds[0]!, measureId = definition().measures[1]!.id;
    act(() => session.select(report.sheetId, {activeCell: {row: 1, col: 2}, ranges: [{start: {row: 1, col: 2}, end: {row: 1, col: 2}}]}));
    const before = session.snapshot();
    const header = () => within(container).getByTestId("pivot-table-field-header-anchor-0-0");
    const menu = async () => {await user.click(header()); return within(await within(document.body).findByTestId("pivot-table-grid-field-menu"));};
    const value = (row: number, col = 0) => unwrapCellValue(getCellData(report.sheetId, row, col)?.value ?? null);
    let current = await menu();
    expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 2});
    await user.click(current.getByTestId("pivot-table-grid-sort-descending"));
    expect(definition().sort).toEqual([{fieldId, direction: "descending", by: {kind: "label"}}]);
    expect(value(1)).toBe("West");
    expect(header().dataset.sortActive).toBe("true");
    for (const kind of ["label", "value", "rank"] as const) {
      expect(header().dataset.filterActive).toBe("false");
      current = await menu();
      await user.selectOptions(current.getByTestId(`pivot-table-grid-${kind === "label" ? "label" : "value"}-filter`),
        kind === "label" ? "beginsWith" : kind === "value" ? "greaterThan" : "top10");
      const dialog = await within(document.body).findByTestId(`pivot-table-${kind}-filter-dialog`);
      expect(dialog.getAttribute("aria-modal")).toBe("true");
      const input = within(dialog).getByTestId(`pivot-table-${kind}-filter-${kind === "rank" ? "count" : "value"}`);
      await waitFor(() => expect(document.activeElement).toBe(input));
      const first = within(dialog).getByTestId(`pivot-table-${kind}-filter-${kind === "label" ? "operator" : "measure"}`);
      const last = within(dialog).getByTestId(`pivot-table-${kind}-filter-apply`);
      last.focus(); await user.tab(); expect(document.activeElement).toBe(first);
      await user.tab({shift: true}); expect(document.activeElement).toBe(last);
      if (kind !== "label") await user.selectOptions(within(dialog).getByRole("combobox", {name: "Value field"}), measureId);
      if (kind === "rank") await user.selectOptions(within(dialog).getByRole("combobox", {name: "Top or bottom"}), "bottom");
      else expect((within(dialog).getByRole("combobox", {name: "Condition"}) as HTMLSelectElement).value).toBe(kind === "label" ? "beginsWith" : "greaterThan");
      await user.clear(input); await user.type(input, kind === "label" ? "E" : kind === "value" ? "25" : "1");
      await user.click(last);
      await waitFor(() => expect(within(document.body).queryByTestId(`pivot-table-${kind}-filter-dialog`)).toBeNull());
      expect(definition().filters).toEqual([expect.objectContaining(kind === "label"
        ? {kind, fieldId, operator: "beginsWith", value: "E"}
        : kind === "value" ? {kind, fieldId, measureId, operator: "greaterThan", value: {kind: "number", value: 25}}
        : {kind, fieldId, measureId, direction: "bottom", count: 1})]);
      expect(value(1)).toBe(kind === "value" ? "West" : "East");
      expect(value(2)).toBe("Grand Total");
      if (kind === "rank") expect(value(2, 2)).toBe(25);
      expect(header().dataset.filterActive).toBe("true");
      current = await menu(); await user.click(current.getByTestId("pivot-table-grid-clear-filter"));
      expect(definition().filters).toEqual([]); expect(value(1)).toBe("West");
      expect(header().dataset.filterActive).toBe("false");
    }
    current = await menu();
    expect(current.getByPlaceholderText("Search values")).toBeTruthy();
    await user.click(current.getByRole("checkbox", {name: "East"}));
    await user.click(current.getByTestId("pivot-table-grid-filter-apply"));
    expect(definition().filters).toEqual([expect.objectContaining({kind: "axisItems", fieldId, mode: "include", items: ["West"]})]);
    expect(value(1)).toBe("West"); expect(value(2)).toBe("Grand Total");
    expect(header().dataset.filterActive).toBe("true");
    expect(within(within(container).getByTestId("workbook-pivot-area-filters")).queryByTestId(/^workbook-pivot-item-/)).toBeNull();
    current = await menu(); await user.click(current.getByTestId("pivot-table-grid-clear-filter"));
    expect(definition().filters).toEqual([]); expect(header().dataset.filterActive).toBe("false");
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 9);
    const after = session.snapshot().workbook.document();
    await act(async () => {for (let index = 0; index < 9; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {for (let index = 0; index < 9; index++) await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("refreshes Pivot results manually, automatically and through Refresh all", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const sourceSheetId = session.snapshot().activeSheetId;
    await seedAndCreate(container, [["Region", "Units", "Sales"], ["East", "2", "20"], ["West", "3", "30"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const panel = within(container).getByTestId("workbook-pivot-panel");
    const value = () => unwrapCellValue(getCellData(report.sheetId, 1, 2)?.value ?? null);
    const policy = () => session.snapshot().workbook.pivotEditor(report.id)!.source.refreshPolicy;
    const write = async (input: string) => {
      await act(async () => {expect((await session.execute({kind: "cells.write", sheetId: sourceSheetId, writes: [{row: 1, col: 2, input}]})).status).toBe("committed");});
    };
    const before = session.snapshot();
    await write("25"); expect(value()).toBe(20);
    await user.click(within(panel).getByRole("button", {name: "Refresh"}));
    await waitFor(() => expect(value()).toBe(25));
    const source = within(panel).getByTestId("workbook-pivot-source");
    await user.click(within(source).getByText("Change PivotTable data source"));
    const automatic = within(source).getByRole("checkbox", {name: "Refresh automatically when source changes"}) as HTMLInputElement;
    expect(automatic.checked).toBe(false);
    await user.click(automatic);
    await waitFor(() => expect(policy()).toBe("onSourceChange"));
    expect(automatic.checked).toBe(true);
    await write("27"); expect(value()).toBe(27);
    await user.click(automatic);
    await waitFor(() => expect(policy()).toBe("manual"));
    expect(automatic.checked).toBe(false);
    await write("25"); expect(value()).toBe(27);
    await user.click(within(panel).getByRole("button", {name: "Refresh all"}));
    await waitFor(() => expect(value()).toBe(25));
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 7);
    const after = session.snapshot().workbook.document();
    await act(async () => {for (let index = 0; index < 7; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {for (let index = 0; index < 7; index++) await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("contains PivotTable field-menu focus, restores its trigger, and explains active conditions", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Sales"], ["East", "30"], ["West", "50"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const definition = session.snapshot().workbook.pivotEditor(report.id)!.report.definition;
    const fieldId = definition.rowFieldIds[0]!, measureId = definition.measures[0]!.id;
    await act(async () => {
      expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: report.id, definition: {...definition, filters: [
        {id: "label", kind: "label", fieldId, operator: "beginsWith", value: "E"},
        {id: "value", kind: "value", fieldId, measureId, operator: "between", value: {kind: "number", value: 20}, secondValue: {kind: "number", value: 40}},
        {id: "rank", kind: "rank", fieldId, measureId, direction: "bottom", count: 3},
      ]}}]})).status).toBe("committed");
    });
    const before = session.snapshot();
    const trigger = within(container).getByTestId("pivot-table-field-header-anchor-0-0");
    await user.click(trigger);
    const menu = await within(document.body).findByTestId("pivot-table-grid-field-menu");
    const first = within(menu).getByTestId("pivot-table-grid-sort-ascending");
    const last = within(menu).getByTestId("pivot-table-grid-filter-cancel");
    await waitFor(() => expect(document.activeElement).toBe(first));
    expect(menu.getAttribute("role")).toBe("dialog");
    expect(within(menu).getByTestId("pivot-table-grid-label-filter-summary").textContent).toBe("Label: Begins with “E”");
    expect(within(menu).getByTestId("pivot-table-grid-value-filter-summary").textContent).toBe("Value: Sum of Sales · Between 20 and 40");
    expect(within(menu).getByTestId("pivot-table-grid-rank-filter-summary").textContent).toBe("Rank: Bottom 3 items · Sum of Sales");
    await user.selectOptions(within(menu).getByTestId("pivot-table-grid-label-filter"), "beginsWith");
    const dialog = await within(document.body).findByTestId("pivot-table-label-filter-dialog");
    const draft = within(dialog).getByTestId("pivot-table-label-filter-value");
    await user.clear(draft); await user.type(draft, "W");
    await user.click(within(dialog).getByRole("button", {name: "Cancel"}));
    expect(within(menu).getByTestId("pivot-table-grid-label-filter-summary").textContent).toBe("Label: Begins with “E”");
    await waitFor(() => expect(document.activeElement).toBe(first));
    last.focus(); await user.tab(); expect(document.activeElement).toBe(first);
    await user.tab({shift: true}); expect(document.activeElement).toBe(last);
    await user.keyboard("{Escape}");
    await waitFor(() => expect(within(document.body).queryByTestId("pivot-table-grid-field-menu")).toBeNull());
    expect(document.activeElement).toBe(trigger);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  });

  it("adds and configures another instance of a field in PivotTable Values", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Units", "Sales"], ["East", "2", "20"], ["West", "3", "30"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const panel = within(container).getByTestId("workbook-pivot-panel");
    // A checked field is added to Values again by dragging it there.
    expect((within(panel).getByRole("checkbox", {name: "Sales"}) as HTMLInputElement).checked).toBe(true);
    const before = session.snapshot();
    dragPivotField(container, "pivot-drag-field-field-3", "values");
    const measures = () => session.snapshot().workbook.pivotEditor(report.id)!.report.definition.measures;
    await waitFor(() => expect(measures()).toHaveLength(3));
    expect(measures()).toMatchObject([{caption: "Sum of Units"}, {caption: "Sum of Sales"}, {caption: "Sum of Sales2"}]);
    expect(new Set(measures().map(measure => measure.id)).size).toBe(3);
    expect(measures()[2]!.sourceFieldId).toBe(measures()[1]!.sourceFieldId);
    expect(unwrapCellValue(getCellData(report.sheetId, 0, 3)?.value ?? null)).toBe("Sum of Sales2");
    expect(unwrapCellValue(getCellData(report.sheetId, 1, 3)?.value ?? null)).toBe(20);
    const added = session.snapshot().workbook.document();
    runPivotItemMenuById(container, measures()[2]!.id, "Value field settings…");
    const settings = within(document.body).getByTestId(`workbook-pivot-measure-${measures()[2]!.id}`);
    const customName = within(settings).getByRole("textbox", {name: "Custom name"}) as HTMLInputElement;
    await user.clear(customName); await user.type(customName, "Sum of Sales{Enter}");
    expect((await within(panel).findByRole("alert")).textContent).toBe("Use a unique value-field name.");
    expect(session.snapshot().workbook.document()).toEqual(added);
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    // Escape reverts the rejected draft (the live field's Cancel).
    await user.keyboard("{Escape}");
    expect(customName.value).toBe("Sum of Sales2");
    const calculation = within(settings).getByRole("combobox", {name: "Show values as"}) as HTMLSelectElement;
    expect(calculation.value).toBe("normal");
    for (const label of ["% of Grand Total", "% of Row Total", "% of Column Total", "% of Parent Row Total", "% of Parent Column Total", "Difference From", "% Difference From", "Running Total", "% Running Total", "Rank Smallest to Largest", "Rank Largest to Smallest"])
      expect(within(calculation).getByRole("option", {name: label})).toBeTruthy();
    // The measure keeps no format of its own (the picker shows Automatic and no custom entry); results carry the
    // calculation's default.
    const format = () => measures()[2]!.displayFormat ?? (within(settings).queryByRole("textbox", {name: "Custom format"}) ? "custom" : "");
    for (const kind of ["percentOfRowTotal", "normal", "differenceFrom", "percentDifferenceFrom", "runningTotal", "percentRunningTotal", "rankSmallestToLargest", "rankLargestToSmallest", "percentOfParentRowTotal"]) {
      await user.selectOptions(calculation, kind);
      expect(calculation.value).toBe(kind);
      expect(format()).toBe("");
      expect(session.snapshot().workbook.document().results.pivots[report.id]!.result.measures[2]!.displayFormat)
        .toBe(kind.startsWith("percent") ? "0.00%" : undefined);
      const needsBase = !["percentOfRowTotal", "normal", "percentOfParentRowTotal"].includes(kind);
      expect(!!within(settings).queryByRole("combobox", {name: "Base field"})).toBe(needsBase);
      expect(!!within(settings).queryByRole("combobox", {name: "Base item"})).toBe(["differenceFrom", "percentDifferenceFrom"].includes(kind));
      if (kind === "differenceFrom") {
        const base = within(settings).getByRole("combobox", {name: "Base field"}) as HTMLSelectElement;
        expect(base.value).toBe(session.snapshot().workbook.pivotEditor(report.id)!.report.definition.rowFieldIds[0]);
        expect(within(base).getByRole("option", {name: "Region"})).toBeTruthy();
        const item = within(settings).getByRole("combobox", {name: "Base item"}) as HTMLSelectElement;
        expect(item.value).toBe("previous");
        for (const name of ["(previous)", "(next)", "East", "West"]) expect(within(item).getByRole("option", {name})).toBeTruthy();
      }
    }
    await user.clear(customName); await user.type(customName, "% of Parent Row Total{Enter}");
    await waitFor(() => expect(measures()[2]!.caption).toBe("% of Parent Row Total"));
    await user.click(within(settings).getByTestId(`workbook-pivot-measure-format-${measures()[2]!.id}`));
    await user.click(within(within(document.body).getByRole("menu", {name: "Number format options"})).getByText("Percent", {exact: true}));
    await waitFor(() => expect(measures()[2]).toMatchObject({caption: "% of Parent Row Total", displayFormat: "0.00%", valueCalculation: {kind: "percentOfParentRowTotal"}}));
    expect(unwrapCellValue(getCellData(report.sheetId, 1, 2)?.value ?? null)).toBe(20);
    expect(unwrapCellValue(getCellData(report.sheetId, 1, 3)?.value ?? null)).toBeCloseTo(0.4);
    expect(getCellData(report.sheetId, 1, 3)?.format?.displayFormat).toBe("0.00%");
    // Caption and format are two live commits now (they shared one Apply before): one more entry than before.
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 12);
    const after = session.snapshot().workbook.document();
    await act(async () => {for (let index = 0; index < 11; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(added);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {for (let index = 0; index < 12; index++) await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("inserts a Pivot timeline and filters a contiguous date interval", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Date", "Product", "Sales"], ["2024-01-05", "Apples", "10"], ["2024-02-10", "Pears", "20"], ["2024-04-02", "Apples", "30"], ["2025-01-10", "Pears", "40"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const definition = session.snapshot().workbook.pivotEditor(report.id)!.report.definition;
    const before = session.snapshot();
    const insertion = within(container).getByTestId("workbook-insert-slicer");
    await user.click(within(insertion).getByText("Insert slicer"));
    await within(insertion).findByTestId(`workbook-insert-timeline-${definition.rowFieldIds[0]}`);
    expect(within(insertion).queryByTestId(`workbook-insert-timeline-${definition.rowFieldIds[1]}`)).toBeNull();
    await user.click(within(insertion).getByTestId(`workbook-insert-timeline-${definition.rowFieldIds[0]}`));
    const object = Object.values(session.snapshot().workbook.document().sheetObjects).find(object => object.kind === "slicer")!;
    const timeline = await within(container).findByTestId(`workbook-slicer-${object.id}`);
    const level = within(timeline).getByRole("combobox", {name: "Timeline interval"}) as HTMLSelectElement;
    expect(level.value).toBe("month");
    expect(within(level).getAllByRole("option")).toHaveLength(4);
    expect(within(timeline).getAllByTestId(/^workbook-timeline-bucket-/)).toHaveLength(4);
    const selected = () => within(timeline).getAllByTestId(/^workbook-timeline-bucket-/)
      .filter(button => button.getAttribute("aria-pressed") === "true").map(button => button.getAttribute("data-testid"));
    const slicer = () => {
      const current = session.snapshot().workbook.object(object.id);
      if (current?.kind !== "slicer") throw new Error("Expected timeline slicer");
      return current.slicer;
    };
    await user.click(within(timeline).getByTestId("workbook-timeline-bucket-month:2024-04"));
    await waitFor(() => expect(slicer().selectedMemberKeys).toHaveLength(1));
    expect(selected()).toEqual(["workbook-timeline-bucket-month:2024-04"]);
    expect(session.snapshot().workbook.pivotEditor(report.id)!.report.definition.filters)
      .toEqual([expect.objectContaining({kind: "slicerItems"})]);
    fireEvent.click(within(timeline).getByTestId("workbook-timeline-bucket-month:2025-01"), {shiftKey: true});
    await waitFor(() => expect(slicer().selectedMemberKeys).toHaveLength(2));
    expect(selected()).toEqual(["workbook-timeline-bucket-month:2024-04", "workbook-timeline-bucket-month:2025-01"]);
    await user.selectOptions(level, "year");
    await waitFor(() => expect(level.value).toBe("year"));
    expect(within(timeline).getAllByTestId(/^workbook-timeline-bucket-/)).toHaveLength(2);
    await user.click(within(timeline).getByRole("button", {name: "Clear slicer filter"}));
    await waitFor(() => expect(session.snapshot().workbook.pivotEditor(report.id)!.report.definition.filters).toEqual([]));
    expect(within(timeline).getByText("All items")).toBeTruthy();
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 5);
    const after = session.snapshot().workbook.document();
    await act(async () => {for (let index = 0; index < 5; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {for (let index = 0; index < 5; index++) await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("inserts and operates a visible Pivot slicer with report connections", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Product", "Sales"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"]]);
    const first = session.snapshot().workbook.pivotReports()[0]!;
    await act(async () => {
      expect((await session.execute({kind: "pivot.duplicate", pivotId: first.id, name: "Connected report", sheetId: first.sheetId, anchor: {row: 10, col: 0}})).status).toBe("committed");
    });
    const second = session.snapshot().workbook.pivotReports().find(report => report.id !== first.id)!;
    const fieldId = session.snapshot().workbook.pivotEditor(first.id)!.report.definition.rowFieldIds[0]!;
    const before = session.snapshot();
    const insertion = within(container).getByTestId("workbook-insert-slicer");
    await user.click(within(insertion).getByText("Insert slicer"));
    await user.click(await within(insertion).findByTestId(`workbook-insert-slicer-${fieldId}`));
    const object = Object.values(session.snapshot().workbook.document().sheetObjects).find(object => object.kind === "slicer")!;
    const slicer = await within(container).findByTestId(`workbook-slicer-${object.id}`);
    expect(slicer.getAttribute("role")).toBe("group");
    expect(within(slicer).getByRole("button", {name: "East"}).getAttribute("aria-pressed")).toBe("true");
    expect(within(slicer).getByRole("button", {name: "West"}).getAttribute("aria-pressed")).toBe("true");
    const inserted = session.snapshot().workbook.document();
    await act(async () => {
      fireEvent.keyDown(within(slicer).getByRole("button", {name: "East"}), {key: "Delete"});
      fireEvent.keyDown(within(slicer).getByRole("button", {name: "East"}), {key: "Backspace"});
    });
    expect(session.snapshot().workbook.document()).toEqual(inserted);
    expect(session.snapshot().workbook.object(object.id)).toBeDefined();
    const firstConnection = within(container).getByTestId(`workbook-slicer-connection-${first.id}`) as HTMLInputElement;
    expect(firstConnection.checked).toBe(true);
    await user.click(within(container).getByTestId(`workbook-slicer-connection-${second.id}`));
    await waitFor(() => expect((within(container).getByTestId(`workbook-slicer-connection-${second.id}`) as HTMLInputElement).checked).toBe(true));
    fireEvent.click(within(slicer).getByRole("button", {name: "East"}), {ctrlKey: true});
    await waitFor(() => {
      for (const report of [first, second]) expect(session.snapshot().workbook.pivotEditor(report.id)!.report.definition.filters)
        .toEqual([expect.objectContaining({kind: "slicerItems", items: ["West"]})]);
    });
    expect(within(slicer).getByText("1 of 2 selected")).toBeTruthy();
    await user.click(within(slicer).getByRole("button", {name: "Clear slicer filter"}));
    await waitFor(() => {
      for (const report of [first, second]) expect(session.snapshot().workbook.pivotEditor(report.id)!.report.definition.filters).toEqual([]);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 4);
    const after = session.snapshot().workbook.document();
    await act(async () => {for (let index = 0; index < 4; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {for (let index = 0; index < 4; index++) await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
    fireEvent.keyDown(within(container).getByTestId(`workbook-slicer-${object.id}`), {key: "Delete"});
    await waitFor(() => expect(session.snapshot().workbook.object(object.id)).toBeUndefined());
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("inserts a synchronized PivotChart with live field buttons", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Product", "Sales"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    let panel = within(container).getByTestId("workbook-pivot-panel");
    runPivotItemMenuById(container, "field-2", "Remove");
    await waitFor(() => expect(session.snapshot().workbook.pivotEditor(report.id)!.report.definition.rowFieldIds).toEqual(["field-1"]));
    const before = session.snapshot();
    await user.click(within(panel).getByRole("button", {name: "Insert PivotChart"}));
    const editor = await within(container).findByRole("complementary", {name: "PivotChart"});
    const object = Object.values(session.snapshot().workbook.document().sheetObjects).find(object => object.chart)!;
    const fields = within(container).getByTestId(`pivot-chart-fields-${object.id}`);
    expect(within(editor).getByTestId("pivot-chart-managed-data")).toBeTruthy();
    expect(within(editor).getByRole("button", {name: "Convert to regular chart"})).toBeTruthy();
    expect(within(editor).queryByTestId("chart-editor-source-kind-select")).toBeNull();
    expect(within(editor).queryByTestId("chart-editor-series-add")).toBeNull();
    expect(object.chart).toMatchObject({pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: report.id}});
    const data = () => {
      const chart = session.snapshot().workbook.chartData(object.id)!;
      return {categories: chart.categories.map(category => category.text),
        series: chart.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)}))};
    };
    expect(data()).toEqual({categories: ["East", "West"], series: [{name: "Sum of Sales", values: [30, 5]}]});
    const reportName = session.snapshot().workbook.pivotEditor(report.id)!.report.name;
    expect(within(fields).getByRole("button", {name: `Open Sum of Sales in ${reportName}`})).toBeTruthy();
    await user.click(within(fields).getByRole("button", {name: `Open Region in ${reportName}`}));
    panel = await within(container).findByTestId("workbook-pivot-panel");
    expect(session.snapshot().selectedSheetObjectId).toBeNull();
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
    expect(panel).toBeTruthy();
    dragPivotField(container, "pivot-drag-field-field-2", "columns");
    await waitFor(() => expect(data()).toEqual({categories: ["East", "West"], series: [
      {name: "Apples", values: [10, 5]}, {name: "Pears", values: [20, null]},
    ]}));
    expect(within(fields).getByRole("button", {name: `Open Product in ${reportName}`})).toBeTruthy();
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo(); await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
    await user.click(within(container).getByTestId(`workbook-chart-${object.id}`));
    await user.click(await within(container).findByRole("button", {name: "Convert to regular chart"}));
    await waitFor(() => expect(session.snapshot().workbook.object(object.id)?.chart?.pivotChart).toBe(false));
    expect(within(container).getByTestId("chart-editor-source-kind-select")).toBeTruthy();
    expect(within(container).queryByTestId("pivot-chart-managed-data")).toBeNull();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("creates durable named-range and chart consumers from a PivotTable result", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [["Region", "Units", "Sales"], ["East", "2", "20"], ["West", "3", "30"]]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    act(() => session.select(report.sheetId, {activeCell: report.range!.start, ranges: [report.range!]}));
    const before = session.snapshot();
    const nameBox = within(container).getByRole("textbox", {name: "Name box"});
    await user.clear(nameBox);
    await user.type(nameBox, "PivotReport{Enter}");
    await waitFor(() => expect(session.snapshot().workbook.namedRanges.PIVOTREPORT).toMatchObject({
      source: {kind: "pivotTableResult", pivotTableId: report.id},
    }));
    const named = session.snapshot().workbook.document();
    runAppMenuCommand(container, "insert-chart");
    const panel = await within(container).findByTestId("chart-editor-panel");
    const chart = Object.values(session.snapshot().workbook.document().sheetObjects).find(object => object.chart)!;
    expect(chart.chart?.source).toEqual({kind: "pivotTableResult", pivotTableId: report.id, orientation: "columns"});
    expect((within(panel).getByTestId("chart-editor-source-kind-select") as HTMLSelectElement).value).toBe("pivotTableResult");
    expect((within(panel).getByTestId("chart-editor-source-pivot-table-select") as HTMLSelectElement).value).toBe(report.id);
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(named);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo(); await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("copies displayed PivotTable results through toolbar and context-menu clipboard bridges", async () => {
    const user = userEvent.setup();
    const originalExec = Object.getOwnPropertyDescriptor(document, "execCommand");
    const values = new Map<string, string>();
    const copy = vi.fn((command: string) => {
      if (command !== "copy") return false;
      values.clear();
      fireEvent.copy(document.activeElement!, {clipboardData: {
        types: [], getData: (type: string) => values.get(type) ?? "",
        setData: (type: string, value: string) => values.set(type, value),
      }});
      return true;
    });
    Object.defineProperty(document, "execCommand", {configurable: true, value: copy});
    try {
      const {container} = mount();
      await seedAndCreate(container, [["Region", "Units", "Sales"], ["East", "2", "20"], ["West", "3", "30"]]);
      const report = session.snapshot().workbook.pivotReports()[0]!;
      const definition = session.snapshot().workbook.pivotEditor(report.id)!.report.definition;
      await act(async () => {
        expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: report.id, definition: {...definition,
          measures: definition.measures.map((measure, index) => index === 1 ? {...measure, displayFormat: "0.00"} : measure),
        }}]})).status).toBe("committed");
        session.select(report.sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 2}}]});
      });
      const before = session.snapshot();
      const expectedText = ["Region\tSum of Units\tSum of Sales", "East\t2\t20.00", "West\t3\t30.00", "Grand Total\t5\t50.00"].join("\n");
      await user.click(within(container).getByRole("menuitem", {name: "Edit"}));
      await user.click(within(container).getByRole("menuitem", {name: /^CopyCtrl/}));
      expect(values.get("text/plain")).toBe(expectedText);
      const captured = session.exportClipboardDocuments();
      expect(captured).not.toBeNull();
      rightClickCell(container, 1, 1);
      const menu = await within(document.body).findByRole("menu", {name: "Cell actions"});
      await user.click(within(menu).getByRole("menuitem", {name: "Copy"}));
      expect(values.get("text/plain")).toBe(expectedText);
      expect(copy).toHaveBeenCalledTimes(2);
      expect(session.exportClipboardDocuments()).toEqual(captured);
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
      await act(async () => {
        session.select(report.sheetId, {activeCell: {row: 6, col: 0}, ranges: [{start: {row: 6, col: 0}, end: {row: 6, col: 0}}]});
        expect((await session.pasteClipboardDocuments(captured)).status).toBe("committed");
      });
      expect(getCellData(report.sheetId, 7, 2)?.value).toMatchObject({kind: "number", value: 20});
      expect(getCellData(report.sheetId, 7, 2)?.format?.displayFormat).toBe("0.00");
      await act(async () => {await session.undo();});
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    } finally {
      if (originalExec) Object.defineProperty(document, "execCommand", originalExec);
      else Reflect.deleteProperty(document, "execCommand");
    }
  });

  it("creates on an existing worksheet and moves the PivotTable from the panel", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const sourceSheetId = session.snapshot().activeSheetId;
    await act(async () => {
      await session.execute({kind: "sheet.create", name: "Move target"});
      session.select(sourceSheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
      await session.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
    });
    const moveSheetId = session.snapshot().workbook.sheets.find(sheet => sheet.id !== sourceSheetId)!.id;
    const beforeCreate = session.snapshot();
    runAppMenuCommand(container, "insert-pivot-table");
    const dialog = within(await within(document.body).findByRole("dialog", {name: "Create PivotTable"}));
    await user.selectOptions(dialog.getByRole("combobox", {name: "Destination"}), "existingSheet");
    await user.click(dialog.getByRole("radio", {name: "Empty"}));
    expect((dialog.getByRole("combobox", {name: "Worksheet"}) as HTMLSelectElement).value).toBe(sourceSheetId);
    const location = dialog.getByRole("textbox", {name: "Location"});
    await user.clear(location);
    await user.click(dialog.getByRole("button", {name: "Create"}));
    expect((await dialog.findByRole("alert")).textContent).toBe("Choose a worksheet and enter a valid cell, like E1.");
    expect(session.snapshot().workbook.document()).toEqual(beforeCreate.workbook.document());
    expect(session.snapshot().history.undoDepth).toBe(beforeCreate.history.undoDepth);
    expect(within(container).queryByTestId("workbook-pivot-panel")).toBeNull();
    await user.type(location, "E1");
    await user.click(dialog.getByRole("button", {name: "Create"}));
    const panel = await within(container).findByTestId("workbook-pivot-panel");
    const reportId = session.snapshot().workbook.pivotReports()[0]!.id;
    expect(session.snapshot().activeSheetId).toBe(sourceSheetId);
    expect(session.snapshot().workbook.sheets).toHaveLength(2);
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 4});
    expect(session.snapshot().workbook.pivotEditor(reportId)!.report.definition).toMatchObject({rowFieldIds: [], columnFieldIds: [], filters: [], measures: []});
    expect(unwrapCellValue(getCellData(sourceSheetId, 0, 4)?.value ?? null)).toBeNull();
    for (const name of ["Region", "Units", "Sales"]) await user.click(within(panel).getByRole("checkbox", {name}));
    expect(unwrapCellValue(getCellData(sourceSheetId, 0, 4)?.value ?? null)).toBe("Region");
    const beforeMove = session.snapshot();
    const controls = within(panel).getByTestId("workbook-pivot-placement");
    await user.click(within(controls).getByText("Move PivotTable"));
    const moveLocation = within(controls).getByRole("textbox", {name: "Location"}) as HTMLInputElement;
    expect(moveLocation.value).toBe("E1");
    await user.selectOptions(within(controls).getByRole("combobox", {name: "Worksheet"}), moveSheetId);
    await user.clear(moveLocation);
    await user.type(moveLocation, "B2");
    await user.click(within(controls).getByRole("button", {name: "Move"}));
    await waitFor(() => expect(session.snapshot().activeSheetId).toBe(moveSheetId));
    expect(session.snapshot().workbook.pivotEditor(reportId)!.report).toMatchObject({sheetId: moveSheetId, anchor: {row: 1, col: 1}});
    expect(unwrapCellValue(getCellData(moveSheetId, 1, 1)?.value ?? null)).toBe("Region");
    expect(getCellData(sourceSheetId, 0, 4)).toBeUndefined();
    expect(session.snapshot().history.undoDepth).toBe(beforeMove.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(beforeMove.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(sourceSheetId);
    expect(session.snapshot().selection).toEqual(beforeMove.selection);
    expect(getCellData(moveSheetId, 1, 1)).toBeUndefined();
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
    expect(unwrapCellValue(getCellData(moveSheetId, 2, 3)?.value ?? null)).toBe(20);
    expect(within(container).getByTestId("workbook-pivot-panel")).toBeTruthy();
  });

  it("duplicates a PivotTable from the panel with a shared retained source", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const sourceSheetId = session.snapshot().activeSheetId;
    await seedAndCreate(container, [["Region", "Units", "Sales"], ["East", "2", "20"], ["West", "3", "30"]]);
    const original = Object.values(session.snapshot().workbook.document().pivotTables)[0]!;
    await act(async () => {
      expect((await session.execute({kind: "cells.write", sheetId: sourceSheetId, writes: [{row: 1, col: 2, input: "25"}]})).status).toBe("committed");
    });
    const before = session.snapshot();
    const panel = within(container).getByTestId("workbook-pivot-panel");
    const controls = within(panel).getByTestId("workbook-pivot-duplicate");
    await user.click(within(controls).getByText("Duplicate PivotTable"));
    expect((within(controls).getByRole("textbox", {name: "Location"}) as HTMLInputElement).value).toBe("A6");
    await user.click(within(controls).getByRole("button", {name: "Duplicate"}));
    await waitFor(() => expect(session.snapshot().workbook.pivotReports()).toHaveLength(2));
    const after = session.snapshot().workbook.document();
    const copy = Object.values(after.pivotTables).find(report => report.id !== original.id)!;
    expect(copy).toMatchObject({name: "PivotTable 2", sourceId: original.sourceId, sheetId: original.sheetId, anchor: {row: 5, col: 0}});
    expect(after.pivotTables[original.id]).toEqual(original);
    expect(Object.keys(after.pivotSources)).toEqual([original.sourceId]);
    expect(unwrapCellValue(getCellData(original.sheetId, 6, 2)?.value ?? null)).toBe(20);
    expect(unwrapCellValue(getCellData(sourceSheetId, 1, 2)?.value ?? null)).toBe(25);
    // The report name now shows in the panel's captured-target line ("name · sheet") instead of a subtitle.
    expect(within(panel).getByTestId("panel-target").textContent?.startsWith("PivotTable 2 · ")).toBe(true);
    expect(session.snapshot().selection.activeCell).toEqual(copy.anchor);
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(getCellData(original.sheetId, 5, 0)).toBeUndefined();
    await act(async () => {await session.redo();});
    // Redo restores the captured report, including its deliberately stale manual source.
    expect(session.snapshot().workbook.document()).toEqual(after);
    expect(unwrapCellValue(getCellData(original.sheetId, 6, 2)?.value ?? null)).toBe(20);
    expect(session.snapshot().selection.activeCell).toEqual(copy.anchor);
  });

  it("groups PivotTable dates into a calendar hierarchy from the field panel", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [
      ["Date", "Sales"],
      ["2024-01-05", "10"],
      ["2024-03-15", "20"],
      ["2025-01-10", "30"],
      ["2025-04-02", "40"],
    ]);
    const report = session.snapshot().workbook.pivotReports()[0]!;
    const fieldId = session.snapshot().workbook.pivotEditor(report.id)!.report.definition.rowFieldIds[0]!;
    const panel = within(container).getByTestId("workbook-pivot-panel");
    openPivotItemEditor(container, `workbook-pivot-date-grouping-${fieldId}`);
    const grouping = within(panel).getByRole("combobox", {name: "Date grouping"}) as HTMLSelectElement;
    expect(grouping.value).toBe("none");
    expect(Array.from(grouping.options).map(option => option.text)).toContain("Years, Quarters, Months");
    const before = session.snapshot();
    await user.selectOptions(grouping, "yearsQuartersMonths");
    await waitFor(() => {
      expect(grouping.value).toBe("yearsQuartersMonths");
      expect(session.snapshot().workbook.pivotEditor(report.id)!.report.definition.dateGroupings)
        .toEqual([{fieldId, levels: ["year", "quarter", "month"]}]);
      expect([0, 1, 2].map(col => unwrapCellValue(getCellData(report.sheetId, 0, col)?.value ?? null)))
        .toEqual(["Years", "Quarters", "Months"]);
    });
    expect(session.snapshot().workbook.document().results.pivots[report.id]!.result.rowTree
      .map(year => ({value: year.value, quarters: year.children.map(quarter => quarter.value)})))
      .toEqual([{value: "2024", quarters: ["Q1"]}, {value: "2025", quarters: ["Q1", "Q2"]}]);
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    await waitFor(() => expect(grouping.value).toBe("none"));
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    await waitFor(() => expect(grouping.value).toBe("yearsQuartersMonths"));
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("groups PivotTable numbers into intervals from the field panel", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await seedAndCreate(container, [
        ["Amount", "Sales"],
        ["-5", "10"],
        ["0", "20"],
        ["9.5", "30"],
        ["10", "40"],
        ["19.99", "50"],
        ["20", "60"],
        ["30", "70"],
        ["35", "80"],
      ]);
    const pivotId = session.snapshot().workbook.pivotReports()[0]!.id;
    const panel = within(container).getByTestId("workbook-pivot-panel");
    expect(panel).toBeTruthy();
    dragPivotField(container, "pivot-drag-field-field-1", "rows");
    await waitFor(() => expect(session.snapshot().workbook.pivotEditor(pivotId)!.report.definition.rowFieldIds).toHaveLength(1));
    const fieldId = session.snapshot().workbook.pivotEditor(pivotId)!.report.definition.rowFieldIds[0]!;
    const controls = openPivotItemEditor(container, `workbook-pivot-numeric-grouping-${fieldId}`);
    const start = within(controls).getByRole("textbox", {name: "Starting at"}) as HTMLInputElement;
    const end = within(controls).getByRole("textbox", {name: "Ending at"}) as HTMLInputElement;
    const step = within(controls).getByRole("textbox", {name: "By"}) as HTMLInputElement;
    await waitFor(() => expect(document.activeElement).toBe(start));
    expect(start.value).toBe("-5");
    expect(end.value).toBe("35");
    expect(step.value).toBe("5");
    const before = session.snapshot();
    await user.clear(step);
    await user.type(step, "0");
    await user.click(within(controls).getByRole("button", {name: "Apply"}));
    expect((await within(panel).findByRole("alert")).textContent).toContain("By greater than zero");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
    await user.clear(start);
    await user.type(start, "0");
    await user.clear(end);
    await user.type(end, "30");
    await user.clear(step);
    await user.type(step, "10");
    await user.click(within(controls).getByRole("button", {name: "Apply"}));
    await waitFor(() => {
      expect(session.snapshot().workbook.pivotEditor(pivotId)!.report.definition.numericGroupings).toEqual([{
        fieldId, start: {kind: "number", value: 0}, end: {kind: "number", value: 30}, step: {kind: "number", value: 10},
      }]);
      expect(controls.textContent).toContain("0 to 30 by 10");
      expect(session.snapshot().workbook.document().results.pivots[pivotId]!.result.rowTree.map(group => group.value))
        .toEqual(["<0", "0–<10", "10–<20", "20–30", ">30"]);
    });
    const grouped = session.snapshot().workbook.document();
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const clear = within(controls).getByRole("button", {name: "Clear grouping"}) as HTMLButtonElement;
    expect(clear.disabled).toBe(false);
    await user.click(clear);
    await waitFor(() => expect(session.snapshot().workbook.pivotEditor(pivotId)!.report.definition.numericGroupings).toEqual([]));
    expect(controls.textContent).not.toContain("0 to 30 by 10");
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(grouped);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo(); await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("groups and ungroups selected PivotTable members from the cell menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotTableId = "";
    let destinationSheetId = "";

    await seedAndCreate(container, [
        ["Region", "Sales"],
        ["East", "10"],
        ["North", "20"],
        ["South", "30"],
        ["West", "40"],
      ]);
    pivotTableId = session.snapshot().workbook.pivotReports()[0]!.id;
    destinationSheetId = session.snapshot().activeSheetId;
    const regionFieldId = session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.rowFieldIds[0]!;
    act(() => {session.select(destinationSheetId, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}]});});
    const before = session.snapshot();

    rightClickCell(container, 1, 0);
    let menu = await within(document.body).findByRole("menu", {
      name: "Cell actions",
    });
    const group = within(menu).getByRole("menuitem", { name: "Group" });
    expect(group.getAttribute("data-testid")).toBe("workbook-context-pivot.group");
    await user.click(group);

    await waitFor(() => {
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.manualGroupings,
      ).toHaveLength(1);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("Group1");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBe(30);
    });

    const fieldList = await within(container).findByTestId("workbook-pivot-panel");
    const groupingDialog = openPivotItemEditor(fieldList, `workbook-pivot-manual-grouping-${regionFieldId}`);
    const fieldNameInput = within(groupingDialog).getByRole("textbox", {name: "Grouped field name"});
    await user.click(fieldNameInput);
    await user.tab();
    expect(document.activeElement).toBe(within(groupingDialog).getByRole("textbox", {name: "Group 1 name"}));
    await user.clear(fieldNameInput);
    await user.type(fieldNameInput, "Territories");
    const groupNameInput = within(groupingDialog).getByRole("textbox", {
      name: "Group 1 name",
    });
    await user.clear(groupNameInput);
    await user.type(groupNameInput, "Atlantic");
    await user.click(
      within(groupingDialog).getByRole("button", { name: "Apply" }),
    );

    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 0, 0)?.value ?? null),
      ).toBe("Territories");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("Atlantic");
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.manualGroupings[0],
      ).toMatchObject({
        fieldName: "Territories",
        groups: [{ name: "Atlantic" }],
      });
    });

    act(() => {
      session.select(destinationSheetId, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
    });
    rightClickCell(container, 1, 0);
    menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(
      within(menu).getByRole("menuitem", { name: "Ungroup" }),
    );

    await waitFor(() => {
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.manualGroupings,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("North");
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 3);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo(); await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo(); await session.redo(); await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("controls automatic field subtotals from the field panel with undo and redo", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotTableId = "";
    let destinationSheetId = "";

    await seedAndCreate(container, [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["West", "Miami", "30"],
      ]);
    pivotTableId = session.snapshot().workbook.pivotReports()[0]!.id;
    destinationSheetId = session.snapshot().activeSheetId;
    const definition = session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition;
    const regionFieldId = definition.rowFieldIds[0]!;
    const before = session.snapshot();

    const fieldList = await within(container).findByTestId("workbook-pivot-panel");
    openPivotItemEditor(fieldList, `workbook-pivot-axis-presentation-${regionFieldId}`);
    const subtotalMode = within(fieldList).getByRole("combobox", {
      name: "Subtotals for Region",
    }) as HTMLSelectElement;
    expect(subtotalMode.value).toBe("none");
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
    ).toBe("West");

    await user.selectOptions(subtotalMode, "automatic");
    await waitFor(() => {
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.subtotals,
      ).toEqual([{
        fieldId: regionFieldId,
        mode: "automatic",
      }]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("East Total");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 2)?.value ?? null),
      ).toBe(20);
      expect(subtotalMode.value).toBe("automatic");
    });

    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
      expect(subtotalMode.value).toBe("none");
    });

    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("East Total");
      expect(subtotalMode.value).toBe("automatic");
    });
  });

  it("shows filtered-out PivotTable items as blank rows from the field panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotTableId = "";
    let destinationSheetId = "";

    await seedAndCreate(container, [
        ["Region", "Channel", "Sales"],
        ["East", "Online", "10"],
        ["West", "Retail", "20"],
        ["North", "Online", "30"],
      ]);
    pivotTableId = session.snapshot().workbook.pivotReports()[0]!.id;
    destinationSheetId = session.snapshot().activeSheetId;
    const definition = session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition;
    const regionFieldId = definition.rowFieldIds[0]!;
    await act(async () => {
      expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: pivotTableId,
        definition: {...definition, rowFieldIds: [regionFieldId], filters: [{id: `${pivotTableId}:filter:1`, kind: "items",
          fieldId: definition.rowFieldIds[1]!, mode: "include", items: ["Online"]}]}}]})).status).toBe("committed");
    });
    const before = session.snapshot();

    const fieldList = await within(container).findByTestId("workbook-pivot-panel");
    const settings = openPivotItemEditor(fieldList, `workbook-pivot-axis-presentation-${regionFieldId}`);
    const showItems = within(settings).getByRole("checkbox", {
      name: "Show items with no data",
    }) as HTMLInputElement;
    expect(showItems.checked).toBe(false);
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
    ).toBe("North");

    await user.click(showItems);
    await waitFor(() => {
      expect(showItems.checked).toBe(true);
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.showItemsWithNoDataFieldIds,
      ).toEqual([regionFieldId]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 4, 1)?.value ?? null),
      ).toBe(40);
    });

    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await waitFor(() => {
      expect(showItems.checked).toBe(false);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("North");
    });

    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
    await waitFor(() => {
      expect(showItems.checked).toBe(true);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
    });
  });

  it("expands and collapses PivotTable row members from grid cells", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotTableId = "";
    let destinationSheetId = "";
    let eastId = "";

    await seedAndCreate(container, [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["East", "Cambridge", "10"],
        ["West", "Miami", "30"],
      ]);
    pivotTableId = session.snapshot().workbook.pivotReports()[0]!.id;
    destinationSheetId = session.snapshot().activeSheetId;
    eastId = session.snapshot().workbook.document().results.pivots[pivotTableId]!.result!.rowTree[0]!.id;
    const before = session.snapshot();

    const collapseEast = await within(container).findByRole("button", {
      name: "Collapse East",
    });
    expect(collapseEast.getAttribute("aria-expanded")).toBe("true");
    expect(collapseEast.getAttribute("data-member-axis")).toBe("row");
    expect(
      session.snapshot().workbook.pivotReports().find(report => report.id === pivotTableId)!.range!.end,
    ).toEqual({ row: 4, col: 2 });
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
    ).toBe("Cambridge");

    await user.click(collapseEast);
    const expandEast = await within(container).findByRole("button", {
      name: "Expand East",
    });
    await waitFor(() => {
      expect(expandEast.getAttribute("aria-expanded")).toBe("false");
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.collapsedRowMemberIds,
      ).toEqual([eastId]);
      expect(
        session.snapshot().workbook.pivotReports().find(report => report.id === pivotTableId)!.range!.end,
      ).toEqual({ row: 3, col: 2 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 2)?.value ?? null),
      ).toBe(30);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
    });

    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const collapsed = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await within(container).findByRole("button", { name: "Collapse East" });
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Cambridge");
    });

    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(collapsed);
    const redoExpandEast = await within(container).findByRole("button", {
      name: "Expand East",
    });
    await user.click(redoExpandEast);
    await within(container).findByRole("button", { name: "Collapse East" });
    await waitFor(() => {
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.collapsedRowMemberIds,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Cambridge");
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("expands and collapses PivotTable column members from grid cells", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotTableId = "";
    let destinationSheetId = "";
    let fy25Id = "";

    await seedAndCreate(container, [
        ["Region", "Year", "Quarter", "Sales"],
        ["East", "FY25", "Q1", "20"],
        ["East", "FY25", "Q2", "10"],
        ["West", "FY25", "Q1", "5"],
        ["West", "FY26", "Q1", "7"],
      ]);
    pivotTableId = session.snapshot().workbook.pivotReports()[0]!.id;
    destinationSheetId = session.snapshot().activeSheetId;
    const panel = within(container).getByTestId("workbook-pivot-panel");
    for (const name of ["Year", "Quarter"]) {
      await user.click(within(panel).getByRole("button", {name: `Options for ${name}`}));
      await user.click(within(within(document.body).getByRole("menu", {name: `Options for ${name}`})).getByRole("menuitem", {name: "Move to Columns"}));
      await waitFor(() => expect(within(within(panel).getByTestId("workbook-pivot-area-columns")).getByText(name)).toBeTruthy());
    }
    fy25Id = session.snapshot().workbook.document().results.pivots[pivotTableId]!.result!.columnTree[0]!.id;
    const before = session.snapshot();

    const collapseFy25 = await within(container).findByRole("button", {
      name: "Collapse FY25",
    });
    expect(collapseFy25.getAttribute("aria-expanded")).toBe("true");
    expect(collapseFy25.getAttribute("data-member-axis")).toBe("column");
    expect(
      session.snapshot().workbook.pivotReports().find(report => report.id === pivotTableId)!.range!.end,
    ).toEqual({ row: 5, col: 4 });
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
    ).toBe("Q1");

    await user.click(collapseFy25);
    const expandFy25 = await within(container).findByRole("button", {
      name: "Expand FY25",
    });
    await waitFor(() => {
      expect(expandFy25.getAttribute("aria-expanded")).toBe("false");
      expect(expandFy25.getAttribute("data-member-axis")).toBe("column");
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.collapsedColumnMemberIds,
      ).toEqual([fy25Id]);
      expect(
        session.snapshot().workbook.pivotReports().find(report => report.id === pivotTableId)!.range!.end,
      ).toEqual({ row: 5, col: 3 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 0, 1)?.value ?? null),
      ).toBe("FY25");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 3, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 3, 1)?.value ?? null),
      ).toBe(30);
    });

    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const collapsed = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await within(container).findByRole("button", { name: "Collapse FY25" });
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBe("Q1");
    });

    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(collapsed);
    const redoExpandFy25 = await within(container).findByRole("button", {
      name: "Expand FY25",
    });
    await user.click(redoExpandFy25);
    await within(container).findByRole("button", { name: "Collapse FY25" });
    await waitFor(() => {
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.collapsedColumnMemberIds,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBe("Q1");
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("switches PivotTable report layouts from the field panel with undo and redo", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotTableId = "";
    let destinationSheetId = "";

    await seedAndCreate(container, [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["West", "Miami", "30"],
      ]);
    pivotTableId = session.snapshot().workbook.pivotReports()[0]!.id;
    destinationSheetId = session.snapshot().activeSheetId;
    const before = session.snapshot();

    const fieldList = await within(container).findByTestId("workbook-pivot-panel");
    await user.click(within(fieldList).getByText("Layout and style"));
    const reportLayout = within(fieldList).getByRole("combobox", {
      name: "Report layout",
    }) as HTMLSelectElement;
    expect(reportLayout.value).toBe("tabular");
    expect(
      getPivotLayout(pivotTableId),
    ).toMatchObject({ width: 3, height: 4 });
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
    ).toBe("Boston");

    await user.selectOptions(reportLayout, "compact");
    await waitFor(() => {
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.reportLayout,
      ).toBe("compact");
      expect(
        getPivotLayout(pivotTableId),
      ).toMatchObject({ width: 2, height: 6 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 0, 0)?.value ?? null),
      ).toBe("Row Labels");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("Boston");
      expect(getCellData(destinationSheetId, 2, 0)?.format?.indent).toBe(3);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe(20);
      expect(reportLayout.value).toBe("compact");
    });

    await user.selectOptions(reportLayout, "outline");
    await waitFor(() => {
      expect(
        getPivotLayout(pivotTableId),
      ).toMatchObject({ width: 3, height: 6 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Boston");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 2)?.value ?? null),
      ).toBe(20);
      expect(reportLayout.value).toBe("outline");
    });

    await act(async () => {await session.undo();});
    await waitFor(() => {
      expect(reportLayout.value).toBe("compact");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("Boston");
      expect(getCellData(destinationSheetId, 2, 0)?.format?.indent).toBe(3);
    });

    await act(async () => {await session.redo();});
    await waitFor(() => {
      expect(reportLayout.value).toBe("outline");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Boston");
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {for (let index = 0; index < 2; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("controls repeated PivotTable item labels from the field panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotTableId = "";
    let destinationSheetId = "";

    await seedAndCreate(container, [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["East", "Cambridge", "10"],
        ["West", "Miami", "30"],
      ]);
    pivotTableId = session.snapshot().workbook.pivotReports()[0]!.id;
    destinationSheetId = session.snapshot().activeSheetId;
    const before = session.snapshot();

    const fieldList = await within(container).findByTestId("workbook-pivot-panel");
    await user.click(within(fieldList).getByText("Layout and style"));
    const itemLabels = within(fieldList).getByRole("combobox", {
      name: "Item labels",
    }) as HTMLSelectElement;
    const reportLayout = within(fieldList).getByRole("combobox", {
      name: "Report layout",
    }) as HTMLSelectElement;
    expect(itemLabels.value).toBe("true");
    expect(itemLabels.disabled).toBe(false);
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
    ).toBe("East");

    await user.selectOptions(itemLabels, "false");
    await waitFor(() => {
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.repeatItemLabels,
      ).toBe(false);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Cambridge");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 2)?.value ?? null),
      ).toBe(10);
      expect(itemLabels.value).toBe("false");
    });

    await act(async () => {await session.undo();});
    await waitFor(() => {
      expect(itemLabels.value).toBe("true");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("East");
    });
    await act(async () => {await session.redo();});
    await waitFor(() => {
      expect(itemLabels.value).toBe("false");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
    });

    await user.selectOptions(reportLayout, "compact");
    await waitFor(() => {
      expect(itemLabels.disabled).toBe(true);
      expect(itemLabels.value).toBe("false");
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.repeatItemLabels,
      ).toBe(false);
    });

    await user.selectOptions(reportLayout, "tabular");
    await waitFor(() => {
      expect(itemLabels.disabled).toBe(false);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 3);
    await act(async () => {for (let index = 0; index < 3; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("controls PivotTable grand totals from the field panel with undo and redo", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotTableId = "";
    let destinationSheetId = "";

    await seedAndCreate(container, [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ]);
    pivotTableId = session.snapshot().workbook.pivotReports()[0]!.id;
    destinationSheetId = session.snapshot().activeSheetId;
    const before = session.snapshot();

    const fieldList = await within(container).findByTestId("workbook-pivot-panel");
    expect(within(fieldList).getByRole("heading", {name: "PivotTable fields"})).toBeTruthy();
    await user.click(within(fieldList).getByText("Layout and style"));
    const grandTotalMode = within(fieldList).getByRole("combobox", {
      name: "Grand totals",
    }) as HTMLSelectElement;
    expect(grandTotalMode.value).toBe("rowsAndColumns");
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 3, 0)?.value ?? null),
    ).toBe("Grand Total");

    await user.selectOptions(grandTotalMode, "off");
    await waitFor(() => {
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.grandTotalMode,
      ).toBe("off");
      expect(getCellData(destinationSheetId, 3, 0)).toBeUndefined();
      expect(grandTotalMode.value).toBe("off");
    });

    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 3, 0)?.value ?? null),
      ).toBe("Grand Total");
      expect(grandTotalMode.value).toBe("rowsAndColumns");
    });

    await act(async () => {await session.redo();});
    await waitFor(() => {
      expect(getCellData(destinationSheetId, 3, 0)).toBeUndefined();
      expect(grandTotalMode.value).toBe("off");
    });
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("applies PivotTable style presets and banding from the field panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotTableId = "";

    await seedAndCreate(container, [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ]);
    pivotTableId = session.snapshot().workbook.pivotReports()[0]!.id;
    const before = session.snapshot();

    const fieldList = await within(container).findByTestId("workbook-pivot-panel");
    expect(within(fieldList).getByRole("heading", {name: "PivotTable fields"})).toBeTruthy();
    await user.click(within(fieldList).getByText("Layout and style"));
    const style = within(fieldList).getByRole("combobox", {name: "PivotTable style"}) as HTMLSelectElement;
    const bandedColumns = within(fieldList).getByRole("checkbox", {
      name: "Banded columns",
    }) as HTMLInputElement;
    expect(style.value).toBe("lightGreen");
    expect(bandedColumns.checked).toBe(false);

    await user.selectOptions(style, "mediumGreen");
    await waitFor(() => {
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.style?.styleId,
      ).toBe("mediumGreen");
      expect(style.value).toBe("mediumGreen");
    });

    await user.click(bandedColumns);
    await waitFor(() => {
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.style?.bandedColumns,
      ).toBe(true);
      expect(bandedColumns.checked).toBe(true);
    });

    await user.selectOptions(style, "none");
    await waitFor(() => {
      expect(bandedColumns.disabled).toBe(true);
      expect(
        session.snapshot().workbook.pivotEditor(pivotTableId)!.report.definition.style?.styleId,
      ).toBe("none");
    });

    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 3);
    await act(async () => {await session.undo();});
    await waitFor(() => {
      expect(style.value).toBe("mediumGreen");
      expect(bandedColumns.disabled).toBe(false);
      expect(bandedColumns.checked).toBe(true);
    });
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("shows PivotTable details from the cell menu on a new worksheet", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let pivotSheetId = "";

    await seedAndCreate(container, [
        ["Region", "Sales"],
        ["East", "10"],
        ["West", "20"],
      ]);
    pivotSheetId = session.snapshot().activeSheetId;
    const before = session.snapshot();

    rightClickCell(container, 3, 1);
    const menu = await within(document.body).findByRole("menu", {
      name: "Cell actions",
    });
    const showDetails = within(menu).getByRole("menuitem", {
      name: "Show details",
    });
    expect(showDetails.getAttribute("data-testid")).toBe("workbook-context-pivot.showDetails");
    await user.click(showDetails);

    let detailsSheetId = "";
    await waitFor(() => {
      detailsSheetId = session.snapshot().activeSheetId;
      expect(detailsSheetId).not.toBe(pivotSheetId);
      expect(unwrapCellValue(getCellData(detailsSheetId, 0, 0)?.value ?? null))
        .toBe("Region");
      expect(unwrapCellValue(getCellData(detailsSheetId, 0, 1)?.value ?? null))
        .toBe("Sales");
      expect(unwrapCellValue(getCellData(detailsSheetId, 1, 0)?.value ?? null))
        .toBe("East");
      expect(unwrapCellValue(getCellData(detailsSheetId, 2, 1)?.value ?? null))
        .toBe(20);
    });

    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.sheets.some(sheet => sheet.id === detailsSheetId)).toBe(false);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(pivotSheetId);
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("selects PivotTable labels, values, and the entire report from the cell menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await seedAndCreate(container, [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ]);
    const before = session.snapshot();

    async function selectPivotTarget(row: number, col: number, target: string) {
      rightClickCell(container, row, col);
      const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
      const submenu = contextSubmenu(menu, "PivotTable selection");
      await user.click(within(submenu).getByRole("menuitem", { name: target }));
    }

    await selectPivotTarget(1, 2, "Values");
    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 1, col: 2 },
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 3, col: 2 } }],
    });

    await selectPivotTarget(1, 0, "Labels");
    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 2 } },
        { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
      ],
    });

    await selectPivotTarget(1, 0, "Entire PivotTable");
    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 3, col: 2 } }],
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

});
