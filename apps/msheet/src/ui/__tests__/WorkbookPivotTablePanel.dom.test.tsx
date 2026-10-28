// @vitest-environment jsdom
import {runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import userEvent from "@testing-library/user-event";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement PivotTable panel must not load the legacy store.");});
import {createWorkbookSession, getWorkbookPivotFieldMenuLocation} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {WorkbookPivotTablePanel} from "../WorkbookPivotTablePanel";
import {StrictMode} from "react";
import {dragPivotField, openPivotItemEditor, openPivotValueSettings, runPivotItemMenu} from "./pivot-field-list-test-helpers";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
const nextFrames = () => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(null))));
async function fixture(name = "Report") {
  const session = createWorkbookSession({rows: 30, cols: 18}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  expect((await session.execute({kind: "pivot.create", name, sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  session.select(sheetId, {activeCell: {row: 5, col: 5}, ranges: [{start: {row: 5, col: 5}, end: {row: 5, col: 5}}]});
  return session;
}
/** Opens a collapsible panel section (its content mounts only while open) and queries inside it. */
function openSection(root: HTMLElement) {
  const toggle = root.querySelector<HTMLElement>(":scope > [data-panel-section-toggle]")!;
  if (toggle.getAttribute("aria-expanded") !== "true") fireEvent.click(toggle);
  return within(root);
}
/** Opens a value field's settings popover from its chip. */
function openValueSettings(view: ReturnType<typeof render>, label: string) {
  return within(openPivotValueSettings(view.container, label));
}
it("edits, refreshes, deletes and restores a PivotTable through the replacement workspace", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = await fixture(), controller = new WorkbookInteractionController(session, () => {}), onError = vi.fn();
  const view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller}
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} onError={onError} /></StrictMode>);
  const panel = await view.findByTestId("workbook-pivot-panel"), query = within(panel);
  fireEvent.change(query.getByTestId("workbook-pivot-name"), {target: {value: "Revenue"}});
  fireEvent.keyDown(query.getByTestId("workbook-pivot-name"), {key: "Enter"});
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.name).toBe("Revenue"));
  fireEvent.click(query.getByText("Layout and style"));
  fireEvent.change(query.getByRole("combobox", {name: "PivotTable style"}), {target: {value: "mediumGreen"}});
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.style.styleId).toBe("mediumGreen"));
  fireEvent.change(query.getByRole("combobox", {name: "Report layout"}), {target: {value: "compact"}});
  await waitFor(() => expect((query.getByRole("combobox", {name: "Item labels"}) as HTMLSelectElement).disabled).toBe(true));
  fireEvent.change(query.getByRole("combobox", {name: "Grand totals"}), {target: {value: "off"}});
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.grandTotalMode).toBe("off"));
  dragPivotField(view.container, "pivot-drag-field-sales", "values");
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures).toHaveLength(2));
  runPivotItemMenu(panel, "Month", "Move to Columns");
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.columnFieldIds).toEqual(["month"]));
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});});
  expect(query.getByRole("status").textContent).toContain("Source data changed");
  fireEvent.click(query.getByRole("button", {name: "Refresh"}));
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.retained!.sourceChanged).toBe(false));
  fireEvent.click(query.getByRole("button", {name: "Delete PivotTable"}));
  await waitFor(() => expect(view.queryByTestId("workbook-pivot-panel")).toBeNull());
  fireEvent.click(view.getByRole("button", {name: "Undo"}));
  await waitFor(() => expect(view.getByTestId("workbook-pivot-panel")).toBeTruthy());
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.name).toBe("Revenue");
  fireEvent.click(within(view.getByTestId("workbook-pivot-panel")).getByRole("button", {name: "Close inspector"}));
  await waitFor(() => expect(view.queryByTestId("workbook-pivot-panel")).toBeNull());
  runAppMenuCommand(view.container, "pivot-field-list");
  expect(view.getByTestId("workbook-pivot-panel")).toBeTruthy();
  expect(onError).not.toHaveBeenCalled(); view.unmount(); controller.dispose(); session.dispose();
});
it("runs a Refresh click after the rename its blur committed, against the fresh revision", async () => {
  const user = userEvent.setup();
  const session = await fixture();
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});
  const depth = session.snapshot().history.undoDepth;
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.retained!.sourceChanged).toBe(true);
  const name = view.getByTestId("workbook-pivot-name");
  await user.clear(name); await user.type(name, "Revenue");
  await user.click(view.getByRole("button", {name: "Refresh"}));
  await waitFor(() => expect(session.snapshot().history.undoDepth).toBe(depth + 2));
  const editor = session.snapshot().workbook.pivotEditor("pivot-1")!;
  expect(editor.report.name).toBe("Revenue");
  expect(editor.retained!.sourceChanged).toBe(false);
  expect(view.queryByRole("alert")).toBeNull();
  view.unmount(); session.dispose();
});
it("shows localized rejection feedback and keeps the rejected draft", async () => {
  const session = await fixture(), onClose = vi.fn();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" displayLanguage="fr" onClose={onClose} />);
  fireEvent.change(view.getByTestId("workbook-pivot-name"), {target: {value: ""}});
  fireEvent.keyDown(view.getByTestId("workbook-pivot-name"), {key: "Enter"});
  await waitFor(() => expect(view.getByRole("alert").textContent).toBeTruthy());
  expect((view.getByTestId("workbook-pivot-name") as HTMLInputElement).value).toBe("");
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.name).toBe("Report");
  expect(onClose).not.toHaveBeenCalled(); view.unmount(); session.dispose();
});
it("ignores settlements from a replaced workbook and prevents duplicate submissions", async () => {
  const first = await fixture("First"), second = await fixture("Second"), onClose = vi.fn();
  let reject!: (reason: unknown) => void;
  const execute = vi.fn(() => new Promise<Awaited<ReturnType<typeof first.execute>>>((_resolve, rejectPromise) => {reject = rejectPromise;}));
  const host = {...first, execute};
  const view = render(<WorkbookPivotTablePanel session={host} pivotId="pivot-1" onClose={onClose} />);
  fireEvent.click(view.getByRole("button", {name: "Refresh"}));
  fireEvent.click(view.getByRole("button", {name: "Refresh"}));
  expect(execute).toHaveBeenCalledTimes(1);
  view.rerender(<WorkbookPivotTablePanel session={second} pivotId="pivot-1" onClose={onClose} />);
  await act(async () => {reject(new Error("Retired operation"));});
  expect(view.queryByRole("alert")).toBeNull();
  expect((view.getByTestId("workbook-pivot-name") as HTMLInputElement).value).toBe("Second");
  expect((view.getByRole("button", {name: "Refresh"}) as HTMLButtonElement).disabled).toBe(false);
  expect(onClose).not.toHaveBeenCalled(); view.unmount(); first.dispose(); second.dispose();
});
it("edits value aggregation, caption and format and retains rejected drafts", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  // Live panel: each control commits on its own (no Apply); the format is one picker with an inline custom entry.
  const controls = openValueSettings(view, "Sales");
  fireEvent.change(controls.getByRole("combobox", {name: "Summarize Sales by"}), {target: {value: "average"}});
  const measure = () => session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures[0]!;
  await waitFor(() => expect(measure().summarizeBy).toBe("average"));
  fireEvent.click(controls.getByTestId("workbook-pivot-measure-format-sales"));
  fireEvent.click(within(view.getByRole("menu", {name: "Number format options"})).getByText("Currency", {exact: true}));
  await waitFor(() => expect(measure().displayFormat).toBe("$#,##0.00"));
  const caption = () => controls.getByRole("textbox", {name: "Custom name"}) as HTMLInputElement;
  fireEvent.change(caption(), {target: {value: "Revenue"}});
  fireEvent.keyDown(caption(), {key: "Enter"});
  fireEvent.click(controls.getByTestId("workbook-pivot-measure-format-sales"));
  fireEvent.click(within(view.getByRole("menu", {name: "Number format options"})).getByText("Custom format ...", {exact: true}));
  fireEvent.change(controls.getByRole("textbox", {name: "Custom format"}), {target: {value: "0.00"}});
  fireEvent.keyDown(controls.getByRole("textbox", {name: "Custom format"}), {key: "Enter"});
  await waitFor(() => expect(measure()).toMatchObject({caption: "Revenue", displayFormat: "0.00", summarizeBy: "average"}));
  fireEvent.change(caption(), {target: {value: ""}});
  fireEvent.keyDown(caption(), {key: "Enter"});
  await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
  expect(caption().value).toBe("");
  expect(measure().caption).toBe("Revenue");
  fireEvent.keyDown(caption(), {key: "Escape"});
  expect(caption().value).toBe("Revenue");
  fireEvent.click(controls.getByTestId("workbook-pivot-measure-format-sales"));
  fireEvent.click(within(view.getByRole("menu", {name: "Number format options"})).getByText("Automatic", {exact: true}));
  await waitFor(() => expect(measure().displayFormat).toBeUndefined());
  // A draft edited before an unrelated publication is stale: the pivot queue rejects it, the draft stays with its
  // error, and Escape reverts it to the published caption.
  fireEvent.change(caption(), {target: {value: "Stale caption"}});
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});});
  fireEvent.keyDown(caption(), {key: "Enter"});
  await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
  expect(measure().caption).toBe("Revenue");
  expect(caption().value).toBe("Stale caption");
  fireEvent.keyDown(caption(), {key: "Escape"});
  expect(caption().value).toBe("Revenue");
  view.unmount(); session.dispose();
});
it("selects value calculations and explicit retained base items", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  openValueSettings(view, "Sales");
  const controls = within(await view.findByTestId("workbook-pivot-calculation-sales"));
  fireEvent.change(controls.getByRole("combobox", {name: "Show values as"}), {target: {value: "percentOfGrandTotal"}});
  const measure = () => session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures[0]!;
  await waitFor(() => expect(measure().valueCalculation).toEqual({kind: "percentOfGrandTotal"}));
  fireEvent.change(controls.getByRole("combobox", {name: "Show values as"}), {target: {value: "differenceFrom"}});
  await waitFor(() => expect(controls.getByRole("combobox", {name: "Base field"})).toBeTruthy());
  fireEvent.change(controls.getByRole("combobox", {name: "Base item"}), {target: {value: "item-0"}});
  await waitFor(() => expect(measure().valueCalculation).toEqual({kind: "differenceFrom", baseFieldId: "month", baseItem: {kind: "item", value: "Jan"}}));
  fireEvent.change(controls.getByRole("combobox", {name: "Show values as"}), {target: {value: "normal"}});
  await waitFor(() => expect(controls.queryByRole("combobox", {name: "Base field"})).toBeNull());
  view.unmount(); session.dispose();
});
it("places and removes fields with the field list checkboxes, one undo step each", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const definition = () => session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
  const box = (name: string) => view.getByRole("checkbox", {name}) as HTMLInputElement;
  expect([box("Month").checked, box("Sales").checked]).toEqual([true, true]);
  const start = session.snapshot().history.undoDepth;
  fireEvent.click(box("Month"));
  await waitFor(() => expect(definition().rowFieldIds).toEqual([]));
  expect(box("Month").checked).toBe(false);
  fireEvent.click(box("Sales"));
  await waitFor(() => expect(definition().measures).toEqual([]));
  expect(within(view.getByTestId("workbook-pivot-area-values")).queryByTestId(/^workbook-pivot-item-/)).toBeNull();
  // Checking places by type: the number in Values as Sum, the text in Rows.
  fireEvent.click(box("Sales"));
  await waitFor(() => expect(definition().measures).toMatchObject([{sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]));
  expect(definition().measures).toHaveLength(1);
  fireEvent.click(box("Month"));
  await waitFor(() => expect(definition().rowFieldIds).toEqual(["month"]));
  expect(within(view.getByTestId("workbook-pivot-area-rows")).getByText("Month")).toBeTruthy();
  expect(session.snapshot().history.undoDepth).toBe(start + 4);
  await act(async () => {await session.undo();});
  expect(definition().rowFieldIds).toEqual([]);
  expect(box("Month").checked).toBe(false);
  view.unmount(); session.dispose();
});
it("moves area items by keyboard through their options menu, within and between areas", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const definition = () => session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
  dragPivotField(view.container, "pivot-drag-field-sales", "values");
  await waitFor(() => expect(definition().measures.map(measure => measure.caption)).toEqual(["Sales", "Sum of Sales"]));
  // The menu button is a Tab stop; Enter opens the menu and focuses its first entry; the entries are menu items.
  const button = view.getByRole("button", {name: "Options for Sum of Sales"});
  button.focus(); expect(document.activeElement).toBe(button);
  fireEvent.click(button);
  const menu = within(view.getByRole("menu", {name: "Options for Sum of Sales"}));
  expect(menu.getAllByRole("menuitem").map(item => [item.textContent, (item as HTMLButtonElement).disabled])).toEqual([
    ["Move up", false], ["Move down", true], ["Move to Filters", false], ["Move to Columns", false], ["Move to Rows", false],
    ["Value field settings…", false], ["Remove", false]]);
  await waitFor(() => expect(document.activeElement).toBe(menu.getAllByRole("menuitem")[0]));
  fireEvent.keyDown(document.activeElement!, {key: "Enter"});
  await waitFor(() => expect(definition().measures.map(measure => measure.caption)).toEqual(["Sum of Sales", "Sales"]));
  // After the command settles and the panel re-renders, focus is back on the moved item's options button.
  const optionsFor = (name: string, area: string) => within(view.getByTestId(`workbook-pivot-area-${area}`)).getByRole("button", {name: `Options for ${name}`});
  await waitFor(() => expect(document.activeElement).toBe(optionsFor("Sum of Sales", "values")));
  await act(async () => {await nextFrames();});
  expect(document.activeElement).toBe(optionsFor("Sum of Sales", "values"));
  runPivotItemMenu(view.container, "Sum of Sales", "Move down");
  await waitFor(() => expect(definition().measures.map(measure => measure.caption)).toEqual(["Sales", "Sum of Sales"]));
  runPivotItemMenu(view.container, "Month", "Move to Columns");
  await waitFor(() => expect(definition()).toMatchObject({rowFieldIds: [], columnFieldIds: ["month"]}));
  expect(within(view.getByTestId("workbook-pivot-area-columns")).getByText("Month")).toBeTruthy();
  // Moving to another area remounts the item there: focus follows it to its new options button.
  await waitFor(() => expect(document.activeElement).toBe(optionsFor("Month", "columns")));
  await act(async () => {await nextFrames();});
  expect(document.activeElement).toBe(optionsFor("Month", "columns"));
  // Remove: focus goes to the field's checkbox in the field list (that row always exists).
  runPivotItemMenu(view.container, "Sum of Sales", "Remove");
  await waitFor(() => expect(definition().measures.map(measure => measure.caption)).toEqual(["Sales"]));
  await waitFor(() => expect(document.activeElement).toBe(within(view.getByTestId("workbook-pivot-field-sales")).getByRole("checkbox", {name: "Sales"})));
  view.unmount(); session.dispose();
});
it("lays the four areas out as a 2x2 grid with filter links for axis and filter fields", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const grid = view.getByTestId("workbook-pivot-area-filters").parentElement!;
  expect(grid.className.split(" ")).toContain("grid-cols-2");
  expect(Array.from(grid.children, child => child.getAttribute("data-testid"))).toEqual([
    "workbook-pivot-area-filters", "workbook-pivot-area-columns", "workbook-pivot-area-rows", "workbook-pivot-area-values"]);
  expect(within(view.getByTestId("workbook-pivot-area-rows")).getByRole("button", {name: "Filter Month in the grid"})).toBeTruthy();
  // An empty area is a one-line drop zone; the field list is a bounded scroll region above the areas.
  expect(view.getByTestId("workbook-pivot-area-filters").textContent).toBe("FiltersDrag a field here");
  expect(view.getByTestId("workbook-pivot-field-list").className.split(" ")).toEqual(expect.arrayContaining(["max-h-60", "overflow-y-auto"]));
  expect(view.getByTestId("workbook-pivot-field-month").textContent).toBe("MonthRows");
  // The item name truncates with its full text as a tooltip.
  expect(within(view.getByTestId("workbook-pivot-item-sales")).getByText("Sales").getAttribute("title")).toBe("Sales");
  expect(within(view.getByTestId("workbook-pivot-area-values")).queryByRole("button", {name: /in the grid$/})).toBeNull();
  view.unmount(); session.dispose();
});
it("disables the filter link with the reason when the header row is hidden, and reports a menu that never opened", async () => {
  const session = await fixture(), onNotice = vi.fn();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} onNotice={onNotice} />);
  // No grid is mounted here, so no overlay can honor the request: after a second the panel reports it.
  fireEvent.click(view.getByRole("button", {name: "Filter Month in the grid"}));
  await waitFor(() => expect(onNotice).toHaveBeenCalledWith("The filter menu for Month did not open. Scroll its header into view and try again."), {timeout: 2500});
  expect(onNotice).toHaveBeenCalledTimes(1);
  const header = getWorkbookPivotFieldMenuLocation(session.snapshot(), "pivot-1", "rows", "month")!.cell;
  await act(async () => {
    session.select("sheet-1", {activeCell: header, ranges: [{start: header, end: header}]});
    expect((await session.execute({kind: "session.setSelectedAxisVisibility", axis: "row", operation: "hide"})).status).toBe("committed");
  });
  const link = within(view.getByTestId("workbook-pivot-area-rows")).getByRole("button", {name: "Show the header row to filter Month"}) as HTMLButtonElement;
  expect(link.disabled).toBe(true);
  await act(async () => {await session.undo();});
  expect((within(view.getByTestId("workbook-pivot-area-rows")).getByRole("button", {name: "Filter Month in the grid"}) as HTMLButtonElement).disabled).toBe(false);
  view.unmount(); session.dispose();
});
it("drags a field from the field list into an area as one undo step", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const panel = view.getByTestId("workbook-pivot-panel");
  vi.spyOn(panel.querySelector("fieldset")!, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 500, 500));
  vi.spyOn(view.getByTestId("workbook-pivot-area-filters"), "getBoundingClientRect").mockReturnValue(new DOMRect(100, 100, 200, 100));
  const pointer = (target: HTMLElement | Window, type: string, x: number, y: number) => {
    const event = new Event(type, {bubbles: true, cancelable: true});
    Object.assign(event, {pointerId: 1, clientX: x, clientY: y, button: 0, isPrimary: true}); fireEvent(target, event);
  };
  const before = session.snapshot();
  pointer(view.getByTestId("pivot-drag-field-sales"), "pointerdown", 10, 10);
  pointer(window, "pointermove", 150, 120);
  expect(view.getByTestId("workbook-pivot-area-filters").dataset.pivotDropActive).toBe("true");
  pointer(window, "pointerup", 150, 120);
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.filters).toMatchObject([{kind: "items", fieldId: "sales"}]));
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  view.unmount(); session.dispose();
});
it("sorts axis fields and toggles their subtotals through session descriptors", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const controls = openSection(openPivotItemEditor(view.container, "workbook-pivot-axis-presentation-month"));
  const definition = () => session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
  fireEvent.change(controls.getByRole("combobox", {name: "Sort Month"}), {target: {value: "label:descending"}});
  await waitFor(() => expect(definition().sort).toEqual([{fieldId: "month", direction: "descending", by: {kind: "label"}}]));
  fireEvent.change(controls.getByRole("combobox", {name: "Subtotals for Month"}), {target: {value: "automatic"}});
  await waitFor(() => expect(definition().subtotals).toEqual([{fieldId: "month", mode: "automatic"}]));
  fireEvent.change(controls.getByRole("combobox", {name: "Sort Month"}), {target: {value: JSON.stringify(["sales", "ascending"])}});
  await waitFor(() => expect(definition().sort).toEqual([{fieldId: "month", direction: "ascending", by: {kind: "value", measureId: "sales"}}]));
  fireEvent.change(controls.getByRole("combobox", {name: "Sort Month"}), {target: {value: "source"}});
  await waitFor(() => expect(definition().sort).toEqual([]));
  fireEvent.change(controls.getByRole("combobox", {name: "Subtotals for Month"}), {target: {value: "none"}});
  await waitFor(() => expect(definition().subtotals).toEqual([]));
  fireEvent.click(controls.getByRole("checkbox", {name: "Show items with no data"}));
  await waitFor(() => expect(definition().showItemsWithNoDataFieldIds).toEqual(["month"]));
  fireEvent.click(controls.getByRole("checkbox", {name: "Show items with no data"}));
  await waitFor(() => expect(definition().showItemsWithNoDataFieldIds).toEqual([]));
  view.unmount(); session.dispose();
});
it("changes and removes date grouping from the field panel", async () => {
  const session = createWorkbookSession({rows: 40, cols: 15}, () => {});
  await session.pasteText("Date\tSales\n2024-01-01\t10\n2024-02-01\t20\n2025-01-01\t30");
  expect((await session.execute({kind: "pivot.create", name: "Dates", sheetId: "sheet-1", anchor: {row: 8, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: ["date", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  // Grouping and sort open one at a time under the item: each read reopens the grouping editor if sort replaced it.
  const select = () => {openPivotItemEditor(view.container, "workbook-pivot-date-grouping-date"); return view.getByRole("combobox", {name: "Date grouping"}) as HTMLSelectElement;};
  fireEvent.change(select(), {target: {value: "yearsMonths"}});
  await waitFor(() => expect(select().value).toBe("yearsMonths"));
  openPivotItemEditor(view.container, "workbook-pivot-axis-presentation-date:date-group:month");
  fireEvent.change(select(), {target: {value: "years"}});
  await waitFor(() => expect(select().value).toBe("years"));
  expect(view.queryByTestId("workbook-pivot-axis-presentation-date:date-group:month")).toBeNull();
  fireEvent.change(select(), {target: {value: "none"}});
  await waitFor(() => expect(select().value).toBe("none"));
  expect(openPivotItemEditor(view.container, "workbook-pivot-axis-presentation-date")).toBeTruthy();
  await act(async () => {await session.undo();});
  expect(select().value).toBe("years"); session.dispose();
});
it("applies, clears and undoes numeric grouping through the field panel", async () => {
  const session = await fixture();
  await session.execute({kind: "session.editPivotField", pivotId: "pivot-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision,
    edit: {kind: "add", area: "rows", fieldId: "sales"}});
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const controls = openSection(openPivotItemEditor(view.container, "workbook-pivot-numeric-grouping-sales"));
  expect(document.activeElement).toBe(controls.getByRole("textbox", {name: "Starting at"}));
  expect((controls.getByRole("textbox", {name: "Starting at"}) as HTMLInputElement).value).toBe("10");
  expect((controls.getByRole("textbox", {name: "Ending at"}) as HTMLInputElement).value).toBe("20");
  expect((controls.getByRole("textbox", {name: "By"}) as HTMLInputElement).value).toBe("1");
  for (const [name, value] of [["Starting at", "0"], ["Ending at", "30"], ["By", "10"]]) {
    fireEvent.change(controls.getByRole("textbox", {name}), {target: {value}});
  }
  fireEvent.submit(controls.getByRole("button", {name: "Apply"}).closest("form")!);
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.numericGroupings).toHaveLength(1));
  expect(within(view.getByTestId("workbook-pivot-area-rows")).getByRole("button", {name: "Options for Sales"})).toBeTruthy();
  fireEvent.click(controls.getByRole("button", {name: "Clear grouping"}));
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.numericGroupings).toHaveLength(0));
  expect((controls.getByRole("textbox", {name: "By"}) as HTMLInputElement).value).toBe("1");
  await act(async () => {await session.undo();});
  expect((controls.getByRole("textbox", {name: "By"}) as HTMLInputElement).value).toBe("10"); session.dispose();
});
it("keeps focus in an item editor opened from the options menu once the menu has closed", async () => {
  const session = await fixture();
  await session.execute({kind: "session.editPivotField", pivotId: "pivot-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision,
    edit: {kind: "add", area: "rows", fieldId: "sales"}});
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const options = (name: string) => within(view.getByTestId("workbook-pivot-area-rows")).getByRole("button", {name: `Options for ${name}`});
  // Grouping focuses its first bound as it opens; the menu's return focus (next frame) must not take it back.
  const grouping = within(openPivotItemEditor(view.container, "workbook-pivot-numeric-grouping-sales"));
  await act(async () => {await nextFrames();});
  expect(document.activeElement).toBe(grouping.getByRole("textbox", {name: "Starting at"}));
  // An editor that does not take focus (sort and subtotals) leaves it on the item's options button.
  openPivotItemEditor(view.container, "workbook-pivot-axis-presentation-month");
  await act(async () => {await nextFrames();});
  expect(view.getByTestId("workbook-pivot-axis-presentation-month")).toBeTruthy();
  expect(document.activeElement).toBe(options("Month"));
  view.unmount(); session.dispose();
});
it("creates, renames and removes a manual member group from the panel", async () => {
  const session = await fixture(), view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const controls = openSection(openPivotItemEditor(view.container, "workbook-pivot-manual-grouping-month"));
  fireEvent.change(await controls.findByRole("textbox", {name: "Group 1 name"}), {target: {value: "Quarter"}});
  fireEvent.click(controls.getByRole("checkbox", {name: "Jan"})); fireEvent.click(controls.getByRole("checkbox", {name: "Feb"}));
  fireEvent.submit(controls.getByRole("button", {name: /^Group$/}).closest("form")!);
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.manualGroupings[0]?.groups[0]?.name).toBe("Quarter"));
  expect(within(view.getByTestId("workbook-pivot-area-rows")).getByRole("button", {name: "Options for Month"})).toBeTruthy();
  fireEvent.change(controls.getByRole("textbox", {name: "Group 1 name"}), {target: {value: "First quarter"}});
  fireEvent.submit(controls.getByRole("button", {name: "Apply"}).closest("form")!);
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.manualGroupings[0]?.groups[0]?.name).toBe("First quarter"));
  fireEvent.click(controls.getByRole("button", {name: "Ungroup"}));
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.manualGroupings).toHaveLength(0));
  expect(controls.getByRole("checkbox", {name: "Jan"})).toBeTruthy();
  await act(async () => {await session.undo();});
  expect((controls.getByRole("textbox", {name: "Group 1 name"}) as HTMLInputElement).value).toBe("First quarter"); session.dispose();
});
it("moves a PivotTable through the placement form and restores its position with undo", async () => {
  const session = await fixture(), view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const controls = openSection(view.getByTestId("workbook-pivot-placement"));
  fireEvent.change(controls.getByRole("textbox", {name: "Location"}), {target: {value: "K8"}});
  fireEvent.submit(controls.getByRole("button", {name: "Move"}).closest("form")!);
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.anchor).toEqual({row: 7, col: 10}));
  expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 10});
  await act(async () => {await session.undo();});
  expect((controls.getByRole("textbox", {name: "Location"}) as HTMLInputElement).value).toBe("F6"); session.dispose();
});
it("duplicates a report through the placement form", async () => {
  const session = await fixture(), view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const controls = openSection(view.getByTestId("workbook-pivot-duplicate"));
  fireEvent.change(controls.getByRole("textbox", {name: "Location"}), {target: {value: "K8"}});
  fireEvent.submit(controls.getByRole("button", {name: "Duplicate"}).closest("form")!);
  await waitFor(() => expect(session.snapshot().workbook.pivotReports()).toHaveLength(2));
  expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 10});
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.pivotReports()).toHaveLength(1); session.dispose();
});
it("changes a shared source through the panel and restores it with undo", async () => {
  const session = await fixture();
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [["Month", "Sales"], ["Mar", "50"], ["Apr", "60"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col: col + 9, input})))});
  await session.execute({kind: "pivot.duplicate", pivotId: "pivot-1", name: "Linked", sheetId: "sheet-1", anchor: {row: 12, col: 5}});
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />), controls = openSection(view.getByTestId("workbook-pivot-source"));
  expect(controls.getByText("Source changes also update: Sheet1!Linked")).toBeTruthy();
  fireEvent.change(controls.getByRole("textbox", {name: "Source range"}), {target: {value: "J1:K3"}});
  fireEvent.submit(controls.getByRole("button", {name: "Apply"}).closest("form")!);
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 6, col: 6})?.value).toEqual({kind: "number", value: 50}));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 13, col: 6})?.value).toEqual({kind: "number", value: 50});
  fireEvent.click(controls.getByRole("checkbox", {name: "Refresh automatically when source changes"}));
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.source.refreshPolicy).toBe("onSourceChange"));
  await act(async () => {await session.undo(); await session.undo();});
  expect((controls.getByRole("textbox", {name: "Source range"}) as HTMLInputElement).value).toBe("A1:B3"); session.dispose();
});

it("creates a slicer for a report field and undoes it exactly", async () => {
  const session = await fixture(), before = session.snapshot().workbook.document();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  openSection(view.getByTestId("workbook-insert-slicer"));
  fireEvent.click(await view.findByTestId("workbook-insert-slicer-month"));
  await waitFor(() => expect(session.snapshot().selectedSheetObjectId).toBe("object-1"));
  expect(session.snapshot().workbook.object("object-1")).toMatchObject({kind: "slicer", slicer: {fieldId: "month", pivotTableIds: ["pivot-1"]}});
  expect(session.snapshot().workbook.slicerMembers("object-1")?.members).toHaveLength(2);
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});

it("creates a managed PivotChart from the report panel", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Insert PivotChart"}));
  await waitFor(() => expect(session.snapshot().selectedSheetObjectId).toBe("object-1"));
  expect(session.snapshot().workbook.object("object-1")?.chart).toMatchObject({pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1"}});
  expect(session.snapshot().workbook.chartData("object-1")?.kind).toBe("pivot"); session.dispose();
});

it("suggests a separate duplicate destination", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const duplicate = within(view.getByTestId('workbook-pivot-duplicate'));
  fireEvent.click(duplicate.getByText('Duplicate PivotTable'));
  expect((duplicate.getByRole('textbox', {name:'Location'}) as HTMLInputElement).value).toBe('F11');
  fireEvent.click(duplicate.getByRole('button',{name:'Duplicate'}));
  await waitFor(()=>expect(session.snapshot().workbook.pivotReports()).toHaveLength(2));
  const reports=session.snapshot().workbook.pivotReports();
  expect(reports[1]).toMatchObject({anchor:{row:10,col:5},sourceId:reports[0].sourceId});
  expect(session.snapshot().selection.activeCell).toEqual({row:10,col:5});
  view.unmount();session.dispose();
});

it("applies a percentage calculation after renaming an added measure", async () => {
  const session = await fixture();
  const execute = vi.fn(session.execute), observed = {...session, execute};
  const view = render(<WorkbookPivotTablePanel session={observed} pivotId="pivot-1" onClose={() => {}} />);
  dragPivotField(view.container, 'pivot-drag-field-sales', 'values');
  await waitFor(()=>expect(session.snapshot().workbook.pivotEditor('pivot-1')!.report.definition.measures).toHaveLength(2));
  const id=session.snapshot().workbook.pivotEditor('pivot-1')!.report.definition.measures[1].id;
  runPivotItemMenu(view.container, 'Sum of Sales', 'Value field settings…');
  const controls=within(view.getByTestId(`workbook-pivot-measure-${id}`));
  fireEvent.change(controls.getByRole('textbox',{name:'Custom name'}),{target:{value:'% of Grand Total'}});
  fireEvent.keyDown(controls.getByRole('textbox',{name:'Custom name'}),{key:'Enter'});
  const measure=()=>session.snapshot().workbook.pivotEditor('pivot-1')!.report.definition.measures[1];
  await waitFor(()=>expect(measure().caption).toBe('% of Grand Total'));
  fireEvent.change(controls.getByRole('combobox',{name:'Show values as'}),{target:{value:'percentOfGrandTotal'}});
  await act(async()=>{await Promise.all(execute.mock.results.map(item=>item.value));});
  const outcomes=await Promise.all(execute.mock.results.map(item=>item.value));
  expect(outcomes.map(outcome=>outcome.status==='rejected'?outcome:outcome.status)).not.toContainEqual(expect.objectContaining({status:'rejected'}));
  expect(measure().valueCalculation).toEqual({kind:'percentOfGrandTotal'});
  view.unmount();session.dispose();
});

it("drags fields with pointer capture, exact undo and cancellation across edits and owners", async () => {
  const session = await fixture(), second = await fixture("Second");
  const execute = vi.fn(session.execute), host = {...session, execute};
  const view = render(<WorkbookPivotTablePanel session={host} pivotId="pivot-1" onClose={() => {}} />);
  const panel = view.getByTestId("workbook-pivot-panel");
  vi.spyOn(panel.querySelector("fieldset")!, "getBoundingClientRect").mockReturnValue(new DOMRect(0, 0, 500, 500));
  vi.spyOn(view.getByTestId("workbook-pivot-area-columns"), "getBoundingClientRect").mockReturnValue(new DOMRect(100, 100, 200, 100));
  const pointer = (target: HTMLElement | Window, type: string, x: number, y: number, id = 1) => {
    const event = new Event(type, {bubbles: true, cancelable: true});
    Object.assign(event, {pointerId: id, clientX: x, clientY: y, button: 0, isPrimary: true}); fireEvent(target, event);
  };
  const before = session.snapshot().workbook.document();
  const start = () => pointer(view.getByTestId("pivot-drag-item-month"), "pointerdown", 10, 10);
  start(); pointer(window, "pointermove", 150, 120);
  expect(view.getByTestId("workbook-pivot-area-columns").dataset.pivotDropActive).toBe("true");
  pointer(window, "pointerup", 150, 120);
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.columnFieldIds).toEqual(["month"]));
  expect(execute).toHaveBeenCalledTimes(1);
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before);
  for (const reason of ["Escape", "blur", "pointercancel", "lostpointercapture"]) {
    start(); pointer(window, "pointermove", 150, 120);
    if (reason === "Escape") fireEvent.keyDown(window, {key: "Escape"});
    else if (reason === "blur") fireEvent.blur(window);
    else pointer(window, reason, 150, 120);
    pointer(window, "pointerup", 150, 120); expect(execute).toHaveBeenCalledTimes(1);
  }
  start(); pointer(window, "pointermove", 150, 120);
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 20, col: 10, input: "changed"}]});});
  pointer(window, "pointerup", 150, 120); expect(execute).toHaveBeenCalledTimes(1);
  start(); pointer(window, "pointermove", 150, 120);
  await act(async () => {session.beginEdit("draft");});
  expect(view.getByTestId("workbook-pivot-area-columns").dataset.pivotDropActive).toBeUndefined();
  pointer(window, "pointerup", 150, 120); expect(execute).toHaveBeenCalledTimes(1);
  await act(async () => {session.cancelEdit();});
  start(); pointer(window, "pointermove", 150, 120);
  view.rerender(<WorkbookPivotTablePanel session={second} pivotId="pivot-1" onClose={() => {}} />);
  pointer(window, "pointerup", 150, 120); expect(execute).toHaveBeenCalledTimes(1);
  expect(second.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.rowFieldIds).toEqual(["month"]);
  view.unmount(); session.dispose(); second.dispose();
});
