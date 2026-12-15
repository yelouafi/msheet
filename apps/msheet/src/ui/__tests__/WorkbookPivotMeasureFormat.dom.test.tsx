// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";
import {readXlsx} from "@msheet/xlsx";
import {WorkbookPivotTablePanel} from "../WorkbookPivotTablePanel";
import {openPivotValueSettings} from "./pivot-field-list-test-helpers";
afterEach(cleanup);

async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 18}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  return session;
}

it("enters a custom measure format inline and keeps it through native save/reload; XLSX pins the documented loss diagnostic", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  openPivotValueSettings(view.container, "Sales");
  const popover = within(view.getByRole("dialog", {name: "Value field settings for Sales"}));
  fireEvent.click(popover.getByTestId("workbook-pivot-measure-format-sales"));
  fireEvent.click(within(view.getByRole("menu", {name: "Number format options"})).getByText("Custom format ...", {exact: true}));
  const custom = popover.getByRole("textbox", {name: "Custom format"}) as HTMLInputElement;
  fireEvent.change(custom, {target: {value: "0.0 \"units\""}});
  fireEvent.keyDown(custom, {key: "Enter"});
  const measure = () => session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures[0]!;
  await waitFor(() => expect(measure().displayFormat).toBe("0.0 \"units\""));
  expect(custom.value).toBe("0.0 \"units\"");

  const native = new RuntimeMsheetFormatAdapter({});
  const reloaded = await native.import((await native.export(session.snapshot().workbook.document())).bytes);
  const pivots = Object.values(reloaded.document.pivotTables);
  expect(pivots).toHaveLength(1);
  expect(pivots[0]!.definition.measures.map(item => item.displayFormat)).toEqual(["0.0 \"units\""]);

  const exported = await serializeRuntimeXlsxWorkbook(session.snapshot().workbook.document());
  // Pins the documented XLSX loss (workbook-xlsx pivot codec policy), not a lossless round trip: the custom format stays
  // on the materialized value cells and the semantic definition falls back to General, with a diagnostic.
  expect(exported.warnings.map(warning => warning.message)).toContain(
    "A custom PivotTable measure format is preserved in materialized cells but uses General in the semantic definition.");
  const {workbook} = await readXlsx(exported.bytes);
  const values = workbook.sheets[0]!.cells.filter(cell => cell.col === 6 && cell.row >= 6 && cell.row <= 8);
  expect(values).toHaveLength(3);
  expect(values.map(cell => workbook.styles[cell.styleIndex!]?.numberFormat)).toEqual(["0.0 \"units\"", "0.0 \"units\"", "0.0 \"units\""]);
  const parsed = await parseRuntimeXlsxWorkbook(exported.bytes);
  expect(Object.values(parsed.document.pivotTables).map(pivot => pivot.definition.measures.map(item => item.displayFormat))).toEqual([[undefined]]);
  view.unmount(); session.dispose();
});

it("applies the caption live; undo restores the exact prior definition and the field shows it", async () => {
  const session = await fixture(), prior = session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  openPivotValueSettings(view.container, "Sales");
  const popover = within(view.getByRole("dialog", {name: "Value field settings for Sales"}));
  expect(popover.queryByRole("textbox", {name: "Number format"})).toBeNull();
  expect(popover.queryByRole("button", {name: "Apply"})).toBeNull();
  const caption = popover.getByRole("textbox", {name: "Custom name"}) as HTMLInputElement;
  fireEvent.change(caption, {target: {value: "Revenue"}});
  fireEvent.blur(caption);
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures[0]!.caption).toBe("Revenue"));
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition).toEqual(prior);
  // The field follows the published snapshot, even when the undo lands before the caption commit's promise settles.
  await waitFor(() => expect(caption.value).toBe("Sales"));
  view.unmount(); session.dispose();
});

it("shows the measure's own format (Automatic), not the calculation's default, through a calculation change and undo", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  openPivotValueSettings(view.container, "Sales");
  const popover = () => within(view.getByRole("dialog", {name: "Value field settings for Sales"}));
  const expectAutomatic = () => {
    const picker = popover().getByTestId("workbook-pivot-measure-format-sales");
    expect(picker.getAttribute("aria-label")).toBe("Number format: Automatic");
    fireEvent.click(picker);
    const checked = within(view.getByRole("menu", {name: "Number format options"})).getAllByRole("menuitemradio").filter(item => item.getAttribute("aria-checked") === "true");
    expect(checked.map(item => item.textContent?.startsWith("Automatic"))).toEqual([true]);
    fireEvent.keyDown(view.getByRole("menu", {name: "Number format options"}), {key: "Escape"});
  };
  expectAutomatic();
  fireEvent.change(popover().getByRole("combobox", {name: "Show values as"}), {target: {value: "percentOfGrandTotal"}});
  await waitFor(() => expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures[0]!.valueCalculation).toEqual({kind: "percentOfGrandTotal"}));
  expect(session.snapshot().workbook.document().results.pivots["pivot-1"]!.result.measures[0]!.displayFormat).toBe("0.00%");
  expectAutomatic();
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures[0]!.valueCalculation ?? {kind: "normal"}).toEqual({kind: "normal"});
  expectAutomatic();
  view.unmount(); session.dispose();
});

it("opens value field settings as a popover from the item menu: Tab stays inside and Escape returns to the menu button", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  const chip = view.getByRole("button", {name: "Options for Sales"});
  chip.focus();
  const dialog = openPivotValueSettings(view.container, "Sales");
  expect(view.queryByRole("menu")).toBeNull();
  await waitFor(() => expect(dialog.contains(document.activeElement)).toBe(true));
  // The menu does not take focus back to its button once the popover has it.
  await act(async () => {await new Promise(resolve => requestAnimationFrame(() => setTimeout(resolve, 0)));});
  expect(dialog.contains(document.activeElement)).toBe(true);
  expect(view.getByTestId("workbook-pivot-item-sales").contains(chip)).toBe(true);
  const focusable = [...dialog.querySelectorAll<HTMLElement>("select, input, button")].filter(element => !(element as HTMLInputElement).disabled);
  expect(focusable.length).toBeGreaterThan(2);
  const last = focusable[focusable.length - 1]!;
  last.focus(); fireEvent.keyDown(last, {key: "Tab"});
  expect(document.activeElement).toBe(focusable[0]);
  fireEvent.keyDown(focusable[0]!, {key: "Tab", shiftKey: true});
  expect(document.activeElement).toBe(last);
  fireEvent.keyDown(last, {key: "Escape"});
  await waitFor(() => expect(view.queryByRole("dialog", {name: "Value field settings for Sales"})).toBeNull());
  await waitFor(() => expect(document.activeElement).toBe(chip));
  view.unmount(); session.dispose();
});

it("Escape in a dirty caption reverts it first; the popover stays open until a second Escape", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  openPivotValueSettings(view.container, "Sales");
  const caption = within(view.getByRole("dialog", {name: "Value field settings for Sales"})).getByRole("textbox", {name: "Custom name"}) as HTMLInputElement;
  caption.focus(); fireEvent.change(caption, {target: {value: "Draft"}});
  fireEvent.keyDown(caption, {key: "Escape"});
  expect(caption.value).toBe("Sales");
  expect(view.getByRole("dialog", {name: "Value field settings for Sales"})).toBeTruthy();
  await act(async () => {fireEvent.keyDown(caption, {key: "Escape"});});
  expect(view.queryByRole("dialog", {name: "Value field settings for Sales"})).toBeNull();
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures[0]!.caption).toBe("Sales");
  view.unmount(); session.dispose();
});

it("an outside press commits a valid caption before closing and keeps an invalid one open with its error", async () => {
  const session = await fixture();
  const view = render(<WorkbookPivotTablePanel session={session} pivotId="pivot-1" onClose={() => {}} />);
  openPivotValueSettings(view.container, "Sales");
  const caption = within(view.getByRole("dialog", {name: "Value field settings for Sales"})).getByRole("textbox", {name: "Custom name"}) as HTMLInputElement;
  fireEvent.change(caption, {target: {value: ""}});
  await act(async () => {fireEvent.pointerDown(document.body);});
  await waitFor(() => expect(caption.getAttribute("aria-invalid")).toBe("true"));
  expect(view.getByRole("dialog", {name: "Value field settings for Sales"})).toBeTruthy();
  fireEvent.change(caption, {target: {value: "Total"}});
  await act(async () => {fireEvent.pointerDown(document.body);});
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures[0]!.caption).toBe("Total");
  view.unmount(); session.dispose();
});
