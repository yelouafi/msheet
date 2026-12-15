// @vitest-environment jsdom
// The conditional formatting rule form's reference fields on the session's one pick API (docs/ui-shell.md,
// "ReferenceField"): the pick button begins, the live selection shows in the field, Enter commits, Escape cancels, both
// restore the selection the pick began from, and the panel and its rule form stay open.
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/session", () => {throw new Error("Reference fields must use the current session entry point.");});
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookConditionalFormatPanel} from "../WorkbookConditionalFormatPanel";
import {chooseConditionalFormatRule} from "./conditional-format-dom-test-harness";

const sessions: WorkbookSession[] = [];
afterEach(() => {cleanup(); for (const session of sessions.splice(0)) session.dispose();});
const range = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
const prior = {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 0)]};
const select = (session: WorkbookSession, sheetId: string, ...cells: ReturnType<typeof range>[]) =>
  act(() => session.select(sheetId, {activeCell: cells[0].start, ranges: cells}));
const key = (init: {key: string; keyCode?: number}) => act(async () => {fireEvent.keyDown(document.body, init);});

async function panel(locale?: "fr-FR") {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), onError = vi.fn();
  sessions.push(session);
  if (locale) await session.execute({kind: "workbook.setSettings", settings: {locale, functionLanguage: "fr", decimalSeparator: ","}});
  await session.pasteText("9\t4");
  await session.createSheet("Data 2");
  session.select("sheet-1", prior);
  const view = render(<WorkbookConditionalFormatPanel session={session} displayLanguage="en" onClose={vi.fn()} onError={onError} />);
  return {session, view, onError, user: userEvent.setup()};
}
const pickButton = (input: HTMLElement) => input.parentElement!.querySelector("button")!;
const form = (view: ReturnType<typeof render>) => view.queryByTestId("conditional-format-rule-form");

const fields = [
  {name: "Apply to range", rule: null, sheet: "sheet-1", picked: "C3:D4"},
  {name: "Threshold", rule: null, sheet: "sheet-2", picked: "='Data 2'!C3:D4"},
  {name: "Second threshold", rule: "Between", sheet: "sheet-1", picked: "=C3:D4"},
  {name: "Text", rule: "Text contains", sheet: "sheet-2", picked: "='Data 2'!C3:D4"},
  {name: "Date", rule: "Date is", sheet: "sheet-1", picked: "=C3:D4"},
  {name: "Formula", rule: "Custom formula is", sheet: "sheet-1", picked: "=C3:D4"},
  // Stop values: a picked reference replaces the literal (50, 67, 33) instead of extending it.
  {name: "Midpoint value", rule: "Color scale", threeColor: true, stopType: "Midpoint value type", sheet: "sheet-1", picked: "=C3:D4", before: "50"},
  {name: "Min value", rule: "Data bar", stopType: "Min value type", sheet: "sheet-2", picked: "='Data 2'!C3:D4", before: "50"},
  {name: "High icon starts at", rule: "Icon set", sheet: "sheet-1", picked: "=C3:D4", before: "67"},
  {name: "Middle icon starts at", rule: "Icon set", sheet: "sheet-2", picked: "='Data 2'!C3:D4", before: "33"},
] as const;
it.each(fields)("$name: Escape cancels and restores the selection, Enter commits, the panel stays open", async (field) => {
  const {session, view, user} = await panel();
  await user.click(await view.findByRole("button", {name: "New rule"}));
  if (field.rule) await chooseConditionalFormatRule(user, view.container, field.rule);
  if ("threeColor" in field) await user.click(view.getByRole("button", {name: "3-color"}));
  if ("stopType" in field) {
    fireEvent.change(view.getByRole("combobox", {name: field.stopType}), {target: {value: "number"}});
    fireEvent.change(view.getByRole("textbox", {name: field.name}), {target: {value: "50"}});
  }
  const input = () => view.getByRole("textbox", {name: field.name}) as HTMLInputElement, before = input().value;
  if ("before" in field) expect(before).toBe(field.before);
  fireEvent.click(pickButton(input()));
  expect(input().getAttribute("data-picking")).toBe("true");
  select(session, field.sheet, range(2, 2, 3, 3));
  expect(input().value).toBe(field.picked);
  await key({key: "Escape"});
  expect(input()).toMatchObject({value: before});
  expect(input().getAttribute("data-picking")).toBe("false");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect(form(view)).toBeTruthy();
  fireEvent.click(pickButton(input()));
  select(session, field.sheet, range(2, 2, 3, 3));
  await key({key: "Enter"});
  expect(input()).toMatchObject({value: field.picked});
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect(form(view)).toBeTruthy();
  expect(view.getByRole("complementary", {name: "Conditional formatting"})).toBeTruthy();
});

it("inserts a stop's picked reference at the caret when the stop already holds a formula", async () => {
  const {session, view, user} = await panel();
  await user.click(await view.findByRole("button", {name: "New rule"}));
  await chooseConditionalFormatRule(user, view.container, "Icon set");
  const high = view.getByRole("textbox", {name: "High icon starts at"}) as HTMLInputElement;
  fireEvent.change(high, {target: {value: "=1+"}});
  high.setSelectionRange(3, 3); fireEvent.select(high);
  fireEvent.click(pickButton(high));
  select(session, "sheet-1", range(0, 1, 0, 1));
  await key({key: "Enter"});
  expect(high.value).toBe("=1+B1");
});

it("rejects a cross-sheet pick into Apply to range inline and keeps picking until a pick on the panel's sheet", async () => {
  const {session, view, user} = await panel();
  await user.click(await view.findByRole("button", {name: "New rule"}));
  const applyRange = view.getByRole("textbox", {name: "Apply to range"}) as HTMLInputElement;
  fireEvent.click(pickButton(applyRange));
  select(session, "sheet-2", range(0, 0, 1, 0));
  expect(view.getByTestId("conditional-format-applyRange-reference-error").textContent).toBe("Select cells on this field’s own sheet.");
  expect(applyRange.getAttribute("aria-invalid")).toBe("true");
  await key({key: "Enter"});
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-2", referencePick: {mode: "range", sheetPolicy: "owner"}});
  // Save cannot take a refused pick either: nothing is dispatched and the field keeps picking.
  fireEvent.change(view.getByRole("textbox", {name: "Threshold"}), {target: {value: "5"}});
  await user.click(view.getByRole("button", {name: "Bold"}));
  fireEvent.click(view.getByRole("button", {name: "Add rule"}));
  await act(async () => {});
  expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats ?? []).toHaveLength(0);
  expect(applyRange.getAttribute("data-picking")).toBe("true");
  select(session, "sheet-1", range(0, 1, 1, 1));
  expect(view.queryByTestId("conditional-format-applyRange-reference-error")).toBeNull();
  await key({key: "Enter"});
  expect(applyRange.value).toBe("B1:B2");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
});

it("saves what a picking field shows: Add rule commits the pick into the draft first", async () => {
  const {session, view, user} = await panel();
  await user.click(await view.findByRole("button", {name: "New rule"}));
  fireEvent.change(view.getByRole("textbox", {name: "Threshold"}), {target: {value: "5"}});
  await user.click(view.getByRole("button", {name: "Bold"}));
  fireEvent.click(pickButton(view.getByRole("textbox", {name: "Apply to range"})));
  select(session, "sheet-1", range(0, 1, 1, 1));
  fireEvent.click(view.getByRole("button", {name: "Add rule"}));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats).toHaveLength(1));
  expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats![0]).toMatchObject({ranges: [range(0, 1, 1, 1)],
    condition: {type: "cellValue", operator: "greaterThan", value: 5}});
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  await waitFor(() => expect(form(view)).toBeNull());
});

it("keeps the selection-scoped rule list on the captured selection while picking and after pick + Save", async () => {
  const {session, view, user} = await panel();
  for (const [col, value] of [[0, 5], [1, 7]] as const) {
    await act(async () => {await session.execute({kind: "conditionalFormat.create", position: "first", sheetId: "sheet-1",
      definition: {condition: {type: "cellValue", operator: "greaterThan", value}, format: {bold: true}, ranges: [range(0, col, 0, col)]}});});
  }
  fireEvent.change(await view.findByRole("combobox", {name: "Show formatting rules for"}), {target: {value: "selection"}});
  const listed = () => ["Greater than 5", "Greater than 7", "Greater than 9"].filter(text => view.queryByText(text));
  expect(listed()).toEqual(["Greater than 5"]);
  await user.click(view.getByRole("button", {name: "New rule"}));
  fireEvent.change(view.getByRole("textbox", {name: "Threshold"}), {target: {value: "9"}});
  await user.click(view.getByRole("button", {name: "Bold"}));
  fireEvent.click(pickButton(view.getByRole("textbox", {name: "Apply to range"})));
  select(session, "sheet-1", range(0, 1, 0, 1));
  expect(listed()).toEqual(["Greater than 5"]);
  await key({key: "Enter"});
  fireEvent.click(view.getByRole("button", {name: "Add rule"}));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats).toHaveLength(3));
  await waitFor(() => expect(form(view)).toBeNull());
  // The new rule is on B1; the list still scopes to A1, the selection before the pick.
  expect(listed()).toEqual(["Greater than 5"]);
  expect(view.getByText("Rules for A1 · Sheet1")).toBeTruthy();
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior});
});

it("joins a multi-range Apply to pick with the fr-FR list separator and saves both ranges", async () => {
  const {session, view, user} = await panel("fr-FR");
  await user.click(await view.findByRole("button", {name: "New rule"}));
  const applyRange = view.getByRole("textbox", {name: "Apply to range"}) as HTMLInputElement;
  fireEvent.click(pickButton(applyRange));
  select(session, "sheet-1", range(0, 0, 1, 0), range(0, 2, 0, 3));
  expect(applyRange.value).toBe("A1:A2; C1:D1");
  await key({key: "Enter"});
  expect(applyRange.value).toBe("A1:A2; C1:D1");
  fireEvent.change(view.getByRole("textbox", {name: "Threshold"}), {target: {value: "5"}});
  await user.click(view.getByRole("button", {name: "Bold"}));
  fireEvent.click(view.getByRole("button", {name: "Add rule"}));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats).toHaveLength(1));
  expect(session.snapshot().workbook.sheet("sheet-1").conditionalFormats![0].ranges).toEqual([range(0, 0, 1, 0), range(0, 2, 0, 3)]);
});

it("ignores Enter while an IME composes: the pick and the field's live reference stay", async () => {
  const {session, view, user} = await panel();
  await user.click(await view.findByRole("button", {name: "New rule"}));
  const threshold = view.getByRole("textbox", {name: "Threshold"}) as HTMLInputElement;
  fireEvent.click(pickButton(threshold));
  select(session, "sheet-1", range(0, 1, 0, 1));
  await key({key: "Enter", keyCode: 229});
  expect(session.snapshot().referencePick).toMatchObject({mode: "formula"});
  expect(threshold).toMatchObject({value: "=B1"});
  expect(threshold.getAttribute("data-picking")).toBe("true");
  await key({key: "Enter"});
  expect(threshold.getAttribute("data-picking")).toBe("false");
  expect(threshold.value).toBe("=B1");
});

it("cancels an active pick when the form switches to editing a rule, so the pick cannot write into it", async () => {
  const {session, view, user} = await panel();
  await act(async () => {await session.execute({kind: "conditionalFormat.create", position: "first", sheetId: "sheet-1",
    definition: {condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bold: true}, ranges: [range(0, 0, 0, 0)]}});});
  await user.click(await view.findByRole("button", {name: "New rule"}));
  fireEvent.click(pickButton(view.getByRole("textbox", {name: "Threshold"})));
  select(session, "sheet-1", range(4, 4, 4, 4));
  fireEvent.click(view.getByRole("button", {name: "Edit rule Greater than 5"}));
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  const threshold = view.getByRole("textbox", {name: "Threshold"}) as HTMLInputElement;
  expect(threshold).toMatchObject({value: "5"});
  expect(threshold.getAttribute("data-picking")).toBe("false");
});

it("cancels an active pick when the rule form closes, restoring the selection", async () => {
  const {session, view, user} = await panel();
  await user.click(await view.findByRole("button", {name: "New rule"}));
  fireEvent.click(pickButton(view.getByRole("textbox", {name: "Threshold"})));
  select(session, "sheet-2", range(4, 4, 4, 4));
  fireEvent.click(view.getByRole("button", {name: "Cancel"}));
  await act(async () => {});
  expect(form(view)).toBeNull();
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect(within(view.container).getByRole("button", {name: "New rule"})).toBeTruthy();
});

const rules = (session: WorkbookSession) => session.snapshot().workbook.sheet("sheet-1").conditionalFormats ?? [];
it("whole Applies-to header picks save and existing rule rows display C:C", async () => {
  const {session, view, user} = await panel();
  await user.click(await view.findByRole("button", {name: "New rule"}));
  const input = view.getByRole("textbox", {name: "Apply to range"}) as HTMLInputElement;
  fireEvent.click(pickButton(input));
  await act(async () => {await session.selectHeader("sheet-1", {kind: "column", index: 2});});
  expect(input.value).toBe("C:C");
  fireEvent.change(view.getByRole("textbox", {name: "Threshold"}), {target: {value: "5"}});
  await user.click(view.getByRole("button", {name: "Bold"}));
  fireEvent.click(view.getByRole("button", {name: "Add rule"}));
  await waitFor(() => expect(rules(session)).toHaveLength(1));
  expect(rules(session)[0].ranges).toEqual([range(0, 2, 1048575, 2)]);
  await waitFor(() => expect(form(view)).toBeNull());
  expect(view.getByText("Range C:C")).toBeTruthy();
});

it("typing fr whole Applies-to saves two worksheet columns", async () => {
  const {session, view, user} = await panel("fr-FR");
  await user.click(await view.findByRole("button", {name: "New rule"}));
  fireEvent.change(view.getByRole("textbox", {name: "Apply to range"}), {target: {value: "C:C; E:E"}});
  fireEvent.change(view.getByRole("textbox", {name: "Threshold"}), {target: {value: "5"}});
  await user.click(view.getByRole("button", {name: "Bold"}));
  fireEvent.click(view.getByRole("button", {name: "Add rule"}));
  await waitFor(() => expect(rules(session)).toHaveLength(1));
  expect(rules(session)[0].ranges).toEqual([range(0, 2, 1048575, 2), range(0, 4, 1048575, 4)]);
});

it("Save validates what a picking field shows: a pick repairs an invalid threshold or Apply to range", async () => {
  const {session, view, user} = await panel();
  await user.click(await view.findByRole("button", {name: "New rule"}));
  await user.click(view.getByRole("button", {name: "Bold"}));
  const threshold = view.getByRole("textbox", {name: "Threshold"}) as HTMLInputElement;
  fireEvent.change(threshold, {target: {value: "="}});
  const save = view.getByRole("button", {name: "Add rule"}) as HTMLButtonElement;
  expect(save.disabled).toBe(true);
  fireEvent.click(pickButton(threshold));
  select(session, "sheet-1", range(0, 1, 0, 1));
  expect(save.disabled).toBe(false);
  fireEvent.click(save);
  await waitFor(() => expect(rules(session)).toHaveLength(1));
  expect(rules(session)[0].condition).toEqual({type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=B1"}});
  await waitFor(() => expect(form(view)).toBeNull());
  expect(rules(session)).toHaveLength(1);

  await user.click(view.getByRole("button", {name: "New rule"}));
  await user.click(view.getByRole("button", {name: "Bold"}));
  fireEvent.change(view.getByRole("textbox", {name: "Threshold"}), {target: {value: "1"}});
  const applyRange = view.getByRole("textbox", {name: "Apply to range"}) as HTMLInputElement;
  fireEvent.change(applyRange, {target: {value: "A0"}});
  expect((view.getByRole("button", {name: "Add rule"}) as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(pickButton(applyRange));
  select(session, "sheet-1", range(2, 0, 3, 0));
  fireEvent.click(view.getByRole("button", {name: "Add rule"}));
  await waitFor(() => expect(rules(session)).toHaveLength(2));
  expect(rules(session)[0]).toMatchObject({ranges: [range(2, 0, 3, 0)], condition: {value: 1}});
});

it("Save directly after picking a threshold or a stop keeps each picked formula; undo restores the prior rule", async () => {
  const {session, view, user} = await panel();
  await act(async () => {await session.execute({kind: "conditionalFormat.create", position: "first", sheetId: "sheet-1",
    definition: {condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bold: true}, ranges: [range(0, 0, 0, 0)]}});});
  const before = rules(session);
  await user.click(await view.findByRole("button", {name: "Edit rule Greater than 5"}));
  fireEvent.click(pickButton(view.getByRole("textbox", {name: "Threshold"})));
  select(session, "sheet-1", range(0, 1, 0, 1));
  fireEvent.click(view.getByRole("button", {name: "Save rule"}));
  await waitFor(() => expect(rules(session)[0].condition).toMatchObject({value: {kind: "formula", formula: "=B1"}}));
  expect(rules(session)).toHaveLength(1);
  await act(async () => {await session.undo();});
  expect(rules(session)).toEqual(before);

  await waitFor(() => expect(form(view)).toBeNull());
  await user.click(view.getByRole("button", {name: "New rule"}));
  await chooseConditionalFormatRule(user, view.container, "Icon set");
  fireEvent.click(pickButton(view.getByRole("textbox", {name: "High icon starts at"})));
  select(session, "sheet-2", range(0, 2, 0, 2));
  fireEvent.click(view.getByRole("button", {name: "Add rule"}));
  await waitFor(() => expect(rules(session)).toHaveLength(2));
  expect(rules(session)[0].condition).toMatchObject({type: "iconSet",
    thresholds: [{type: "percent", value: 33}, {type: "percent", value: {kind: "formula", formula: "='Data 2'!C1"}}]});
  await act(async () => {await session.undo();});
  expect(rules(session)).toEqual(before);
});

it("selection-scoped CF manager lists a beyond-grid rule after selecting header C", async () => {
  const {session, view} = await panel();
  await act(async () => {
    expect((await session.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
      ranges: [range(199, 2, 299, 2)], condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bold: true},
    }})).status).toBe("committed");
  });
  fireEvent.change(await view.findByRole("combobox", {name: "Show formatting rules for"}), {target: {value: "selection"}});
  expect(view.queryAllByRole("button", {name: "Edit rule Greater than 5"})).toHaveLength(0);
  await act(async () => {await session.selectHeader("sheet-1", {kind: "column", index: 2});});
  expect(view.getAllByRole("button", {name: "Edit rule Greater than 5"})).toHaveLength(1);
  expect(view.getByText("Range C200:C300")).toBeTruthy();
  expect(rules(session).map(rule => rule.ranges)).toEqual([[range(199, 2, 299, 2)]]);
});
