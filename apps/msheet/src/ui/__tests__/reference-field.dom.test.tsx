// @vitest-environment jsdom
// ReferenceField on the session's one pick API (docs/ui-shell.md, "ReferenceField"), and every migrated field: picking
// projects the live selection into the field, Enter commits, Escape cancels, both restore the captured selection, and
// the panel or dialog stays open.
import {act, cleanup, fireEvent, render} from "@testing-library/react";
import {useState} from "react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/session", () => {throw new Error("Reference fields must use the current session entry point.");});
import {createWorkbookDataValidationEditor, createWorkbookSession, getWorkbookChartPanelReadModel, type WorkbookChartReferenceDraft, type WorkbookSession} from "@msheet/session/runtime";
import {ReferenceField} from "../controls/ReferenceField";
import {announceReferencePickGesture, useReferencePickField, type ReferencePickFieldOptions} from "../controls/use-reference-pick-field";
import {ChartEditorPanelView} from "../ChartEditorPanelView";
import {DataValidationPanelView, type DataValidationPanelViewProps} from "../DataValidationPanelView";
import type {ChartEditorActions} from "../chart-editor-contract";
import {WorkbookNamedRangePanel} from "../WorkbookNamedRangePanel";

const sessions: WorkbookSession[] = [];
const editors: ReturnType<typeof createWorkbookDataValidationEditor>[] = [];
afterEach(() => {cleanup(); for (const editor of editors.splice(0)) editor.dispose(); for (const session of sessions.splice(0)) session.dispose();});
const nextFrame = () => act(() => new Promise<void>(done => requestAnimationFrame(() => done())));
const range = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
const select = (session: WorkbookSession, sheetId: string, cells: ReturnType<typeof range>) =>
  act(() => session.select(sheetId, {activeCell: cells.start, ranges: [cells]}));
const prior = {activeCell: {row: 1, col: 1}, ranges: [range(1, 1, 1, 1)]};
async function workbook() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  sessions.push(session);
  await session.pasteText("Month\tSales\tCosts\nJan\t10\t5\nFeb\t20\t8");
  await session.createSheet("Data 2");
  session.select("sheet-1", prior);
  return session;
}

function Field({options, initial = ""}: {options: Omit<ReferencePickFieldOptions, "onCommit"> & {onCommit?: ReferencePickFieldOptions["onCommit"]}; initial?: string}) {
  const [value, setValue] = useState(initial);
  const pick = useReferencePickField({...options, onCommit: result => {options.onCommit?.(result); setValue(result.value);}});
  return <ReferenceField pick={pick} value={value} onValueChange={setValue} inputTestId="field" pickLabel="Pick" doneLabel="Done"
    cancelLabel="Cancel" errorTestId="field-error" />;
}
const fieldOptions = (session: WorkbookSession, overrides: Partial<ReferencePickFieldOptions> = {}) =>
  ({picker: session, targetId: "field", mode: "range" as const, allowMultiple: true, sheetPolicy: "any" as const, ownerSheetId: "sheet-1", ...overrides});

it("projects the live selection, commits on Enter and returns focus to the field input", async () => {
  const session = await workbook(), onCommit = vi.fn();
  const view = render(<Field options={fieldOptions(session, {onCommit})} initial="A1" />);
  const input = view.getByTestId("field") as HTMLInputElement, button = view.getByTestId("field-pick");
  button.focus(); fireEvent.click(button);
  expect(input.getAttribute("data-picking")).toBe("true");
  expect(input.value).toBe("A1");
  select(session, "sheet-2", range(0, 0, 2, 1));
  expect(input.value).toBe("'Data 2'!A1:B3");
  act(() => (document.activeElement as HTMLElement).blur());
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(onCommit).toHaveBeenCalledExactlyOnceWith(expect.objectContaining({status: "committed", sheetId: "sheet-2", value: "'Data 2'!A1:B3"}));
  expect(input.getAttribute("data-picking")).toBe("false");
  expect(input.value).toBe("'Data 2'!A1:B3");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  // Focus returns to the field's input with the caret after the reference (Excel's RefEdit).
  await nextFrame();
  expect(document.activeElement).toBe(input);
  expect([input.selectionStart, input.selectionEnd]).toEqual([14, 14]);
});

it("cancels on Escape and on the Cancel button, and typing ends the pick keeping the typed text", async () => {
  const session = await workbook();
  const view = render(<Field options={fieldOptions(session)} initial="B2:B3" />);
  const input = view.getByTestId("field") as HTMLInputElement;
  fireEvent.click(view.getByTestId("field-pick"));
  select(session, "sheet-1", range(4, 0, 5, 0));
  expect(input.value).toBe("A5:A6");
  fireEvent.keyDown(document.body, {key: "Escape"});
  expect(input.value).toBe("B2:B3");
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
  fireEvent.click(view.getByTestId("field-pick"));
  select(session, "sheet-1", range(4, 0, 5, 0));
  fireEvent.click(view.getByTestId("field-cancel"));
  expect(input.value).toBe("B2:B3");
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
  fireEvent.click(view.getByTestId("field-pick"));
  select(session, "sheet-1", range(4, 0, 5, 0));
  input.focus();
  fireEvent.change(input, {target: {value: "A5:A9"}});
  expect(input).toMatchObject({value: "A5:A9"});
  expect(input.getAttribute("data-picking")).toBe("false");
  expect(document.activeElement).toBe(input);
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
});

it("leaves Enter in another text control (the Name Box) to that control while picking", async () => {
  const session = await workbook(), onCommit = vi.fn();
  const view = render(<><input data-testid="name-box" /><Field options={fieldOptions(session, {onCommit})} initial="A1" /></>);
  fireEvent.click(view.getByTestId("field-pick"));
  select(session, "sheet-1", range(2, 2, 3, 3));
  fireEvent.keyDown(view.getByTestId("name-box"), {key: "Enter"});
  expect(onCommit).not.toHaveBeenCalled();
  expect(session.snapshot().referencePick).toMatchObject({targetId: "field"});
  fireEvent.keyDown(view.getByTestId("field"), {key: "Enter"});
  expect(onCommit).toHaveBeenCalledExactlyOnceWith(expect.objectContaining({value: "C3:D4"}));
});

it("inserts a formula-mode reference at the remembered caret", async () => {
  const session = await workbook();
  const view = render(<Field options={fieldOptions(session, {mode: "formula"})} initial="=SUM()" />);
  const input = view.getByTestId("field") as HTMLInputElement;
  input.focus(); input.setSelectionRange(5, 5); fireEvent.select(input);
  fireEvent.click(view.getByTestId("field-pick"));
  select(session, "sheet-1", range(1, 1, 2, 1));
  expect(input.value).toBe("=SUM(B2:B3)");
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(input.value).toBe("=SUM(B2:B3)");
  await nextFrame();
  expect(document.activeElement).toBe(input);
  expect([input.selectionStart, input.selectionEnd]).toEqual([10, 10]);
});

it("rejects a cross-sheet pick into an owner-only field inline and keeps picking", async () => {
  const session = await workbook(), onCommit = vi.fn();
  const view = render(<Field options={fieldOptions(session, {sheetPolicy: "owner", onCommit})} initial="A1" />);
  fireEvent.click(view.getByTestId("field-pick"));
  select(session, "sheet-2", range(0, 0, 1, 0));
  expect(view.getByTestId("field-error").textContent).toBe("Select cells on this field’s own sheet.");
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(onCommit).not.toHaveBeenCalled();
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-2", referencePick: {targetId: "field"}});
  select(session, "sheet-1", range(0, 0, 1, 0));
  expect(view.queryByTestId("field-error")).toBeNull();
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(onCommit).toHaveBeenCalledExactlyOnceWith(expect.objectContaining({value: "A1:A2"}));
});

it("cancels the pick when the owner unmounts, restoring the cells without reselecting an object", async () => {
  const session = await workbook();
  await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId: "sheet-1", orientation: "columns", range: range(0, 0, 2, 1)}}}});
  session.select("sheet-1", prior);
  expect(session.selectSheetObject("object-1")).toBe(true);
  const view = render(<Field options={fieldOptions(session)} />);
  fireEvent.click(view.getByTestId("field-pick"));
  select(session, "sheet-2", range(3, 3, 3, 3));
  view.unmount();
  await act(async () => {});
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, selectedSheetObjectId: null, referencePick: null});
});

// Chart panel: every range field picks through the session.
async function chart(type: "column" | "bubble" = "column", submit?: (draft: WorkbookChartReferenceDraft) => boolean | Promise<boolean>) {
  const session = await workbook();
  expect((await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type, source: {kind: "range", sheetId: "sheet-1", orientation: "columns", range: range(0, 0, 2, 2)}}}})).status).toBe("committed");
  session.select("sheet-1", prior);
  const submitted: WorkbookChartReferenceDraft[] = [];
  const actions = new Proxy({getCurrentSelection: () => ({activeSheetId: "sheet-1", selectionRanges: []}), parseSourceRangeText: () => null},
    {get: (target, key) => key in target ? Reflect.get(target, key) : () => true}) as unknown as ChartEditorActions;
  const view = render(<ChartEditorPanelView picker={session} onCollapse={vi.fn()} returnFocusToGrid={vi.fn()}
    model={{actions, viewModel: getWorkbookChartPanelReadModel(session.snapshot(), "object-1"),
      referenceCommands: {submit: (draft: WorkbookChartReferenceDraft) => {submitted.push(draft); return submit?.(draft) ?? true;}, highlight: () => {}}}} />);
  return {session, view, submitted};
}
const chartFields = [
  {name: "data range", input: "chart-editor-source-range-input", pick: "chart-editor-source-pick", target: {kind: "source"}, picked: "E1:E3"},
  {name: "x-axis labels", input: "chart-editor-category-range-input", pick: "chart-editor-category-pick", target: {kind: "category"}, picked: "E1:E3"},
  {name: "series values", input: "chart-editor-series-values-0", pick: "chart-editor-series-values-pick-0", target: {kind: "values", seriesPosition: 0}, picked: "E1:E3", expand: true},
  {name: "series x values", input: "chart-editor-series-x-values-0", pick: "chart-editor-series-x-values-pick-0", target: {kind: "xValues", seriesPosition: 0}, picked: "E1:E3", expand: true},
  {name: "series name cell", input: "chart-editor-series-name-0", pick: "chart-editor-series-name-pick-0", target: {kind: "nameCell", seriesPosition: 0}, picked: "E1", expand: true},
  {name: "bubble sizes", input: "chart-editor-series-bubble-sizes-0", pick: "chart-editor-series-bubble-sizes-pick-0", target: {kind: "bubbleSizes", seriesPosition: 0}, picked: "E1:E3", expand: true, type: "bubble" as const},
] as const;
it.each(chartFields)("chart $name: Escape cancels and restores the selection, Enter commits, the panel stays open", async (field) => {
  const {session, view, submitted} = await chart("type" in field ? field.type : "column");
  if ("expand" in field) fireEvent.click(view.getByTestId("chart-editor-series-toggle-0"));
  const input = () => view.getByTestId(field.input) as HTMLInputElement, before = input().value;
  const pickCells = field.picked === "E1" ? range(0, 4, 0, 4) : range(0, 4, 2, 4);
  fireEvent.click(view.getByTestId(field.pick));
  select(session, "sheet-1", pickCells);
  expect(input().value).toBe(field.picked);
  fireEvent.keyDown(document.body, {key: "Escape"});
  expect(input().value).toBe(before);
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
  expect(submitted).toEqual([]);
  fireEvent.click(view.getByTestId(field.pick));
  select(session, "sheet-1", pickCells);
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(submitted).toEqual([{objectId: "object-1", sheetId: "sheet-1", text: field.picked, target: field.target}]);
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
  expect(view.getByTestId("chart-editor-panel")).toBeTruthy();
});
it("chart pending series values: adding a series arms the pick, Enter adds it from the picked range", async () => {
  const {session, view, submitted} = await chart();
  fireEvent.click(view.getByTestId("chart-editor-series-add"));
  expect(view.getByTestId("chart-editor-series-values-new").getAttribute("data-picking")).toBe("true");
  select(session, "sheet-2", range(0, 0, 2, 0));
  expect((view.getByTestId("chart-editor-series-values-new") as HTMLInputElement).value).toBe("'Data 2'!A1:A3");
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(submitted).toEqual([expect.objectContaining({sheetId: "sheet-2", text: "'Data 2'!A1:A3", target: {kind: "values", seriesPosition: "new"}})]);
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
});

// Data validation: the panel picks from the grid and keeps its draft.
function dataValidation(session: WorkbookSession) {
  const editor = createWorkbookDataValidationEditor(session); editors.push(editor);
  const props: DataValidationPanelViewProps = {displayLanguage: "en", onClose: vi.fn(), onCancel: vi.fn(), onCollapse: vi.fn(), onNotice: vi.fn(),
    returnFocusToGrid: vi.fn(), picker: session,
    viewModel: {enabled: true, activeCell: prior.activeCell, activeSheetId: "sheet-1", activeRule: null, rules: [], selectionRangeText: "B2", selectionRanges: prior.ranges,
      targetSheetId: "sheet-1", targetSheetName: "Sheet1", revision: 0, listSuggestion: null, targetLost: false, clearAvailable: false,
      sourceSheets: [{id: "sheet-1", name: "Sheet1"}, {id: "sheet-2", name: "Data 2"}], namedRangeNames: []},
    actions: {referenceSourceFromText: editor.referenceSourceFromText, sourceRangeFromPick: editor.sourceRangeFromPick, dispatchCommand: vi.fn(async () => ({ok: true as const, changed: true})), recapture: () => true, currentRevision: () => 0}};
  return {props, view: render(<DataValidationPanelView {...props} />)};
}
const dvFields = [
  {name: "list source range", kind: "range", input: "data-validation-source-range", picked: "$A$1:$A$2", sheet: "sheet-2"},
  {name: "minimum", kind: "decimal", input: "data-validation-numeric-operand", picked: "='Data 2'!A1:A2", sheet: "sheet-2"},
  {name: "maximum", kind: "decimal", input: "data-validation-numeric-operand-2", picked: "=A1:A2", sheet: "sheet-1"},
  {name: "custom formula", kind: "customFormula", input: "data-validation-custom-formula", picked: "=A1:A2", sheet: "sheet-1"},
] as const;
it.each(dvFields)("data validation $name: Escape cancels and restores the selection, Enter commits, the panel stays open", async (field) => {
  const session = await workbook(), {props, view} = dataValidation(session);
  await nextFrame();
  fireEvent.change(view.getByTestId("data-validation-source-kind"), {target: {value: field.kind}});
  const input = () => view.getByTestId(field.input) as HTMLInputElement, before = input().value;
  const panel = view.getByRole("complementary", {name: "Data validation"});
  fireEvent.click(view.getByTestId(`${field.input}-pick`));
  expect(input().getAttribute("data-picking")).toBe("true");
  select(session, field.sheet, range(0, 0, 1, 0));
  fireEvent.keyDown(document.body, {key: "Escape"});
  expect(input().value).toBe(before);
  expect(input().getAttribute("data-picking")).toBe("false");
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
  fireEvent.click(view.getByTestId(`${field.input}-pick`));
  select(session, field.sheet, range(0, 0, 1, 0));
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(input().value).toBe(field.picked);
  if (field.kind === "range") expect((view.getByTestId("data-validation-source-sheet") as HTMLSelectElement).value).toBe(field.sheet);
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect(view.getByRole("complementary", {name: "Data validation"})).toBe(panel);
  expect(props.onClose).not.toHaveBeenCalled();
  expect(props.onCancel).not.toHaveBeenCalled();
});

it("keeps each chart field's pending command independent: a later pick elsewhere does not drop an earlier rejection", async () => {
  let rejectSource!: (error: Error) => void;
  const {session, view, submitted} = await chart("column", draft => draft.target.kind === "source"
    ? new Promise<boolean>((_resolve, reject) => {rejectSource = reject;}) : true);
  const field = (id: string) => view.getByTestId(id) as HTMLInputElement;
  fireEvent.click(view.getByTestId("chart-editor-source-pick"));
  select(session, "sheet-1", range(0, 4, 2, 5));
  fireEvent.keyDown(document.body, {key: "Enter"});
  fireEvent.click(view.getByTestId("chart-editor-category-pick"));
  select(session, "sheet-1", range(1, 6, 2, 6));
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(submitted.map(draft => [draft.target.kind, draft.text])).toEqual([["source", "E1:F3"], ["category", "G2:G3"]]);
  await act(async () => {rejectSource(new Error("Admission failed"));});
  expect(field("chart-editor-source-range-input")).toMatchObject({value: "E1:F3"});
  expect(field("chart-editor-source-range-input").getAttribute("aria-invalid")).toBe("true");
  expect(view.getByTestId("chart-editor-source-range-input-error").textContent).toBeTruthy();
  expect(field("chart-editor-category-range-input").getAttribute("aria-invalid")).not.toBe("true");
});

it("ignores Enter while an IME composes (keyCode 229): no commit, the pick and draft stay", async () => {
  const session = await workbook(), onCommit = vi.fn();
  const view = render(<Field options={fieldOptions(session, {onCommit})} initial="A1" />);
  fireEvent.click(view.getByTestId("field-pick"));
  select(session, "sheet-1", range(2, 0, 3, 0));
  fireEvent.keyDown(document.body, {key: "Enter", keyCode: 229});
  expect(onCommit).not.toHaveBeenCalled();
  expect(session.snapshot().referencePick).toMatchObject({targetId: "field"});
  expect((view.getByTestId("field") as HTMLInputElement).value).toBe("A3:A4");
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(onCommit).toHaveBeenCalledOnce();
});

// Excel's RefEdit: with the field focused, a selection gesture on the grid starts the pick; the pick captures the
// selection from before the click (the stand-in grid announces the gesture before it selects, as WorkbookGrid does).
function Grid({session, sheetId, cells}: {session: WorkbookSession; sheetId: string; cells: ReturnType<typeof range>}) {
  return <div data-testid="workbook-grid" onPointerDown={event => {
    announceReferencePickGesture(event.currentTarget);
    session.select(sheetId, {activeCell: cells.start, ranges: [cells]});
  }} />;
}
const clickGrid = (grid: HTMLElement) => act(() => {fireEvent.pointerDown(grid, {button: 0});});

it("starts a pick from the grid only while the field has focus, capturing the selection before the click", async () => {
  const session = await workbook(), onCommit = vi.fn();
  const view = render(<><button data-testid="other">Other</button><Grid session={session} sheetId="sheet-1" cells={range(3, 0, 4, 0)} />
    <Field options={fieldOptions(session, {onCommit})} initial="A1" /></>);
  const input = view.getByTestId("field") as HTMLInputElement, grid = view.getByTestId("workbook-grid");
  input.focus();
  expect(session.snapshot().referencePick).toBeNull();
  // A pointer on a control outside the grid is not a pick gesture.
  act(() => {fireEvent.pointerDown(view.getByTestId("other"), {button: 0});});
  expect(session.snapshot().referencePick).toBeNull();
  view.getByTestId("other").focus();
  clickGrid(grid);
  expect(session.snapshot().referencePick).toBeNull();
  expect(input.value).toBe("A1");
  act(() => session.select("sheet-1", prior));
  input.focus();
  clickGrid(grid);
  expect(session.snapshot().referencePick).toMatchObject({targetId: "field", prior: {activeSheetId: "sheet-1", selection: prior}});
  expect(input).toMatchObject({value: "A4:A5"});
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(onCommit).toHaveBeenCalledExactlyOnceWith(expect.objectContaining({value: "A4:A5"}));
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
});

it("chart data range: focus then a grid click picks; Escape cancels and restores, Enter commits", async () => {
  const {session, view, submitted} = await chart();
  const grid = render(<Grid session={session} sheetId="sheet-1" cells={range(0, 4, 2, 4)} />).getByTestId("workbook-grid");
  const input = () => view.getByTestId("chart-editor-source-range-input") as HTMLInputElement, before = input().value;
  input().focus();
  clickGrid(grid);
  expect(input().value).toBe("E1:E3");
  fireEvent.keyDown(document.body, {key: "Escape"});
  expect(input().value).toBe(before);
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
  input().focus();
  clickGrid(grid);
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(submitted).toEqual([{objectId: "object-1", sheetId: "sheet-1", text: "E1:E3", target: {kind: "source"}}]);
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
});

it("data validation custom formula: focus then a grid click picks; Enter commits and the panel stays open", async () => {
  const session = await workbook(), {props, view} = dataValidation(session);
  await nextFrame();
  fireEvent.change(view.getByTestId("data-validation-source-kind"), {target: {value: "customFormula"}});
  const grid = render(<Grid session={session} sheetId="sheet-1" cells={range(0, 0, 1, 0)} />).getByTestId("workbook-grid");
  const input = () => view.getByTestId("data-validation-custom-formula") as HTMLInputElement;
  input().focus();
  clickGrid(grid);
  expect(session.snapshot().referencePick).toMatchObject({mode: "formula", prior: {activeSheetId: "sheet-1", selection: prior}});
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(input().value).toBe("=A1:A2");
  expect(session.snapshot()).toMatchObject({selection: prior, referencePick: null});
  expect(props.onClose).not.toHaveBeenCalled();
  expect(props.onCancel).not.toHaveBeenCalled();
});

it("named range Refers to: focus then a grid click picks in the defined-name form", async () => {
  const session = await workbook();
  const view = render(<WorkbookNamedRangePanel session={session} displayLanguage="en" onClose={vi.fn()} onCancel={vi.fn()} onCollapse={vi.fn()} onNotice={vi.fn()} returnFocusToGrid={vi.fn()} />);
  await nextFrame();
  const grid = render(<Grid session={session} sheetId="sheet-2" cells={range(2, 2, 3, 3)} />).getByTestId("workbook-grid");
  const input = () => view.getByTestId("named-range-reference") as HTMLInputElement;
  input().focus();
  clickGrid(grid);
  expect(input().value).toBe("='Data 2'!$C$3:$D$4");
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(input().value).toBe("='Data 2'!$C$3:$D$4");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect(view.getByRole("complementary", {name: "Named range manager"})).toBeTruthy();
});
