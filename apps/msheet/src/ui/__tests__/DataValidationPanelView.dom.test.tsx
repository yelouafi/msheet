// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {StrictMode, startTransition, useState} from "react";
import {createRoot} from "react-dom/client";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("The validation panel must not load the legacy store.");});
import {createWorkbookDataValidationEditor, createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {DataValidationPanelView, type DataValidationPanelViewProps} from "../DataValidationPanelView";
import {WorkbookDataValidationPanel} from "../WorkbookDataValidationPanel";

const sessions: WorkbookSession[] = [];
const editors: ReturnType<typeof createWorkbookDataValidationEditor>[] = [];
afterEach(() => {cleanup(); for (const editor of editors.splice(0)) editor.dispose(); for (const session of sessions.splice(0)) session.dispose();});
const makeSession = () => {const session = createWorkbookSession({rows: 100, cols: 10}, () => {}); sessions.push(session); return session;};
type Model = DataValidationPanelViewProps["viewModel"];
const baseModel: Model = {enabled: true, activeCell: {row: 1, col: 2}, activeSheetId: "sheet-1", activeRule: null, rules: [],
  selectionRangeText: "C2:C5", selectionRanges: [{start: {row: 1, col: 2}, end: {row: 4, col: 2}}], targetSheetId: "sheet-1", targetSheetName: "Sheet1",
  revision: 7, listSuggestion: null, targetLost: false, clearAvailable: false, sourceSheets: [{id: "sheet-1", name: "Sheet1"}], namedRangeNames: []};
function makeProps(model: Partial<Model> = {}, picker = makeSession()): DataValidationPanelViewProps {
  const editor = createWorkbookDataValidationEditor(picker); editors.push(editor);
  return {displayLanguage: "en", viewModel: {...baseModel, ...model}, picker,
    actions: {referenceSourceFromText: editor.referenceSourceFromText, sourceRangeFromPick: editor.sourceRangeFromPick, dispatchCommand: vi.fn(async () => ({ok: true as const, changed: true})),
      recapture: vi.fn(() => true), currentRevision: vi.fn(() => 9)},
    onClose: vi.fn(), onCancel: vi.fn(), onCollapse: vi.fn(), onNotice: vi.fn(), returnFocusToGrid: vi.fn()};
}
const kind = (view: ReturnType<typeof render>) => view.getByTestId("data-validation-source-kind") as HTMLSelectElement;
const save = (view: ReturnType<typeof render>) => view.getByRole("button", {name: "Save"}) as HTMLButtonElement;

it.each([
  {name: "untouched source follows the new target and preserves per-cell lists", typedSource: false,
    displayed: "H4", formula: "=H1", anchor: {row: 0, col: 0}, lists: [["r4"], ["r5"], ["r6"], ["r7"], ["r8"], ["r9"], ["r10"]]},
  {name: "typed source survives recapture and anchors at the new target", typedSource: true,
    displayed: "H2", formula: "=H2", anchor: {row: 3, col: 0}, lists: [["r2"], ["r3"], ["r4"], ["r5"], ["r6"], ["r7"], ["r8"]]},
])("production recapture: $name", async ({typedSource, displayed, formula, anchor, lists}) => {
  const session = makeSession(), fullRange = {start: {row: 0, col: 0}, end: {row: 9, col: 0}};
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1",
    writes: ["r1", "r2", "r3", "r4", "r5", "r6", "r7", "r8", "r9", "r10"].map((input, row) => ({row, col: 7, input}))})).status).toBe("committed");
  expect((await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [fullRange],
    condition: {kind: "list", source: {kind: "reference", formula: "=H1"}, formulaAnchor: {row: 0, col: 0}},
    allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [fullRange]});
  const view = render(<WorkbookDataValidationPanel session={session} displayLanguage="en"
    onClose={() => {}} onCancel={() => {}} onCollapse={() => {}} onNotice={() => {}} returnFocusToGrid={() => {}} />);
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("H1");
  fireEvent.click(view.getByTestId("data-validation-more-options").querySelector("button")!);
  fireEvent.change(view.getByTestId("data-validation-error-message"), {target: {value: "Choose again"}});
  if (typedSource) fireEvent.change(view.getByTestId("data-validation-source-range"), {target: {value: "H2"}});
  await act(async () => {session.select("sheet-1", {activeCell: {row: 3, col: 0},
    ranges: [{start: {row: 3, col: 0}, end: {row: 9, col: 0}}]});});
  expect(view.getByTestId("panel-target").textContent).toBe("Applies to A1:A10 · Sheet1");
  fireEvent.click(view.getByRole("button", {name: "Use current selection"}));
  expect(view.getByTestId("panel-target").textContent).toBe("Applies to A4:A10 · Sheet1");
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe(displayed);
  expect((view.getByTestId("data-validation-error-message") as HTMLInputElement).value).toBe("Choose again");
  fireEvent.click(save(view));
  await waitFor(() => expect(save(view).disabled).toBe(true));
  const workbook = session.snapshot().workbook, rules = workbook.sheet("sheet-1").dataValidationRules;
  expect(rules).toHaveLength(2);
  expect(rules![1].ranges).toEqual([{start: {row: 3, col: 0}, end: {row: 9, col: 0}}]);
  expect(rules![1].condition).toEqual({kind: "list", source: {kind: "reference", formula}, formulaAnchor: anchor});
  expect(rules![1].errorMessage).toEqual({message: "Choose again"});
  expect([3, 4, 5, 6, 7, 8, 9].map(row => workbook.dataValidation("sheet-1", {row, col: 0})?.list?.values)).toEqual(lists);
  expect(workbook.dataValidation("sheet-1", {row: 0, col: 0})?.list).toEqual({values: ["r1"]});
  expect(workbook.dataValidation("sheet-1", {row: 2, col: 0})?.list).toEqual({values: ["r3"]});
});

it("production DV panel preserves header C through picking, commit and save", async () => {
  const session = makeSession();
  expect(session.snapshot().workbook.sheet("sheet-1").rows).toBe(100);
  const view = render(<WorkbookDataValidationPanel session={session} displayLanguage="en"
    onClose={() => {}} onCancel={() => {}} onCollapse={() => {}} onNotice={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.change(kind(view), {target: {value: "range"}});
  fireEvent.click(view.getByTestId("data-validation-source-range-pick"));
  await act(async () => {await session.selectHeader("sheet-1", {kind: "column", index: 2});});
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(session.snapshot().referencePick).toBeNull();
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("$C:$C");
  expect((view.getByTestId("data-validation-source-sheet") as HTMLSelectElement).value).toBe("sheet-1");
  fireEvent.click(save(view));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(1));
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules?.[0].condition).toEqual({kind: "list",
    source: {kind: "reference", formula: "=$C:$C"}, formulaAnchor: {row: 0, col: 0}});
});

it("starts a target without a rule at Any value, shows the captured target and focuses the Allow field", async () => {
  const props = makeProps(), view = render(<DataValidationPanelView {...props} />);
  expect(view.getByTestId("panel-target").textContent).toBe("Applies to C2:C5 · Sheet1");
  expect(kind(view).value).toBe("any");
  await waitFor(() => expect(document.activeElement).toBe(kind(view)));
  // Nothing to save until the draft changes; "Any value" has no options to show.
  expect(save(view).disabled).toBe(true);
  expect(view.queryByTestId("data-validation-more-options")).toBeNull();
  expect(view.queryByTestId("data-validation-allow-blank")).toBeNull();
});

it("saves Any value as clearing the target, against the revision the draft was edited on", async () => {
  const props = makeProps({activeRule: {id: "rule-1", ranges: [{start: {row: 1, col: 2}, end: {row: 4, col: 2}}], condition: {kind: "boolean"},
    allowBlank: true, invalidBehavior: "reject"}});
  const view = render(<DataValidationPanelView {...props} />);
  expect(kind(view).value).toBe("checkbox");
  fireEvent.change(kind(view), {target: {value: "any"}});
  fireEvent.click(save(view));
  await waitFor(() => expect(props.actions.dispatchCommand).toHaveBeenCalledTimes(1));
  expect(vi.mocked(props.actions.dispatchCommand).mock.calls[0]).toEqual([{kind: "clearSelectedRules"}, 7]);
  await waitFor(() => expect(props.returnFocusToGrid).toHaveBeenCalledTimes(1));
});

it("awaits one save, keeps a rejected draft and saves it on retry", async () => {
  const props = makeProps(); let resolve!: (result: {ok: false; code: "writeFailed"}) => void;
  const dispatch = vi.fn().mockImplementationOnce(() => new Promise(done => {resolve = done;})).mockResolvedValue({ok: true, changed: true});
  props.actions.dispatchCommand = dispatch;
  const view = render(<StrictMode><DataValidationPanelView {...props} /></StrictMode>);
  fireEvent.change(kind(view), {target: {value: "literal"}});
  fireEvent.change(view.getByTestId("data-validation-values-input"), {target: {value: "Red\nBlue"}});
  const form = view.getByTestId("data-validation-panel-form");
  fireEvent.submit(form); fireEvent.submit(form);
  expect(dispatch).toHaveBeenCalledTimes(1);
  expect(view.getByTestId("data-validation-values-input").closest("fieldset")?.disabled).toBe(true);
  await act(async () => {resolve({ok: false, code: "writeFailed"});});
  expect(view.getByRole("alert").textContent).toBe("The validation rule could not be applied.");
  expect((view.getByTestId("data-validation-values-input") as HTMLTextAreaElement).value).toBe("Red\nBlue");
  expect(props.returnFocusToGrid).not.toHaveBeenCalled();
  fireEvent.click(save(view));
  await waitFor(() => expect(props.returnFocusToGrid).toHaveBeenCalledTimes(1));
  expect(dispatch.mock.calls[1][0]).toMatchObject({kind: "applyListRule", source: {kind: "literal", values: ["Red", "Blue"]}});
  expect(props.onCancel).not.toHaveBeenCalled();
});

it("reports a thrown save and permits retry", async () => {
  const props = makeProps();
  props.actions.dispatchCommand = vi.fn().mockRejectedValueOnce(new Error("rejected")).mockResolvedValue({ok: true, changed: false});
  const view = render(<DataValidationPanelView {...props} />);
  fireEvent.change(kind(view), {target: {value: "checkbox"}});
  fireEvent.click(save(view));
  await waitFor(() => expect(view.getByRole("alert").textContent).toBe("The validation rule could not be applied."));
  fireEvent.click(save(view));
  await waitFor(() => expect(props.returnFocusToGrid).toHaveBeenCalledTimes(1));
});

it("keeps the draft on a stale save, shows a notice, and saves against the re-resolved revision next", async () => {
  const props = makeProps();
  props.actions.dispatchCommand = vi.fn().mockResolvedValueOnce({ok: false, code: "staleRevision"}).mockResolvedValue({ok: true, changed: true});
  const view = render(<DataValidationPanelView {...props} />);
  fireEvent.change(kind(view), {target: {value: "checkbox"}});
  fireEvent.click(save(view));
  await waitFor(() => expect(props.onNotice).toHaveBeenCalledWith("The workbook changed. Check “Applies to” and save again."));
  expect(kind(view).value).toBe("checkbox");
  expect(save(view).disabled).toBe(false);
  expect(props.returnFocusToGrid).not.toHaveBeenCalled();
  fireEvent.click(save(view));
  await waitFor(() => expect(props.returnFocusToGrid).toHaveBeenCalledTimes(1));
  expect(vi.mocked(props.actions.dispatchCommand).mock.calls.map(call => call[1])).toEqual([7, 9]);
});

it("re-captures the target from the selection, keeping the draft and its new base revision", async () => {
  const props = makeProps(), view = render(<DataValidationPanelView {...props} />);
  fireEvent.change(kind(view), {target: {value: "checkbox"}});
  fireEvent.click(view.getByRole("button", {name: "Use current selection"}));
  expect(props.actions.recapture).toHaveBeenCalledTimes(1);
  expect(kind(view).value).toBe("checkbox");
  fireEvent.click(save(view));
  await waitFor(() => expect(props.actions.dispatchCommand).toHaveBeenCalledTimes(1));
  expect(vi.mocked(props.actions.dispatchCommand).mock.calls[0][1]).toBe(9);
});

it("offers a nearby column for a list source without filling it in", () => {
  const props = makeProps({listSuggestion: {sheetId: "sheet-1", rangeText: "$F$2:$F$4"}});
  const view = render(<DataValidationPanelView {...props} />);
  expect(view.queryByTestId("data-validation-list-suggestion")).toBeNull();
  fireEvent.change(kind(view), {target: {value: "range"}});
  const range = view.getByTestId("data-validation-source-range") as HTMLInputElement;
  expect(range.value).toBe("");
  const suggestion = view.getByTestId("data-validation-list-suggestion");
  expect(suggestion.textContent).toContain("Suggested source: $F$2:$F$4");
  fireEvent.click(within(suggestion).getByRole("button", {name: "Use"}));
  expect(range.value).toBe("$F$2:$F$4");
  expect(view.queryByTestId("data-validation-list-suggestion")).toBeNull();
  // From a literal list the suggestion switches to the range source.
  fireEvent.change(kind(view), {target: {value: "literal"}});
  expect((view.getByTestId("data-validation-values-input") as HTMLTextAreaElement).value).toBe("");
  fireEvent.click(within(view.getByTestId("data-validation-list-suggestion")).getByRole("button", {name: "Use"}));
  expect(kind(view).value).toBe("range");
});

it("keeps the invalid behavior and messages under one closed More options disclosure", async () => {
  const props = makeProps({activeRule: {id: "rule-1", ranges: [{start: {row: 1, col: 2}, end: {row: 4, col: 2}}], condition: {kind: "boolean"},
    allowBlank: false, invalidBehavior: "warn", inputMessage: {message: "Tick it"}}});
  const view = render(<DataValidationPanelView {...props} />);
  const more = view.getByRole("button", {name: "More options"});
  expect(more.getAttribute("aria-expanded")).toBe("false");
  expect(view.getByTestId("data-validation-more-options").textContent).toContain("Warn but allow");
  expect(view.queryByTestId("data-validation-input-message")).toBeNull();
  expect((view.getByTestId("data-validation-allow-blank") as HTMLInputElement).checked).toBe(false);
  fireEvent.click(more);
  // The open section shows the fields themselves; the collapsed summary line goes away.
  expect(more.textContent).toBe("More options");
  expect((view.getByTestId("data-validation-input-message") as HTMLInputElement).value).toBe("Tick it");
  expect((view.getByTestId("data-validation-invalid-behavior") as HTMLSelectElement).value).toBe("warn");
  fireEvent.change(view.getByTestId("data-validation-error-message"), {target: {value: "Only ticks"}});
  fireEvent.click(save(view));
  await waitFor(() => expect(props.actions.dispatchCommand).toHaveBeenCalledTimes(1));
  expect(vi.mocked(props.actions.dispatchCommand).mock.calls[0][0]).toEqual({kind: "applyCheckboxRule", invalidBehavior: "warn", allowBlank: false,
    inputMessage: {message: "Tick it"}, errorMessage: {message: "Only ticks"}});
});

it("keeps the draft of a lost target as #REF! and saves nothing until it is resolved again", () => {
  const props = makeProps({targetLost: true, selectionRangeText: "#REF!", targetSheetName: ""});
  const view = render(<DataValidationPanelView {...props} />);
  expect(view.getByTestId("panel-target").textContent).toBe("Applies to #REF!");
  expect(view.getByTestId("panel-target-hint").textContent).toBe("Select cells, then choose Use current selection.");
  fireEvent.change(kind(view), {target: {value: "checkbox"}});
  expect(save(view).disabled).toBe(true);
  fireEvent.submit(view.getByTestId("data-validation-panel-form"));
  expect(props.actions.dispatchCommand).not.toHaveBeenCalled();
  expect((view.getByRole("button", {name: "Use current selection"}) as HTMLButtonElement).disabled).toBe(false);
  view.rerender(<DataValidationPanelView {...props} viewModel={{...props.viewModel, targetLost: false, selectionRangeText: "A1", targetSheetName: "Sheet1"}} />);
  expect(view.getByTestId("panel-target").textContent).toBe("Applies to A1 · Sheet1");
  expect(view.queryByTestId("panel-target-hint")).toBeNull();
  expect(kind(view).value).toBe("checkbox");
  expect(save(view).disabled).toBe(false);
});

it("enables Save for an explicit Any value only when the target has validation to clear", () => {
  const props = makeProps({clearAvailable: true});
  const view = render(<DataValidationPanelView {...props} />);
  expect(kind(view).value).toBe("any");
  expect(save(view).disabled).toBe(true);
  fireEvent.change(kind(view), {target: {value: "any"}});
  expect(save(view).disabled).toBe(false);
  view.rerender(<DataValidationPanelView {...props} viewModel={{...props.viewModel, clearAvailable: false}} />);
  expect(save(view).disabled).toBe(true);
});

it("reverts the draft on Escape and discards it on Cancel", () => {
  const props = makeProps(), view = render(<DataValidationPanelView {...props} />);
  fireEvent.change(kind(view), {target: {value: "checkbox"}});
  expect(save(view).disabled).toBe(false);
  fireEvent.keyDown(kind(view), {key: "Escape"});
  expect(kind(view).value).toBe("any");
  expect(save(view).disabled).toBe(true);
  fireEvent.change(kind(view), {target: {value: "checkbox"}});
  fireEvent.click(view.getByRole("button", {name: "Cancel"}));
  expect(props.onCancel).toHaveBeenCalledTimes(1);
  expect(props.onClose).not.toHaveBeenCalled();
  expect(props.actions.dispatchCommand).not.toHaveBeenCalled();
});

// lint-tests-disable spy-only: no focus return or notice after unmount is the contract
it("ignores a save that settles after unmount", async () => {
  const props = makeProps(); let resolve!: (result: {ok: true; changed: boolean}) => void;
  props.actions.dispatchCommand = vi.fn(() => new Promise<{ok: true; changed: boolean}>(done => {resolve = done;}));
  const view = render(<DataValidationPanelView {...props} />);
  fireEvent.change(kind(view), {target: {value: "checkbox"}});
  fireEvent.click(save(view));
  view.unmount();
  await act(async () => {resolve({ok: true, changed: true});});
  expect(props.returnFocusToGrid).not.toHaveBeenCalled();
  expect(props.onNotice).not.toHaveBeenCalled();
});

it("keeps its draft across a pick from the grid; Escape cancels only the pick", async () => {
  const props = makeProps(), view = render(<DataValidationPanelView {...props} />);
  const session = props.picker as WorkbookSession;
  fireEvent.change(kind(view), {target: {value: "range"}});
  fireEvent.click(view.getByTestId("data-validation-allow-blank"));
  fireEvent.change(view.getByTestId("data-validation-source-range"), {target: {value: "B1:B4"}});
  fireEvent.click(view.getByTestId("data-validation-source-range-pick"));
  act(() => session.select("sheet-1", {activeCell: {row: 2, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 3, col: 3}}]}));
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("C3:D4");
  // While a field picks, re-capturing would take the picked cells: it waits.
  expect((view.getByRole("button", {name: "Use current selection"}) as HTMLButtonElement).disabled).toBe(true);
  fireEvent.keyDown(view.getByTestId("data-validation-source-range"), {key: "Escape"});
  expect(session.snapshot().referencePick).toBeNull();
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("B1:B4");
  expect((view.getByTestId("data-validation-allow-blank") as HTMLInputElement).checked).toBe(false);
  expect(kind(view).value).toBe("range");
});

// The app mounts under StrictMode, whose development double-invocation re-runs mount effects when the deferred passive
// effects flush, which an early Cancel precedes: the panel's mount-time focus must not land after the grid's.
it.each([["plain", false], ["StrictMode", true]] as const)("keeps grid focus when cancelled before a deferred %s mount's passive effects run", async (_name, strict) => {
  const previousActEnvironment = (globalThis as {IS_REACT_ACT_ENVIRONMENT?: boolean}).IS_REACT_ACT_ENVIRONMENT;
  (globalThis as {IS_REACT_ACT_ENVIRONMENT?: boolean}).IS_REACT_ACT_ENVIRONMENT = false;
  const grid = document.body.appendChild(document.createElement("div")); grid.tabIndex = 0;
  const container = document.body.appendChild(document.createElement("div")), root = createRoot(container);
  let close!: () => void;
  function Host() {
    const [open, setOpen] = useState(true); close = () => setOpen(false);
    return open ? <DataValidationPanelView {...makeProps()} onCancel={() => {close(); grid.focus();}} /> : null;
  }
  try {
    const cancelled = new Promise<void>(done => {
      const observer = new MutationObserver(() => {
        const cancel = Array.from(container.querySelectorAll("button")).find(button => button.textContent?.trim() === "Cancel");
        if (!cancel) return;
        observer.disconnect(); cancel.click(); done();
      });
      observer.observe(container, {childList: true, subtree: true});
    });
    startTransition(() => root.render(strict ? <StrictMode><Host /></StrictMode> : <Host />));
    await cancelled;
    await new Promise(done => setTimeout(done, 60));
    expect(container.querySelector('[role="complementary"]')).toBeNull();
    expect(document.activeElement).toBe(grid);
  } finally {
    root.unmount(); grid.remove(); container.remove();
    (globalThis as {IS_REACT_ACT_ENVIRONMENT?: boolean}).IS_REACT_ACT_ENVIRONMENT = previousActEnvironment;
  }
});

it.each([
  {name: "header C", sheetId: "sheet-1", drag: false, text: "$C:$C", formula: "=$C:$C"},
  {name: "quoted Sheet2 header C", sheetId: "sheet-2", drag: false, text: "$C:$C", formula: "='Data 2'!$C:$C"},
  {name: "cell drag C1:C10", sheetId: "sheet-1", drag: true, text: "$C$1:$C$10", formula: "=$C$1:$C$10"},
])("DV list source $name commits field text and saves the source range", async ({sheetId, drag, text, formula}) => {
  const session = makeSession(), editor = createWorkbookDataValidationEditor(session); editors.push(editor);
  if (sheetId === "sheet-2") expect((await session.createSheet("Data 2")).status).toBe("committed");
  const props = makeProps({}, session);
  expect(session.snapshot().workbook.sheet(sheetId).rows).toBe(100);
  props.viewModel = editor.read()!;
  props.actions = {...props.actions, referenceSourceFromText: editor.referenceSourceFromText, sourceRangeFromPick: editor.sourceRangeFromPick,
    dispatchCommand: editor.dispatchCommand, currentRevision: () => session.snapshot().workbook.revision};
  const view = render(<DataValidationPanelView {...props} />);
  fireEvent.change(kind(view), {target: {value: "range"}});
  fireEvent.click(view.getByTestId("data-validation-source-range-pick"));
  await act(async () => {
    if (drag) {
      await session.selectCell(sheetId, {row: 0, col: 2});
      await session.selectCell(sheetId, {row: 9, col: 2}, true);
    } else await session.selectHeader(sheetId, {kind: "column", index: 2});
  });
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe(text);
  expect((view.getByTestId("data-validation-source-sheet") as HTMLSelectElement).value).toBe(sheetId);
  expect(session.snapshot().referencePick).toBeNull();
  fireEvent.click(save(view));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(1));
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules?.[0].condition).toEqual({kind: "list",
    source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}});
  expect(editor.read()?.rules).toHaveLength(1);
});

it.each([
  {formula: "=$H1:H$3", text: "$H1:H$3", error: "empty"},
  {formula: "=Missing!$H$1:$H$3", text: "=Missing!$H$1:$H$3", error: "missingSheet"},
  {formula: "=#REF!", text: "#REF!", error: "deletedRange"},
  {formula: "='Sheet 2'!#REF!", text: "#REF!", error: "deletedRange"},
])("saves message-only edits for $formula and reparses only changed source text", async ({formula, text, error}) => {
  const session = makeSession();
  expect((await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    condition: {kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}},
    allowBlank: true, invalidBehavior: "reject",
  }})).status).toBe("committed");
  const view = render(<WorkbookDataValidationPanel session={session} displayLanguage="en"
    onClose={() => {}} onCancel={() => {}} onCollapse={() => {}} onNotice={() => {}} returnFocusToGrid={() => {}} />);
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe(text);
  fireEvent.click(view.getByTestId("data-validation-more-options").querySelector("button")!);
  fireEvent.change(view.getByTestId("data-validation-error-message"), {target: {value: "Choose again"}});
  fireEvent.click(save(view));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules?.[0].errorMessage).toEqual({message: "Choose again"}));
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(1);
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules?.[0].condition).toEqual({kind: "list",
    source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}});
  expect(session.snapshot().workbook.dataValidation("sheet-1", {row: 0, col: 0})?.list).toEqual({values: [], error});
  fireEvent.change(view.getByTestId("data-validation-source-range"), {target: {value: "SUM(A1)"}});
  const before = session.snapshot().workbook;
  fireEvent.click(save(view));
  expect(view.getByText("Enter a valid range for this workbook.")).toBeTruthy();
  expect(session.snapshot().workbook).toBe(before);
  fireEvent.change(view.getByTestId("data-validation-source-range"), {target: {value: "H1:H3"}});
  fireEvent.click(save(view));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules?.[0].condition).toEqual({kind: "list",
    source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 0, col: 0}}));
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(1);
  expect(session.snapshot().workbook.dataValidation("sheet-1", {row: 0, col: 0})?.list).toEqual({values: [], error: "empty"});
});

it("production suggestion saves an absolute source for target A2:A10", async () => {
  const session = makeSession();
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Header"}, {row: 0, col: 1, input: "B"}, {row: 0, col: 2, input: "C"},
    {row: 1, col: 5, input: "one"}, {row: 2, col: 5, input: "two"}, {row: 3, col: 5, input: "three"}, {row: 4, col: 5, input: "four"},
  ]});
  session.select("sheet-1", {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 9, col: 0}}]});
  const view = render(<WorkbookDataValidationPanel session={session} displayLanguage="en"
    onClose={() => {}} onCancel={() => {}} onCollapse={() => {}} onNotice={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.change(kind(view), {target: {value: "range"}});
  fireEvent.click(within(view.getByTestId("data-validation-list-suggestion")).getByRole("button", {name: "Use"}));
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("$F$2:$F$5");
  fireEvent.click(save(view));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(1));
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$F$2:$F$5"}, formulaAnchor: {row: 1, col: 0}});
  expect(session.snapshot().workbook.dataValidation("sheet-1", {row: 9, col: 0})?.list).toEqual({values: ["one", "two", "three", "four"]});
});

it.each(["SUM(H1:H3)", "Names", "H1:H3,J1", "Sheet2!H1:H3", "5", "Table1[Col]"])("production range field rejects %s without dispatching", text => {
  const session = makeSession(), before = session.snapshot().workbook;
  const view = render(<WorkbookDataValidationPanel session={session} displayLanguage="en"
    onClose={() => {}} onCancel={() => {}} onCollapse={() => {}} onNotice={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.change(kind(view), {target: {value: "range"}});
  fireEvent.change(view.getByTestId("data-validation-source-range"), {target: {value: text}});
  fireEvent.click(save(view));
  expect(view.getByText("Enter a valid range for this workbook.")).toBeTruthy();
  expect(session.snapshot().workbook).toBe(before);
  expect(before.sheet("sheet-1").dataValidationRules).toHaveLength(0);
});

it("production field displays the relative source at target A2", async () => {
  const session = makeSession();
  expect((await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], condition: {kind: "list", source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject",
  }})).status).toBe("committed");
  await session.selectCell("sheet-1", {row: 1, col: 0});
  const view = render(<WorkbookDataValidationPanel session={session} displayLanguage="en"
    onClose={() => {}} onCancel={() => {}} onCollapse={() => {}} onNotice={() => {}} returnFocusToGrid={() => {}} />);
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("H2:H4");
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(1);
});
