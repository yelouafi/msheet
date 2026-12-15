// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {StrictMode} from "react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {contextSubmenu, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";

// Data validation is a Draft + Save inspector panel (docs/ui-shell.md) on a captured "Applies to" target.
afterEach(() => {cleanup(); localStorage.clear(); vi.restoreAllMocks();});
const sheetId = "sheet-1";
const range = (top: number, left: number, bottom: number, right: number) => ({activeCell: {row: top, col: left}, ranges: [{start: {row: top, col: left}, end: {row: bottom, col: right}}]});

async function setup() {
  mockGridLayout();
  const session = createWorkbookSession({rows: 40, cols: 18}, () => {});
  // A Status column C2:C5 in the table A1:C5, and a list of statuses past a blank column in E2:E4.
  await session.pasteText("Id\tName\tStatus\t\tStatuses\n1\tAda\t\t\tOpen\n2\tLin\t\t\tClosed\n3\tBo\t\t\tHold\n4\tCy");
  session.select(sheetId, range(1, 2, 4, 2));
  const controller = new WorkbookInteractionController(session, () => {});
  const view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller} displayLanguage="en"
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} onError={() => {}} /></StrictMode>);
  const panel = () => view.queryByRole("complementary", {name: "Data validation"});
  const inPanel = () => within(panel()!);
  const open = async () => {runAppMenuCommand(view.container, "data-validation"); await waitFor(() => expect(panel()).not.toBeNull());};
  const kind = () => inPanel().getByTestId("data-validation-source-kind") as HTMLSelectElement;
  const save = () => inPanel().getByRole("button", {name: "Save"}) as HTMLButtonElement;
  const rules = () => session.snapshot().workbook.sheet(sheetId).dataValidationRules ?? [];
  const dispose = () => act(async () => {view.unmount(); controller.dispose(); session.dispose();});
  return {session, view, panel, inPanel, open, kind, save, rules, dispose};
}

it("opens from the Data menu on the selection, at Any value, with focus on its first field", async () => {
  const {view, inPanel, open, kind, save, dispose} = await setup();
  try {
    await open();
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to C2:C5 · Sheet1");
    expect(kind().value).toBe("any");
    expect(save().disabled).toBe(true);
    await waitFor(() => expect(document.activeElement).toBe(kind()));
    expect(view.queryAllByRole("dialog")).toHaveLength(0);
  } finally {await dispose();}
});

it("labels a column header target D:D and saves whole-column validation", async () => {
  const {session, inPanel, open, kind, save, rules, dispose} = await setup();
  try {
    await act(async () => {await session.selectHeader(sheetId, {kind: "column", index: 3});});
    await open();
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to D:D · Sheet1");
    fireEvent.change(kind(), {target: {value: "checkbox"}});
    fireEvent.click(save());
    await waitFor(() => expect(rules()).toHaveLength(1));
    expect(rules()[0].ranges).toEqual([{start: {row: 0, col: 3}, end: {row: 1048575, col: 3}}]);
  } finally {await dispose();}
});

it("opens from the cell context menu on the right-clicked selection", async () => {
  const {view, panel, inPanel, dispose} = await setup();
  try {
    fireEvent.contextMenu(view.getByTestId("workbook-grid"), {clientX: 60 + 2 * 100, clientY: 34 + 2 * 24});
    const menu = await within(document.body).findByRole("menu", {name: "Cell actions"});
    const item = within(contextSubmenu(menu, "Data tools")).getByRole("menuitem", {name: "Data validation…"});
    expect(item.getAttribute("data-testid")).toBe("workbook-context-dataValidation");
    fireEvent.click(item);
    await waitFor(() => expect(panel()).not.toBeNull());
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to C2:C5 · Sheet1");
    await waitFor(() => expect(view.queryByTestId("workbook-context-menu")).toBeNull());
  } finally {await dispose();}
});

it("saves only to the captured target, stays open, and Cancel discards a draft", async () => {
  const {session, panel, inPanel, open, kind, save, rules, dispose} = await setup();
  try {
    await open();
    const before = session.snapshot();
    fireEvent.change(kind(), {target: {value: "checkbox"}});
    // Moving the grid selection never retargets the panel.
    act(() => session.select(sheetId, range(8, 6, 9, 6)));
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to C2:C5 · Sheet1");
    fireEvent.click(save());
    await waitFor(() => expect(rules().map(rule => rule.ranges)).toEqual([[{start: {row: 1, col: 2}, end: {row: 4, col: 2}}]]));
    expect(rules()[0].condition).toEqual({kind: "boolean"});
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await waitFor(() => expect(save().disabled).toBe(true));
    expect(kind().value).toBe("checkbox");
    fireEvent.change(kind(), {target: {value: "any"}});
    fireEvent.click(inPanel().getByRole("button", {name: "Cancel"}));
    await waitFor(() => expect(panel()).toBeNull());
    expect(rules()).toHaveLength(1);
    expect(document.activeElement).toBe(within(document.body).getByTestId("workbook-grid"));
  } finally {await dispose();}
});

it("re-captures the target with Use current selection and saves there", async () => {
  const {session, inPanel, open, kind, save, rules, dispose} = await setup();
  try {
    await open();
    fireEvent.change(kind(), {target: {value: "checkbox"}});
    act(() => session.select(sheetId, range(8, 6, 9, 6)));
    fireEvent.click(inPanel().getByRole("button", {name: "Use current selection"}));
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to G9:G10 · Sheet1");
    expect(kind().value).toBe("checkbox");
    fireEvent.click(save());
    await waitFor(() => expect(rules().map(rule => rule.ranges)).toEqual([[{start: {row: 8, col: 6}, end: {row: 9, col: 6}}]]));
  } finally {await dispose();}
});

it("offers the nearby list column without filling the source in", async () => {
  const {inPanel, open, kind, save, rules, dispose} = await setup();
  try {
    await open();
    fireEvent.change(kind(), {target: {value: "range"}});
    expect((inPanel().getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("");
    const suggestion = inPanel().getByTestId("data-validation-list-suggestion");
    expect(suggestion.textContent).toContain("Suggested source: $E$2:$E$4");
    fireEvent.click(within(suggestion).getByRole("button", {name: "Use"}));
    expect((inPanel().getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("$E$2:$E$4");
    fireEvent.click(save());
    await waitFor(() => expect(rules()[0]?.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$E$2:$E$4"}, formulaAnchor: {row: 1, col: 2}}));
  } finally {await dispose();}
});

it("keeps messages under More options", async () => {
  const {inPanel, open, kind, save, rules, dispose} = await setup();
  try {
    await open();
    fireEvent.change(kind(), {target: {value: "literal"}});
    fireEvent.change(inPanel().getByTestId("data-validation-values-input"), {target: {value: "Yes\nNo"}});
    expect(inPanel().queryByTestId("data-validation-input-message")).toBeNull();
    fireEvent.click(inPanel().getByRole("button", {name: "More options"}));
    fireEvent.change(inPanel().getByTestId("data-validation-input-message"), {target: {value: "Yes or no"}});
    fireEvent.change(inPanel().getByTestId("data-validation-invalid-behavior"), {target: {value: "warn"}});
    fireEvent.click(save());
    await waitFor(() => expect(rules()[0]).toMatchObject({inputMessage: {message: "Yes or no"}, invalidBehavior: "warn",
      condition: {kind: "list", source: {kind: "literal", values: ["Yes", "No"]}}}));
  } finally {await dispose();}
});

it("blocks a switch while dirty: Data validation again waits, Revert lets it through", async () => {
  const {session, view, inPanel, open, kind, dispose} = await setup();
  try {
    await open();
    fireEvent.change(kind(), {target: {value: "checkbox"}});
    act(() => session.select(sheetId, range(8, 6, 8, 6)));
    runAppMenuCommand(view.container, "data-validation");
    await waitFor(() => expect(view.getByTestId("panel-draft-blocked").textContent).toBe("Save or revert to continue.Revert"));
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to C2:C5 · Sheet1");
    expect(kind().value).toBe("checkbox");
    fireEvent.click(within(view.getByTestId("panel-draft-blocked")).getByRole("button", {name: "Revert"}));
    await waitFor(() => expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to G9 · Sheet1"));
    expect(kind().value).toBe("any");
  } finally {await dispose();}
});

it("rejects a save after a row is inserted while dirty, shows the moved target and a notice, then saves there", async () => {
  const {session, view, inPanel, open, kind, save, rules, dispose} = await setup();
  try {
    await open();
    fireEvent.change(kind(), {target: {value: "checkbox"}});
    await act(async () => {expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");});
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to C3:C6 · Sheet1");
    fireEvent.click(save());
    await waitFor(() => expect(within(view.getByTestId("inspector-notice")).getByTestId("workbook-message-text").textContent)
      .toBe("The workbook changed. Check “Applies to” and save again."));
    expect(rules()).toHaveLength(0);
    expect(kind().value).toBe("checkbox");
    fireEvent.click(save());
    await waitFor(() => expect(rules().map(rule => rule.ranges)).toEqual([[{start: {row: 2, col: 2}, end: {row: 5, col: 2}}]]));
  } finally {await dispose();}
});

it("rejects a save after an undo while dirty and keeps the draft", async () => {
  const {session, view, open, kind, save, rules, dispose} = await setup();
  try {
    await open();
    fireEvent.change(kind(), {target: {value: "checkbox"}});
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    fireEvent.click(save());
    await waitFor(() => expect(view.getByTestId("inspector-notice")).toBeTruthy());
    expect(rules()).toHaveLength(0);
    expect(kind().value).toBe("checkbox");
  } finally {await dispose();}
});

it("keeps the draft as #REF! when its worksheet is deleted, until Use current selection re-captures", async () => {
  const {session, view, panel, inPanel, open, kind, save, dispose} = await setup();
  try {
    await act(async () => {await session.createSheet("Other");});
    act(() => {session.activateSheet(sheetId); session.select(sheetId, range(1, 2, 4, 2));});
    await open();
    fireEvent.change(kind(), {target: {value: "checkbox"}});
    await act(async () => {expect((await session.execute({kind: "sheet.delete", sheetId})).status).toBe("committed");});
    await waitFor(() => expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to #REF!"));
    expect(panel()).not.toBeNull();
    expect(view.queryByTestId("inspector-notice")).toBeNull();
    expect(kind().value).toBe("checkbox");
    expect(save().disabled).toBe(true);
    act(() => session.select(session.snapshot().activeSheetId, range(0, 0, 1, 0)));
    fireEvent.click(inPanel().getByRole("button", {name: "Use current selection"}));
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to A1:A2 · Other");
    expect(kind().value).toBe("checkbox");
    expect(save().disabled).toBe(false);
  } finally {await dispose();}
});

it("shows a deleted range as #REF! and resolves it again when an undo restores it", async () => {
  const {session, inPanel, open, kind, save, rules, dispose} = await setup();
  try {
    await open();
    fireEvent.change(kind(), {target: {value: "checkbox"}});
    await act(async () => {expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 1, count: 4})).status).toBe("committed");});
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to #REF!");
    expect(save().disabled).toBe(true);
    await act(async () => {await session.undo();});
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Applies to C2:C5 · Sheet1");
    expect(kind().value).toBe("checkbox");
    fireEvent.click(save());
    // The draft was edited before the deletion: the first save shows the notice, the next one saves.
    await waitFor(() => expect(within(document.body).getByTestId("inspector-notice")).toBeTruthy());
    fireEvent.click(save());
    await waitFor(() => expect(rules().map(rule => rule.ranges)).toEqual([[{start: {row: 1, col: 2}, end: {row: 4, col: 2}}]]));
  } finally {await dispose();}
});

it("clears validation on part of the target with Any value when the active cell has none", async () => {
  const {session, open, kind, save, rules, dispose} = await setup();
  try {
    await act(async () => {expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 2, col: 2}, end: {row: 7, col: 2}}],
      condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");});
    act(() => session.select(sheetId, range(1, 2, 4, 2)));
    const before = session.snapshot().workbook.document();
    await open();
    expect(kind().value).toBe("any");
    expect(save().disabled).toBe(true);
    fireEvent.change(kind(), {target: {value: "checkbox"}});
    fireEvent.change(kind(), {target: {value: "any"}});
    expect(save().disabled).toBe(false);
    fireEvent.click(save());
    await waitFor(() => expect(rules().map(rule => rule.ranges)).toEqual([[{start: {row: 5, col: 2}, end: {row: 7, col: 2}}]]));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {await dispose();}
});

it("creates, reopens and clears a real rule with exact undo", async () => {
  const {session, inPanel, open, kind, save, rules, dispose} = await setup();
  try {
    await open();
    fireEvent.change(kind(), {target: {value: "literal"}});
    fireEvent.change(inPanel().getByTestId("data-validation-values-input"), {target: {value: "Red\nBlue"}});
    fireEvent.click(save());
    await waitFor(() => expect(session.snapshot().workbook.dataValidation(sheetId, {row: 1, col: 2})?.list).toEqual({values: ["Red", "Blue"]}));
    await act(async () => {expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "Wrong"}]})).status).toBe("rejected");});
    const before = session.snapshot().workbook.document();
    await open();
    expect((inPanel().getByTestId("data-validation-values-input") as HTMLTextAreaElement).value).toBe("Red\nBlue");
    fireEvent.change(kind(), {target: {value: "any"}});
    fireEvent.click(save());
    await waitFor(() => expect(rules()).toHaveLength(0));
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {await dispose();}
});

it("gives Escape to the command finder opened over an active source pick, keeping the pick, its preview and the draft", async () => {
  const {session, view, inPanel, open, kind, dispose} = await setup();
  try {
    await open();
    fireEvent.change(kind(), {target: {value: "range"}});
    fireEvent.click(inPanel().getByTestId("data-validation-source-range-pick"));
    act(() => session.select(sheetId, range(1, 4, 3, 4)));
    const source = () => inPanel().getByTestId("data-validation-source-range") as HTMLInputElement;
    expect(source().value).toBe("E2:E4");
    fireEvent.click(view.getByTestId("workbook-command-finder-open"));
    await act(() => new Promise<void>(done => requestAnimationFrame(() => done())));
    fireEvent.keyDown(view.getByTestId("command-finder-input"), {key: "Escape"});
    expect(view.queryByRole("dialog", {name: "Command finder"})).toBeNull();
    expect(source().getAttribute("data-picking")).toBe("true");
    expect(session.snapshot().referencePick).not.toBeNull();
    expect(source().value).toBe("E2:E4");
    expect(kind().value).toBe("range");
  } finally {await dispose();}
});
