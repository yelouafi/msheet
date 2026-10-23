// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {StrictMode} from "react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {runAppMenuCommand} from "./workbook-toolbar-test-helpers";

// The conditional formatting panel is Draft + Save (docs/ui-shell.md): its rule form's draft takes part in the
// workspace's dirty-panel rules but only Save dispatches it.
afterEach(() => {cleanup(); localStorage.clear(); vi.restoreAllMocks();});
const sheetId = "sheet-1";
const NOTICE = "The edited object no longer exists; your unsaved change was discarded.";
const cell = (row: number, col: number) => ({activeCell: {row, col}, ranges: [{start: {row, col}, end: {row, col}}]});

async function setup() {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get: (target, key) => Reflect.get(target, key) ?? (() => {})});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 40, cols: 18}, () => {});
  await session.pasteText("9\t9\n1\t1");
  for (const [value, col] of [[5, 0], [7, 1]] as const) expect((await session.execute({kind: "conditionalFormat.create", position: "first", sheetId,
    definition: {condition: {type: "cellValue", operator: "greaterThan", value}, format: {bold: true}, ranges: [{start: {row: 0, col}, end: {row: 1, col}}]}})).status).toBe("committed");
  session.select(sheetId, cell(0, 0));
  const controller = new WorkbookInteractionController(session, () => {});
  const view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller} displayLanguage="en"
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} onError={() => {}} /></StrictMode>);
  runAppMenuCommand(view.container, "conditional-formatting");
  const panel = () => view.queryByRole("complementary", {name: "Conditional formatting"});
  await waitFor(() => expect(panel()).not.toBeNull());
  const inPanel = () => within(panel()!);
  const threshold = () => inPanel().getByRole("textbox", {name: "Threshold"}) as HTMLInputElement;
  const rules = () => session.snapshot().workbook.sheet(sheetId).conditionalFormats ?? [];
  const depth = () => session.snapshot().history.undoDepth;
  const close = () => fireEvent.click(inPanel().getByRole("button", {name: "Close inspector"}));
  const dispose = () => act(async () => {view.unmount(); controller.dispose(); session.dispose();});
  return {session, view, panel, inPanel, threshold, rules, depth, close, dispose};
}

it("shows its worksheet, and the captured selection scope, as the target line", async () => {
  const {view, inPanel, dispose} = await setup();
  try {
    expect(inPanel().getByTestId("panel-target").textContent).toBe("Rules for Sheet1");
    fireEvent.change(inPanel().getByRole("combobox", {name: "Show formatting rules for"}), {target: {value: "selection"}});
    expect(view.getByTestId("panel-target").textContent).toBe("Rules for A1 · Sheet1");
  } finally {await dispose();}
});

it("closes at once when a rule form was opened but not changed", async () => {
  const {inPanel, panel, close, dispose} = await setup();
  try {
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
    close();
    await waitFor(() => expect(panel()).toBeNull());
  } finally {await dispose();}
});

it("blocks a close while the rule form holds an invalid draft, dispatching nothing, until Revert", async () => {
  const {session, view, panel, inPanel, threshold, close, dispose} = await setup();
  try {
    const document = session.snapshot().workbook.document();
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
    fireEvent.change(threshold(), {target: {value: "abc"}});
    close();
    await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
    expect(panel()).not.toBeNull();
    expect(threshold().value).toBe("abc");
    expect(session.snapshot().workbook.document()).toEqual(document);
    fireEvent.click(within(view.getByTestId("panel-draft-blocked")).getByRole("button", {name: "Revert"}));
    await waitFor(() => expect(panel()).toBeNull());
    expect(session.snapshot().workbook.document()).toEqual(document);
  } finally {await dispose();}
});

it("never commits a valid draft on a switch: the switch waits for Save, which commits once and then proceeds", async () => {
  const {session, view, panel, inPanel, threshold, rules, depth, close, dispose} = await setup();
  try {
    const before = depth();
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
    fireEvent.change(threshold(), {target: {value: "6"}});
    close();
    await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
    expect(rules().map(rule => rule.condition)).toEqual([
      {type: "cellValue", operator: "greaterThan", value: 7}, {type: "cellValue", operator: "greaterThan", value: 5}]);
    expect(depth()).toBe(before);
    fireEvent.click(inPanel().getByRole("button", {name: "Save rule"}));
    await waitFor(() => expect(panel()).toBeNull());
    expect(rules().map(rule => rule.condition)).toEqual([
      {type: "cellValue", operator: "greaterThan", value: 7}, {type: "cellValue", operator: "greaterThan", value: 6}]);
    expect(depth()).toBe(before + 1);
    expect(session.snapshot().workbook.sheet(sheetId).conditionalFormats).toHaveLength(2);
  } finally {await dispose();}
});

it("saving an edited rule without changes adds no history entry", async () => {
  const {session, inPanel, depth, dispose} = await setup();
  try {
    const before = depth(), document = session.snapshot().workbook.document();
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
    fireEvent.click(inPanel().getByRole("button", {name: "Save rule"}));
    await waitFor(() => expect(inPanel().queryByTestId("conditional-format-rule-form")).toBeNull());
    expect(depth()).toBe(before);
    expect(session.snapshot().workbook.document()).toEqual(document);
  } finally {await dispose();}
});

it("keeps the selection scope's rules while a rule form is open, and follows the selection again once it closes", async () => {
  const {session, view, inPanel, dispose} = await setup();
  try {
    fireEvent.change(inPanel().getByRole("combobox", {name: "Show formatting rules for"}), {target: {value: "selection"}});
    const listed = () => inPanel().getAllByRole("button", {name: /^Edit rule/}).map(button => button.getAttribute("aria-label"));
    expect(listed()).toEqual(["Edit rule Greater than 5"]);
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
    act(() => {session.select(sheetId, cell(0, 1));});
    expect(listed()).toEqual(["Edit rule Greater than 5"]);
    expect(view.getByTestId("panel-target").textContent).toBe("Rules for A1 · Sheet1");
    fireEvent.click(inPanel().getByRole("button", {name: "Cancel edit"}));
    await waitFor(() => expect(listed()).toEqual(["Edit rule Greater than 7"]));
    expect(view.getByTestId("panel-target").textContent).toBe("Rules for B1 · Sheet1");
  } finally {await dispose();}
});

it("shows a notice and discards the draft when the edited rule is removed", async () => {
  const {session, inPanel, threshold, rules, dispose} = await setup();
  try {
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
    fireEvent.change(threshold(), {target: {value: "6"}});
    const ruleId = rules().find(rule => rule.condition.type === "cellValue" && rule.condition.value === 5)!.id;
    await act(async () => {expect((await session.execute({kind: "conditionalFormat.remove", sheetId, ruleIds: [ruleId]})).status).toBe("committed");});
    await waitFor(() => expect(inPanel().queryByTestId("conditional-format-rule-form")).toBeNull());
    expect(inPanel().getByRole("status").textContent).toBe(NOTICE);
    expect(rules().map(rule => rule.condition)).toEqual([{type: "cellValue", operator: "greaterThan", value: 7}]);
  } finally {await dispose();}
});

it("closes with a notice when its worksheet is deleted while the form holds a draft", async () => {
  const {session, view, panel, inPanel, threshold, dispose} = await setup();
  try {
    await act(async () => {await session.createSheet("Other");});
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
    fireEvent.change(threshold(), {target: {value: "6"}});
    await act(async () => {expect((await session.execute({kind: "sheet.delete", sheetId})).status).toBe("committed");});
    await waitFor(() => expect(panel()).toBeNull());
    expect(within(view.getByTestId("inspector-notice")).getByTestId("workbook-message-text").textContent).toBe(NOTICE);
  } finally {await dispose();}
});

it("saves an edited rule onto the range a structural edit moved it to, with exact undo and redo", async () => {
  const {session, inPanel, threshold, rules, dispose} = await setup();
  try {
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
    fireEvent.change(threshold(), {target: {value: "6"}});
    await act(async () => {expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");});
    const applyTo = inPanel().getByRole("textbox", {name: "Apply to range"}) as HTMLInputElement;
    await waitFor(() => expect(applyTo.value).toBe("A2:A3"));
    const before = session.snapshot().workbook.document();
    fireEvent.click(inPanel().getByRole("button", {name: "Save rule"}));
    await waitFor(() => expect(inPanel().queryByTestId("conditional-format-rule-form")).toBeNull());
    const edited = rules().find(rule => rule.condition.type === "cellValue" && rule.condition.value === 6)!;
    expect(edited.ranges).toEqual([{start: {row: 1, col: 0}, end: {row: 2, col: 0}}]);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before);
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {await dispose();}
});

it.each([["another rule", "Edit rule Greater than 7"], ["the same rule", "Edit rule Greater than 5"], ["a new rule", "New rule"]])(
  "opening %s while the form holds a draft waits for Save or Revert instead of replacing it", async (_name, label) => {
    const {session, view, inPanel, threshold, depth, dispose} = await setup();
    try {
      const before = depth();
      fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
      fireEvent.change(threshold(), {target: {value: "6"}});
      fireEvent.click(inPanel().getByRole("button", {name: label}));
      expect(view.getByTestId("panel-draft-blocked").textContent).toBe("Save or revert to continue.Revert");
      expect(threshold().value).toBe("6");
      expect(inPanel().getByRole("button", {name: "Save rule"})).toBeTruthy();
      expect(depth()).toBe(before);
      expect(session.snapshot().workbook.sheet(sheetId).conditionalFormats).toHaveLength(2);
    } finally {await dispose();}
  });

it("keeps a blocked close waiting when another rule is opened, then Escape reverts the draft and lets the close proceed", async () => {
  const {session, view, panel, inPanel, threshold, depth, close, dispose} = await setup();
  try {
    const before = depth(), document = session.snapshot().workbook.document();
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
    fireEvent.change(threshold(), {target: {value: "6"}});
    close();
    await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 7"}));
    expect(panel()).not.toBeNull();
    expect(threshold().value).toBe("6");
    fireEvent.keyDown(threshold(), {key: "Escape"});
    await waitFor(() => expect(panel()).toBeNull());
    expect(depth()).toBe(before);
    expect(session.snapshot().workbook.document()).toEqual(document);
  } finally {await dispose();}
});

it("freezes the selection scope at the selection current when the form opened", async () => {
  const {session, view, inPanel, dispose} = await setup();
  try {
    act(() => {session.select(sheetId, cell(0, 1));});
    fireEvent.click(inPanel().getByRole("button", {name: "Edit rule Greater than 5"}));
    fireEvent.change(inPanel().getByRole("combobox", {name: "Show formatting rules for"}), {target: {value: "selection"}});
    expect(view.getByTestId("panel-target").textContent).toBe("Rules for B1 · Sheet1");
    expect(inPanel().getAllByRole("button", {name: /^Edit rule/}).map(button => button.getAttribute("aria-label"))).toEqual(["Edit rule Greater than 7"]);
  } finally {await dispose();}
});
