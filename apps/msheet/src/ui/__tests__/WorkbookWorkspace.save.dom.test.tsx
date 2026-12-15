// @vitest-environment jsdom
// File > Save (mod+S): the workbook autosaves in this browser; Save commits an active cell edit, waits for the host's
// save and confirms in the message area. mod+S never reaches the browser's "Save page".
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import type {ComponentProps} from "react";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {appMenuItem, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Save tests must not load the legacy store.");});

let session: WorkbookSession, controller: WorkbookInteractionController;
beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10}, () => {}); controller = new WorkbookInteractionController(session, () => {});});
afterEach(() => {cleanup(); controller.dispose(); session.dispose(); vi.useRealTimers(); vi.restoreAllMocks(); localStorage.clear();});

type Props = Partial<ComponentProps<typeof WorkbookWorkspace>>;
const element = (props: Props = {}) => <WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}}
  onSaveCopy={async () => {}} onDisplayLanguageChange={() => {}} persistenceState="saved"
  viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} {...props} />;
const settle = () => act(async () => {});
const a1 = () => session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input;
const confirmations = () => document.querySelectorAll('[data-testid="workbook-save-confirmation"]');
const ctrlS = {key: "s", ctrlKey: true}, cmdS = {key: "s", metaKey: true};

it("lists Save with its mod+S chord directly above Save as in the File menu and in the command finder", async () => {
  const onSave = vi.fn(async () => true), view = render(element({onSave}));
  const save = appMenuItem(view.container, "file-save");
  const fileItems = Array.from(save.closest('[role="menu"]')!.querySelectorAll("[data-command-id]")).map(item => item.getAttribute("data-command-id"));
  expect(fileItems.indexOf("file-save-as") - fileItems.indexOf("file-save")).toBe(1);
  expect([save.textContent, save.querySelector("kbd")?.textContent]).toEqual(["SaveCtrl+S", "Ctrl+S"]);
  // Save has the floppy; Save as a file-download icon.
  const icons = (id: string) => Array.from(document.querySelector(`[data-command-id="${id}"]`)!.querySelectorAll("svg")).map(svg => svg.getAttribute("class"));
  expect([icons("file-save"), icons("file-save-as")]).toEqual([["tabler-icon tabler-icon-device-floppy pointer-events-none shrink-0"], ["tabler-icon tabler-icon-file-download pointer-events-none shrink-0"]]);
  fireEvent.click(save); await settle();
  expect(onSave).toHaveBeenCalledOnce();
  expect(Array.from(confirmations()).map(item => item.textContent)).toEqual(["All changes are saved in this browser."]);
  fireEvent.click(view.getByTestId("workbook-command-finder-open"));
  const finder = within(document.body).getByRole("dialog", {name: "Command finder"});
  fireEvent.change(within(finder).getByTestId("command-finder-input"), {target: {value: "save"}});
  expect(finder.querySelector('[role="option"][data-command-id="file-save"] kbd')?.textContent).toBe("Ctrl+S");
});

it("commits the active cell edit, keeping the selection, before saving and confirming", async () => {
  const seen: (string | undefined)[] = [];
  const onSave = vi.fn(async () => {seen.push(a1()); return true;}), view = render(element({onSave}));
  act(() => {session.beginEdit("42");});
  const editor = within(view.getByTestId("workbook-grid")).getByLabelText("Cell editor");
  expect(fireEvent.keyDown(editor, cmdS)).toBe(false);
  await waitFor(() => expect(confirmations()).toHaveLength(1));
  expect(seen).toEqual(["42"]);
  expect(session.snapshot().editing).toBeNull();
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  expect(view.getByTestId("workbook-message-area").dataset.tier).toBe("confirmation");
});

it("stays in edit mode with the validation feedback and saves nothing when the commit is rejected", async () => {
  await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["A"]}}}});
  const onSave = vi.fn(async () => true), view = render(element({onSave}));
  act(() => {session.beginEdit("B");});
  const editor = within(view.getByTestId("workbook-grid")).getByLabelText("Cell editor");
  expect(fireEvent.keyDown(editor, ctrlS)).toBe(false); await settle(); await settle();
  expect(session.snapshot().editing?.input).toBe("B");
  expect(a1()).toBeUndefined();
  expect(view.getByTestId("workbook-validation-feedback")).toBeTruthy();
  expect(onSave).not.toHaveBeenCalled();
  expect(confirmations()).toHaveLength(0);
});

it("confirms only when the host reports everything saved, and a repeated Save restarts the confirmation", async () => {
  vi.useFakeTimers({shouldAdvanceTime: true});
  let saved = false;
  const onSave = vi.fn(async () => saved), view = render(element({onSave}));
  const grid = view.getByTestId("workbook-grid");
  act(() => grid.focus());
  expect(fireEvent.keyDown(grid, ctrlS)).toBe(false); await settle();
  expect(onSave).toHaveBeenCalledTimes(1);
  expect(confirmations()).toHaveLength(0);
  expect(view.queryByTestId("workbook-message-area")).toBeNull();
  saved = true;
  fireEvent.keyDown(grid, cmdS); await settle();
  expect(confirmations()).toHaveLength(1);
  act(() => {vi.advanceTimersByTime(4_000);});
  fireEvent.keyDown(grid, ctrlS); await settle();
  // 6 s after the first confirmation, 2 s after the second: still shown, once.
  act(() => {vi.advanceTimersByTime(2_000);});
  expect(confirmations()).toHaveLength(1);
  act(() => {vi.advanceTimersByTime(3_100);});
  expect(confirmations()).toHaveLength(0);
  // A later Save that is not confirmed removes nothing new and shows nothing.
  saved = false;
  fireEvent.keyDown(grid, ctrlS); await settle();
  expect(onSave).toHaveBeenCalledTimes(4);
  expect(confirmations()).toHaveLength(0);
});

it("cancels mod+S in the workbook-name field and saves; with a modal or panel open it only cancels it", async () => {
  const onSave = vi.fn(async () => true), view = render(element({onSave}));
  fireEvent.click(view.getByTestId("workbook-name"));
  const name = view.getByTestId("workbook-name-input");
  expect(fireEvent.keyDown(name, ctrlS)).toBe(false); await settle();
  expect(onSave).toHaveBeenCalledTimes(1);
  fireEvent.keyDown(name, {key: "Escape"});
  fireEvent.click(view.getByTestId("workbook-save-confirmation").querySelector("button")!);
  // Settings is a modal: the key is cancelled and nothing is saved.
  runAppMenuCommand(view.container, "settings");
  const settings = await within(document.body).findByRole("dialog");
  expect(fireEvent.keyDown(settings, cmdS)).toBe(false); await settle();
  expect(onSave).toHaveBeenCalledTimes(1);
  expect(within(document.body).getAllByRole("dialog")).toHaveLength(1);
  fireEvent.keyDown(settings, {key: "Escape"});
  await waitFor(() => expect(within(document.body).queryAllByRole("dialog")).toHaveLength(0));
  // An inspector panel (conditional formatting) is open: cancelled, nothing saved.
  runAppMenuCommand(view.container, "conditional-formatting");
  await view.findByTestId("workbook-conditional-format-panel");
  expect(fireEvent.keyDown(view.getByTestId("workbook-grid"), ctrlS)).toBe(false); await settle();
  expect(onSave).toHaveBeenCalledTimes(1);
  expect(confirmations()).toHaveLength(0);
});

it("cancels mod+S without a host Save and leaves Shift+mod+S to Save as", async () => {
  const onSaveCopy = vi.fn(async () => {}), view = render(element({onSaveCopy}));
  expect(view.container.querySelector('[data-command-id="file-save"]')).toBeNull();
  const grid = view.getByTestId("workbook-grid");
  act(() => grid.focus());
  expect(fireEvent.keyDown(grid, ctrlS)).toBe(false); await settle();
  expect(confirmations()).toHaveLength(0);
  expect(fireEvent.keyDown(grid, {key: "S", ctrlKey: true, shiftKey: true})).toBe(false);
  expect(await view.findByRole("dialog", {name: "Save a copy to your computer"})).toBeTruthy();
  expect(onSaveCopy).not.toHaveBeenCalled();
});

it("commits a changed workbook-name draft before saving; a rejected name keeps the field open with its error", async () => {
  const names: (string | null | undefined)[] = [];
  const onSave = vi.fn(async () => {names.push(session.snapshot().workbook.settings.workbookName); return true;}), view = render(element({onSave}));
  fireEvent.click(view.getByTestId("workbook-name"));
  fireEvent.change(view.getByTestId("workbook-name-input"), {target: {value: " Budget "}});
  expect(fireEvent.keyDown(view.getByTestId("workbook-name-input"), ctrlS)).toBe(false);
  await waitFor(() => expect(confirmations()).toHaveLength(1));
  expect(names).toEqual(["Budget"]);
  expect(view.queryByTestId("workbook-name-input")).toBeNull();
  expect(view.getByTestId("workbook-name").textContent).toBe("Budget");
  fireEvent.click(view.getByTestId("workbook-save-confirmation").querySelector("button")!);
  // "Sheet1" conflicts with a sheet name: the session rejects it.
  fireEvent.click(view.getByTestId("workbook-name"));
  fireEvent.change(view.getByTestId("workbook-name-input"), {target: {value: "Sheet1"}});
  expect(fireEvent.keyDown(view.getByTestId("workbook-name-input"), cmdS)).toBe(false);
  await waitFor(() => expect(view.getByRole("alert").textContent).toContain("conflicts"));
  await settle();
  expect((view.getByTestId("workbook-name-input") as HTMLInputElement).value).toBe("Sheet1");
  expect(session.snapshot().workbook.settings.workbookName).toBe("Budget");
  expect(onSave).toHaveBeenCalledTimes(1);
  expect(confirmations()).toHaveLength(0);
});

it.each(["cell editor", "formula bar"] as const)("returns focus to the grid after Save ends an edit in the %s, so typing starts a new edit", async where => {
  const user = userEvent.setup(), onError = vi.fn();
  const view = render(element({onSave: async () => true, onError}));
  const grid = view.getByTestId("workbook-grid");
  if (where === "cell editor") {act(() => grid.focus()); await user.keyboard("12");}
  else {await user.click(view.getByRole("textbox", {name: "Formula bar"})); await user.keyboard("12");}
  expect(session.snapshot().editing?.input).toBe("12");
  await user.keyboard("{Control>}s{/Control}");
  await waitFor(() => expect(confirmations()).toHaveLength(1));
  expect(a1()).toBe("12");
  expect(document.activeElement).toBe(grid);
  await user.keyboard("7");
  expect(session.snapshot().editing?.input).toBe("7");
  expect(onError).not.toHaveBeenCalled();
});

it("handles a malformed formula as Enter does: committed with its error value, then confirmed", async () => {
  const view = render(element({onSave: async () => true}));
  act(() => {session.beginEdit("=1+");});
  fireEvent.keyDown(within(view.getByTestId("workbook-grid")).getByLabelText("Cell editor"), {key: "Enter"});
  await waitFor(() => expect(session.snapshot().editing).toBeNull());
  const entered = session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0});
  expect(entered).toMatchObject({input: "=1+", value: {kind: "error", type: "#NAME?"}});
  act(() => {session.goTo("B1"); session.beginEdit("=1+");});
  fireEvent.keyDown(within(view.getByTestId("workbook-grid")).getByLabelText("Cell editor"), ctrlS);
  await waitFor(() => expect(confirmations()).toHaveLength(1));
  expect(session.snapshot().editing).toBeNull();
  const saved = session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1});
  expect({input: saved?.input, value: saved?.value}).toEqual({input: entered?.input, value: entered?.value});
});

it("shows the confirmation at once over a sticky warning, and drops it when a command commits or the save state leaves saved", async () => {
  const fileNotice = {fileName: "Report.xlsx", operation: "open" as const, diagnostics: [{code: "tables-and-filters", message: "One filter exported."}]};
  const onSave = vi.fn(async () => true), view = render(element({onSave, fileNotice}));
  const area = () => view.queryByTestId("workbook-message-area");
  expect(area()?.dataset.tier).toBe("warning");
  const grid = view.getByTestId("workbook-grid");
  act(() => grid.focus());
  fireEvent.keyDown(grid, ctrlS); await settle();
  expect(area()?.dataset.tier).toBe("confirmation");
  expect(view.getByTestId("workbook-save-confirmation").textContent).toContain("All changes are saved in this browser.");
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}]});});
  expect(confirmations()).toHaveLength(0);
  expect(area()?.dataset.tier).toBe("warning");
  expect(view.queryByTestId("workbook-message-area-queued")).toBeNull();
  fireEvent.keyDown(grid, ctrlS); await settle();
  expect(confirmations()).toHaveLength(1);
  view.rerender(element({onSave, fileNotice, persistenceState: "saving"}));
  expect(confirmations()).toHaveLength(0);
  view.rerender(element({onSave, fileNotice, persistenceState: "saved"}));
  expect(confirmations()).toHaveLength(0);
  expect(view.queryByTestId("workbook-message-area-queued")).toBeNull();
  // Undo changes the workbook too.
  fireEvent.keyDown(grid, ctrlS); await settle();
  expect(confirmations()).toHaveLength(1);
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})).toBeUndefined();
  expect(confirmations()).toHaveLength(0);
  // Dismissing the warning reveals nothing late.
  fireEvent.click(within(view.getByTestId("workbook-file-warnings")).getByRole("button", {name: "Dismiss notification"}));
  expect(area()).toBeNull();
});

it("cancels mod+S in the capture phase even when the editor or a modal stops the key's propagation", async () => {
  const onSave = vi.fn(async () => true), view = render(element({onSave}));
  act(() => {session.beginEdit("5");});
  const editor = within(view.getByTestId("workbook-grid")).getByLabelText("Cell editor");
  editor.addEventListener("keydown", event => event.stopPropagation());
  expect(fireEvent.keyDown(editor, ctrlS)).toBe(false);
  await waitFor(() => expect(confirmations()).toHaveLength(1));
  expect(a1()).toBe("5");
  runAppMenuCommand(view.container, "settings");
  const settings = await within(document.body).findByRole("dialog");
  settings.addEventListener("keydown", event => event.stopPropagation(), true);
  expect(fireEvent.keyDown(settings, cmdS)).toBe(false); await settle();
  expect(onSave).toHaveBeenCalledTimes(1);
});

it("drops the confirmation while a later command is still running, before it changes the workbook", async () => {
  const releases: (() => void)[] = [];
  let hold = false;
  const executor: PivotComputationExecutor = {execute(input, options) {
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    const gate = hold ? new Promise<void>(resolve => releases.push(resolve)) : Promise.resolve();
    return {result: Promise.all([execution.result, gate]).then(([output]) => output), get allocatedCells() {return execution.allocatedCells;}, cancel() {execution.cancel();}};
  }};
  controller.dispose(); session.dispose();
  session = createWorkbookSession({rows: 20, cols: 12, pivotComputationExecutor: executor}, () => {}); controller = new WorkbookInteractionController(session, () => {});
  await session.execute({kind: "sheet.create", name: "Report"});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}});
  const view = render(element({onSave: async () => true})), grid = view.getByTestId("workbook-grid");
  act(() => grid.focus());
  fireEvent.keyDown(grid, ctrlS); await settle();
  expect(confirmations()).toHaveLength(1);
  const revision = session.snapshot().workbook.revision;
  hold = true;
  let refresh: Promise<unknown> | undefined;
  act(() => {refresh = session.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});});
  await waitFor(() => expect(releases).toHaveLength(1));
  expect([session.snapshot().pendingCommandCount, session.snapshot().workbook.revision]).toEqual([1, revision]);
  expect(confirmations()).toHaveLength(0);
  releases[0]!();
  await act(async () => {await refresh;});
});
