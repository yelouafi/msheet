// @vitest-environment jsdom
// Files dropped on the window open through the same handler as File > Open…; file drags never reach the browser's
// default (navigating to or downloading the file), and other drags are left alone.
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import type {ComponentProps} from "react";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {WorkbookWorkspaceFrame} from "../WorkbookWorkspaceFrame";
import {runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("File drop tests must not load the legacy store.");});

let session: WorkbookSession, controller: WorkbookInteractionController;
beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10}, () => {}); controller = new WorkbookInteractionController(session, () => {});});
afterEach(() => {cleanup(); controller.dispose(); session.dispose(); vi.restoreAllMocks();});

type Props = Partial<ComponentProps<typeof WorkbookWorkspace>>;
const opened: Array<{name: string; file: File; droppedFiles?: number}> = [];
beforeEach(() => {opened.length = 0;});
const onOpenFile: NonNullable<Props["onOpenFile"]> = async (file, _choose, options) => {opened.push({name: file.name, file, droppedFiles: options?.droppedFiles});};
const workspace = (props: Props = {}) => <WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}}
  persistenceState="saved" viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} onOpenFile={onOpenFile} onSaveCopy={async () => {}} {...props} />;
const element = (props: Props = {}, busy = false) => <WorkbookWorkspaceFrame busy={busy} progress={null} displayLanguage="en">{workspace(props)}</WorkbookWorkspaceFrame>;

interface DragData {types?: string[]; files?: File[]; directories?: File[]}
/** A drag event as the browser fires it; jsdom has no DragEvent, so the data transfer is attached to a plain event. */
function drag(type: "dragenter" | "dragover" | "dragleave" | "drop" | "dragend", target: EventTarget, {types = ["Files"], files = [], directories = []}: DragData = {}) {
  const event = new Event(type, {bubbles: true, cancelable: true});
  const items = files.map(file => ({kind: "file", getAsFile: () => file, webkitGetAsEntry: () => ({isDirectory: directories.includes(file)})}));
  const dataTransfer = {types, files, items, dropEffect: "unset"};
  Object.defineProperty(event, "dataTransfer", {value: dataTransfer});
  act(() => {target.dispatchEvent(event);});
  return {prevented: event.defaultPrevented, dropEffect: dataTransfer.dropEffect};
}
const grid = () => document.querySelector<HTMLElement>('[data-testid="workbook-grid"]')!;
const toolbarButton = () => within(document.body).getByRole("button", {name: /^Undo/});
const overlay = () => document.querySelector('[data-testid="workbook-drop-overlay"]');
const messageText = () => document.querySelector('[data-testid="workbook-message-area"] [data-testid="workbook-message-text"]')?.textContent ?? null;
const msheet = (name = "Plan.msheet") => new File(["x"], name, {type: "application/vnd.msheet"});

it("cancels the browser's file drop in every state and shows the copy target only while opening is allowed", async () => {
  const view = render(element());
  const states: Array<[string, () => Promise<void> | void, boolean]> = [
    ["normal", () => {}, true],
    ["editing", async () => {await act(async () => {session.beginEdit("draft");});}, false],
    ["modal", async () => {
      await act(async () => {session.cancelEdit();});
      runAppMenuCommand(view.container, "file-save-as");
      await within(document.body).findByRole("dialog", {name: "Save a copy to your computer"});
    }, false],
    ["busy", () => {view.rerender(element({}, true));}, false],
  ];
  const results: Array<[string, boolean, string, boolean, boolean, string, boolean]> = [];
  for (const [state, enter, allowed] of states) {
    await enter();
    const entered = drag("dragenter", grid()), over = drag("dragover", grid());
    const shown = overlay() !== null;
    const dropped = drag("drop", grid(), {files: [msheet(`${state}.msheet`)]});
    results.push([state, entered.prevented, over.dropEffect, over.prevented, shown, String(dropped.prevented), allowed]);
  }
  expect(results).toEqual([
    ["normal", true, "copy", true, true, "true", true],
    ["editing", true, "none", true, false, "true", false],
    ["modal", true, "none", true, false, "true", false],
    ["busy", true, "none", true, false, "true", false],
  ]);
  // Only the drop made while opening was allowed reached the open handler.
  await waitFor(() => expect(opened.map(entry => entry.name)).toEqual(["normal.msheet"]));
});

it("leaves drags without files to the page: nothing is cancelled and no overlay shows", () => {
  render(element());
  const text = {types: ["text/plain"]};
  expect([drag("dragenter", grid(), text).prevented, drag("dragover", grid(), text).prevented, overlay(), drag("drop", grid(), text).prevented])
    .toEqual([false, false, null, false]);
  expect(opened).toEqual([]);
});

it("keeps the overlay while the drag crosses child elements and hides it on leaving the window, drop, drag end and Escape", () => {
  render(element());
  drag("dragenter", grid());
  expect(overlay()?.textContent).toBe("Drop to open.xlsx, .msheet, .csv or .tsv");
  // Moving onto the toolbar: the browser enters the new element before leaving the old one.
  drag("dragenter", toolbarButton()); drag("dragleave", grid());
  expect(overlay()).not.toBeNull();
  drag("dragover", toolbarButton());
  expect(overlay()).not.toBeNull();
  drag("dragleave", toolbarButton());
  expect(overlay()).toBeNull();
  drag("dragenter", grid()); expect(overlay()).not.toBeNull();
  drag("dragend", grid()); expect(overlay()).toBeNull();
  drag("dragenter", grid()); expect(overlay()).not.toBeNull();
  act(() => {window.dispatchEvent(new KeyboardEvent("keydown", {key: "Escape", bubbles: true, cancelable: true}));});
  expect(overlay()).toBeNull();
  // Escape cancels this drag: it does not come back while the pointer moves, and its drop opens nothing.
  expect(drag("dragover", grid()).dropEffect).toBe("none");
  expect(overlay()).toBeNull();
  expect(drag("drop", grid(), {files: [msheet()]}).prevented).toBe(true);
  expect(opened).toEqual([]);
  // The next drag starts afresh; a drop hides the overlay.
  drag("dragenter", grid()); expect(overlay()).not.toBeNull();
  drag("drop", grid(), {files: [msheet()]});
  expect(overlay()).toBeNull();
  // The overlay never took focus.
  expect(document.activeElement).toBe(grid());
});

it("hands a dropped .msheet or .xlsx to the Open… handler with that file and returns focus to the grid", async () => {
  render(element());
  const plan = msheet(), budget = new File(["x"], "Budget.xlsx");
  toolbarButton().focus();
  drag("drop", toolbarButton(), {files: [plan]});
  await waitFor(() => expect(opened).toHaveLength(1));
  expect(document.activeElement).toBe(grid());
  drag("drop", grid(), {files: [budget]});
  await waitFor(() => expect(opened).toHaveLength(2));
  expect(opened.map(entry => [entry.name, entry.droppedFiles])).toEqual([["Plan.msheet", undefined], ["Budget.xlsx", undefined]]);
  expect(opened[0].file).toBe(plan); expect(opened[1].file).toBe(budget);
});

it("opens a dropped CSV in the import preview; with several files it says only the first opened", async () => {
  render(element());
  drag("drop", grid(), {files: [new File(["x"], "notes.txt"), new File(["Item,Qty\nTea,3"], "sales.csv", {type: "text/csv"}), msheet()]});
  const dialog = await within(document.body).findByRole("dialog", {name: "Import CSV/TSV"});
  expect(within(dialog).getByTestId("delimited-import-destination").textContent).toBe("“sales” will be added as a new sheet in this workbook.");
  expect(opened).toEqual([]);
  expect(document.querySelector('[data-testid="workbook-drop-info"]')?.textContent).toBe("“sales.csv” is ready to import. 2 other dropped files were not opened.");
});

it("passes the number of dropped files with the first supported one, skipping folders", async () => {
  render(element());
  const folder = new File([""], "Archive.xlsx"), plan = msheet();
  drag("drop", grid(), {files: [folder, plan], directories: [folder]});
  await waitFor(() => expect(opened).toHaveLength(1));
  expect([opened[0].name, opened[0].droppedFiles]).toEqual(["Plan.msheet", 2]);
  expect(opened[0].file).toBe(plan);
});

it("refuses a drop with no supported file with the open-refusal banner and leaves the workbook unchanged", async () => {
  render(element());
  const workbook = session.snapshot().workbook;
  drag("drop", grid(), {files: [new File(["x"], "notes.txt"), new File(["x"], "photo.png")]});
  expect(messageText()).toBe("notes.txt could not be opened: this file type is not supported. Open an .xlsx, .msheet, .csv or .tsv file.");
  const folder = new File([""], "Reports");
  drag("drop", grid(), {files: [folder], directories: [folder]});
  expect(messageText()).toBe("Reports could not be opened: this file type is not supported. Open an .xlsx, .msheet, .csv or .tsv file.");
  await act(async () => {});
  expect(opened).toEqual([]);
  expect(session.snapshot().workbook).toBe(workbook);
  expect(document.activeElement).toBe(grid());
});

it("ignores a drop while a cell edit is active and keeps the draft", async () => {
  render(element());
  await act(async () => {session.beginEdit("draft"); session.setEditInput("draft 2");});
  drag("drop", grid(), {files: [msheet(), new File(["a,b"], "sales.csv")]});
  await act(async () => {});
  expect(opened).toEqual([]);
  expect(within(document.body).queryByRole("dialog")).toBeNull();
  expect(messageText()).toBeNull();
  expect(session.snapshot().editing?.input).toBe("draft 2");
});

it("says in the opened workbook's own notice row that only the first of several dropped files opened", () => {
  const view = render(element({fileNotice: {fileName: "Plan.msheet", operation: "open", diagnostics: [], droppedFiles: 2}}));
  expect(messageText()).toBe("You are editing a copy saved in this browser. The original file “Plan.msheet” is not changed. Opened “Plan.msheet”. 1 other dropped file was not opened.");
  // With loss diagnostics the warning row (which does not expire) carries both sentences.
  view.rerender(element({fileNotice: {fileName: "Plan.xlsx", operation: "open", droppedFiles: 3,
    diagnostics: [{code: "tables-and-filters", message: "One filter exported.", sheetName: "Sales"}]}}));
  const warnings = view.getByTestId("workbook-file-warnings");
  expect(within(warnings).getByTestId("workbook-drop-info").textContent).toBe("Opened “Plan.xlsx”. 2 other dropped files were not opened.");
  // A single dropped or picked file adds nothing.
  cleanup();
  render(element({fileNotice: {fileName: "Solo.msheet", operation: "open", diagnostics: []}}));
  expect(messageText()).toBe("You are editing a copy saved in this browser. The original file “Solo.msheet” is not changed.");
});

it.each([
  [2, "« Plan.msheet » a été ouvert. 1 autre fichier déposé n’a pas été ouvert."],
  [3, "« Plan.msheet » a été ouvert. 2 autres fichiers déposés n’ont pas été ouverts."],
] as const)("names the opened file and counts the %s dropped files it skipped in French", (droppedFiles, expected) => {
  render(<WorkbookWorkspaceFrame busy={false} progress={null} displayLanguage="fr">
    {workspace({displayLanguage: "fr", fileNotice: {fileName: "Plan.msheet", operation: "switch", diagnostics: [], droppedFiles}})}
  </WorkbookWorkspaceFrame>);
  expect(messageText()).toBe(expected);
});

it("frames the whole window with a dashed inset border around the centre card while files are dragged over it", () => {
  render(element());
  drag("dragenter", grid());
  const frame = overlay()!.querySelector('[data-testid="drop-overlay-frame"]')!;
  expect(frame.getAttribute("aria-hidden")).toBe("true");
  expect(frame.className).toContain("border-dashed");
  expect(frame.className).toContain("inset-3");
  expect(overlay()!.textContent).toBe("Drop to open.xlsx, .msheet, .csv or .tsv");
  drag("dragleave", grid());
});

it("hides the overlay as soon as opening stops being allowed, without waiting for another drag event", async () => {
  const view = render(element());
  const shownBefore: boolean[] = [], hiddenAfter: boolean[] = [];
  const during = async (disallow: () => Promise<void> | void) => {
    drag("dragenter", grid());
    shownBefore.push(overlay() !== null);
    await disallow();
    hiddenAfter.push(overlay() === null);
    drag("dragleave", grid());
  };
  await during(() => {view.rerender(element({}, true));});
  view.rerender(element());
  await during(async () => {await act(async () => {session.beginEdit("draft");});});
  await act(async () => {session.cancelEdit();});
  await during(async () => {
    runAppMenuCommand(view.container, "file-save-as");
    await within(document.body).findByRole("dialog", {name: "Save a copy to your computer"});
  });
  expect([shownBefore, hiddenAfter]).toEqual([[true, true, true], [true, true, true]]);
});

it("treats a focused text field holding a draft like a cell edit: no overlay, nothing opens, the draft stays and is not committed", async () => {
  const view = render(element());
  fireEvent.click(view.getByTestId("workbook-name"));
  const input = view.getByTestId("workbook-name-input") as HTMLInputElement;
  fireEvent.change(input, {target: {value: "Renamed"}});
  input.focus();
  const entered = drag("dragenter", grid());
  expect([entered.prevented, entered.dropEffect, overlay()]).toEqual([true, "none", null]);
  drag("drop", grid(), {files: [new File(["x"], "notes.txt")]});
  drag("drop", grid(), {files: [msheet()]});
  await act(async () => {});
  expect(opened).toEqual([]);
  expect(messageText()).toBeNull();
  expect(document.activeElement).toBe(input);
  expect(input.value).toBe("Renamed");
  expect(session.snapshot().workbook.settings.workbookName).toBeNull();
});

it("posts the first-of-several row only once the CSV preview opened; an unreadable CSV shows only its error", async () => {
  render(element());
  drag("drop", grid(), {files: [new File(["x"], "notes.txt"), new File(['"open quote,1'], "broken.csv", {type: "text/csv"})]});
  await waitFor(() => expect(messageText()).toBe("Invalid delimited text."));
  // Nothing waits behind the error: no first-of-several row was posted.
  expect(document.querySelector('[data-testid="workbook-message-area-queued"]')).toBeNull();
  expect(document.querySelector('[data-testid="workbook-drop-info"]')).toBeNull();
  expect(within(document.body).queryByRole("dialog")).toBeNull();
});

it("clears an earlier refusal once a later drop or Open… reaches the CSV preview", async () => {
  const view = render(element());
  const refusal = "notes.txt could not be opened: this file type is not supported. Open an .xlsx, .msheet, .csv or .tsv file.";
  drag("drop", grid(), {files: [new File(["x"], "notes.txt")]});
  expect(messageText()).toBe(refusal);
  drag("drop", grid(), {files: [new File(["Item,Qty\nTea,3"], "sales.csv", {type: "text/csv"})]});
  let dialog = await within(document.body).findByRole("dialog", {name: "Import CSV/TSV"});
  expect(view.queryByText(refusal)).toBeNull();
  fireEvent.click(within(dialog).getByRole("button", {name: "Cancel"}));
  await waitFor(() => expect(within(document.body).queryByRole("dialog")).toBeNull());
  drag("drop", grid(), {files: [new File(["x"], "notes.txt")]});
  expect(messageText()).toBe(refusal);
  fireEvent.change(view.getByTestId("workbook-open-file"), {target: {files: [new File(["a\tb"], "stock.tsv")]}});
  dialog = await within(document.body).findByRole("dialog", {name: "Import CSV/TSV"});
  expect(view.queryByText(refusal)).toBeNull();
});

it("cancels file drags in the capture phase even when an element stops their propagation, and lets text drags reach it", () => {
  render(element());
  const reached: string[] = [];
  const stop = (event: Event) => {reached.push(`${event.type}:${(event as DragEvent).dataTransfer?.types[0]}`); event.stopPropagation();};
  for (const type of ["dragenter", "dragover", "drop"]) grid().addEventListener(type, stop);
  const file = [drag("dragenter", grid()).prevented, drag("dragover", grid()).prevented];
  expect(overlay()).not.toBeNull();
  file.push(drag("drop", grid(), {files: [msheet()]}).prevented);
  const text = {types: ["text/plain"]};
  const plain = [drag("dragenter", grid(), text).prevented, drag("dragover", grid(), text).prevented, drag("drop", grid(), text).prevented];
  expect([file, plain]).toEqual([[true, true, true], [false, false, false]]);
  expect(reached).toEqual(["dragenter:Files", "dragover:Files", "drop:Files", "dragenter:text/plain", "dragover:text/plain", "drop:text/plain"]);
});

it("while the host is busy, cancels a file drag over the page outside the locked workspace and opens nothing", async () => {
  render(element({}, true));
  const outside = document.body;
  expect(document.querySelector('[data-testid="workbook-workspace-root"]')?.hasAttribute("inert")).toBe(true);
  const results = [drag("dragenter", outside), drag("dragover", outside)];
  expect(overlay()).toBeNull();
  results.push(drag("drop", outside, {files: [msheet()]}));
  await act(async () => {});
  expect(results).toEqual([{prevented: true, dropEffect: "none"}, {prevented: true, dropEffect: "none"}, {prevented: true, dropEffect: "unset"}]);
  expect(opened).toEqual([]);
});
