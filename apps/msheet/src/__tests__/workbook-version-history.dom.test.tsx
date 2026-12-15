// @vitest-environment jsdom
// Version history in the mounted workspace with the real library host: Save confirms without waiting for its snapshot,
// and a snapshot failure shows the host's warning until dismissed.
import {installIndexedDb} from "../browser-persistence/__tests__/indexeddb-test-storage";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {act, fireEvent, waitFor, within} from "@testing-library/react";
import {createRoot} from "react-dom/client";
import type {ReactElement} from "react";
import type {WorkbookSession} from "@msheet/session/runtime";
import {mockGridLayout} from "../ui/__tests__/grid-canvas-dom-test-harness";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {IndexedDbWorkbookLibrary} from "../browser-persistence/workbook-library";
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";
import {appMenuItem, runAppMenuCommand} from "../ui/__tests__/workbook-toolbar-test-helpers";

let dispose: (() => void) | undefined, element: HTMLDivElement | undefined, session: WorkbookSession;
beforeEach(() => {
  localStorage.clear(); mockGridLayout();
  vi.stubGlobal("ResizeObserver", class {observe() {} disconnect() {} unobserve() {}});
  vi.stubGlobal("Worker", undefined); installIndexedDb();
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
});
afterEach(async () => {
  await act(async () => {dispose?.();}); dispose = undefined; element?.remove();
  vi.useRealTimers(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();
});
const mount = async () => {
  element = document.createElement("div"); document.body.appendChild(element);
  const root = createRoot(element), render = root.render.bind(root);
  vi.spyOn(root, "render").mockImplementation(tree => {
    session = (tree as ReactElement<{children: ReactElement<{children: ReactElement<{session: WorkbookSession}>}>}>).props.children.props.children.props.session;
    render(tree);
  });
  await act(async () => {dispose = await mountWorkbookWorkspace(root);});
  const screen = within(element);
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved"));
  return screen;
};
/** Types `input` into A1 and presses mod+S. */
const editAndSave = (screen: ReturnType<typeof within>, input: string) => {
  act(() => {session.beginEdit(input);});
  fireEvent.keyDown(within(screen.getByTestId("workbook-grid")).getByLabelText("Cell editor"), {key: "s", ctrlKey: true});
};

it("confirms Save while its version-history snapshot is still being written, and keeps the confirmation", async () => {
  let release!: () => void;
  const held = new Promise<void>(resolve => {release = resolve;});
  const snapshots: string[] = [];
  const snapshot = IndexedDbWorkbookLibrary.prototype.snapshot;
  // Only Save's snapshot is held; the edit's autosave snapshot goes through.
  vi.spyOn(IndexedDbWorkbookLibrary.prototype, "snapshot").mockImplementation(async function (this: IndexedDbWorkbookLibrary, ...args) {
    snapshots.push(args[2]); if (args[2] === "manual") await held; return snapshot.apply(this, args);
  });
  const screen = await mount();
  editAndSave(screen, "42");
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("All changes are saved in this browser."));
  await waitFor(() => expect(snapshots).toEqual(["auto", "manual"]));
  for (let index = 0; index < 20; index++) await act(async () => {await Promise.resolve();});
  expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("All changes are saved in this browser.");
  expect(screen.queryByTestId("workbook-history-warning")).toBeNull();
  await act(async () => {release(); await held;});
});

it("shows the host's warning when a snapshot cannot be kept, and dismissing it clears it", async () => {
  vi.spyOn(IndexedDbWorkbookLibrary.prototype, "snapshot").mockRejectedValue(new Error("Storage failed."));
  const screen = await mount();
  editAndSave(screen, "42");
  // Save's confirmation shows first; the warning is queued behind it.
  const confirmation = await screen.findByTestId("workbook-save-confirmation");
  await waitFor(() => expect(screen.getByRole("button", {name: /^Show next message \(1 more\)/})).toBeTruthy());
  fireEvent.click(within(confirmation).getByRole("button", {name: "Dismiss notification"}));
  const warning = await screen.findByTestId("workbook-history-warning");
  expect(within(warning).getByTestId("workbook-message-text").textContent)
    .toBe("A version of this workbook could not be kept in its version history (browser storage may be full). Your changes are saved.");
  expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved");
  fireEvent.click(within(warning).getByRole("button", {name: "Dismiss notification"}));
  await waitFor(() => expect(screen.queryByTestId("workbook-history-warning")).toBeNull());
});

// File > Version history… in the mounted workspace.
const cellA1 = () => session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input;
const commit = async (input: string) => {act(() => {session.beginEdit(input);}); await act(async () => {await session.commitEdit();});};
const openHistory = async (screen: ReturnType<typeof within>) => {
  runAppMenuCommand(element!, "file-version-history");
  const dialog = await screen.findByRole("dialog", {name: "Version history"});
  await waitFor(() => expect(within(dialog).queryByText("Loading versions…")).toBeNull());
  return dialog;
};
const listed = (dialog: HTMLElement) => within(dialog).queryAllByTestId("version-history-row")
  .map(row => [within(row).getByTestId("version-history-saved").textContent!.replace(/\s/g, " "), within(row).getByTestId("version-history-kind").textContent,
    within(row).queryByText("Current") ? "current" : ""]);

it("restores an older version from File > Version history…, keeping the unsaved current content as a version", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date(2026, 2, 9, 9, 0, 0));
  const screen = await mount();
  editAndSave(screen, "Old");
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation")).toBeTruthy());
  vi.setSystemTime(new Date(2026, 2, 9, 9, 2, 0));
  await commit("New");
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved"));
  let dialog = await openHistory(screen);
  expect(listed(dialog)).toEqual([["Mar 9, 2026, 9:00:00 AM", "Autosave", ""]]);
  vi.setSystemTime(new Date(2026, 2, 9, 9, 5, 0));
  const [row] = within(dialog).getAllByTestId("version-history-row");
  fireEvent.click(within(row).getByRole("button", {name: "Restore"}));
  fireEvent.click(within(within(dialog).getByTestId("version-history-confirmation")).getByRole("button", {name: "Restore"}));
  await waitFor(() => expect(cellA1()).toBe("Old"));
  expect(session.snapshot().history.undoDepth).toBe(0);
  const notice = await screen.findByTestId("workbook-version-restored");
  expect(within(notice).getByTestId("workbook-message-text").textContent!.replace(/\s/g, " "))
    .toBe("Restored the version from Mar 9, 2026, 9:00:00 AM. The previous content is in Version history.");
  dialog = await openHistory(screen);
  expect(listed(dialog)).toEqual([["Mar 9, 2026, 9:05:00 AM", "Before restore", ""], ["Mar 9, 2026, 9:00:00 AM", "Autosave", ""]]);
});

it("opens a version as a copy and switches to it; Version history is unavailable while editing", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date(2026, 2, 9, 9, 0, 0));
  const screen = await mount();
  const id = () => screen.getByTestId("workbook-workspace").dataset.workbookId;
  editAndSave(screen, "Kept");
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation")).toBeTruthy());
  act(() => {session.beginEdit("x");});
  expect((appMenuItem(element!, "file-version-history") as HTMLButtonElement).disabled).toBe(true);
  fireEvent.keyDown(document.body, {key: "Escape"});
  act(() => {session.cancelEdit();});
  const before = id(), dialog = await openHistory(screen);
  expect(listed(dialog)).toEqual([["Mar 9, 2026, 9:00:00 AM", "Autosave", "current"]]);
  fireEvent.click(within(dialog).getByRole("button", {name: "Open as copy"}));
  await waitFor(() => expect(id()).not.toBe(before));
  expect(cellA1()).toBe("Kept");
  const notice = await screen.findByTestId("workbook-copy-made");
  expect(within(notice).getByTestId("workbook-message-text").textContent!.replace(/\s/g, " "))
    .toBe("Now editing “Untitled spreadsheet (Mar 9, 2026, 9:00 AM)”, a copy saved in this browser.");
  expect(listed(await openHistory(screen))).toEqual([]);
});

const nativeFile = async (name: string, input: string) => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});
  const {bytes} = await new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}).export(runtime.snapshot().document()); runtime.dispose();
  const file = new File([], name);
  Object.defineProperty(file, "size", {value: bytes.length});
  Object.defineProperty(file, "arrayBuffer", {value: async () => new Uint8Array(bytes).buffer});
  return file;
};

it("warns, when the same file is opened again, that Replace also deletes the saved copy's versions", async () => {
  const screen = await mount();
  const reopenHint = async () => {
    fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [await nativeFile("Plan.msheet", "plan")]}});
    const dialog = await screen.findByRole("dialog", {name: "Open workbook"});
    const replace = within(dialog).getByRole("button", {name: "Replace saved copy"});
    const hint = (replace.getAttribute("aria-describedby") ?? "").split(" ").filter(Boolean).map(id => document.getElementById(id)?.textContent);
    fireEvent.click(within(dialog).getByRole("button", {name: "Cancel"}));
    await waitFor(() => expect(screen.queryByRole("dialog")).toBeNull());
    return hint;
  };
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [await nativeFile("Plan.msheet", "plan")]}});
  await waitFor(() => expect(screen.queryByTestId("workbook-file-opened")).not.toBeNull());
  expect(await reopenHint()).toEqual(["Open the file and remove the saved copy."]);
  editAndSave(screen, "Edited");
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation")).toBeTruthy());
  await waitFor(async () => expect(listed(await openHistory(screen))).toHaveLength(1));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  await waitFor(() => expect(screen.queryByRole("dialog")).toBeNull());
  // The edit also makes the saved copy differ from the file.
  expect(await reopenHint()).toEqual(["Open the file and remove the saved copy and its saved versions.", "Changes made to the saved copy in this browser will be lost."]);
});

it("deletes a version from the mounted dialog: only that snapshot is gone when the history is opened again", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date(2026, 2, 9, 9, 0, 0));
  const screen = await mount();
  editAndSave(screen, "First");
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation")).toBeTruthy());
  vi.setSystemTime(new Date(2026, 2, 9, 9, 1, 0));
  editAndSave(screen, "Second");
  const id = screen.getByTestId("workbook-workspace").dataset.workbookId!;
  await waitFor(async () => expect(await new IndexedDbWorkbookLibrary(indexedDB).listVersions(id)).toHaveLength(2));
  const dialog = await openHistory(screen);
  expect(listed(dialog)).toEqual([["Mar 9, 2026, 9:01:00 AM", "Manual save", "current"], ["Mar 9, 2026, 9:00:00 AM", "Autosave", ""]]);
  fireEvent.click(within(dialog).getByRole("button", {name: "Delete the version from Mar 9, 2026, 9:00:00 AM"}));
  fireEvent.click(within(within(dialog).getByTestId("version-history-confirmation")).getByRole("button", {name: "Delete"}));
  await waitFor(() => expect(listed(dialog)).toHaveLength(1));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  await waitFor(() => expect(screen.queryByRole("dialog")).toBeNull());
  expect(listed(await openHistory(screen))).toEqual([["Mar 9, 2026, 9:01:00 AM", "Manual save", "current"]]);
});

it("warns that Replace may delete saved versions when the history cannot be read", async () => {
  const screen = await mount();
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [await nativeFile("Plan.msheet", "plan")]}});
  await waitFor(() => expect(screen.queryByTestId("workbook-file-opened")).not.toBeNull());
  vi.spyOn(IndexedDbWorkbookLibrary.prototype, "listVersions").mockRejectedValueOnce(new Error("Storage read failed."));
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [await nativeFile("Plan.msheet", "plan")]}});
  const dialog = await screen.findByRole("dialog", {name: "Open workbook"});
  const replace = within(dialog).getByRole("button", {name: "Replace saved copy"});
  expect((replace.getAttribute("aria-describedby") ?? "").split(" ").filter(Boolean).map(id => document.getElementById(id)?.textContent))
    .toEqual(["Open the file and remove the saved copy and its saved versions."]);
});

it("labels Version history in French in the File menu and the command finder", async () => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: "fr"}));
  element = document.createElement("div"); document.body.appendChild(element);
  const root = createRoot(element);
  await act(async () => {dispose = await mountWorkbookWorkspace(root);});
  await waitFor(() => expect(within(element!).getByTestId("workbook-save-state").dataset.saveState).toBe("saved"));
  expect(appMenuItem(element!, "file-version-history").textContent).toBe("Historique des versions…");
  fireEvent.click(within(element!).getByTestId("workbook-command-finder-open"));
  const finder = await waitFor(() => within(document.body).getByTestId("command-finder-layer"));
  fireEvent.change(within(finder).getByTestId("command-finder-input"), {target: {value: "historique"}});
  const option = finder.querySelector<HTMLElement>('[role="option"][data-command-id="file-version-history"]');
  expect(option?.textContent).toContain("Historique des versions…");
});
