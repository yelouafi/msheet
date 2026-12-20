// @vitest-environment jsdom
// Save (mod+S) with the real library host: the typed cell is committed and in the stored document once Save confirms;
// persistent storage is requested once per page load; an opened disk file is announced as a browser copy.
import {installIndexedDb} from "../browser-persistence/__tests__/indexeddb-test-storage";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {act, fireEvent, waitFor, within} from "@testing-library/react";
import {createRoot} from "react-dom/client";
import type {ReactElement} from "react";
import type {WorkbookSession} from "@msheet/session/runtime";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {mockGridLayout} from "../ui/__tests__/grid-canvas-dom-test-harness";
import {activeStoredWorkbook} from "./workbook-library-test-storage";
import {IndexedDbWorkbookLibrary} from "../browser-persistence/workbook-library";
import {mountWorkbookWorkspace, type MountWorkbookWorkspaceOptions} from "../mount-workbook-workspace";

const native = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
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
  vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();
});
const mount = async (options?: MountWorkbookWorkspaceOptions) => {
  element = document.createElement("div"); document.body.appendChild(element);
  const root = createRoot(element), render = root.render.bind(root);
  vi.spyOn(root, "render").mockImplementation(tree => {
    session = (tree as ReactElement<{children: ReactElement<{children: ReactElement<{session: WorkbookSession}>}>}>).props.children.props.children.props.session;
    render(tree);
  });
  await act(async () => {dispose = await mountWorkbookWorkspace(root, options);});
  return within(element);
};
const storedA1 = async () => (await native.import((await activeStoredWorkbook()).document)).document.sheets["sheet-1"].cells
  .find(cell => cell.row === 0 && cell.col === 0)?.data.content;
const nativeFile = async (name: string, input: string) => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});
  const {bytes} = await native.export(runtime.snapshot().document()); runtime.dispose();
  const file = new File([], name);
  Object.defineProperty(file, "size", {value: bytes.length});
  Object.defineProperty(file, "arrayBuffer", {value: async () => new Uint8Array(bytes).buffer});
  return file;
};

it("commits the cell editor on mod+S; once Save confirms, the stored document holds the typed value (no Storage API)", async () => {
  // jsdom has no navigator.storage: the default persistent-storage request must stay silent.
  expect((navigator as Navigator & {storage?: unknown}).storage).toBeUndefined();
  const screen = await mount();
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved"));
  act(() => {session.beginEdit("42");});
  const editor = within(screen.getByTestId("workbook-grid")).getByLabelText("Cell editor");
  expect(fireEvent.keyDown(editor, {key: "s", ctrlKey: true})).toBe(false);
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("All changes are saved in this browser."));
  expect(session.snapshot().editing).toBeNull();
  expect(await storedA1()).toMatchObject({input: "42"});
  expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved");
});

it("requests persistent storage once across several Saves and a file open, and announces the opened file as a browser copy", async () => {
  const requests: string[] = [];
  // The first request never settles: later Saves and the open still do not ask again.
  const screen = await mount({requestPersistentStorage: () => {requests.push("persist"); return new Promise<boolean>(() => {});}});
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved"));
  expect(requests).toEqual([]);
  const grid = screen.getByTestId("workbook-grid");
  act(() => grid.focus());
  fireEvent.keyDown(grid, {key: "s", metaKey: true});
  await waitFor(() => expect(screen.queryByTestId("workbook-save-confirmation")).not.toBeNull());
  fireEvent.keyDown(grid, {key: "s", ctrlKey: true});
  await act(async () => {});
  expect(requests).toEqual(["persist"]);
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [await nativeFile("Budget.msheet", "opened")]}});
  await waitFor(() => expect(screen.getByTestId("workbook-file-opened").textContent)
    .toBe("You are editing a copy saved in this browser. The original file “Budget.msheet” is not changed."));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("opened");
  expect(screen.getByTestId("workbook-message-area").dataset.tier).toBe("info");
  expect(requests).toEqual(["persist"]);
});

it("requests persistent storage after a successful file open, not again on a later Save", async () => {
  const requests: string[] = [];
  const screen = await mount({requestPersistentStorage: () => {requests.push("persist"); return Promise.reject(new Error("denied"));}});
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved"));
  expect(requests).toEqual([]);
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [await nativeFile("Plan.msheet", "plan")]}});
  await waitFor(() => expect(screen.queryByTestId("workbook-file-opened")).not.toBeNull());
  expect(requests).toEqual(["persist"]);
  act(() => {session.beginEdit("7");});
  fireEvent.keyDown(within(screen.getByTestId("workbook-grid")).getByLabelText("Cell editor"), {key: "s", ctrlKey: true});
  await waitFor(() => expect(screen.queryByTestId("workbook-save-confirmation")).not.toBeNull());
  expect(await storedA1()).toMatchObject({input: "7"});
  expect(requests).toEqual(["persist"]);
});

it("does not request persistent storage for a file that fails to open", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const requests: string[] = [];
  const screen = await mount({requestPersistentStorage: () => {requests.push("persist"); return Promise.resolve(true);}});
  const broken = new Uint8Array([0x1f, 0x8b, 0xff, 0x00]), file = new File([broken], "broken.msheet");
  Object.defineProperty(file, "arrayBuffer", {value: async () => broken.buffer});
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [file]}});
  await waitFor(() => expect(screen.getByTestId("workbook-message-area").dataset.tier).toBe("error"));
  expect(screen.queryByTestId("workbook-file-opened")).toBeNull();
  expect(requests).toEqual([]);
});

it("shows no confirmation, visible or queued, when the browser write keeps failing", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const screen = await mount();
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved"));
  const write = vi.spyOn(IndexedDbWorkbookLibrary.prototype, "save").mockRejectedValue(new Error("QuotaExceededError"));
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}]});});
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("error"));
  const attempts = write.mock.calls.length;
  const grid = screen.getByTestId("workbook-grid");
  act(() => grid.focus());
  expect(fireEvent.keyDown(grid, {key: "s", ctrlKey: true})).toBe(false);
  // Save retried the write, which failed again.
  await waitFor(() => expect(write.mock.calls.length).toBeGreaterThan(attempts));
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("error"));
  await act(async () => {});
  expect(screen.queryByTestId("workbook-save-confirmation")).toBeNull();
  expect(screen.getByTestId("workbook-message-area").dataset.tier).toBe("saveFailure");
  expect(screen.queryByTestId("workbook-message-area-queued")).toBeNull();
});

it("saves from the command finder after an edit; the stored document holds it", async () => {
  const screen = await mount();
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved"));
  act(() => {session.beginEdit("finder");});
  fireEvent.keyDown(within(screen.getByTestId("workbook-grid")).getByLabelText("Cell editor"), {key: "Enter"});
  await waitFor(() => expect(session.snapshot().editing).toBeNull());
  fireEvent.click(screen.getByTestId("workbook-command-finder-open"));
  const finder = within(document.body).getByRole("dialog", {name: "Command finder"});
  fireEvent.change(within(finder).getByTestId("command-finder-input"), {target: {value: "save"}});
  fireEvent.click(finder.querySelector('[role="option"][data-command-id="file-save"]')!);
  await waitFor(() => expect(screen.queryByTestId("workbook-save-confirmation")).not.toBeNull());
  expect(await storedA1()).toMatchObject({input: "finder"});
});

it("commits a workbook-name draft on mod+S; once Save confirms, the stored record has the new name", async () => {
  const screen = await mount();
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved"));
  fireEvent.click(screen.getByTestId("workbook-name"));
  fireEvent.change(screen.getByTestId("workbook-name-input"), {target: {value: "Budget 2027"}});
  expect(fireEvent.keyDown(screen.getByTestId("workbook-name-input"), {key: "s", metaKey: true})).toBe(false);
  await waitFor(() => expect(screen.queryByTestId("workbook-save-confirmation")).not.toBeNull());
  expect((await activeStoredWorkbook()).entry.name).toBe("Budget 2027");
  expect(screen.getByTestId("workbook-name").textContent).toBe("Budget 2027");
});
