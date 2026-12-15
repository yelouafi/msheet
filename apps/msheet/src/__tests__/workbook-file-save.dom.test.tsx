// @vitest-environment jsdom
// Save back to a linked .msheet file through the mounted app, with fake IndexedDB and the strict fake file system:
// the permission request runs in the Save gesture, the header and notices say what the file holds, a changed file is
// asked about, and Open… through the picker links the file it opened.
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
import {IndexedDbWorkbookLibrary} from "../browser-persistence/workbook-library";
import {openWorkbookLibraryHost} from "../browser-persistence/workbook-library-host";
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";

const downloads: {bytes: Uint8Array; fileName: string}[] = [];
vi.mock("../workbook-file-download", async importOriginal => ({
  ...await importOriginal<typeof import("../workbook-file-download")>(),
  downloadBytes: (bytes: Uint8Array, fileName: string) => {downloads.push({bytes, fileName});},
}));
import {FakeFileSystemAccess} from "./fake-file-system-access";

const native = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
let dispose: (() => void) | undefined, element: HTMLDivElement | undefined, session: WorkbookSession;
beforeEach(() => {
  localStorage.clear(); mockGridLayout(); downloads.length = 0;
  vi.stubGlobal("ResizeObserver", class {observe() {} disconnect() {} unobserve() {}});
  vi.stubGlobal("Worker", undefined); installIndexedDb();
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
  // The save confirmation is a timed notice: keep it from expiring while the test reads it.
  vi.useFakeTimers({toFake: ["Date"]});
});
afterEach(async () => {
  await act(async () => {dispose?.();}); dispose = undefined; element?.remove();
  vi.useRealTimers(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();
});
const mount = async (fake: FakeFileSystemAccess) => {
  element = document.createElement("div"); document.body.appendChild(element);
  const root = createRoot(element), render = root.render.bind(root);
  vi.spyOn(root, "render").mockImplementation(tree => {
    session = (tree as ReactElement<{children: ReactElement<{children: ReactElement<{session: WorkbookSession}>}>}>).props.children.props.children.props.session;
    render(tree);
  });
  await act(async () => {dispose = await mountWorkbookWorkspace(root, {fileAccess: fake, tabLocks: undefined});});
  return within(element);
};
const nativeBytes = async (input: string) => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});
  const {bytes} = await native.export(runtime.snapshot().document()); runtime.dispose();
  return bytes;
};
const a1 = async (bytes: Uint8Array) => {
  const content = (await native.import(bytes)).document.sheets["sheet-1"].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content;
  return content?.kind === "literal" ? content.input : undefined;
};
/** The active library workbook, linked to "Plan.msheet" on the fake disk (as after Open… through the picker). */
const seedLinked = async (fake: FakeFileSystemAccess) => {
  const bytes = await nativeBytes("On disk"), handle = fake.addFile("Plan.msheet", bytes);
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  const record = await repository.create(bytes, null, "Plan.msheet", undefined,
    {handle, name: "Plan.msheet", fingerprint: {size: bytes.byteLength, lastModified: fake.lastModified(handle)}});
  await repository.setActive(record.entry.id);
  return {handle, original: bytes};
};
const saveState = (screen: ReturnType<typeof within>) => screen.getByTestId("workbook-save-state").textContent;
const edit = async (input: string) => {
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});});
};
const pressSave = (fake: FakeFileSystemAccess, screen: ReturnType<typeof within>) => {
  const grid = screen.getByTestId("workbook-grid");
  act(() => grid.focus());
  fake.gesture(() => fireEvent.keyDown(grid, {key: "s", ctrlKey: true}));
};

it("requests the file permission in the Save gesture, before the cell edit commits, then writes the file", async () => {
  const fake = new FakeFileSystemAccess(), {handle} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  act(() => {session.beginEdit("42");});
  const editor = within(screen.getByTestId("workbook-grid")).getByLabelText("Cell editor");
  fake.gesture(() => fireEvent.keyDown(editor, {key: "s", ctrlKey: true}));
  // The request was made while the gesture flag was set, i.e. before Save's first wait (the edit commit).
  expect(fake.permissionRequests).toEqual([{name: "Plan.msheet", gesture: true}]);
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("Saved to “Plan.msheet”"));
  expect(await a1(fake.bytes(handle))).toBe("42");
  expect(saveState(screen)).toBe("Saved to Plan.msheet");
  expect(screen.getByTestId("workbook-save-state").dataset.fileState).toBe("saved");
});

it("says the file is behind after autosave, and confirms Save without asking permission when nothing is new", async () => {
  const fake = new FakeFileSystemAccess(), {handle, original} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  pressSave(fake, screen);
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("Saved to “Plan.msheet”"));
  expect(fake.permissionRequests).toEqual([]);
  await edit("Autosaved");
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser · not yet in Plan.msheet"));
  expect(screen.getByTestId("workbook-save-state").dataset.fileState).toBe("behind");
  expect(fake.bytes(handle)).toEqual(original);
});

it("warns when the file cannot be written, keeps the edit, and Retry writes it", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const fake = new FakeFileSystemAccess(), {handle, original} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  await edit("Edited");
  fake.failNextWrite();
  pressSave(fake, screen);
  const warning = await screen.findByTestId("workbook-file-save-failure");
  expect(warning.querySelector('[data-testid="workbook-message-text"]')!.textContent)
    .toBe("Could not save to “Plan.msheet” (the file could not be written). Your changes are saved in this browser.");
  expect(fake.bytes(handle)).toEqual(original);
  expect(saveState(screen)).toBe("Saved in this browser · not yet in Plan.msheet");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Edited");
  expect(within(warning).getAllByRole("button").map(button => button.textContent || button.getAttribute("aria-label")))
    .toEqual(["Retry", "Save as…", "Dismiss"]);
  fake.gesture(() => fireEvent.click(within(warning).getByRole("button", {name: "Retry"})));
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("Saved to “Plan.msheet”"));
  expect(screen.queryByTestId("workbook-file-save-failure")).toBeNull();
  expect(await a1(fake.bytes(handle))).toBe("Edited");
});

it("names a refused permission, and the warning's Save as… opens Save as", async () => {
  const fake = new FakeFileSystemAccess(), {handle, original} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  await edit("Edited");
  fake.answerPermissions("denied");
  pressSave(fake, screen);
  const warning = await screen.findByTestId("workbook-file-save-failure");
  expect(warning.querySelector('[data-testid="workbook-message-text"]')!.textContent)
    .toBe("Could not save to “Plan.msheet” (permission denied). Your changes are saved in this browser.");
  expect(fake.bytes(handle)).toEqual(original);
  fireEvent.click(within(warning).getByRole("button", {name: "Save as…"}));
  expect(await within(document.body).findByRole("dialog", {name: "Save a copy to your computer"})).not.toBeNull();
});

it("asks before overwriting a file changed on disk: Cancel keeps it, Overwrite file writes", async () => {
  const fake = new FakeFileSystemAccess(), {handle} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  await edit("Mine");
  const theirs = await nativeBytes("Theirs");
  fake.replaceExternally(handle, theirs);
  pressSave(fake, screen);
  let dialog = await within(document.body).findByRole("dialog", {name: "File changed on disk"});
  expect(within(dialog).getByText("“Plan.msheet” was changed outside msheet since it was last opened or saved here.")).not.toBeNull();
  fireEvent.click(within(dialog).getByRole("button", {name: "Cancel"}));
  await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "File changed on disk"})).toBeNull());
  await act(async () => {});
  expect(fake.bytes(handle)).toEqual(theirs);
  expect(screen.queryByTestId("workbook-file-save-failure")).toBeNull();
  expect(screen.queryByTestId("workbook-save-confirmation")).toBeNull();
  pressSave(fake, screen);
  dialog = await within(document.body).findByRole("dialog", {name: "File changed on disk"});
  fireEvent.click(within(dialog).getByRole("button", {name: "Overwrite file"}));
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("Saved to “Plan.msheet”"));
  expect(await a1(fake.bytes(handle))).toBe("Mine");
});

it("links a .msheet file opened through the picker; a failed picker falls back to the file input", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const fake = new FakeFileSystemAccess();
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  const handle = fake.addFile("Budget.msheet", await nativeBytes("Budget"));
  fake.queuePick(handle);
  const grid = screen.getByTestId("workbook-grid");
  act(() => grid.focus());
  fake.gesture(() => fireEvent.keyDown(grid, {key: "o", ctrlKey: true}));
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Budget.msheet"));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Budget");
  expect(fake.pickerCalls).toEqual([{gesture: true}]);

  fake.queuePick(new DOMException("The picker is blocked.", "SecurityError"));
  act(() => screen.getByTestId("workbook-grid").focus());
  fake.gesture(() => fireEvent.keyDown(screen.getByTestId("workbook-grid"), {key: "o", ctrlKey: true}));
  await waitFor(() => expect(screen.getByTestId("workbook-message-area").textContent).toContain("The selected file could not be opened: the file could not be read."));
  const click = vi.spyOn(HTMLInputElement.prototype, "click").mockImplementation(() => {});
  act(() => screen.getByTestId("workbook-grid").focus());
  fake.gesture(() => fireEvent.keyDown(screen.getByTestId("workbook-grid"), {key: "o", ctrlKey: true}));
  expect(fake.pickerCalls).toHaveLength(2);
  expect(click).toHaveBeenCalledTimes(1);
});

it("says the changes are not saved in this browser when the browser copy failed or another tab saved first", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const unsaved = "Could not save to “Plan.msheet”. Your changes could not be saved in this browser; use Save as…";
  const fake = new FakeFileSystemAccess(), {handle, original} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  const write = vi.spyOn(IndexedDbWorkbookLibrary.prototype, "save").mockRejectedValue(new Error("QuotaExceededError"));
  await edit("Not stored");
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("error"));
  pressSave(fake, screen);
  // The browser save failure stays on top; the file warning waits behind it.
  await waitFor(() => expect(screen.queryByTestId("workbook-message-area-queued")).not.toBeNull());
  expect(screen.getByTestId("workbook-message-area").dataset.tier).toBe("saveFailure");
  fireEvent.click(screen.getByTestId("workbook-message-area-queued"));
  expect(screen.getByTestId("workbook-file-save-failure").querySelector('[data-testid="workbook-message-text"]')!.textContent).toBe(unsaved);
  expect(fake.bytes(handle)).toEqual(original);
  write.mockRestore();
  await act(async () => {dispose?.();}); dispose = undefined; element?.remove();

  // Another tab saved a newer version and wrote it to the file; this tab, with nothing new, must not overwrite it.
  const other = new FakeFileSystemAccess(), seeded = await seedLinked(other);
  const stale = await mount(other);
  await waitFor(() => expect(saveState(stale)).toBe("Saved to Plan.msheet"));
  const repository = new IndexedDbWorkbookLibrary(indexedDB), id = (await repository.active())!;
  const newer = await nativeBytes("Other tab"), entry = await repository.save(id, 1, newer);
  other.gesture(() => void other.permission(seeded.handle, true));
  await other.write(seeded.handle, newer);
  await repository.setLink(id, {handle: seeded.handle, name: "Plan.msheet", version: entry.version,
    fingerprint: {size: newer.byteLength, lastModified: other.lastModified(seeded.handle)}});
  pressSave(other, stale);
  await waitFor(() => expect(stale.getByTestId("workbook-file-save-failure").querySelector('[data-testid="workbook-message-text"]')!.textContent).toBe(unsaved));
  expect(await a1(other.bytes(seeded.handle))).toBe("Other tab");
});

it("does not claim the changes are saved in this browser when the browser save failed too", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const fake = new FakeFileSystemAccess(), {handle, original} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  vi.spyOn(IndexedDbWorkbookLibrary.prototype, "save").mockRejectedValue(new Error("QuotaExceededError"));
  await edit("Not stored");
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("error"));
  // Both fail: the permission is refused before the browser save is retried.
  fake.answerPermissions("denied");
  pressSave(fake, screen);
  await waitFor(() => expect(screen.queryByTestId("workbook-message-area-queued")).not.toBeNull());
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("error"));
  fireEvent.click(screen.getByTestId("workbook-message-area-queued"));
  expect(screen.getByTestId("workbook-file-save-failure").querySelector('[data-testid="workbook-message-text"]')!.textContent)
    .toBe("Could not save to “Plan.msheet” (permission denied). Your changes could not be saved in this browser either; use Save as…");
  expect(fake.bytes(handle)).toEqual(original);
});

it("rescues this tab's content through the warning's Save as when another tab deleted the workbook", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const fake = new FakeFileSystemAccess(), {handle} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  await edit("Only in this tab");
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser · not yet in Plan.msheet"));
  const repository = new IndexedDbWorkbookLibrary(indexedDB), id = (await repository.active())!;
  const other = await openWorkbookLibraryHost(repository, {runtime: {rows: 20, cols: 10}, onError: () => {}, fileAccess: fake});
  try {await other.create(); await other.remove(id);} finally {other.dispose(); await other.flush();}
  pressSave(fake, screen);
  const warning = await screen.findByTestId("workbook-file-save-failure");
  expect(warning.querySelector('[data-testid="workbook-message-text"]')!.textContent)
    .toBe("Could not save to “Plan.msheet”. Your changes could not be saved in this browser; use Save as…");
  fireEvent.click(within(warning).getByRole("button", {name: "Save as…"}));
  const dialog = await within(document.body).findByTestId("workbook-save-as-dialog");
  expect(within(dialog).getByTestId("workbook-save-as-extension").textContent).toBe(".msheet");
  fireEvent.click(within(dialog).getByTestId("workbook-save-as-download"));
  await waitFor(() => expect(downloads).toHaveLength(1));
  expect(await a1(downloads[0].bytes)).toBe("Only in this tab");
  expect(await a1(fake.bytes(handle))).toBe("On disk");
});
