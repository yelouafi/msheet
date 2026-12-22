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
import {appMenuItem, runAppMenuCommand} from "../ui/__tests__/workbook-toolbar-test-helpers";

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
  // The first autosaved edit after the file save puts the file behind.
  await edit("43");
  await waitFor(() => expect(saveState(screen)).toBe("Not saved to Plan.msheet yet"));
  const state = screen.getByTestId("workbook-save-state");
  expect([state.dataset.fileState, state.title]).toEqual([
    "behind",
    "Not saved to Plan.msheet yet\nSaved in this browser. Press Ctrl+S to save to Plan.msheet.",
  ]);
  // A long status uses one line with ellipsis inside its width-capped slot.
  expect(["truncate", "whitespace-nowrap"].map(name => state.classList.contains(name))).toEqual([true, true]);
  expect(state.parentElement?.classList.contains("max-w-[50%]")).toBe(true);
});

it("says the file is behind after autosave, and confirms Save without asking permission when nothing is new", async () => {
  const fake = new FakeFileSystemAccess(), {handle, original} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  pressSave(fake, screen);
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("Saved to “Plan.msheet”"));
  expect(fake.permissionRequests).toEqual([]);
  await edit("Autosaved");
  await waitFor(() => expect(saveState(screen)).toBe("Not saved to Plan.msheet yet"));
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
    .toBe("Couldn’t save to “Plan.msheet”: the file could not be written. Your changes are kept in this browser.");
  expect(fake.bytes(handle)).toEqual(original);
  expect(saveState(screen)).toBe("Not saved to Plan.msheet yet");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Edited");
  expect(within(warning).getAllByRole("button").map(button => button.textContent || button.getAttribute("aria-label")))
    .toEqual(["Retry", "Save as…", "Dismiss"]);
  // Retry is the primary action, Save as… the secondary one.
  expect([within(warning).getByRole("button", {name: "Retry"}).classList.contains("bg-accent"),
    within(warning).getByRole("button", {name: "Save as…"}).classList.contains("bg-accent")]).toEqual([true, false]);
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
    .toBe("Couldn’t save to “Plan.msheet”: permission denied. Your changes are kept in this browser.");
  expect(fake.bytes(handle)).toEqual(original);
  fireEvent.click(within(warning).getByRole("button", {name: "Save as…"}));
  // With the save picker, Save as .msheet saves (and links) rather than downloading a copy.
  expect(await within(document.body).findByRole("dialog", {name: "Save as"})).not.toBeNull();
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
  expect(within(dialog).getByText("“Plan.msheet” was changed outside msheet since it was opened or saved here.")).not.toBeNull();
  fireEvent.click(within(dialog).getByRole("button", {name: "Cancel"}));
  await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "File changed on disk"})).toBeNull());
  await act(async () => {});
  expect(fake.bytes(handle)).toEqual(theirs);
  expect(screen.queryByTestId("workbook-file-save-failure")).toBeNull();
  expect(screen.queryByTestId("workbook-save-confirmation")).toBeNull();
  pressSave(fake, screen);
  dialog = await within(document.body).findByRole("dialog", {name: "File changed on disk"});
  fireEvent.click(within(dialog).getByRole("button", {name: "Overwrite Plan.msheet"}));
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

it("says the changes are not saved in this browser when the browser copy failed, and that another tab changed the workbook when it saved first", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const unsaved = "Couldn’t save to “Plan.msheet”. Your changes could not be saved in this browser; use Save as…";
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
  expect(within(screen.getByTestId("workbook-file-save-failure")).getAllByRole("button").map(button => button.textContent || button.getAttribute("aria-label")))
    .toEqual(["Retry", "Save as…", "Dismiss", "+1 more"]);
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
  // The other tab's Save keeps the link's identity.
  await repository.setLink(id, {...(await repository.link(id))!, version: entry.version,
    fingerprint: {size: newer.byteLength, lastModified: other.lastModified(seeded.handle)}});
  pressSave(other, stale);
  await waitFor(() => expect(stale.getByTestId("workbook-file-save-failure").querySelector('[data-testid="workbook-message-text"]')!.textContent)
    .toBe("Couldn’t save to “Plan.msheet”: this workbook was changed or deleted in another tab. Use Save as… to keep your version."));
  // Retry could never succeed from this tab: only Save as is offered.
  expect(within(stale.getByTestId("workbook-file-save-failure")).getAllByRole("button").map(button => button.textContent || button.getAttribute("aria-label")))
    .toEqual(["Save as…", "Dismiss"]);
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
    .toBe("Couldn’t save to “Plan.msheet”: permission denied. Your changes could not be saved in this browser either; use Save as…");
  expect(fake.bytes(handle)).toEqual(original);
});

it("rescues this tab's content through the warning's Save as when another tab deleted the workbook", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  // A browser without the save picker: Save as downloads.
  const fake = new FakeFileSystemAccess({savePicker: false}), {handle} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  await edit("Only in this tab");
  await waitFor(() => expect(saveState(screen)).toBe("Not saved to Plan.msheet yet"));
  const repository = new IndexedDbWorkbookLibrary(indexedDB), id = (await repository.active())!;
  const other = await openWorkbookLibraryHost(repository, {runtime: {rows: 20, cols: 10}, onError: () => {}, fileAccess: fake});
  try {await other.create(); await other.remove(id);} finally {other.dispose(); await other.flush();}
  pressSave(fake, screen);
  const warning = await screen.findByTestId("workbook-file-save-failure");
  expect(warning.querySelector('[data-testid="workbook-message-text"]')!.textContent).toBe("Couldn’t save to “Plan.msheet”: this workbook was changed or deleted in another tab. Use Save as… to keep your version.");
  fireEvent.click(within(warning).getByRole("button", {name: "Save as…"}));
  const dialog = await within(document.body).findByTestId("workbook-save-as-dialog");
  expect(within(dialog).getByTestId("workbook-save-as-extension").textContent).toBe(".msheet");
  fireEvent.click(within(dialog).getByTestId("workbook-save-as-download"));
  await waitFor(() => expect(downloads).toHaveLength(1));
  expect(await a1(downloads[0].bytes)).toBe("Only in this tab");
  expect(await a1(fake.bytes(handle))).toBe("On disk");
});

const messageText = (testId: string) => document.querySelector(`[data-testid="${testId}"] [data-testid="workbook-message-text"]`)?.textContent ?? null;
const openSaveAs = async () => {
  runAppMenuCommand(element!, "file-save-as");
  return within(document.body).findByTestId("workbook-save-as-dialog");
};

it("links a .msheet file dropped with its handle, read during the drop event", async () => {
  const fake = new FakeFileSystemAccess();
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  const handle = fake.addFile("Budget.msheet", await nativeBytes("Budget")), file = await fake.read(handle);
  const event = new Event("drop", {bubbles: true, cancelable: true});
  Object.defineProperty(event, "dataTransfer", {value: {types: ["Files"], files: [file], items: [fake.dropItem(file, handle)], dropEffect: "none"}});
  act(() => {screen.getByTestId("workbook-grid").dispatchEvent(event);});
  fake.endDrop();
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Budget.msheet"));
  expect(fake.droppedHandleCalls).toEqual([{duringDrop: true}]);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Budget");
  // Save writes the dropped file (its permission is requested in the Save gesture).
  await edit("Edited");
  pressSave(fake, screen);
  await waitFor(() => expect(messageText("workbook-save-confirmation")).toBe("Saved to “Budget.msheet”"));
  expect(await a1(fake.bytes(handle))).toBe("Edited");
});

it("Save as .msheet saves through the save picker, started in the click: Save links the file; a cancelled picker keeps the dialog", async () => {
  const fake = new FakeFileSystemAccess();
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  await edit("Mine");
  let dialog = await openSaveAs();
  const button = within(dialog).getByTestId("workbook-save-as-download");
  expect(button.textContent).toBe("Save");
  expect(within(dialog).getByRole("heading").textContent).toBe("Save as");
  expect(within(dialog).getByText("Saves the workbook to a file you choose. Later saves write that file.")).not.toBeNull();
  fake.queuePick(null);
  fake.gesture(() => fireEvent.click(button));
  await waitFor(() => expect(button.hasAttribute("disabled")).toBe(false));
  expect(fake.savePickerCalls).toEqual([{gesture: true, suggestedName: "Untitled spreadsheet.msheet"}]);
  expect(within(document.body).queryByTestId("workbook-save-as-dialog")).toBe(dialog);
  expect(within(dialog).queryByRole("alert")).toBeNull();
  // Other formats still download.
  fireEvent.click(within(dialog).getByRole("radio", {name: "Excel workbook (.xlsx)"}));
  expect(button.textContent).toBe("Download");
  expect(within(dialog).getByRole("heading").textContent).toBe("Save a copy to your computer");
  fireEvent.click(within(dialog).getByRole("radio", {name: "msheet workbook (.msheet)"}));
  const target = fake.addFile("New.msheet", new Uint8Array());
  fake.queuePick(target);
  fake.gesture(() => fireEvent.click(button));
  await waitFor(() => expect(within(document.body).queryByTestId("workbook-save-as-dialog")).toBeNull());
  await waitFor(() => expect(saveState(screen)).toBe("Saved to New.msheet"));
  expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("Saved to “New.msheet”");
  expect(await a1(fake.bytes(target))).toBe("Mine");
  expect(fake.savePickerCalls).toHaveLength(2);
  expect(downloads).toEqual([]);
  dialog = await openSaveAs();
  expect(within(dialog).getByTestId("workbook-save-as-download").textContent).toBe("Save");
});

it("Save as from a stale tab writes a copy of this tab's content and does not link it", async () => {
  const fake = new FakeFileSystemAccess();
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  await edit("This tab");
  const repository = new IndexedDbWorkbookLibrary(indexedDB), id = (await repository.active())!;
  const stored = await repository.get(id);
  await repository.save(id, stored.entry.version, await nativeBytes("Other tab"));
  const dialog = await openSaveAs();
  const target = fake.addFile("Rescue.msheet", new Uint8Array());
  fake.queuePick(target);
  fake.gesture(() => fireEvent.click(within(dialog).getByTestId("workbook-save-as-download")));
  await waitFor(() => expect(messageText("workbook-file-saved-copy")).toBe("Saved a copy to “Rescue.msheet”. It is not linked to this workbook."));
  expect(await a1(fake.bytes(target))).toBe("This tab");
  expect(saveState(screen)).toBe("Saved in this browser");
  expect(await repository.link(id)).toBeNull();
});

it("Open saved copy relinks the reopened file; a file that is not the copy's source is asked about on the first Save", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(indexedDB);
  const copy = await nativeBytes("Browser copy");
  const record = await repository.create(copy, null, "Plan.msheet", new File([new Uint8Array(copy)], "Plan.msheet", {lastModified: 5}));
  await repository.setActive(record.entry.id);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  const handle = fake.addFile("Plan.msheet", await nativeBytes("Changed on disk"));
  fake.queuePick(handle);
  act(() => screen.getByTestId("workbook-grid").focus());
  fake.gesture(() => fireEvent.keyDown(screen.getByTestId("workbook-grid"), {key: "o", ctrlKey: true}));
  const reopen = await within(document.body).findByTestId("workbook-reopen-dialog");
  fireEvent.click(within(reopen).getByRole("button", {name: "Open saved copy"}));
  await waitFor(() => expect(saveState(screen)).toBe("Not saved to Plan.msheet yet"));
  expect(await repository.link(record.entry.id)).toMatchObject({name: "Plan.msheet", version: null, fingerprint: null});
  pressSave(fake, screen);
  const changed = await within(document.body).findByRole("dialog", {name: "File changed on disk"});
  fireEvent.click(within(changed).getByRole("button", {name: "Overwrite Plan.msheet"}));
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  expect(await a1(fake.bytes(handle))).toBe("Browser copy");
});

it("marks linked workbooks in the Workbooks table and names the linked file on File > Save", async () => {
  const fake = new FakeFileSystemAccess();
  await seedLinked(fake);
  await new IndexedDbWorkbookLibrary(indexedDB).create(await nativeBytes("Other"), "Other");
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  expect(appMenuItem(element!, "file-save").getAttribute("title")).toBe("Saves to “Plan.msheet”");
  fireEvent.keyDown(document.activeElement ?? document.body, {key: "Escape"});
  runAppMenuCommand(element!, "file-workbooks");
  const library = await within(document.body).findByTestId("workbook-library");
  await waitFor(() => expect(within(library).getAllByTestId("library-entry")).toHaveLength(2));
  await waitFor(() => expect(within(library).getAllByTestId("library-entry").map(row =>
    [row.querySelector('[data-testid="library-entry-name"]')!.textContent, row.querySelectorAll("td")[1].textContent])
    // Both were saved at the same (frozen) time: their order is not the point.
    .sort(([a], [b]) => a!.localeCompare(b!))).toEqual([["Other", "Created here"], ["Plan", "Linked file"]]));
});

it("offers Stop saving to file when the linked file was moved or deleted; the header then says saved in this browser", async () => {
  const fake = new FakeFileSystemAccess(), {handle} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  await edit("Edited");
  fake.remove(handle);
  pressSave(fake, screen);
  const warning = await screen.findByTestId("workbook-file-save-failure");
  expect(messageText("workbook-file-save-failure"))
    .toBe("Couldn’t save to “Plan.msheet”: the file was moved or deleted. Your changes are kept in this browser.");
  expect(within(warning).getAllByRole("button").map(button => button.textContent || button.getAttribute("aria-label")))
    .toEqual(["Retry", "Save as…", "Stop saving to file", "Dismiss"]);
  fireEvent.click(within(warning).getByRole("button", {name: "Stop saving to file"}));
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  expect(screen.queryByTestId("workbook-file-save-failure")).toBeNull();
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  expect(await repository.link((await repository.active())!)).toBeNull();
  expect(appMenuItem(element!, "file-save").hasAttribute("title")).toBe(false);
});

it("does not write the file once another tab linked the workbook to another one: it names the new file, and Retry saves to it", async () => {
  const fake = new FakeFileSystemAccess(), {handle, original} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  const other = await openWorkbookLibraryHost(repository, {runtime: {rows: 20, cols: 10}, onError: () => {}, fileAccess: fake});
  const target = fake.addFile("New.msheet", new Uint8Array());
  fake.queuePick(target);
  try {
    await fake.gesture(() => fake.pickSave!("New.msheet"));
    expect(await other.saveToNewFile(target)).toEqual({linked: true});
  } finally {other.dispose(); await other.flush();}
  const written = fake.bytes(target);
  await edit("From this tab");
  pressSave(fake, screen);
  await waitFor(() => expect(messageText("workbook-file-save-failure"))
    .toBe("This workbook is now linked to “New.msheet” (changed in another tab). Press Save again to save to it."));
  expect(fake.bytes(handle)).toEqual(original);
  expect(fake.bytes(target)).toEqual(written);
  expect(saveState(screen)).toBe("Not saved to New.msheet yet");
  fake.gesture(() => fireEvent.click(within(screen.getByTestId("workbook-file-save-failure")).getByRole("button", {name: "Retry"})));
  await waitFor(() => expect(messageText("workbook-save-confirmation")).toBe("Saved to “New.msheet”"));
  expect(await a1(fake.bytes(target))).toBe("From this tab");
  expect(fake.bytes(handle)).toEqual(original);
});

it("says when Open saved copy could not link the reopened file", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(indexedDB);
  const copy = await nativeBytes("Browser copy");
  const record = await repository.create(copy, null, "Plan.msheet", new File([new Uint8Array(copy)], "Plan.msheet", {lastModified: 5}));
  await repository.setActive(record.entry.id);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  const handle = fake.addFile("Plan.msheet", await nativeBytes("Changed on disk"));
  vi.spyOn(IndexedDbWorkbookLibrary.prototype, "setLink").mockRejectedValue(new Error("QuotaExceededError"));
  fake.queuePick(handle);
  act(() => screen.getByTestId("workbook-grid").focus());
  fake.gesture(() => fireEvent.keyDown(screen.getByTestId("workbook-grid"), {key: "o", ctrlKey: true}));
  fireEvent.click(within(await within(document.body).findByTestId("workbook-reopen-dialog")).getByRole("button", {name: "Open saved copy"}));
  await waitFor(() => expect(messageText("workbook-relink-failure"))
    .toBe("Couldn’t link “Plan.msheet” to this workbook. It is saved only in this browser."));
  expect(saveState(screen)).toBe("Saved in this browser");
});

it("relinks a reopened file with the saved copy's metadata but other bytes as unknown: Save asks, and Cancel leaves the file", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(indexedDB);
  const copy = await nativeBytes("Browser copy"), disk = copy.slice(); disk[disk.length - 1] ^= 1;
  const handle = fake.addFile("Plan.msheet", disk);
  // The saved copy's source has the disk file's name, size and last-modified time.
  const record = await repository.create(copy, null, "Plan.msheet", new File([new Uint8Array(disk)], "Plan.msheet", {lastModified: fake.lastModified(handle)}));
  await repository.setActive(record.entry.id);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  fake.queuePick(handle);
  act(() => screen.getByTestId("workbook-grid").focus());
  fake.gesture(() => fireEvent.keyDown(screen.getByTestId("workbook-grid"), {key: "o", ctrlKey: true}));
  fireEvent.click(within(await within(document.body).findByTestId("workbook-reopen-dialog")).getByRole("button", {name: "Open saved copy"}));
  await waitFor(() => expect(saveState(screen)).toBe("Not saved to Plan.msheet yet"));
  pressSave(fake, screen);
  const changed = await within(document.body).findByRole("dialog", {name: "File changed on disk"});
  fireEvent.click(within(changed).getByRole("button", {name: "Cancel"}));
  await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "File changed on disk"})).toBeNull());
  await act(async () => {});
  expect(fake.bytes(handle)).toEqual(disk);
});

it("shows the Save as rescue copy's notice at once, over the browser save failure", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const fake = new FakeFileSystemAccess();
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  vi.spyOn(IndexedDbWorkbookLibrary.prototype, "save").mockRejectedValue(new Error("QuotaExceededError"));
  await edit("Unsaved");
  await waitFor(() => expect(screen.getByTestId("workbook-message-area").dataset.tier).toBe("saveFailure"));
  const dialog = await openSaveAs();
  const target = fake.addFile("Rescue.msheet", new Uint8Array());
  fake.queuePick(target);
  fake.gesture(() => fireEvent.click(within(dialog).getByTestId("workbook-save-as-download")));
  await waitFor(() => expect(screen.getByTestId("workbook-message-area").dataset.tier).toBe("confirmation"));
  expect(messageText("workbook-file-saved-copy")).toBe("Saved a copy to “Rescue.msheet”. It is not linked to this workbook.");
  expect(await a1(fake.bytes(target))).toBe("Unsaved");
});

it("pairs each dropped file with its own handle: only the opened workbook's file is written", async () => {
  const fake = new FakeFileSystemAccess();
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  const notesHandle = fake.addFile("notes.txt", new TextEncoder().encode("notes")), notes = await fake.read(notesHandle);
  const budgetHandle = fake.addFile("Budget.msheet", await nativeBytes("Budget")), budget = await fake.read(budgetHandle);
  const event = new Event("drop", {bubbles: true, cancelable: true});
  Object.defineProperty(event, "dataTransfer", {value: {types: ["Files"], files: [notes, budget],
    items: [fake.dropItem(notes, notesHandle), fake.dropItem(budget, budgetHandle)], dropEffect: "none"}});
  act(() => {screen.getByTestId("workbook-grid").dispatchEvent(event);});
  fake.endDrop();
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Budget.msheet"));
  expect(fake.droppedHandleCalls).toEqual([{duringDrop: true}, {duringDrop: true}]);
  await edit("Edited");
  pressSave(fake, screen);
  await waitFor(() => expect(messageText("workbook-save-confirmation")).toBe("Saved to “Budget.msheet”"));
  expect(await a1(fake.bytes(budgetHandle))).toBe("Edited");
  expect(new TextDecoder().decode(fake.bytes(notesHandle))).toBe("notes");
});

it("Replace through the picker links only the newly picked file of the same name", async () => {
  const fake = new FakeFileSystemAccess(), {handle: old, original} = await seedLinked(fake);
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved to Plan.msheet"));
  const repository = new IndexedDbWorkbookLibrary(indexedDB), oldId = (await repository.active())!;
  const picked = fake.addFile("Plan.msheet", await nativeBytes("Other folder"));
  fake.queuePick(picked);
  act(() => screen.getByTestId("workbook-grid").focus());
  fake.gesture(() => fireEvent.keyDown(screen.getByTestId("workbook-grid"), {key: "o", ctrlKey: true}));
  fireEvent.click(within(await within(document.body).findByTestId("workbook-reopen-dialog")).getByRole("button", {name: "Replace saved copy"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Other folder"));
  const newId = (await repository.active())!;
  expect(newId).not.toBe(oldId);
  expect(await repository.linkedIds()).toEqual([newId]);
  await edit("Edited");
  pressSave(fake, screen);
  await waitFor(() => expect(messageText("workbook-save-confirmation")).toBe("Saved to “Plan.msheet”"));
  expect(await a1(fake.bytes(picked))).toBe("Edited");
  expect(fake.bytes(old)).toEqual(original);
});

it("reports a save picker that fails, then downloads on the next Save as without the picker", async () => {
  const fake = new FakeFileSystemAccess();
  const screen = await mount(fake);
  await waitFor(() => expect(saveState(screen)).toBe("Saved in this browser"));
  const dialog = await openSaveAs();
  fake.queuePick(new DOMException("The picker is blocked.", "SecurityError"));
  fake.gesture(() => fireEvent.click(within(dialog).getByTestId("workbook-save-as-download")));
  await waitFor(() => expect(within(dialog).getByRole("alert").textContent).toBe("Could not save a copy. Please try again."));
  const button = within(dialog).getByTestId("workbook-save-as-download");
  await waitFor(() => expect(button.textContent).toBe("Download"));
  fake.gesture(() => fireEvent.click(button));
  await waitFor(() => expect(downloads.map(download => download.fileName)).toEqual(["Untitled spreadsheet.msheet"]));
  expect(fake.savePickerCalls).toHaveLength(1);
});
