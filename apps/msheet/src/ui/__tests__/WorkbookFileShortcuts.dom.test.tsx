// @vitest-environment jsdom
import {appMenuItem, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";

afterEach(() => {cleanup(); vi.restoreAllMocks();});
function mount(onNewWorkbook = vi.fn()) {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  let finishSave!: () => void;
  const onSaveCopy = vi.fn(() => new Promise<void>(resolve => {finishSave = resolve;})), onError = vi.fn();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onNewWorkbook={onNewWorkbook}
    onOpenFile={async () => {}} onSaveCopy={onSaveCopy} onError={onError} viewport={{width: 700, height: 300, scrollLeft: 0, scrollTop: 0}} />);
  return {view, session, onNewWorkbook, onSaveCopy, onError, finishSave: () => finishSave(), dispose() {view.unmount(); controller.dispose(); session.dispose();}};
}
it("routes file shortcuts through the File menu's host commands and ignores editing, dialogs, composition and duplicate saves", async () => {
  const host = mount(), {view, session, onNewWorkbook, onSaveCopy} = host;
  const press = (key: string, extra = {}) => fireEvent.keyDown(document, {key, ctrlKey: true, ...extra});
  press("n"); press("n", {ctrlKey: false, metaKey: true});
  expect(onNewWorkbook).toHaveBeenCalledTimes(2);
  press("n", {shiftKey: true}); press("n", {altKey: true}); press("n", {isComposing: true});
  expect(onNewWorkbook).toHaveBeenCalledTimes(2);
  const fileClick = vi.spyOn(view.getByTestId("workbook-open-file"), "click").mockImplementation(() => {});
  press("o"); expect(fileClick).toHaveBeenCalledOnce();
  // Shift+mod+S opens Save as… (one dialog however often it is pressed); nothing downloads before Download.
  press("s", {shiftKey: true});
  const saveAs = await view.findByRole("dialog", {name: "Save a copy to your computer"});
  press("s", {shiftKey: true});
  expect(view.getAllByRole("dialog")).toHaveLength(1); expect(onSaveCopy).not.toHaveBeenCalled();
  fireEvent.keyDown(saveAs, {key: "Escape"});
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(onSaveCopy).not.toHaveBeenCalled();
  expect((appMenuItem(view.container, "file-save-as") as HTMLButtonElement).disabled).toBe(false);
  fireEvent.keyDown(document, {key: "Escape"});
  await act(async () => {session.beginEdit("draft");});
  press("n"); press("o"); press("s", {shiftKey: true}); press("p");
  expect(onNewWorkbook).toHaveBeenCalledTimes(2); expect(fileClick).toHaveBeenCalledOnce();
  await act(async () => {});
  expect(view.queryByRole("dialog")).toBeNull(); expect(view.queryByTestId("print-preview")).toBeNull();
  await act(async () => {session.cancelEdit();});
  runAppMenuCommand(view.container, "find");
  press("n"); expect(onNewWorkbook).toHaveBeenCalledTimes(2);
  fireEvent.keyDown(view.getByTestId("find-query-input"), {key: "Escape"});
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  press("p"); await waitFor(() => expect(view.getByTestId("print-preview")).toBeTruthy());
  press("n"); expect(onNewWorkbook).toHaveBeenCalledTimes(2);
  host.dispose(); press("n"); expect(onNewWorkbook).toHaveBeenCalledTimes(2);
});
it("reports a New workbook failure without hiding the current grid", () => {
  const failure = new Error("host failed"), host = mount(vi.fn(() => {throw failure;}));
  runAppMenuCommand(host.view.container, "file-new-workbook");
  expect(host.view.getByRole("alert").textContent).toContain("The new workbook could not be created.");
  expect(host.view.getByTestId("workbook-grid")).toBeTruthy(); expect(host.onError).toHaveBeenCalledWith(failure); host.dispose();
});
