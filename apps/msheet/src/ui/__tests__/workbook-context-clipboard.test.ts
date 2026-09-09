// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {runWorkbookContextClipboard} from "../workbook-context-clipboard";
import {handleWorkbookTextCopyEvent} from "../workbook-text-copy-event";
import {handleWorkbookTextPasteEvent} from "../workbook-text-paste-event";
afterEach(() => {vi.restoreAllMocks(); vi.unstubAllGlobals();});
it("uses the native rich copy path and reads captured formulas back from system clipboard data", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("2\t=A1*2"); session.goTo("A1:B1");
  const values = new Map<string, string>();
  Object.defineProperty(document, "execCommand", {configurable: true, value: vi.fn((mode: string) => {
    if (mode === "paste") return false;
    handleWorkbookTextCopyEvent({defaultPrevented: false, preventDefault() {}, clipboardData: {setData: (type, text) => values.set(type, text)}}, controller, "grid"); return true;
  })});
  const focus = vi.fn(); await runWorkbookContextClipboard("copy", controller, () => true, focus);
  expect(focus).toHaveBeenCalledTimes(1); expect(values.has("application/x-msheet-capture")).toBe(true);
  vi.stubGlobal("navigator", {clipboard: {read: async () => [{types: [...values.keys()], getType: async (type: string) => ({text: async () => values.get(type)!})}]}});
  session.goTo("D2");
  expect((await runWorkbookContextClipboard("paste", controller, () => true, focus))?.status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 4})?.input).toBe("=D2*2");
  controller.dispose(); session.dispose();
});
it("prefers a native rich paste event over a lossy asynchronous text read", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("2\t=A1*2"); session.goTo("A1:B1");
  const values = new Map<string, string>();
  handleWorkbookTextCopyEvent({defaultPrevented: false, preventDefault() {}, clipboardData: {setData: (type, text) => values.set(type, text)}}, controller, "grid");
  session.goTo("D2");
  let pending: ReturnType<typeof handleWorkbookTextPasteEvent> = null;
  Object.defineProperty(document, "execCommand", {configurable: true, value: vi.fn((mode: string) => {
    expect(mode).toBe("paste");
    pending = handleWorkbookTextPasteEvent({defaultPrevented: false, preventDefault() {},
      clipboardData: {types: [...values.keys()], getData: type => values.get(type) ?? ""}}, controller, "grid");
    return true;
  })});
  const readText = vi.fn(async () => "2\t4"); vi.stubGlobal("navigator", {clipboard: {readText}});
  expect(await runWorkbookContextClipboard("paste", controller, () => true, () => {})).toBeNull();
  await pending;
  expect(readText).not.toHaveBeenCalled();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 4})?.input).toBe("=D2*2");
  controller.dispose(); session.dispose();
});
it("falls back after native paste throws and refuses focus-induced destination changes", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const exec = vi.fn(() => {throw new Error("Native paste unavailable");});
  Object.defineProperty(document, "execCommand", {configurable: true, value: exec});
  const readText = vi.fn(async () => "5"); vi.stubGlobal("navigator", {clipboard: {readText}});
  expect((await runWorkbookContextClipboard("paste", controller, () => true, () => {}))?.status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 5});
  let current = true;
  await expect(runWorkbookContextClipboard("paste", controller, () => current, () => {current = false;})).rejects.toThrow("destination changed");
  expect(exec).toHaveBeenCalledTimes(1); expect(readText).toHaveBeenCalledTimes(1);
  controller.dispose(); session.dispose();
});
it("reports unavailable clipboard writes and ignores changed paste destinations", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  Object.defineProperty(document, "execCommand", {configurable: true, value: vi.fn(() => false)});
  await expect(runWorkbookContextClipboard("cut", controller, () => true, () => {})).rejects.toThrow("Clipboard access");
  let current = true;
  vi.stubGlobal("navigator", {clipboard: {readText: async () => {current = false; return "ignored";}}});
  await expect(runWorkbookContextClipboard("paste", controller, () => current, () => {})).rejects.toThrow("destination changed");
  expect(session.snapshot().history.undoDepth).toBe(0); controller.dispose(); session.dispose();
});
