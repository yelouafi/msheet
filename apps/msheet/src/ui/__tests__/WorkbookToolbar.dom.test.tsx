// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Responsive toolbars must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});
async function mount() {
  const callbacks = new Set<() => void>();
  vi.stubGlobal("ResizeObserver", class {
    callback: () => void;
    constructor(callback: () => void) {this.callback = callback; callbacks.add(callback);}
    observe() {} unobserve() {} disconnect() {callbacks.delete(this.callback);}
  });
  let width = 2000;
  vi.spyOn(HTMLElement.prototype, "clientWidth", "get").mockImplementation(function(this: HTMLElement) {
    return this.dataset.testid?.endsWith("toolbar-content") ? width : 0;
  });
  vi.spyOn(HTMLElement.prototype, "scrollWidth", "get").mockImplementation(function(this: HTMLElement) {
    if (!this.dataset.testid?.endsWith("toolbar-content")) return 0;
    const mode = this.closest('[role="toolbar"]')?.getAttribute("data-layout-mode");
    return mode === "full" ? 1900 : mode === "compact" ? 800 : 300;
  });
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Name\tValue\nA\t10");
  const saveCopy = vi.fn(async () => {throw Error("download failed");});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={vi.fn()} onSaveCopy={saveCopy}
    viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  return {view, session, saveCopy, resize(next: number) {act(() => {width = next; for (const callback of [...callbacks]) callback();});},
    dispose() {view.unmount(); controller.dispose(); session.dispose(); expect(callbacks.size).toBe(0);}};
}
it("condenses measured controls, keeps overflow mounted, restores focus and expands again", async () => {
  const host = await mount();
  try {
    const toolbar = host.view.getByTestId("workbook-command-toolbar"), controls = within(toolbar);
    const save = controls.getByRole("button", {name: "Save a Copy"});
    expect(toolbar.dataset.layoutMode).toBe("full");
    host.resize(1400); expect(toolbar.dataset.layoutMode).toBe("compact");
    expect(controls.queryByRole("button", {name: "Save a Copy"})).toBeNull(); expect(save.isConnected).toBe(true);
    const more = controls.getByRole("button", {name: "More tools"}); fireEvent.click(more);
    expect(controls.getByRole("button", {name: "Save a Copy"})).toBe(save);
    save.focus(); fireEvent.keyDown(save, {key: "Escape"}); expect(document.activeElement).toBe(more);
    expect(controls.queryByRole("button", {name: "Save a Copy"})).toBeNull();
    host.resize(760); expect(toolbar.dataset.layoutMode).toBe("condensed");
    expect(controls.getByRole("button", {name: "Search commands"})).toBeTruthy();
    host.resize(2000); expect(toolbar.dataset.layoutMode).toBe("full");
    expect(controls.getByRole("button", {name: "Save a Copy"})).toBe(save);
    save.focus(); host.resize(1400);
    expect(controls.getByRole("button", {name: "Save a Copy"})).toBe(save);
    expect(more.getAttribute("aria-expanded")).toBe("true");
  } finally {host.dispose();}
});
it("keeps menu-triggered file errors and open dialogs visible outside collapsed controls", async () => {
  const host = await mount();
  try {
    host.resize(760);
    const menubar = within(host.view.getByRole("menubar"));
    fireEvent.click(menubar.getByRole("menuitem", {name: "File"}));
    fireEvent.click(within(menubar.getByRole("menu", {name: "File"})).getByRole("menuitem", {name: /Save a Copy/}));
    await waitFor(() => expect(host.saveCopy).toHaveBeenCalledOnce());
    const alert = await host.view.findByRole("alert"); expect(alert.closest("[hidden]")).toBeNull();
    const formatting = within(host.view.getByTestId("workbook-formatting-toolbar"));
    fireEvent.click(formatting.getByRole("button", {name: "More tools"}));
    fireEvent.click(formatting.getByRole("button", {name: "Create table"}));
    const dialog = await host.view.findByRole("dialog");
    fireEvent.click(formatting.getByRole("button", {name: "More tools"}));
    expect(dialog.closest("[hidden]")).toBeNull(); expect(host.view.getByRole("dialog")).toBe(dialog);
  } finally {host.dispose();}
});
