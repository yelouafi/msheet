// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {ToolbarAdaptiveGroup, WorkbookToolbar} from "../WorkbookToolbar";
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
/** The first control's name of each group in the overflow panel, in panel order. */
const overflowGroups = (overflow: HTMLElement) => Array.from(overflow.querySelectorAll<HTMLElement>("button, select, input"))
  .reduce<{group: Element; name: string}[]>((groups, control) => {
    const group = control.closest("[data-toolbar-group]")!;
    if (!groups.some(entry => entry.group === group)) groups.push({group, name: control.getAttribute("aria-label") ?? control.textContent ?? ""});
    return groups;
  }, []).map(entry => entry.name);
it("shows only the groups that collapsed at the current width in the overflow, in toolbar order", async () => {
  const host = await mount();
  try {
    const toolbar = host.view.getByTestId("workbook-command-toolbar"), controls = within(toolbar);
    expect(host.view.getAllByRole("toolbar")).toHaveLength(1);
    const more = controls.getByTestId("workbook-command-toolbar-more"), overflow = controls.getByTestId("workbook-command-toolbar-overflow");
    // Wide: every group fits, so there is no overflow to open.
    expect(toolbar.dataset.layoutMode).toBe("full");
    expect(more.hidden).toBe(true);
    expect(overflow.hidden).toBe(true);
    expect(overflow.querySelectorAll("button, select, input")).toHaveLength(0);
    // File, protection, view and other menu commands are not toolbar controls at any width.
    for (const name of ["Save a Copy", "Print settings", "Protect Sheet", "Border options", "Fill series…", "Go To"])
      expect(controls.queryByRole("button", {name, hidden: true})).toBeNull();
    host.resize(1400); expect(toolbar.dataset.layoutMode).toBe("compact");
    expect(more.hidden).toBe(false);
    fireEvent.click(more); expect(overflow.hidden).toBe(false);
    expect(overflowGroups(overflow)).toEqual(["Currency format", "Create filter"]);
    expect(within(overflow).getByRole("group", {name: "Data and insert"})).toBeTruthy();
    host.resize(760); expect(toolbar.dataset.layoutMode).toBe("condensed");
    expect(overflowGroups(overflow)).toEqual(["Copy", "Currency format", "Font family", "Decrease font size", "Increase font size",
      "Underline (Ctrl+U)", "Strikethrough", "Text color", "Align Left", "Create filter"]);
    expect(controls.getByRole("button", {name: "Search commands"})).toBeTruthy();
    host.resize(1400);
    expect(overflowGroups(overflow)).toEqual(["Currency format", "Create filter"]);
    // Back to wide: the overflow closes and its trigger hides.
    host.resize(2000); expect(toolbar.dataset.layoutMode).toBe("full");
    expect(more.hidden).toBe(true); expect(more.getAttribute("aria-expanded")).toBe("false"); expect(overflow.hidden).toBe(true);
    expect(overflow.querySelectorAll("button, select, input")).toHaveLength(0);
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

it("executes Trim Whitespace from the compact toolbar and restores grid focus", async () => {
  const host = await mount();
  try {
    await act(async () => {await host.session.pasteText("  Compact   toolbar  ");});
    const before = host.session.snapshot();
    const toolbar = host.view.getByTestId("workbook-formatting-toolbar"), controls = within(toolbar);
    host.resize(1400);
    expect(toolbar.dataset.layoutMode).toBe("compact");
    expect(controls.queryByRole("button", {name: "Trim whitespace"})).toBeNull();
    fireEvent.click(controls.getByRole("button", {name: "More tools"}));
    fireEvent.click(controls.getByRole("button", {name: "Trim whitespace"}));
    await waitFor(() => {
      expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Compact toolbar");
      expect(document.activeElement).toBe(host.view.getByTestId("workbook-grid"));
    });
    // The overflow panel retains controls without publishing another command.
    fireEvent.click(controls.getByRole("button", {name: "More tools"}));
    expect(controls.queryByRole("button", {name: "Trim whitespace"})).toBeNull();
    expect(host.session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await host.session.undo();});
    expect(host.session.snapshot().workbook.document()).toEqual(before.workbook.document());
  } finally {host.dispose();}
});

it("supports keyboard navigation through expanded compact toolbar controls", async () => {
  const host = await mount(), user = userEvent.setup();
  try {
    const before = host.session.snapshot();
    host.resize(760);
    const controls = within(host.view.getByTestId("workbook-formatting-toolbar"));
    const trigger = controls.getByRole("button", {name: "More tools"});
    trigger.focus(); await user.keyboard("{Enter}");
    expect(trigger.getAttribute("aria-expanded")).toBe("true");
    expect(controls.getByRole("group", {name: "More tools"})).toBeTruthy();
    // End reaches the last control of the last collapsed group (the overflow holds only collapsed groups).
    await user.keyboard("{End}");
    expect(document.activeElement).toBe(controls.getByRole("button", {name: "Find"}));
    controls.getByRole("button", {name: "Create table"}).focus();
    await user.keyboard("{Home}");
    expect(document.activeElement).toBe(controls.getByRole("button", {name: "Undo"}));
    const left = controls.getByRole("button", {name: /align left/i});
    left.focus(); await user.keyboard("{ArrowRight}");
    expect(document.activeElement).toBe(controls.getByRole("button", {name: /align center/i}));
    await user.keyboard("{ArrowLeft}"); expect(document.activeElement).toBe(left);
    await user.keyboard("{Escape}");
    expect(trigger.getAttribute("aria-expanded")).toBe("false");
    expect(document.activeElement).toBe(trigger);
    expect(controls.queryByRole("button", {name: /align left/i})).toBeNull();
    expect(host.session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(host.session.snapshot().history).toEqual(before.history);
  } finally {host.dispose();}
});

it("keeps toolbar order in the overflow for a group that mounts after the others collapsed", () => {
  // Without layout measurement, a narrow viewport starts the toolbar compact: every "full" group collapses.
  vi.stubGlobal("ResizeObserver", undefined);
  vi.stubGlobal("matchMedia", (query: string) => ({matches: query === "(max-width: 1100px)", media: query, addEventListener() {}, removeEventListener() {}}));
  const toolbar = (middle: boolean) => <WorkbookToolbar label="Tools" moreLabel="More tools" testId="tools" primary={<>
    <ToolbarAdaptiveGroup><button type="button">First</button></ToolbarAdaptiveGroup>
    {middle ? <ToolbarAdaptiveGroup><button type="button">Middle</button></ToolbarAdaptiveGroup> : null}
    <ToolbarAdaptiveGroup><button type="button">Last</button></ToolbarAdaptiveGroup>
  </>} />;
  const view = render(toolbar(false)), overflow = view.getByTestId("tools-overflow");
  expect(view.getByTestId("tools").dataset.layoutMode).toBe("compact");
  const names = () => Array.from(overflow.querySelectorAll("button")).map(button => button.textContent);
  expect(names()).toEqual(["First", "Last"]);
  view.rerender(toolbar(true));
  expect(names()).toEqual(["First", "Middle", "Last"]);
  view.rerender(toolbar(false));
  expect(names()).toEqual(["First", "Last"]);
  view.unmount();
});

it("measures the compact layout without the groups that collapsed, so it does not condense needlessly", () => {
  vi.stubGlobal("ResizeObserver", class {observe() {} unobserve() {} disconnect() {}});
  // Each control left in the toolbar row takes 100px; the row has 450px.
  vi.spyOn(HTMLElement.prototype, "clientWidth", "get").mockImplementation(function(this: HTMLElement) {
    return this.dataset.testid === "tools-content" ? 450 : 0;
  });
  vi.spyOn(HTMLElement.prototype, "scrollWidth", "get").mockImplementation(function(this: HTMLElement) {
    return this.dataset.testid === "tools-content" ? this.querySelectorAll("button").length * 100 : 0;
  });
  const buttons = (names: string[]) => names.map(name => <button key={name} type="button">{name}</button>);
  const view = render(<WorkbookToolbar label="Tools" moreLabel="More tools" testId="tools" primary={<>
    <button type="button">Always</button>
    <ToolbarAdaptiveGroup>{buttons(["A1", "A2", "A3"])}</ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup priority="compact">{buttons(["C1", "C2"])}</ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup>{buttons(["B1", "B2", "B3"])}</ToolbarAdaptiveGroup>
  </>} />);
  expect(view.getByTestId("tools").dataset.layoutMode).toBe("compact");
  expect(Array.from(view.getByTestId("tools-content").querySelectorAll("button")).map(button => button.textContent)).toEqual(["Always", "C1", "C2"]);
  expect(Array.from(view.getByTestId("tools-overflow").querySelectorAll("button")).map(button => button.textContent)).toEqual(["A1", "A2", "A3", "B1", "B2", "B3"]);
  view.unmount();
});

it("widens back to the full layout once the row fits it without the hidden More tools trigger", () => {
  const callbacks = new Set<() => void>();
  vi.stubGlobal("ResizeObserver", class {
    callback: () => void;
    constructor(callback: () => void) {this.callback = callback; callbacks.add(callback);}
    observe() {} unobserve() {} disconnect() {callbacks.delete(this.callback);}
  });
  // The row is `width` px; a visible More tools trigger (32px with its gap) takes room from the content.
  let width = 2000;
  const more = () => document.querySelector<HTMLElement>('[data-testid="tools-more"]');
  vi.spyOn(HTMLElement.prototype, "offsetWidth", "get").mockImplementation(function(this: HTMLElement) {
    return this.dataset.testid === "tools-more" && !this.hidden ? 32 : 0;
  });
  vi.spyOn(HTMLElement.prototype, "clientWidth", "get").mockImplementation(function(this: HTMLElement) {
    return this.dataset.testid === "tools-content" ? width - (more()?.hidden === false ? 32 : 0) : 0;
  });
  vi.spyOn(HTMLElement.prototype, "scrollWidth", "get").mockImplementation(function(this: HTMLElement) {
    if (this.dataset.testid !== "tools-content") return 0;
    const mode = this.closest('[role="toolbar"]')?.getAttribute("data-layout-mode");
    return mode === "full" ? 1900 : mode === "compact" ? 800 : 300;
  });
  const view = render(<WorkbookToolbar label="Tools" moreLabel="More tools" testId="tools" primary={<>
    <ToolbarAdaptiveGroup><button type="button">Group</button></ToolbarAdaptiveGroup></>} />);
  const resize = (next: number) => act(() => {width = next; for (const callback of [...callbacks]) callback();});
  const toolbar = view.getByTestId("tools");
  expect(toolbar.dataset.layoutMode).toBe("full");
  resize(1500); expect(toolbar.dataset.layoutMode).toBe("compact"); expect(more()!.hidden).toBe(false);
  // 1910px holds the 1900px full layout once the trigger hides, though the content is only 1878px while it shows.
  resize(1910);
  expect(toolbar.dataset.layoutMode).toBe("full");
  expect(more()!.hidden).toBe(true);
  expect(view.getByTestId("tools-overflow").querySelectorAll("button")).toHaveLength(0);
  view.unmount();
});
