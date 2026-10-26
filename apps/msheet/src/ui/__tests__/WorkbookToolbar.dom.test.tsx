// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {ToolbarAdaptiveGroup, WorkbookToolbar} from "../WorkbookToolbar";
import {appMenuItem, mockToolbarLayout, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Responsive toolbars must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});

/**
 * The workspace toolbar with 300px of fixed controls and nine 100px collapsible groups (1200px in all): copy..paste,
 * the currency/percent/decimal shortcuts ("full" priority), font family, the two font size steps, underline,
 * strikethrough, the color/conditional format/borders group and alignment.
 */
async function mount() {
  const layout = mockToolbarLayout({width: 2000});
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Name\tValue\nA\t10");
  const saveCopy = vi.fn(async () => {throw Error("download failed");});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={vi.fn()} onSaveCopy={saveCopy}
    onDisplayLanguageChange={() => {}} viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  return {view, session, saveCopy, resize: layout.resize,
    dispose() {view.unmount(); controller.dispose(); session.dispose(); expect(layout.callbacks.size).toBe(0);}};
}
/** The first control's name of each group in the overflow panel, in panel order. */
const overflowGroups = (overflow: HTMLElement) => Array.from(overflow.querySelectorAll<HTMLElement>("[data-toolbar-group]"))
  .map(group => group.querySelector("button, select, input")?.getAttribute("aria-label") ?? "");

it("collapses groups one at a time from the measured free width, lowest priority and rightmost first", async () => {
  const host = await mount();
  try {
    const toolbar = host.view.getByTestId("workbook-command-toolbar"), controls = within(toolbar);
    expect(host.view.getAllByRole("toolbar")).toHaveLength(1);
    const more = controls.getByTestId("workbook-command-toolbar-more"), overflow = controls.getByTestId("workbook-command-toolbar-overflow");
    // Wide: every group fits, so there is no overflow to open.
    expect([toolbar.dataset.layoutMode, more.hidden, overflow.hidden]).toEqual(["full", true, true]);
    expect(overflow.querySelectorAll("button, select, input")).toHaveLength(0);
    // 1150px less the trigger holds all but one 100px group: the "full" priority shortcuts go first.
    host.resize(1150);
    expect([toolbar.dataset.layoutMode, more.hidden]).toEqual(["compact", false]);
    fireEvent.click(more); expect(overflow.hidden).toBe(false);
    expect(overflowGroups(overflow)).toEqual(["Currency format"]);
    // 760px: then the rightmost "compact" groups, only as many as needed; copy, font family and size stay inline.
    host.resize(760);
    expect(overflowGroups(overflow)).toEqual(["Currency format", "Underline (Ctrl+U)", "Strikethrough", "Text color", "Align left"]);
    expect(controls.getByTestId("workbook-command-toolbar-content").querySelectorAll("[data-toolbar-group]")).toHaveLength(4);
    expect(controls.getByRole("button", {name: "Search commands"})).toBeTruthy();
    host.resize(300); expect(toolbar.dataset.layoutMode).toBe("condensed");
    expect(overflowGroups(overflow)).toHaveLength(9);
    // Back to wide: the overflow closes and its trigger hides.
    host.resize(2000);
    expect([toolbar.dataset.layoutMode, more.hidden, more.getAttribute("aria-expanded"), overflow.hidden]).toEqual(["full", true, "false", true]);
    expect(overflow.querySelectorAll("button, select, input")).toHaveLength(0);
  } finally {host.dispose();}
});

it("keeps commands with no toolbar slot out of the toolbar and its overflow at every width, and in the menus", async () => {
  const host = await mount();
  try {
    const toolbar = host.view.getByTestId("workbook-command-toolbar");
    const names = ["Create filter", "Trim whitespace", "Remove duplicates", "Text to columns", "Create table", "Insert chart", "Create PivotTable", "Find", "Settings"];
    for (const width of [2000, 760, 300]) {
      host.resize(width);
      for (const name of names) expect([width, name, within(toolbar).queryByRole("button", {name, hidden: true})]).toEqual([width, name, null]);
    }
    // File, protection, view and other menu commands are not toolbar controls either.
    for (const name of ["Save a copy", "Print settings", "Protect sheet", "Border options", "Fill series…", "Go to"])
      expect(within(toolbar).queryByRole("button", {name, hidden: true})).toBeNull();
    for (const id of ["create-filter", "trim-whitespace", "remove-duplicates", "text-to-columns", "create-table", "insert-chart", "insert-pivot-table", "find", "settings"]) {
      expect(appMenuItem(host.view.container, id).dataset.commandId).toBe(id);
      fireEvent.keyDown(document, {key: "Escape"});
    }
  } finally {host.dispose();}
});

it("divides the overflow by toolbar section, showing no divider above the first, without the row's own separators", async () => {
  const host = await mount();
  try {
    const toolbar = host.view.getByTestId("workbook-command-toolbar"), controls = within(toolbar);
    host.resize(300);
    const more = controls.getByTestId("workbook-command-toolbar-more");
    expect([more.getAttribute("aria-label"), more.title]).toEqual(["More tools", "More tools"]);
    fireEvent.click(more);
    const overflow = controls.getByTestId("workbook-command-toolbar-overflow");
    // Each group's first control and whether a section divider shows before it.
    const sections = () => Array.from(overflow.querySelectorAll<HTMLElement>("[data-toolbar-group]")).map(group => {
      const divider = group.previousElementSibling as HTMLElement | null;
      return [group.querySelector("button, select, input")?.getAttribute("aria-label"), divider?.hasAttribute("data-overflow-divider") === true && !divider.hidden];
    });
    expect(sections()).toEqual([["Copy", false], ["Currency format", true], ["Font family", false], ["Decrease font size", false],
      ["Increase font size", false], ["Underline (Ctrl+U)", true], ["Strikethrough", false], ["Text color", false], ["Align left", true]]);
    expect(overflow.querySelectorAll("[data-toolbar-group] .w-px")).toHaveLength(0);
    expect(toolbar.querySelector("[data-testid=workbook-command-toolbar-content] .w-px")).not.toBeNull();
    // A group that continues a section starts one when the group it continues stays in the row.
    host.resize(760);
    expect(sections()).toEqual([["Currency format", false], ["Underline (Ctrl+U)", true], ["Strikethrough", false], ["Text color", false], ["Align left", true]]);
    host.resize(1150);
    expect(sections()).toEqual([["Currency format", false]]);
  } finally {host.dispose();}
});

it("keeps menu-triggered file errors and open dialogs visible outside collapsed controls", async () => {
  const host = await mount();
  try {
    host.resize(300);
    const menubar = within(host.view.getByRole("menubar"));
    fireEvent.click(menubar.getByRole("menuitem", {name: "File"}));
    fireEvent.click(within(menubar.getByRole("menu", {name: "File"})).getByRole("menuitem", {name: /Save a copy/}));
    await waitFor(() => expect(host.saveCopy).toHaveBeenCalledOnce());
    const alert = await host.view.findByRole("alert"); expect(alert.closest("[hidden]")).toBeNull();
    const formatting = within(host.view.getByTestId("workbook-formatting-toolbar"));
    fireEvent.click(formatting.getByRole("button", {name: "More tools"}));
    runAppMenuCommand(host.view.container, "create-table");
    const dialog = await host.view.findByRole("dialog");
    fireEvent.click(formatting.getByRole("button", {name: "More tools"}));
    expect(dialog.closest("[hidden]")).toBeNull(); expect(host.view.getByRole("dialog")).toBe(dialog);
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
    expect(document.activeElement?.closest('[data-testid="workbook-command-toolbar-overflow"]')).not.toBeNull();
    controls.getByRole("button", {name: "Strikethrough"}).focus();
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
  mockToolbarLayout({width: 150, fixed: 0});
  const toolbar = (middle: boolean) => <WorkbookToolbar label="Tools" moreLabel="More tools" testId="tools" primary={<>
    <ToolbarAdaptiveGroup><button type="button">First</button></ToolbarAdaptiveGroup>
    {middle ? <ToolbarAdaptiveGroup><button type="button">Middle</button></ToolbarAdaptiveGroup> : null}
    <ToolbarAdaptiveGroup><button type="button">Last</button></ToolbarAdaptiveGroup>
  </>} />;
  const view = render(toolbar(false)), overflow = view.getByTestId("tools-overflow");
  const names = () => Array.from(overflow.querySelectorAll("button")).map(button => button.textContent);
  expect(names()).toEqual(["Last"]);
  view.rerender(toolbar(true));
  expect(names()).toEqual(["Middle", "Last"]);
  view.rerender(toolbar(false));
  expect(names()).toEqual(["Last"]);
  view.unmount();
});

it("collapses only the groups the free width requires, lower priority first, so the row is never emptied needlessly", () => {
  // Each control in a group takes 100px; "Always" and the trigger need 132px; the row has 450px.
  mockToolbarLayout({width: 450, fixed: 100, groupWidth: group => group.querySelectorAll("button").length * 100});
  const buttons = (names: string[]) => names.map(name => <button key={name} type="button">{name}</button>);
  const view = render(<WorkbookToolbar label="Tools" moreLabel="More tools" testId="tools" primary={<>
    <button type="button">Always</button>
    <ToolbarAdaptiveGroup>{buttons(["A1", "A2", "A3"])}</ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup priority="compact">{buttons(["C1", "C2"])}</ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup>{buttons(["B1"])}</ToolbarAdaptiveGroup>
  </>} />);
  expect(view.getByTestId("tools").dataset.layoutMode).toBe("compact");
  expect(Array.from(view.getByTestId("tools-content").querySelectorAll("button")).map(button => button.textContent)).toEqual(["Always", "C1", "C2"]);
  expect(Array.from(view.getByTestId("tools-overflow").querySelectorAll("button")).map(button => button.textContent)).toEqual(["A1", "A2", "A3", "B1"]);
  view.unmount();
});

it("widens back to the full layout once the row fits it without the hidden More tools trigger", () => {
  const layout = mockToolbarLayout({width: 2000, fixed: 1800});
  const view = render(<WorkbookToolbar label="Tools" moreLabel="More tools" testId="tools" primary={<>
    <ToolbarAdaptiveGroup><button type="button">Group</button></ToolbarAdaptiveGroup></>} />);
  const toolbar = view.getByTestId("tools"), more = () => view.getByTestId("tools-more");
  expect(toolbar.dataset.layoutMode).toBe("full");
  layout.resize(1500); expect(toolbar.dataset.layoutMode).toBe("condensed"); expect(more().hidden).toBe(false);
  // 1910px holds the 1900px row once the trigger hides, though the content is only 1878px while it shows.
  layout.resize(1910);
  expect(toolbar.dataset.layoutMode).toBe("full");
  expect(more().hidden).toBe(true);
  expect(view.getByTestId("tools-overflow").querySelectorAll("button")).toHaveLength(0);
  view.unmount();
});

it("keeps an act-wrapped resize stable: measuring twice at one width changes nothing", async () => {
  const host = await mount();
  try {
    host.resize(760);
    const overflow = host.view.getByTestId("workbook-command-toolbar-overflow"), before = overflowGroups(overflow);
    host.resize(760); act(() => {});
    expect(overflowGroups(overflow)).toEqual(before);
    expect(before).toHaveLength(5);
  } finally {host.dispose();}
});
