// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession} from "@msheet/session/runtime";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {ToolbarAdaptiveGroup, WorkbookToolbar} from "../WorkbookToolbar";
import {appMenuItem, mockToolbarLayout, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Responsive toolbars must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});

/**
 * The workspace toolbar with fourteen 100px collapsible groups (1400px in all; undo and redo take no room): copy..paste,
 * the number format picker ("essential" priority), the currency/percent/decimal shortcuts ("optional"), font family, the
 * two font size steps, the font size box ("essential"), Bold and Italic ("essential"), underline, strikethrough, the
 * color/conditional format/borders group, alignment, Insert (link, chart, filter; "full") and AutoSum.
 */
async function mount() {
  // A test may mount several workspaces in turn: each gets its own layout mocks.
  vi.restoreAllMocks(); vi.unstubAllGlobals();
  const layout = mockToolbarLayout({width: 2000, fixed: 0});
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Name\tValue\nA\t10");
  const saveCopy = vi.fn(async () => {throw Error("download failed");});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={vi.fn()} onSaveCopy={saveCopy}
    onDisplayLanguageChange={() => {}} viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  return {view, session, controller, saveCopy, resize: layout.resize,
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
    // 1350px less the trigger holds all but one 100px group: the "optional" number format shortcuts go first.
    host.resize(1350);
    expect([toolbar.dataset.layoutMode, more.hidden]).toEqual(["compact", false]);
    fireEvent.click(more); expect(overflow.hidden).toBe(false);
    expect(overflowGroups(overflow)).toEqual(["Currency format"]);
    // 1250px: then the "full" priority Insert group, still before any core formatting group.
    host.resize(1250);
    expect(overflowGroups(overflow)).toEqual(["Currency format", "Insert link"]);
    // 760px: then the rightmost "compact" groups, only as many as needed; copy, font family and size, and the "essential"
    // number format, size box and Bold/Italic stay inline.
    host.resize(760);
    expect(overflowGroups(overflow)).toEqual(["Currency format", "Underline (Ctrl+U)", "Strikethrough", "Text color", "Align left",
      "Insert link", "AutoSum (Alt+=)"]);
    expect(controls.getByTestId("workbook-command-toolbar-content").querySelectorAll("[data-toolbar-group]")).toHaveLength(7);
    // 600px: every "compact" group goes, the clipboard last, before any "essential" one.
    host.resize(400);
    expect(overflowGroups(overflow)).toEqual(["Copy", "Currency format", "Font family", "Decrease font size", "Increase font size",
      "Underline (Ctrl+U)", "Strikethrough", "Text color", "Align left", "Insert link", "AutoSum (Alt+=)"]);
    // Then the "essential" groups, rightmost first: Bold and Italic, then the size box, then the number format picker.
    const row = () => Array.from(controls.getByTestId("workbook-command-toolbar-content").querySelectorAll("button[aria-label], input[aria-label]"))
      .map(control => control.getAttribute("aria-label")?.replace(/^Number format.*/, "Number format"));
    host.resize(260);
    expect(row()).toEqual(["Undo", "Redo", "Number format", "Font size"]);
    expect(overflowGroups(overflow)).toContain("Bold (Ctrl+B)");
    host.resize(200);
    expect(row()).toEqual(["Undo", "Redo", "Number format"]);
    host.resize(100); expect(toolbar.dataset.layoutMode).toBe("condensed");
    expect(row()).toEqual(["Undo", "Redo"]);
    expect(controls.getByRole("button", {name: "Search commands"})).toBeTruthy();
    expect(overflowGroups(overflow).map(name => name.replace(/^Number format.*/, "Number format"))).toEqual(["Copy", "Number format",
      "Currency format", "Font family", "Decrease font size", "Font size", "Increase font size", "Bold (Ctrl+B)", "Underline (Ctrl+U)",
      "Strikethrough", "Text color", "Align left", "Insert link", "AutoSum (Alt+=)"]);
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
    const names = ["Trim whitespace", "Remove duplicates", "Text to columns", "Create table", "Create PivotTable", "Settings"];
    for (const width of [2000, 760, 300]) {
      host.resize(width);
      for (const name of names) expect([width, name, within(toolbar).queryByRole("button", {name, hidden: true})]).toEqual([width, name, null]);
    }
    // File, protection, view and other menu commands are not toolbar controls either.
    for (const name of ["Save as", "Make a copy", "Print settings", "Protect sheet", "Border options", "Fill series…", "Go to"])
      expect(within(toolbar).queryByRole("button", {name, hidden: true})).toBeNull();
    for (const id of ["trim-whitespace", "remove-duplicates", "text-to-columns", "create-table", "insert-pivot-table", "settings"]) {
      expect(appMenuItem(host.view.container, id).dataset.commandId).toBe(id);
      fireEvent.keyDown(document, {key: "Escape"});
    }
  } finally {host.dispose();}
});

it("divides the overflow by toolbar section, showing no divider above the first, without the row's own separators", async () => {
  const host = await mount();
  try {
    const toolbar = host.view.getByTestId("workbook-command-toolbar"), controls = within(toolbar);
    host.resize(100);
    const more = controls.getByTestId("workbook-command-toolbar-more");
    expect([more.getAttribute("aria-label"), more.title]).toEqual(["More tools", "More tools"]);
    fireEvent.click(more);
    const overflow = controls.getByTestId("workbook-command-toolbar-overflow");
    // Each group's first control and whether a section divider shows before it.
    const sections = () => Array.from(overflow.querySelectorAll<HTMLElement>("[data-toolbar-group]")).map(group => {
      const divider = group.previousElementSibling as HTMLElement | null;
      return [group.querySelector("button, select, input")?.getAttribute("aria-label"), divider?.hasAttribute("data-overflow-divider") === true && !divider.hidden] as const;
    });
    // The number format and font controls share one line, and the text style controls the next.
    expect(sections().map(([name, divider]) => [name?.replace(/^Number format.*/, "Number format"), divider])).toEqual([["Copy", false],
      ["Number format", true], ["Currency format", false], ["Font family", false], ["Decrease font size", false], ["Font size", false],
      ["Increase font size", false], ["Bold (Ctrl+B)", true], ["Underline (Ctrl+U)", false], ["Strikethrough", false], ["Text color", false],
      ["Align left", true], ["Insert link", true], ["AutoSum (Alt+=)", true]]);
    expect(overflow.querySelectorAll("[data-toolbar-group] .w-px")).toHaveLength(0);
    // Every row separator belongs to a group, so none is left in the row once they all collapse.
    expect(toolbar.querySelector("[data-testid=workbook-command-toolbar-content] .w-px")).toBeNull();
    // A group that continues a section starts one when the group it continues stays in the row.
    // 600px: the size box stays in the row while both its steps collapse; they still share one line, the box's empty
    // slot between them starting no section.
    host.resize(600);
    expect(sections()).toEqual([["Currency format", false], ["Decrease font size", false], ["Increase font size", false],
      ["Underline (Ctrl+U)", true], ["Strikethrough", false], ["Text color", false], ["Align left", true], ["Insert link", true], ["AutoSum (Alt+=)", true]]);
    host.resize(760);
    expect(toolbar.querySelector("[data-testid=workbook-command-toolbar-content] .w-px")).not.toBeNull();
    expect(sections()).toEqual([["Currency format", false], ["Underline (Ctrl+U)", true], ["Strikethrough", false], ["Text color", false], ["Align left", true],
      ["Insert link", true], ["AutoSum (Alt+=)", true]]);
    host.resize(1250);
    expect(sections()).toEqual([["Currency format", false], ["Insert link", true]]);
    host.resize(1350);
    expect(sections()).toEqual([["Currency format", false]]);
  } finally {host.dispose();}
});

it("keeps menu-triggered file errors and open dialogs visible outside collapsed controls", async () => {
  const host = await mount();
  try {
    host.resize(300);
    const menubar = within(host.view.getByRole("menubar"));
    fireEvent.click(menubar.getByRole("menuitem", {name: "File"}));
    fireEvent.click(within(menubar.getByRole("menu", {name: "File"})).getByRole("menuitem", {name: /Save as/}));
    const saveAs = await host.view.findByRole("dialog", {name: "Save a copy to your computer"});
    fireEvent.click(within(saveAs).getByRole("button", {name: "Download"}));
    await waitFor(() => expect(host.saveCopy).toHaveBeenCalledOnce());
    const alert = await within(saveAs).findByRole("alert"); expect(alert.closest("[hidden]")).toBeNull();
    fireEvent.keyDown(saveAs, {key: "Escape"});
    await waitFor(() => expect(host.view.queryByRole("dialog")).toBeNull());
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

it.each([2000, 1250])("disables Link, Chart and Find while a cell is being edited, and they do nothing (%ipx)", async width => {
  const host = await mount();
  try {
    host.resize(width);
    const toolbar = within(host.view.getByTestId("workbook-command-toolbar"));
    if (width === 1250) fireEvent.click(toolbar.getByTestId("workbook-command-toolbar-more"));
    const inOverflow = (name: string) => !!toolbar.getByRole("button", {name}).closest('[data-testid="workbook-command-toolbar-overflow"]');
    expect(["Insert link", "Insert chart", "Find"].map(inOverflow)).toEqual(width === 1250 ? [true, true, false] : [false, false, false]);
    await act(async () => {await host.controller.dispatch({kind: "beginEdit"});});
    expect(host.session.snapshot().editing).not.toBeNull();
    const before = host.session.snapshot().workbook.document();
    for (const name of ["Insert link", "Insert chart", "Find"]) {
      const button = toolbar.getByRole("button", {name}) as HTMLButtonElement;
      expect([name, button.disabled]).toEqual([name, true]);
      fireEvent.click(button);
    }
    await act(async () => {});
    expect(host.view.queryAllByRole("dialog")).toHaveLength(0);
    expect(host.session.snapshot().workbook.document().sheetObjects).toEqual(before.sheetObjects);
    expect(Object.keys(host.session.snapshot().workbook.document().sheetObjects)).toHaveLength(0);
  } finally {host.dispose();}
});

it("disables Link and Chart on a protected sheet, as their menu items are, and keeps Find available", async () => {
  const host = await mount();
  try {
    await act(async () => {await host.session.execute({kind: "sheet.protect", sheetId: host.session.snapshot().activeSheetId,
      definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});});
    const toolbar = within(host.view.getByTestId("workbook-command-toolbar"));
    const states = ["Insert link", "Insert chart", "Find"].map(name => [name, (toolbar.getByRole("button", {name}) as HTMLButtonElement).disabled]);
    expect(states).toEqual([["Insert link", true], ["Insert chart", true], ["Find", false]]);
    const menu = [["insert-hyperlink", "Insert link"], ["insert-chart", "Insert chart"], ["find", "Find"]].map(([id, name]) => {
      const disabled = (appMenuItem(host.view.container, id!) as HTMLButtonElement).disabled; fireEvent.keyDown(document, {key: "Escape"}); return [name, disabled];
    });
    expect(menu).toEqual(states);
  } finally {host.dispose();}
});

it("brings the number format shortcuts and the Insert group back inline when the toolbar widens again", async () => {
  const host = await mount();
  try {
    const toolbar = host.view.getByTestId("workbook-command-toolbar"), controls = within(toolbar);
    const content = controls.getByTestId("workbook-command-toolbar-content"), more = controls.getByTestId("workbook-command-toolbar-more");
    host.resize(1250);
    expect(overflowGroups(controls.getByTestId("workbook-command-toolbar-overflow"))).toEqual(["Currency format", "Insert link"]);
    // 1700px holds the 1400px of groups and 300px of fixed controls exactly once the trigger hides.
    for (const width of [1700, 2000]) {
      host.resize(1250); host.resize(width);
      expect([width, toolbar.dataset.layoutMode, more.hidden]).toEqual([width, "full", true]);
      expect(within(content).getAllByRole("button", {name: /^(Currency format|Insert link|Insert chart|Create filter)$/}).map(button => button.getAttribute("aria-label")))
        .toEqual(["Currency format", "Insert link", "Insert chart", "Create filter"]);
      expect(overflowGroups(controls.getByTestId("workbook-command-toolbar-overflow"))).toEqual([]);
    }
  } finally {host.dispose();}
});

it("collapses an optional group before a full one even when the optional group is further left", () => {
  // 100px fixed and four 100px groups in a 350px row (318px beside the trigger): two groups go, the optional one
  // first, then the rightmost full one.
  mockToolbarLayout({width: 350, fixed: 100});
  const view = render(<WorkbookToolbar label="Tools" moreLabel="More tools" testId="tools" primary={<>
    <button type="button">Always</button>
    <ToolbarAdaptiveGroup priority="compact"><button type="button">Compact</button></ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup><button type="button">Full</button></ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup priority="optional"><button type="button">Optional</button></ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup><button type="button">Full right</button></ToolbarAdaptiveGroup>
  </>} />);
  const names = (testId: string) => Array.from(view.getByTestId(testId).querySelectorAll("button")).map(button => button.textContent);
  expect(names("tools-overflow")).toEqual(["Optional", "Full right"]);
  expect(names("tools-content")).toEqual(["Always", "Compact", "Full"]);
  view.unmount();
});

it("collapses an essential group only after every compact one, even those to its left, and brings them back in reverse", () => {
  // Four 100px groups and 100px fixed: the trigger leaves 18px less than the row.
  const layout = mockToolbarLayout({width: 600, fixed: 100});
  const view = render(<WorkbookToolbar label="Tools" moreLabel="More tools" testId="tools" primary={<>
    <button type="button">Always</button>
    <ToolbarAdaptiveGroup priority="compact"><button type="button">Compact left</button></ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup priority="essential"><button type="button">Essential left</button></ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup priority="compact"><button type="button">Compact</button></ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup priority="essential"><button type="button">Essential right</button></ToolbarAdaptiveGroup>
  </>} />);
  const names = (testId: string) => Array.from(view.getByTestId(testId).querySelectorAll("button")).map(button => button.textContent);
  const steps: [number, string[]][] = [[480, ["Compact"]], [380, ["Compact left", "Compact"]], [280, ["Compact left", "Compact", "Essential right"]],
    [180, ["Compact left", "Essential left", "Compact", "Essential right"]]];
  for (const [width, overflow] of [...steps, ...steps.slice(0, -1).reverse()]) {
    layout.resize(width);
    expect([width, names("tools-overflow")]).toEqual([width, overflow]);
  }
  expect(view.getByTestId("tools").dataset.layoutMode).toBe("compact");
  layout.resize(600);
  expect([view.getByTestId("tools").dataset.layoutMode, names("tools-overflow")]).toEqual(["full", []]);
  view.unmount();
});

it("never leaves a doubled, leading or trailing separator in the workspace toolbar row at any width", async () => {
  const host = await mount();
  try {
    const content = host.view.getByTestId("workbook-command-toolbar-content");
    // The row's controls and separators in order, as "x" and "|".
    const row = () => Array.from(content.querySelectorAll("button[aria-label], input[aria-label], .w-px"))
      .map(element => element.classList.contains("w-px") ? "|" : "x").join("");
    for (const width of [2000, 1350, 1250, 760, 600, 400, 260, 200, 100]) {
      host.resize(width);
      expect([width, /\|\||^\||\|$/.test(row())]).toEqual([width, false]);
    }
    host.resize(760); expect(row()).toContain("|");
  } finally {host.dispose();}
});

it("commits a font size typed in the overflow once the size box has collapsed", async () => {
  const host = await mount();
  try {
    host.resize(100);
    const toolbar = within(host.view.getByTestId("workbook-command-toolbar"));
    fireEvent.click(toolbar.getByTestId("workbook-command-toolbar-more"));
    const box = within(toolbar.getByTestId("workbook-command-toolbar-overflow")).getByRole("textbox", {name: "Font size"});
    await userEvent.setup().click(box);
    await userEvent.keyboard("{Control>}a{/Control}18{Enter}");
    await waitFor(() => expect(host.session.snapshot().workbook.cell(host.session.snapshot().activeSheetId, {row: 0, col: 0})?.format?.fontSize).toBe(18));
  } finally {host.dispose();}
});

it("collapses only the optional group when that is enough, wherever it sits", () => {
  // 400px of content in a 380px row: removing any one 100px group is enough, and it is the optional one.
  mockToolbarLayout({width: 380, fixed: 100});
  const view = render(<WorkbookToolbar label="Tools" moreLabel="More tools" testId="tools" primary={<>
    <button type="button">Always</button>
    <ToolbarAdaptiveGroup><button type="button">Full</button></ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup priority="optional"><button type="button">Optional</button></ToolbarAdaptiveGroup>
    <ToolbarAdaptiveGroup><button type="button">Full right</button></ToolbarAdaptiveGroup>
  </>} />);
  expect(Array.from(view.getByTestId("tools-overflow").querySelectorAll("button")).map(button => button.textContent)).toEqual(["Optional"]);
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
    expect(before).toHaveLength(7);
  } finally {host.dispose();}
});

const activeSheet = (session: Awaited<ReturnType<typeof mount>>["session"]) => session.snapshot().workbook.sheet(session.snapshot().activeSheetId);
/** A1:B2, the pasted data's region. */
const DATA_RANGE = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};

it("places the Insert group after the format groups and before AutoSum, and keeps Find on the right edge at every width", async () => {
  const host = await mount();
  try {
    const toolbar = host.view.getByTestId("workbook-command-toolbar"), controls = within(toolbar);
    const content = controls.getByTestId("workbook-command-toolbar-content");
    expect(toolbar.dataset.layoutMode).toBe("full");
    const group = within(content).getByRole("group", {name: "Data and insert"});
    const buttons = Array.from(group.querySelectorAll("button"));
    expect(buttons.map(button => [button.getAttribute("aria-label"), button.title, button.dataset.commandId, button.disabled])).toEqual([
      ["Insert link", "Insert link (Ctrl+K)", "insert-hyperlink", false], ["Insert chart", "Insert chart", "insert-chart", false],
      ["Create filter", "Create filter (Ctrl+Shift+L)", "create-filter", false]]);
    // Toolbar order: alignment, then Insert, then AutoSum.
    const order = Array.from(content.querySelectorAll("button")).map(button => button.getAttribute("aria-label"));
    const at = (name: string) => order.indexOf(name);
    expect([at("Align left") > -1, at("Align left") < at("Insert link"), at("Create filter") < at("AutoSum (Alt+=)")]).toEqual([true, true, true]);
    for (const width of [2000, 760, 300]) {
      host.resize(width);
      const find = controls.getByRole("button", {name: "Find"});
      expect([width, find.title, find.dataset.commandId, content.contains(find), find.closest("[hidden]"),
        find.nextElementSibling?.getAttribute("aria-label")]).toEqual([width, "Find (Ctrl+F)", "find", false, null, "Search commands"]);
    }
    // Find keeps the magnifier; the command finder has its own icon.
    const icon = (name: string) => controls.getByRole("button", {name}).querySelector("svg")?.getAttribute("class");
    expect([icon("Find"), icon("Search commands")]).toEqual([expect.stringContaining("tabler-icon-search"), expect.stringContaining("tabler-icon-list-search")]);
    expect(icon("Find")).not.toContain("list-search");
  } finally {host.dispose();}
});

it("shows the Insert group as its own overflow section once it collapses, with working buttons", async () => {
  const host = await mount();
  try {
    host.resize(1250);
    const toolbar = within(host.view.getByTestId("workbook-command-toolbar"));
    expect(within(toolbar.getByTestId("workbook-command-toolbar-content")).queryByRole("button", {name: "Insert chart"})).toBeNull();
    fireEvent.click(toolbar.getByTestId("workbook-command-toolbar-more"));
    const sections = within(toolbar.getByTestId("workbook-command-toolbar-overflow")).getAllByRole("group", {name: "Data and insert"});
    expect(sections).toHaveLength(1);
    expect(Array.from(sections[0]!.querySelectorAll("button")).map(button => button.getAttribute("aria-label"))).toEqual(["Insert link", "Insert chart", "Create filter"]);
    fireEvent.click(within(sections[0]!).getByRole("button", {name: "Create filter"}));
    await waitFor(() => expect(activeSheet(host.session).filters.default?.range).toEqual(DATA_RANGE));
  } finally {host.dispose();}
});

it("runs the same command from each Insert button and Find as from its menu item", async () => {
  // Link and Find open the same surfaces as the Insert > Link and Edit > Find menu items.
  for (const [name, id, dialog] of [["Insert link", "insert-hyperlink", "Insert link"], ["Find", "find", "Find"]] as const) {
    for (const via of ["toolbar", "menu"] as const) {
      const host = await mount();
      try {
        expect(host.view.queryByRole("dialog", {name: dialog})).toBeNull();
        if (via === "toolbar") fireEvent.click(within(host.view.getByTestId("workbook-command-toolbar")).getByRole("button", {name}));
        else runAppMenuCommand(host.view.container, id);
        expect([via, id, (await host.view.findAllByRole("dialog", {name: dialog})).length]).toEqual([via, id, 1]);
      } finally {host.dispose();}
    }
  }
  // Chart and filter produce the same sheet objects and filters from the toolbar as from the menu (the rest of the
  // document carries per-session evaluation seeds).
  const charts: unknown[] = [], filters: unknown[] = [];
  for (const via of ["toolbar", "menu"] as const) {
    let host = await mount();
    try {
      if (via === "toolbar") fireEvent.click(within(host.view.getByTestId("workbook-command-toolbar")).getByRole("button", {name: "Insert chart"}));
      else runAppMenuCommand(host.view.container, "insert-chart");
      await waitFor(() => expect(Object.keys(host.session.snapshot().workbook.document().sheetObjects)).toHaveLength(1));
      charts.push(host.session.snapshot().workbook.document().sheetObjects);
    } finally {host.dispose();}
    host = await mount();
    try {
      const toolbar = within(host.view.getByTestId("workbook-command-toolbar"));
      if (via === "toolbar") fireEvent.click(toolbar.getByRole("button", {name: "Create filter"}));
      else runAppMenuCommand(host.view.container, "create-filter");
      await waitFor(() => expect(activeSheet(host.session).filters.default?.range).toEqual(DATA_RANGE));
      filters.push(activeSheet(host.session).filters);
      // With a filter on the sheet, the button is pressed and runs Clear filter.
      const pressed = toolbar.getByRole("button", {name: "Clear filter"});
      expect([pressed.getAttribute("aria-pressed"), pressed.dataset.commandId, pressed.title]).toEqual(["true", "clear-filter", "Clear filter (Ctrl+Shift+L)"]);
      if (via === "toolbar") fireEvent.click(pressed);
      else runAppMenuCommand(host.view.container, "clear-filter");
      await waitFor(() => expect(Object.keys(activeSheet(host.session).filters)).toEqual([]));
      expect(toolbar.getByRole("button", {name: "Create filter"}).getAttribute("aria-pressed")).toBe("false");
    } finally {host.dispose();}
  }
  expect(charts).toHaveLength(2); expect(charts[0]).toEqual(charts[1]);
  expect(filters).toHaveLength(2); expect(filters[0]).toEqual(filters[1]);
});

it("disables Create filter with the session's reason in its tooltip and accessible description", async () => {
  const host = await mount();
  try {
    // An empty cell has no data region to filter.
    act(() => host.session.select(host.session.snapshot().activeSheetId, {activeCell: {row: 9, col: 6}, ranges: [{start: {row: 9, col: 6}, end: {row: 9, col: 6}}]}));
    const filter = within(host.view.getByTestId("workbook-command-toolbar")).getByRole("button", {name: "Create filter"}) as HTMLButtonElement;
    expect([filter.disabled, filter.title, filter.getAttribute("aria-description")]).toEqual([true,
      "Create filter (Ctrl+Shift+L)\nSelect a range with a header row and data.", "Select a range with a header row and data."]);
    expect(appMenuItem(host.view.container, "create-filter").title).toBe("Select a range with a header row and data.");
  } finally {host.dispose();}
});

it("toggles the filter with Ctrl+Shift+L in the grid as the toolbar button does, and the button follows", async () => {
  const host = await mount();
  try {
    const grid = host.view.getByTestId("workbook-grid"), toolbar = within(host.view.getByTestId("workbook-command-toolbar"));
    fireEvent.keyDown(grid, {key: "L", ctrlKey: true, shiftKey: true});
    await waitFor(() => expect(activeSheet(host.session).filters.default?.range).toEqual(DATA_RANGE));
    expect(Object.keys(activeSheet(host.session).filters)).toEqual(["default"]);
    expect(toolbar.getByRole("button", {name: "Clear filter"}).getAttribute("aria-pressed")).toBe("true");
    fireEvent.keyDown(grid, {key: "l", metaKey: true, shiftKey: true});
    await waitFor(() => expect(activeSheet(host.session).filters).toEqual({}));
    expect(toolbar.getByRole("button", {name: "Create filter"}).getAttribute("aria-pressed")).toBe("false");
  } finally {host.dispose();}
});
