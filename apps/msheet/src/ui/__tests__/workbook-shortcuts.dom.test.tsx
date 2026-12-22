// @vitest-environment jsdom
// One shortcut table per owning layer (docs/ui-shell.md, "Ownership"): interaction's grid keys and the app's host
// commands. Labels in menus, the command finder and tooltips derive from them; the app runs its host shortcuts with
// the guards they always had.
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WORKBOOK_GRID_SELECTION_SHORTCUTS, WorkbookInteractionController, findShortcut, formatKeyChord, getKeyChordIdentities, matchKeyChord, shortcutContextsOverlap, type KeyInput} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {getWorkbookCommandCatalogReadModel} from "../spreadsheet-ui-session";
import {APP_MENU_DEFINITIONS, type AppMenuNode} from "../app-menu-schema";
import {ALL_WORKBOOK_SHORTCUTS, WORKSPACE_SHORTCUTS} from "../workbook-shortcuts";
import {appMenuItem, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("The workspace must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks(); localStorage.clear();});

const emptyLibrary = {activeId: "active", list: async () => [], open: async () => {}, rename: async () => {}, duplicate: async () => {},
  remove: async () => {}, download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}};
const asMac = () => vi.spyOn(navigator, "platform", "get").mockReturnValue("MacIntel");

async function mount(setup?: (session: WorkbookSession) => unknown) {
  mockGridLayout();
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Name\tValue\nA\t10\nB\t20");
  session.goTo("A1:B3");
  await setup?.(session);
  const host = {onNewWorkbook: vi.fn(), onSave: vi.fn(async () => true), onSaveCopy: vi.fn(async () => {}), onDownloadXlsx: vi.fn(async () => {}), onOpenFile: vi.fn(async () => {})};
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}} {...host}
    library={emptyLibrary} onDisplayLanguageChange={() => {}} viewport={{width: 1200, height: 600, scrollLeft: 0, scrollTop: 0}} />);
  const grid = within(view.container).getByTestId("workbook-grid");
  return {view, session, grid, ...host, dispose: () => act(async () => {view.unmount(); controller.dispose(); session.dispose();})};
}
const dialogNames = () => within(document.body).queryAllByRole("dialog").map(dialog => dialog.getAttribute("aria-label")
  ?? document.getElementById(dialog.getAttribute("aria-labelledby") ?? "")?.textContent);
const settle = () => act(async () => {});

function inMenu(nodes: readonly AppMenuNode[], commandId: string): boolean {
  return nodes.some(node => node.kind === "command" ? node.commandId === commandId : node.kind === "submenu" && inMenu(node.items, commandId));
}
/** The shortcut each menu bar item shows, for every command the shortcut tables bind. */
function menuShortcutLabels(container: HTMLElement) {
  const labels: [string, string | null][] = [];
  for (const {commandId} of ALL_WORKBOOK_SHORTCUTS) {
    const definition = APP_MENU_DEFINITIONS.find(menu => inMenu(menu.items, commandId));
    if (!definition) continue;
    labels.push([commandId, appMenuItem(container, commandId).querySelector("kbd")?.textContent ?? null]);
    fireEvent.click(container.querySelector<HTMLElement>(`[aria-controls="app-menu-${definition.category}"]`)!);
  }
  return labels;
}

it("binds each chord once per context across both tables, and only to catalog or host commands", async () => {
  expect(ALL_WORKBOOK_SHORTCUTS.map(binding => binding.commandId)).toEqual([
    "undo", "redo", "cut", "copy", "paste", "format-bold", "format-italic", "format-underline", "fill-down", "fill-right", "clear-content",
    "create-filter", "command-finder", "file-new-workbook", "file-open-workbook", "file-save", "file-save-as", "print", "formula-suggestion-sum",
    "find", "replace", "go-to", "insert-hyperlink", "create-table", "insert-cells", "delete-cells", "view-menus",
  ]);
  const clashes: string[] = [];
  const selectionAndCommands = [...ALL_WORKBOOK_SHORTCUTS, ...WORKBOOK_GRID_SELECTION_SHORTCUTS];
  selectionAndCommands.forEach((binding, index) => selectionAndCommands.slice(index + 1).forEach(other => {
    if (!shortcutContextsOverlap(binding.context, other.context)) return;
    const keys = new Set(other.chords.flatMap(getKeyChordIdentities));
    for (const identity of binding.chords.flatMap(getKeyChordIdentities)) if (keys.has(identity)) clashes.push(`${binding.commandId}/${other.commandId}: ${identity}`);
  }));
  expect(clashes).toEqual([]);
  // A key press can match one chord by key and another by an Alt chord's code fallback: probe every key/code pairing
  // with the same modifiers and require one winner (a key match beats a code match).
  const chords = selectionAndCommands.flatMap(binding => binding.chords);
  const probes: KeyInput[] = chords.flatMap(chord => chords.filter(other => !!(other.primary || other.ctrl) === !!(chord.primary || chord.ctrl) && !!other.alt === !!chord.alt && !!other.shift === !!chord.shift)
    .map(other => ({key: chord.key, code: other.code ?? chord.code, ctrl: chord.primary || chord.ctrl, alt: chord.alt, shift: chord.shift})));
  expect(probes).toHaveLength(547);
  const ambiguous = probes.filter(probe => {
    const matching = (kind: "key" | "code") => selectionAndCommands.filter(binding => binding.chords.some(chord => matchKeyChord(chord, probe) === kind)).length;
    return matching("key") > 1 || matching("key") === 0 && matching("code") > 1;
  });
  expect(ambiguous).toEqual([]);
  expect(findShortcut(ALL_WORKBOOK_SHORTCUTS, {key: "/", code: "Equal", alt: true})?.commandId).toBe("command-finder");
  expect(findShortcut(ALL_WORKBOOK_SHORTCUTS, {key: "=", code: "Slash", alt: true})?.commandId).toBe("formula-suggestion-sum");
  expect(new Set(selectionAndCommands.flatMap(binding => binding.chords.flatMap(getKeyChordIdentities))).size).toBe(37);

  const host = await mount();
  try {
    const catalog = new Set(getWorkbookCommandCatalogReadModel(host.session.snapshot()).items.map(item => item.id));
    const hostOnly = ALL_WORKBOOK_SHORTCUTS.map(binding => binding.commandId).filter(id => !catalog.has(id));
    expect(hostOnly).toEqual(["command-finder", "file-new-workbook", "file-open-workbook", "file-save", "file-save-as", "print",
      "find", "replace", "go-to", "insert-hyperlink", "create-table", "insert-cells", "delete-cells", "view-menus"]);
    for (const id of hostOnly) {
      fireEvent.click(within(host.view.container).getByTestId("workbook-command-finder-open"));
      const finder = within(document.body).getByRole("dialog", {name: "Command finder"});
      fireEvent.change(within(finder).getByTestId("command-finder-input"), {target: {value: id.replaceAll("-", " ")}});
      expect(finder.querySelector(`[role="option"][data-command-id="${id}"]`), id).not.toBeNull();
      fireEvent.keyDown(within(finder).getByTestId("command-finder-input"), {key: "Escape"});
      await waitFor(() => expect(dialogNames()).toEqual([]));
    }
  } finally {await host.dispose();}
});

it("shows each bound command's table chord in the menu bar, with ⌘ symbols on Mac only", async () => {
  const expected = (platform: "mac" | "other") => ALL_WORKBOOK_SHORTCUTS
    .filter(binding => APP_MENU_DEFINITIONS.some(menu => inMenu(menu.items, binding.commandId)))
    .map(binding => [binding.commandId, formatKeyChord(binding.chords[0]!, platform)]);
  let host = await mount();
  try {
    const labels = menuShortcutLabels(host.view.container);
    expect(labels).toEqual(expected("other"));
    expect(labels).toEqual([
      ["undo", "Ctrl+Z"], ["redo", "Ctrl+Y"], ["cut", "Ctrl+X"], ["copy", "Ctrl+C"], ["paste", "Ctrl+V"],
      ["format-bold", "Ctrl+B"], ["format-italic", "Ctrl+I"], ["format-underline", "Ctrl+U"], ["fill-down", "Ctrl+D"], ["fill-right", "Ctrl+R"],
      ["clear-content", "Delete"], ["create-filter", "Ctrl+Shift+L"], ["file-new-workbook", "Ctrl+N"], ["file-open-workbook", "Ctrl+O"], ["file-save", "Ctrl+S"], ["file-save-as", "Ctrl+Shift+S"],
      ["print", "Ctrl+P"], ["formula-suggestion-sum", "Alt+="], ["find", "Ctrl+F"], ["replace", "Ctrl+H"], ["go-to", "Ctrl+G"],
      ["insert-hyperlink", "Ctrl+K"], ["create-table", "Ctrl+T"], ["insert-cells", "Ctrl+Shift+="], ["delete-cells", "Ctrl+-"],
      ["view-menus", "Ctrl+Shift+F"],
    ]);
  } finally {await host.dispose();}
  asMac();
  host = await mount();
  try {
    const labels = menuShortcutLabels(host.view.container);
    expect(labels).toEqual(expected("mac"));
    expect(labels.filter(([id]) => ["redo", "file-save", "file-save-as", "formula-suggestion-sum", "clear-content", "insert-cells", "delete-cells", "view-menus"].includes(id)))
      .toEqual([["redo", "⌘Y"], ["clear-content", "Delete"], ["file-save", "⌘S"], ["file-save-as", "⇧⌘S"], ["formula-suggestion-sum", "⌥="], ["insert-cells", "⇧⌘="], ["delete-cells", "⌘-"], ["view-menus", "⇧⌘F"]]);
    expect(labels.filter(([, label]) => label?.includes("Ctrl"))).toEqual([]);
  } finally {await host.dispose();}
});

it.each([
  ["other", "Bold (Ctrl+B)", "AutoSum (Alt+=)", "Alt+/", "Ctrl+Z", "Ctrl+Y", "Ctrl+X"],
  ["mac", "Bold (⌘B)", "AutoSum (⌥=)", "⌥/", "⌘Z", "⌘Y", "⌘X"],
] as const)("derives %s tooltips, finder and context menu labels from the tables", async (platform, bold, autoSum, finderLabel, undo, redo, cut) => {
  if (platform === "mac") asMac();
  const host = await mount();
  try {
    const {container} = host.view;
    expect(within(container).getByRole("button", {name: bold, hidden: true})).toBeTruthy();
    expect(within(container).getByRole("button", {name: autoSum, hidden: true})).toBeTruthy();
    // Undo and Redo keep their bare accessible names; the tooltip names the table chord.
    expect(["Undo", "Redo"].map(name => within(container).getByRole("button", {name, hidden: true}).title)).toEqual([`Undo (${undo})`, `Redo (${redo})`]);
    fireEvent.click(within(container).getByTestId("workbook-command-finder-open"));
    const finder = within(document.body).getByRole("dialog", {name: "Command finder"});
    const option = (query: string, id: string) => {
      fireEvent.change(within(finder).getByTestId("command-finder-input"), {target: {value: query}});
      return finder.querySelector(`[role="option"][data-command-id="${id}"] kbd`)?.textContent;
    };
    // A command with several chords shows its first one.
    expect(option("search commands", "command-finder")).toBe(finderLabel);
    expect(option("redo", "redo")).toBe(redo);
    fireEvent.keyDown(within(finder).getByTestId("command-finder-input"), {key: "Escape"});
    await waitFor(() => expect(dialogNames()).toEqual([]));
    fireEvent.contextMenu(host.grid, {clientX: 60, clientY: 34});
    expect((await within(document.body).findByTestId("workbook-context-cut")).querySelector("kbd")?.textContent).toBe(cut);
  } finally {await host.dispose();}
});

type Effect = {dialogs: (string | null | undefined)[]; newWorkbook: number; picks: string[]; saveCopy: number; print: boolean; editing: string | null; menus: boolean};
type Case = [name: string, key: {key: string; code?: string; ctrlKey?: boolean; metaKey?: boolean; shiftKey?: boolean; altKey?: boolean}, change: Partial<Effect>];
const ctrlAndCmd = (name: string, key: Case[1], change: Partial<Effect>): Case[] => [
  [name, {...key, ctrlKey: true}, change], [name.replace("Ctrl", "Cmd"), {...key, metaKey: true}, change]];
const cases: Case[] = [
  ["Alt+/", {key: "/", code: "Slash", altKey: true}, {dialogs: ["Command finder"]}],
  ["Option+/ on Mac (÷)", {key: "÷", code: "Slash", altKey: true}, {dialogs: ["Command finder"]}],
  ...ctrlAndCmd("Ctrl+Shift+P", {key: "P", shiftKey: true}, {dialogs: ["Command finder"]}),
  ...ctrlAndCmd("Ctrl+N", {key: "n"}, {newWorkbook: 1}),
  ...ctrlAndCmd("Ctrl+O", {key: "o"}, {picks: ["keydown"]}),
  // Save as… opens its dialog; nothing downloads until Download.
  ...ctrlAndCmd("Ctrl+Shift+S", {key: "S", shiftKey: true}, {dialogs: ["Save a copy to your computer"]}),
  ...ctrlAndCmd("Ctrl+P", {key: "p"}, {print: true, dialogs: ["Print preview"]}),
  ["Alt+=", {key: "=", code: "Equal", altKey: true}, {editing: "=SUM(B2:B3)"}],
  ["Option+= on Mac (≠)", {key: "≠", code: "Equal", altKey: true}, {editing: "=SUM(B2:B3)"}],
  ...ctrlAndCmd("Ctrl+F", {key: "f"}, {dialogs: ["Find"]}),
  ...ctrlAndCmd("Ctrl+H", {key: "h"}, {dialogs: ["Replace"]}),
  ...ctrlAndCmd("Ctrl+G", {key: "g"}, {dialogs: ["Go to"]}),
  ["F5", {key: "F5"}, {dialogs: ["Go to"]}],
  ...ctrlAndCmd("Ctrl+K", {key: "k"}, {dialogs: ["Insert link"]}),
  ...ctrlAndCmd("Ctrl+T", {key: "t"}, {dialogs: ["Create table"]}),
  // A single cell has no whole row or column: Insert/Delete cells ask (whole rows: WorkbookWorkspace.cell-shift-direct).
  ...ctrlAndCmd("Ctrl+Shift+=", {key: "+", code: "Equal", shiftKey: true}, {dialogs: ["Insert cells"]}),
  ...ctrlAndCmd("Ctrl+Shift+= (key =)", {key: "=", code: "Equal", shiftKey: true}, {dialogs: ["Insert cells"]}),
  ...ctrlAndCmd("Ctrl+-", {key: "-", code: "Minus"}, {dialogs: ["Delete cells"]}),
  // Hide menus (Google Sheets' chord): the title and menu row goes.
  ...ctrlAndCmd("Ctrl+Shift+F", {key: "F", shiftKey: true}, {menus: false}),
];
it("covers every host chord in the table", () => {
  expect(cases).toHaveLength(33);
  // Save (the one window-listener binding) has its own guards: WorkbookWorkspace.save.dom.test.tsx.
  expect(WORKSPACE_SHORTCUTS.filter(binding => binding.listener !== "window").flatMap(binding => binding.chords).length).toBe(17);
  expect(WORKSPACE_SHORTCUTS.filter(binding => binding.listener === "window").map(binding => [binding.commandId, binding.chords])).toEqual([["file-save", [{key: "s", primary: true}]]]);
});
it.each(cases)("runs %s from the grid; not from a text field, during composition or under a blocking dialog", async (_name, key, change) => {
  const host = await mount(session => {if (key.code === "Equal") session.goTo("B4");});
  try {
    const {container} = host.view, picks: string[] = [];
    vi.spyOn(within(container).getByTestId("workbook-open-file"), "click").mockImplementation(() => {picks.push(window.event?.type ?? "");});
    const effect = (): Effect => ({dialogs: dialogNames(), newWorkbook: host.onNewWorkbook.mock.calls.length, picks: [...picks],
      saveCopy: host.onSaveCopy.mock.calls.length, print: within(container).queryByTestId("print-preview") !== null, editing: host.session.snapshot().editing?.input ?? null,
      menus: within(container).queryByTestId("workbook-title-row") !== null});
    const idle: Effect = {dialogs: [], newWorkbook: 0, picks: [], saveCopy: 0, print: false, editing: null, menus: true};
    // Guarded presses keep the browser default; a handled one cancels it.
    expect(fireEvent.keyDown(within(container).getByRole("textbox", {name: "Name box"}), key)).toBe(true); await settle();
    expect(effect()).toEqual(idle);
    act(() => host.grid.focus());
    expect(fireEvent.keyDown(host.grid, {...key, isComposing: true})).toBe(true); await settle();
    expect(effect()).toEqual(idle);
    runAppMenuCommand(container, "settings");
    const settings = effect();
    expect(settings.dialogs).toHaveLength(1);
    expect(fireEvent.keyDown(host.grid, key)).toBe(true); await settle();
    expect(effect()).toEqual(settings);
    fireEvent.keyDown(within(document.body).getByRole("dialog"), {key: "Escape"});
    await waitFor(() => expect(dialogNames()).toEqual([]));
    act(() => host.grid.focus());
    expect(fireEvent.keyDown(host.grid, key)).toBe(false); await settle();
    expect(effect()).toEqual({...idle, ...change});
  } finally {await host.dispose();}
});

it.each([
  ["Ctrl+Alt+/", {key: "/", code: "Slash", altKey: true, ctrlKey: true}],
  ["Cmd+Option+/", {key: "÷", code: "Slash", altKey: true, metaKey: true}],
  ["Ctrl+Alt+= (AltGr)", {key: "=", code: "Equal", altKey: true, ctrlKey: true}],
  ["Cmd+Option+=", {key: "≠", code: "Equal", altKey: true, metaKey: true}],
] as const)("ignores %s: the finder and AutoSum chords take Alt alone", async (_name, key) => {
  const host = await mount(session => session.goTo("B4"));
  try {
    act(() => host.grid.focus());
    expect(fireEvent.keyDown(host.grid, key)).toBe(true); await settle();
    expect(dialogNames()).toEqual([]);
    expect(host.session.snapshot().editing).toBeNull();
  } finally {await host.dispose();}
});

it.each(["other", "mac"] as const)("undoes with Ctrl+Z and Cmd+Z and redoes with Ctrl+Y, Cmd+Y and Ctrl+Shift+Z on %s", async platform => {
  if (platform === "mac") asMac();
  const host = await mount(session => session.goTo("D1"));
  try {
    const input = () => host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 3})?.input;
    await act(async () => {await host.session.pasteText("1");});
    act(() => host.grid.focus());
    const press = async (key: Parameters<typeof fireEvent.keyDown>[1]) => {fireEvent.keyDown(host.grid, key); await settle();};
    await press({key: "z", ctrlKey: true, isComposing: true}); expect(input()).toBe("1");
    await press({key: "z", ctrlKey: true}); await waitFor(() => expect(input()).toBeUndefined());
    await press({key: "y", metaKey: true}); await waitFor(() => expect(input()).toBe("1"));
    await press({key: "z", metaKey: true}); await waitFor(() => expect(input()).toBeUndefined());
    await press({key: "y", ctrlKey: true}); await waitFor(() => expect(input()).toBe("1"));
    await press({key: "z", ctrlKey: true}); await waitFor(() => expect(input()).toBeUndefined());
    await press({key: "Z", ctrlKey: true, shiftKey: true}); await waitFor(() => expect(input()).toBe("1"));
  } finally {await host.dispose();}
});

it("prevents grid Ctrl+A while leaving editor select-all native", async () => {
  const host = await mount(session => session.selectCell("sheet-1", {row: 1, col: 1}));
  try {
    act(() => host.grid.focus());
    expect(fireEvent.keyDown(host.grid, {key: "a", ctrlKey: true})).toBe(false); await settle();
    expect(host.session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 1}}]});
    fireEvent.keyDown(host.grid, {key: "F2"}); await settle();
    const editor = within(host.view.container).getByRole("textbox", {name: "Cell editor"});
    const before = host.session.snapshot();
    expect(fireEvent.keyDown(editor, {key: "a", ctrlKey: true})).toBe(true); await settle();
    expect(host.session.snapshot()).toBe(before);
  } finally {await host.dispose();}
});
