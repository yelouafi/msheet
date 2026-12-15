import {afterEach, beforeEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {
  WORKBOOK_GRID_SHORTCUTS, WorkbookInteractionController, findShortcut, formatKeyChord, getKeyChordIdentities, getShortcutLabel,
  matchKeyChord, matchesKeyChord, shortcutContextsOverlap,
} from "../index";

let session: ReturnType<typeof createWorkbookSession>, controller: WorkbookInteractionController;
const sheetId = "sheet-1", cell = {row: 0, col: 0};
beforeEach(() => {
  session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  controller = new WorkbookInteractionController(session, error => {throw error;});
});
afterEach(() => {controller.dispose(); session.dispose();});
const input = () => session.snapshot().workbook.cell(sheetId, cell)?.input;

it("matches Ctrl and Cmd alike, requires exact modifiers and ignores IME composition", () => {
  const undo = {key: "z", primary: true} as const;
  expect(matchesKeyChord(undo, {key: "z", ctrl: true})).toBe(true);
  expect(matchesKeyChord(undo, {key: "z", meta: true})).toBe(true);
  expect(matchesKeyChord(undo, {key: "Z", ctrl: true})).toBe(true);
  expect(matchesKeyChord(undo, {key: "z"})).toBe(false);
  expect(matchesKeyChord(undo, {key: "z", ctrl: true, shift: true})).toBe(false);
  expect(matchesKeyChord(undo, {key: "z", ctrl: true, alt: true})).toBe(false);
  expect(matchesKeyChord(undo, {key: "z", ctrl: true, composing: true})).toBe(false);
  expect(matchesKeyChord({key: "F5"}, {key: "F5"})).toBe(true);
  expect(matchesKeyChord({key: "F5"}, {key: "f5"})).toBe(false);
});

it("falls back to the physical code for Alt chords only (Option+/ yields ÷ on Mac)", () => {
  const finder = {key: "/", code: "Slash", alt: true} as const;
  expect(matchesKeyChord(finder, {key: "/", code: "Slash", alt: true})).toBe(true);
  expect(matchesKeyChord(finder, {key: "÷", code: "Slash", alt: true})).toBe(true);
  expect(matchesKeyChord(finder, {key: "÷", code: "Slash", alt: true, composing: true})).toBe(false);
  expect(matchesKeyChord(finder, {key: "÷", code: "Slash"})).toBe(false);
  expect(matchesKeyChord({key: "y", code: "KeyY", primary: true}, {key: "z", code: "KeyY", ctrl: true})).toBe(false);
});

it("does not match an Alt chord pressed with Ctrl or Cmd (AltGr reports Ctrl+Alt)", () => {
  const finder = {key: "/", code: "Slash", alt: true} as const;
  expect(matchesKeyChord(finder, {key: "/", code: "Slash", alt: true, ctrl: true})).toBe(false);
  expect(matchesKeyChord(finder, {key: "÷", code: "Slash", alt: true, meta: true})).toBe(false);
});

it("prefers a binding's key match over another binding's code fallback", () => {
  const bindings = [
    {commandId: "formula-suggestion-sum", context: "workspace", chords: [{key: "=", code: "Equal", alt: true}]},
    {commandId: "command-finder", context: "workspace", chords: [{key: "/", code: "Slash", alt: true}]},
  ] as const;
  expect(matchKeyChord(bindings[0].chords[0], {key: "/", code: "Equal", alt: true})).toBe("code");
  expect(matchKeyChord(bindings[1].chords[0], {key: "/", code: "Equal", alt: true})).toBe("key");
  expect(findShortcut(bindings, {key: "/", code: "Equal", alt: true})?.commandId).toBe("command-finder");
  expect(findShortcut(bindings, {key: "≠", code: "Equal", alt: true})?.commandId).toBe("formula-suggestion-sum");
  expect(findShortcut(bindings, {key: "=", code: "Slash", alt: true})?.commandId).toBe("formula-suggestion-sum");
  expect(findShortcut(bindings, {key: "÷", code: "Slash", alt: true})?.commandId).toBe("command-finder");
  expect(findShortcut(bindings, {key: "÷", code: "Digit1", alt: true})).toBeNull();
});

it("formats ⌥⇧⌘ symbols on Mac and Ctrl+ names elsewhere", () => {
  expect(formatKeyChord({key: "s", primary: true, shift: true}, "mac")).toBe("⇧⌘S");
  expect(formatKeyChord({key: "s", primary: true, shift: true}, "other")).toBe("Ctrl+Shift+S");
  expect(formatKeyChord({key: "/", code: "Slash", alt: true}, "mac")).toBe("⌥/");
  expect(formatKeyChord({key: "/", code: "Slash", alt: true}, "other")).toBe("Alt+/");
  expect(formatKeyChord({key: "F5"}, "mac")).toBe("F5");
  expect(formatKeyChord({key: "y", primary: true}, "other")).toBe("Ctrl+Y");
});

it("labels each grid command with its first chord: redo shows Ctrl+Y", () => {
  expect(WORKBOOK_GRID_SHORTCUTS.map(binding => [binding.commandId, getShortcutLabel(WORKBOOK_GRID_SHORTCUTS, binding.commandId, "other")])).toEqual([
    ["undo", "Ctrl+Z"], ["redo", "Ctrl+Y"], ["cut", "Ctrl+X"], ["copy", "Ctrl+C"], ["paste", "Ctrl+V"],
    ["format-bold", "Ctrl+B"], ["format-italic", "Ctrl+I"], ["format-underline", "Ctrl+U"],
    ["fill-down", "Ctrl+D"], ["fill-right", "Ctrl+R"], ["clear-content", "Delete"], ["create-filter", "Ctrl+Shift+L"],
  ]);
  expect(getShortcutLabel(WORKBOOK_GRID_SHORTCUTS, "create-filter", "mac")).toBe("⇧⌘L");
  expect(getShortcutLabel(WORKBOOK_GRID_SHORTCUTS, "redo", "mac")).toBe("⌘Y");
  expect(getShortcutLabel(WORKBOOK_GRID_SHORTCUTS, "fill-up", "other")).toBeUndefined();
});

it("leaves clipboard chords to the browser's clipboard events", () => {
  expect(findShortcut(WORKBOOK_GRID_SHORTCUTS, {key: "c", ctrl: true})).toBeNull();
  expect(controller.handleGridKey({key: "c", ctrl: true})).toBeNull();
  expect(controller.handleGridKey({key: "v", meta: true})).toBeNull();
});

it("treats Ctrl and Cmd chords as the same keys and an Alt chord's code as another identity", () => {
  expect(getKeyChordIdentities({key: "z", primary: true})).toEqual(["P:key:z"]);
  expect(getKeyChordIdentities({key: "/", code: "Slash", alt: true})).toEqual(["A:key:/", "A:code:Slash"]);
  expect(shortcutContextsOverlap("grid", "grid")).toBe(true);
  expect(shortcutContextsOverlap("grid", "workspace")).toBe(true);
});

it.each([
  ["Ctrl+Z", {ctrl: true}], ["Cmd+Z", {meta: true}],
] as const)("undoes with %s and redoes with Ctrl+Y, Cmd+Y and Ctrl+Shift+Z", async (_name, modifier) => {
  await session.pasteText("1");
  expect(input()).toBe("1");
  expect(await controller.handleGridKey({key: "z", ...modifier})).toMatchObject({status: "committed"});
  expect(input()).toBeUndefined();
  expect(await controller.handleGridKey({key: "y", ctrl: true})).toMatchObject({status: "committed"});
  expect(input()).toBe("1");
  await controller.handleGridKey({key: "z", ...modifier});
  expect(await controller.handleGridKey({key: "y", meta: true})).toMatchObject({status: "committed"});
  expect(input()).toBe("1");
  await controller.handleGridKey({key: "z", ...modifier});
  expect(await controller.handleGridKey({key: "Z", shift: true, ...modifier})).toMatchObject({status: "committed"});
  expect(input()).toBe("1");
});

it("ignores grid chords during IME composition", async () => {
  await session.pasteText("1");
  expect(controller.handleGridKey({key: "z", ctrl: true, composing: true})).toBeNull();
  expect(controller.handleGridKey({key: "a", composing: true})).toBeNull();
  expect(input()).toBe("1");
  expect(session.snapshot().editing).toBeNull();
});

it.each([
  ["Ctrl+Shift+L", {ctrl: true}], ["Cmd+Shift+L", {meta: true}],
] as const)("toggles the filter with %s: creates it on the data region, then clears it", async (_name, modifier) => {
  await session.pasteText("Name\tValue\nA\t10");
  session.select(sheetId, {activeCell: cell, ranges: [{start: cell, end: cell}]});
  const filters = () => session.snapshot().workbook.sheet(sheetId).filters;
  expect(await controller.handleGridKey({key: "L", shift: true, ...modifier})).toMatchObject({status: "committed"});
  expect(Object.keys(filters())).toEqual(["default"]);
  expect(filters().default?.range).toEqual({start: {row: 0, col: 0}, end: {row: 1, col: 1}});
  expect(await controller.handleGridKey({key: "l", shift: true, ...modifier})).toMatchObject({status: "committed"});
  expect(filters()).toEqual({});
  // Without Shift, or while editing, the chord is not the filter toggle.
  expect(controller.handleGridKey({key: "l", ...modifier})).toBeNull();
  await controller.dispatch({kind: "beginEdit"}); expect(session.snapshot().editing).not.toBeNull();
  expect(controller.handleGridKey({key: "l", shift: true, ...modifier})).toBeNull();
  expect(filters()).toEqual({});
});

it("leaves Ctrl+Shift+L to the host when there is no region to filter or the sheet is protected", async () => {
  session.select(sheetId, {activeCell: {row: 5, col: 5}, ranges: [{start: {row: 5, col: 5}, end: {row: 5, col: 5}}]});
  expect(controller.handleGridKey({key: "l", shift: true, ctrl: true})).toBeNull();
  expect(session.snapshot().workbook.sheet(sheetId).filters).toEqual({});
  // A protected sheet has a region but no filter command available.
  session.select(sheetId, {activeCell: cell, ranges: [{start: cell, end: cell}]});
  await session.pasteText("Name\tValue\nA\t10");
  session.select(sheetId, {activeCell: cell, ranges: [{start: cell, end: cell}]});
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  expect(session.snapshot().workbook.sheet(sheetId).protection).toBeTruthy();
  expect(controller.handleGridKey({key: "l", shift: true, ctrl: true})).toBeNull();
  expect(session.snapshot().workbook.sheet(sheetId).filters).toEqual({});
});

it("leaves Ctrl+Shift+L and Cmd+Shift+L to the host on a protected sheet that already has a filter", async () => {
  await session.pasteText("Name\tValue\nA\t10");
  session.select(sheetId, {activeCell: cell, ranges: [{start: cell, end: cell}]});
  await controller.handleGridKey({key: "l", shift: true, ctrl: true});
  expect(Object.keys(session.snapshot().workbook.sheet(sheetId).filters)).toEqual(["default"]);
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const before = session.snapshot();
  expect(before.workbook.sheet(sheetId).protection).toBeTruthy();
  for (const modifier of [{ctrl: true}, {meta: true}]) expect(controller.handleGridKey({key: "l", shift: true, ...modifier})).toBeNull();
  await Promise.resolve();
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().history).toEqual(before.history);
  expect(Object.keys(session.snapshot().workbook.sheet(sheetId).filters)).toEqual(["default"]);
});

it("clears with Delete, Backspace and Shift+Delete as before", async () => {
  for (const key of [{key: "Delete"}, {key: "Backspace"}, {key: "Delete", shift: true}]) {
    await session.pasteText("1");
    expect(await controller.handleGridKey(key)).toMatchObject({status: "committed"});
    expect(input()).toBeUndefined();
  }
});
