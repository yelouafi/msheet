import {afterEach, beforeEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {getWorkbookReferencePickReadModel} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "../workbook-interaction";
import {formatKeyChord, getKeyChordIdentities, matchKeyChord} from "../keyboard-shortcuts";
const id = "sheet-1";
let session: ReturnType<typeof createWorkbookSession>, controller: WorkbookInteractionController;
beforeEach(() => {
  session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  controller = new WorkbookInteractionController(session, () => {});
});
afterEach(() => {controller.dispose(); session.dispose();});

it("K1 selects region with Control+A and sheet with Cmd+A, requiring exact modifiers", async () => {
  await session.pasteText("a\tb\nc\td"); await session.selectCell(id, {row: 1, col: 1});
  const region = controller.handleGridKey({key: "a", ctrl: true}); expect(region).not.toBeNull(); await region;
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]});
  const sheet = controller.handleGridKey({key: "A", meta: true}); expect(sheet).not.toBeNull(); await sheet;
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"}]);
  const before = session.snapshot(); expect(controller.handleGridKey({key: "a", ctrl: true, shift: true})).toBeNull(); expect(session.snapshot()).toBe(before);
});
it("K2 selects columns with Control only and leaves conflicting Space chords alone", async () => {
  await session.selectCell(id, {row: 4, col: 2});
  const result = controller.handleGridKey({key: " ", ctrl: true}); expect(result).not.toBeNull(); await result;
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 2}, ranges: [{start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"}]});
  const before = session.snapshot();
  for (const modifiers of [{meta: true}, {ctrl: true, meta: true}, {ctrl: true, shift: true}]) {
    expect(controller.handleGridKey({key: " ", ...modifiers})).toBeNull(); expect(session.snapshot()).toBe(before);
  }
});
it("K4 leaves every selection chord to the editor and other keyboard targets", async () => {
  await controller.dispatch({kind: "keyboardTarget", target: "editor"}); const before = session.snapshot();
  for (const key of [{key: "a", ctrl: true}, {key: " ", shift: true}, {key: " ", ctrl: true}]) {
    expect(controller.handleGridKey(key)).toBeNull(); expect(session.snapshot()).toBe(before);
  }
  await controller.dispatch({kind: "keyboardTarget", target: "grid"}); session.beginEdit("x"); const editing = session.snapshot();
  for (const key of [{key: "a", ctrl: true}, {key: " ", shift: true}, {key: " ", ctrl: true}]) {
    expect(controller.handleGridKey(key)).toBeNull(); expect(session.snapshot()).toBe(editing);
  }
});
it("K5 routes Shift+Arrow through whole selection semantics", async () => {
  await controller.dispatch({kind: "selectHeader", sheetId: id, header: {kind: "column", index: 2}});
  const result = controller.handleGridKey({key: "ArrowRight", shift: true}); expect(result).not.toBeNull(); await result;
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 3}, whole: "columns"}]);
});
it("K6 returns the calculation-limit rejection without publishing a fallback", async () => {
  controller.dispose(); session.dispose(); session = createWorkbookSession({rows: 20, cols: 26, calculationLimits: {maxCellReads: 1}}, () => {});
  controller = new WorkbookInteractionController(session, () => {}); const before = session.snapshot();
  expect(await controller.dispatch({kind: "selectAll"})).toEqual({status: "rejected", code: "calculationLimit", message: "Current region selection exceeded the calculation limit."});
  expect(session.snapshot()).toBe(before);
});
it("K7 labels and identifies Control+Space separately from Cmd matching", () => {
  expect(formatKeyChord({key: " ", ctrl: true}, "mac")).toBe("⌃Space");
  expect(formatKeyChord({key: " ", ctrl: true}, "other")).toBe("Ctrl+Space");
  expect(formatKeyChord({key: " ", shift: true}, "other")).toBe("Shift+Space");
  expect(getKeyChordIdentities({key: " ", ctrl: true})).toEqual(["P:key: "]);
  expect(matchKeyChord({key: " ", ctrl: true}, {key: " ", meta: true})).toBeNull();
  expect(matchKeyChord({key: " ", ctrl: true}, {key: " ", ctrl: true})).toBe("key");
});

it.each([
  {label: "column", header: {kind: "column", index: 2} as const, key: {key: " ", ctrl: true},
    ranges: [{start: {row: 0, col: 2}, end: {row: 19, col: 2}}], reference: "C1:C20", cursor: 6},
  {label: "row", header: {kind: "row", index: 4} as const, key: {key: " ", shift: true},
    ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 25}}], reference: "A5:Z5", cursor: 5},
  {label: "sheet", header: {kind: "all"} as const, key: {key: "a", ctrl: true},
    ranges: [{start: {row: 0, col: 0}, end: {row: 19, col: 25}}], reference: "A1:Z20", cursor: 6},
])("K8 commits an already-selected $label after a keyboard reference-pick gesture", async ({header, key, ranges, reference, cursor}) => {
  await session.selectHeader(id, header);
  const prior = session.snapshot().selection;
  expect(session.beginReferencePick({targetId: "field", mode: "range", allowMultiple: true, sheetPolicy: "any", ownerSheetId: id})).toBe(true);
  expect(getWorkbookReferencePickReadModel(session.snapshot())?.projection).toBeNull();
  const result = controller.handleGridKey(key); expect(result).not.toBeNull(); await result;
  expect(session.snapshot().selection).toEqual(prior);
  expect(getWorkbookReferencePickReadModel(session.snapshot())?.projection).toEqual({sheetId: id, ranges, reference, value: reference, cursor});
  expect(session.commitReferencePick()).toEqual({status: "committed", targetId: "field", sheetId: id, ranges, reference, value: reference, cursor});
  expect(session.snapshot().referencePick).toBeNull();
  expect(session.snapshot().selection).toEqual(prior);
});
