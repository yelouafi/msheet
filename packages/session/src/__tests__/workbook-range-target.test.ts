import {expect, it} from "vitest";
import type {WorkbookCommand, WorkbookRowHeightResolver} from "@msheet/workbook-runtime";
import {createWorkbookSession, type WorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";
import {restoreWorkbookRangeTarget, type WorkbookRangeTargetState} from "../workbook-range-target";

// The session's range target tracker (an inspector panel's captured "Applies to") and the data validation editor's
// saves against it.
const range = (startRow: number, startCol: number, endRow: number, endCol: number) =>
  ({start: {row: startRow, col: startCol}, end: {row: endRow, col: endCol}});
const selection = (value: ReturnType<typeof range>) => ({activeCell: value.start, ranges: [value]});
const rows = (session: WorkbookSession, operation: "insert" | "delete", index: number, count = 1) =>
  session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation, index, count});
const coverage = (session: WorkbookSession) => (session.snapshot().workbook.sheet("sheet-1").dataValidationRules ?? []).map(rule => rule.ranges);
const resolved = (value: ReturnType<typeof range>) => ({status: "resolved", sheetId: "sheet-1", selection: {activeCell: value.start, ranges: [value]}});

it("retains per-area whole intent when capturing and publishing a validation target", async () => {
  const session = createWorkbookSession({rows: 100, cols: 26}, () => {});
  try {
    await session.selectHeader("sheet-1", {kind: "column", index: 3});
    const tracker = session.trackRangeTarget("sheet-1", session.snapshot().selection);
    const expected = {status: "resolved", sheetId: "sheet-1", selection: {activeCell: {row: 0, col: 3},
      ranges: [{...range(0, 3, 99, 3), whole: "columns"}]}};
    expect(tracker.read()).toEqual(expected);
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");
    expect(tracker.read()).toEqual(expected);
    tracker.dispose();
  } finally {session.dispose();}
});

it("loses a target deleted entirely, refuses writes to it, and finds it again on undo", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  session.select("sheet-1", selection(range(1, 1, 4, 1)));
  const editor = createWorkbookDataValidationEditor(session);
  expect((await rows(session, "delete", 0, 6)).status).toBe("committed");
  expect(editor.read()).toMatchObject({targetLost: true, selectionRangeText: "#REF!", targetSheetId: "sheet-1"});
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, session.snapshot().workbook.revision)).toEqual({ok: false, code: "targetLost"});
  expect(coverage(session)).toEqual([]);
  await session.undo();
  expect(editor.read()).toMatchObject({targetLost: false, selectionRangeText: "B2:B5"});
  session.dispose();
});

it("shrinks a partly deleted target to what remains, and drops only the deleted one of several ranges", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const tracker = session.trackRangeTarget("sheet-1", selection(range(1, 1, 4, 1)));
  const pair = session.trackRangeTarget("sheet-1", {activeCell: {row: 6, col: 3}, ranges: [range(1, 3, 2, 3), range(6, 3, 6, 3)]});
  // Rows 4-8 deleted: B2:B5 keeps B2:B3; D7 goes, D2:D3 stays.
  expect((await rows(session, "delete", 3, 5)).status).toBe("committed");
  expect(tracker.read()).toEqual(resolved(range(1, 1, 2, 1)));
  expect(pair.read()).toEqual({status: "resolved", sheetId: "sheet-1", selection: {activeCell: {row: 1, col: 3}, ranges: [range(1, 3, 2, 3)]}});
  // A deletion from the top shrinks the start.
  expect((await rows(session, "delete", 0, 2)).status).toBe("committed");
  expect(tracker.read()).toEqual(resolved(range(0, 1, 0, 1)));
  session.dispose();
});

it("undoes and redoes an insertion made before the capture, before and after a re-capture, saving where it shows", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const size = () => session.snapshot().workbook.sheet("sheet-1").rows;
  expect((await rows(session, "insert", 0)).status).toBe("committed");
  session.select("sheet-1", selection(range(2, 1, 5, 1)));
  const editor = createWorkbookDataValidationEditor(session);
  const captured = editor.read()!.revision;
  await session.undo();
  expect([size(), editor.read()!.selectionRangeText]).toEqual([20, "B2:B5"]);
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, captured)).toEqual({ok: false, code: "staleRevision"});
  expect(coverage(session)).toEqual([]);
  await session.redo();
  expect([size(), editor.read()!.selectionRangeText]).toEqual([21, "B3:B6"]);
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, editor.read()!.revision)).toEqual({ok: true, changed: true});
  expect(coverage(session)).toEqual([[range(2, 1, 5, 1)]]);
  // Back past the rule and the insertion, then forward again: the target and the rule stay together.
  await session.undo(); await session.undo();
  expect([size(), editor.read()!.selectionRangeText, coverage(session)]).toEqual([20, "B2:B5", []]);
  await session.redo(); await session.redo();
  expect([size(), editor.read()!.selectionRangeText, coverage(session)]).toEqual([21, "B3:B6", [[range(2, 1, 5, 1)]]]);
  // A re-captured target, later than every checkpoint, follows the same history.
  session.select("sheet-1", selection(range(4, 2, 6, 2)));
  expect(editor.recapture()).toBe(true);
  await session.undo(); await session.undo();
  expect([size(), editor.read()!.selectionRangeText]).toEqual([20, "C4:C6"]);
  await session.redo();
  expect([size(), editor.read()!.selectionRangeText]).toEqual([21, "C5:C7"]);
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, editor.read()!.revision)).toEqual({ok: true, changed: true});
  expect(coverage(session)).toEqual([[range(4, 2, 6, 2)]]);
  session.dispose();
});

it("follows an insertion through history entries composed with a row-height refresh", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  // Restorations re-measure row 1, so the timeline composes each insertion entry with a height refresh.
  let height = 30;
  const resolver: WorkbookRowHeightResolver = input => input.command ? {updates: [], automaticRows: []}
    : (height += 2, {updates: [{sheetId: "sheet-1", writes: [{index: 0, size: height}]}], automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size: height}]});
  session.attachRowHeightResolver(resolver);
  expect((await rows(session, "insert", 0)).status).toBe("committed");
  const tracker = session.trackRangeTarget("sheet-1", selection(range(2, 1, 5, 1)));
  await session.undo();
  expect(session.snapshot().workbook.sheet("sheet-1").rowHeights[0]).toBe(32);
  expect(tracker.read()).toEqual(resolved(range(1, 1, 4, 1)));
  await session.redo();
  expect(session.snapshot().workbook.sheet("sheet-1").rows).toBe(21);
  expect(tracker.read()).toEqual(resolved(range(2, 1, 5, 1)));
  await session.undo();
  expect(tracker.read()).toEqual(resolved(range(1, 1, 4, 1)));
  session.dispose();
});

it("moves with a cell shift in the target's columns, not with one beside it, and is lost when a shift splits it", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const tracker = session.trackRangeTarget("sheet-1", selection(range(1, 1, 4, 1)));
  const wide = session.trackRangeTarget("sheet-1", selection(range(10, 1, 11, 2)));
  const shift = (cells: ReturnType<typeof range>) => session.execute({kind: "range.shiftCells", sheetId: "sheet-1", range: cells, axis: "row", operation: "insert"});
  expect((await shift(range(0, 3, 0, 3))).status).toBe("committed");
  expect(tracker.read()).toEqual(resolved(range(1, 1, 4, 1)));
  expect((await shift(range(0, 1, 0, 1))).status).toBe("committed");
  expect(tracker.read()).toEqual(resolved(range(2, 1, 5, 1)));
  expect(wide.read()).toEqual({status: "lost", sheetId: "sheet-1"});
  await session.undo();
  expect(tracker.read()).toEqual(resolved(range(1, 1, 4, 1)));
  expect(wide.read()).toEqual(resolved(range(10, 1, 11, 2)));
  session.dispose();
});

it("leaves a target above a cell shift unchanged, whether cells are inserted or deleted", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const above = session.trackRangeTarget("sheet-1", selection(range(0, 0, 0, 3)));
  for (const operation of ["insert", "delete"] as const) {
    expect((await session.execute({kind: "range.shiftCells", sheetId: "sheet-1", range: range(4, 1, 4, 1), axis: "row", operation})).status).toBe("committed");
    expect(above.read()).toEqual(resolved(range(0, 0, 0, 3)));
  }
  session.dispose();
});

it("undoes a cell shift whose history entry absorbed a row-height refresh, for a target captured after both", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  let height = 30;
  const resolver: WorkbookRowHeightResolver = () => (height += 2,
    {updates: [{sheetId: "sheet-1", writes: [{index: 0, size: height}]}], automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size: height}]});
  session.attachRowHeightResolver(resolver);
  expect((await session.execute({kind: "range.shiftCells", sheetId: "sheet-1", range: range(0, 1, 0, 1), axis: "row", operation: "insert"})).status).toBe("committed");
  const before = session.snapshot().workbook.sheet("sheet-1").rowHeights[0];
  await session.refreshRowHeights().result;
  expect(session.snapshot().workbook.sheet("sheet-1").rowHeights[0]).not.toBe(before);
  expect(session.snapshot().history.undoDepth).toBe(1);
  const tracker = session.trackRangeTarget("sheet-1", selection(range(2, 1, 5, 1)));
  await session.undo();
  expect(tracker.read()).toEqual(resolved(range(1, 1, 4, 1)));
  session.dispose();
});

it("restores a target unknown to the checkpoint by the recorded changes, and loses it when none are on record", () => {
  const sheets = [{id: "sheet-1", rows: 20, columns: 10}], state = resolved(range(2, 1, 5, 1)) as WorkbookRangeTargetState;
  const insert = [{sheetId: "sheet-1", axis: "row" as const, operation: "insert" as const, index: 0, count: 1}];
  expect(restoreWorkbookRangeTarget(state, insert, "undo", sheets)).toEqual(resolved(range(1, 1, 4, 1)));
  expect(restoreWorkbookRangeTarget(state, insert, "redo", sheets)).toEqual(resolved(range(3, 1, 6, 1)));
  expect(restoreWorkbookRangeTarget(state, [], "undo", sheets)).toEqual(state);
  expect(restoreWorkbookRangeTarget(state, undefined, "redo", sheets)).toEqual({status: "lost", sheetId: "sheet-1"});
});

it("undoes a batch of splices made before the capture in reverse order, and loses a target with its sheet", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  // Two rows inserted at the top, then the second row deleted: row 2 now holds what row 1 held.
  expect((await session.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 2},
    {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 1, count: 1},
  ]})).status).toBe("committed");
  const tracker = session.trackRangeTarget("sheet-1", selection(range(1, 1, 1, 1)));
  await session.undo();
  expect(tracker.read()).toEqual(resolved(range(0, 1, 0, 1)));
  await session.createSheet("Second");
  const other = session.trackRangeTarget("sheet-2", selection(range(0, 0, 1, 0)));
  expect((await session.execute({kind: "sheet.delete", sheetId: "sheet-2"})).status).toBe("committed");
  expect(other.read()).toEqual({status: "lost", sheetId: "sheet-2"});
  session.dispose();
});

it("forgets a disposed target, even when an undo crosses its checkpoint, and every target when the session is disposed", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const disposed = session.trackRangeTarget("sheet-1", selection(range(1, 1, 4, 1)));
  const kept = session.trackRangeTarget("sheet-1", selection(range(1, 2, 4, 2)));
  expect((await rows(session, "insert", 0)).status).toBe("committed");
  disposed.dispose();
  expect(disposed.read()).toBeNull();
  await session.undo();
  expect(disposed.read()).toBeNull();
  expect(kept.read()).toEqual(resolved(range(1, 2, 4, 2)));
  const editor = createWorkbookDataValidationEditor(session);
  editor.dispose();
  expect(editor.read()).toBeNull();
  expect(editor.recapture()).toBe(false);
  session.dispose();
  expect(kept.read()).toBeNull();
});

it("rejects a save queued behind an insertion and keeps writing nothing until it is retried on the moved target", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  session.select("sheet-1", selection(range(1, 1, 4, 1)));
  const editor = createWorkbookDataValidationEditor(session);
  const inserted = rows(session, "insert", 0);
  const saved = editor.dispatchCommand({kind: "applyCheckboxRule"}, editor.read()!.revision);
  expect((await inserted).status).toBe("committed");
  expect(await saved).toEqual({ok: false, code: "staleRevision"});
  expect(coverage(session)).toEqual([]);
  expect(session.snapshot().history.undoDepth).toBe(1);
  expect(editor.read()!.selectionRangeText).toBe("B3:B6");
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"}, editor.read()!.revision)).toEqual({ok: true, changed: true});
  expect(coverage(session)).toEqual([[range(2, 1, 5, 1)]]);
  session.dispose();
});

it("clears all captured coverage with Any value when the active cell has none, keeping coverage outside", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect((await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [range(2, 1, 6, 1)],
    condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
  session.select("sheet-1", selection(range(1, 1, 4, 1)));
  const editor = createWorkbookDataValidationEditor(session);
  expect(editor.read()).toMatchObject({activeRule: null, clearAvailable: true});
  const before = session.snapshot().workbook.document();
  expect(await editor.dispatchCommand({kind: "clearSelectedRules"}, editor.read()!.revision)).toEqual({ok: true, changed: true});
  expect(coverage(session)).toEqual([[range(5, 1, 6, 1)]]);
  expect(editor.read()).toMatchObject({clearAvailable: false});
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});

// Whole targets keep worksheet meaning while their published selection remains grid-sized.
it.each([
  {name: "D:D", header: {kind: "column", index: 3}, whole: "columns", initial: range(0, 3, 1048575, 3), finite: range(0, 3, 99, 3),
    edits: [
      {axis: "row", operation: "delete", index: 0, count: 100, text: "D:D", coverage: [range(0, 3, 1048575, 3)], finite: range(0, 3, 99, 3)},
      {axis: "row", operation: "insert", index: 0, count: 1, text: "D:D", coverage: [range(0, 3, 1048575, 3)], finite: range(0, 3, 100, 3)},
      {axis: "column", operation: "insert", index: 0, count: 1, text: "E:E", coverage: [range(0, 4, 1048575, 4)], finite: range(0, 4, 99, 4)},
      {axis: "column", operation: "delete", index: 0, count: 1, text: "C:C", coverage: [range(0, 2, 1048575, 2)], finite: range(0, 2, 99, 2)},
      {axis: "column", operation: "delete", index: 3, count: 1, text: "#REF!", coverage: [], finite: null},
    ]},
  {name: "5:5", header: {kind: "row", index: 4}, whole: "rows", initial: range(4, 0, 4, 16383), finite: range(4, 0, 4, 25),
    edits: [
      {axis: "column", operation: "delete", index: 0, count: 26, text: "5:5", coverage: [range(4, 0, 4, 16383)], finite: range(4, 0, 4, 25)},
      {axis: "column", operation: "insert", index: 0, count: 1, text: "5:5", coverage: [range(4, 0, 4, 16383)], finite: range(4, 0, 4, 26)},
      {axis: "row", operation: "insert", index: 0, count: 1, text: "6:6", coverage: [range(5, 0, 5, 16383)], finite: range(5, 0, 5, 25)},
      {axis: "row", operation: "delete", index: 0, count: 1, text: "4:4", coverage: [range(3, 0, 3, 16383)], finite: range(3, 0, 3, 25)},
      {axis: "row", operation: "delete", index: 4, count: 1, text: "#REF!", coverage: [], finite: null},
    ]},
  {name: "1:1048576", header: {kind: "all"}, whole: "sheet", initial: range(0, 0, 1048575, 16383), finite: range(0, 0, 99, 25),
    edits: [
      {axis: "row", operation: "delete", index: 0, count: 100, text: "1:1048576", coverage: [range(0, 0, 1048575, 16383)], finite: range(0, 0, 99, 25)},
      {axis: "column", operation: "delete", index: 0, count: 26, text: "1:1048576", coverage: [range(0, 0, 1048575, 16383)], finite: range(0, 0, 99, 25)},
      {axis: "row", operation: "insert", index: 0, count: 1, text: "1:1048576", coverage: [range(0, 0, 1048575, 16383)], finite: range(0, 0, 100, 25)},
      {axis: "column", operation: "insert", index: 0, count: 1, text: "1:1048576", coverage: [range(0, 0, 1048575, 16383)], finite: range(0, 0, 99, 26)},
    ]},
] as const)("rebases whole $name targets through splices, undo and redo while DV is open", async target => {
  for (const edit of target.edits) {
    const session = createWorkbookSession({rows: 100, cols: 26}, error => {throw error;});
    try {
      await seedWholeRules(session, target.initial);
      await session.selectHeader("sheet-1", target.header);
      const tracker = session.trackRangeTarget("sheet-1", session.snapshot().selection);
      const editor = createWorkbookDataValidationEditor(session, tracker);
      try {
        expect((await session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: edit.axis,
          operation: edit.operation, index: edit.index, count: edit.count})).status).toBe("committed");
        const assertEdited = () => {
          expect(editor.read()).toMatchObject({targetSheetId: "sheet-1", targetLost: edit.finite === null, selectionRangeText: edit.text});
          expect(tracker.read()).toMatchObject(edit.finite === null ? {status: "lost", sheetId: "sheet-1"}
            : {status: "resolved", sheetId: "sheet-1", selection: {ranges: [{...edit.finite, whole: target.whole}]}});
          expect(ruleCoverage(session)).toEqual({cf: edit.coverage.length ? [edit.coverage] : [], dv: edit.coverage.length ? [edit.coverage] : []});
        };
        assertEdited();
        await session.undo();
        expect(editor.read()).toMatchObject({targetLost: false, selectionRangeText: target.name});
        expect(tracker.read()).toMatchObject({status: "resolved", selection: {ranges: [{...target.finite, whole: target.whole}]}});
        expect(ruleCoverage(session)).toEqual({cf: [[target.initial]], dv: [[target.initial]]});
        await session.redo(); assertEdited();
        if (edit.finite === null) {
          expect(await editor.dispatchCommand({kind: "applyCheckboxRule"})).toEqual({ok: false, code: "targetLost"});
          expect(ruleCoverage(session)).toEqual({cf: [], dv: []});
        } else {
          expect(await editor.dispatchCommand({kind: "clearSelectedRules"})).toEqual({ok: true, changed: true});
          expect(ruleCoverage(session)).toEqual({cf: [edit.coverage], dv: []});
        }
      } finally {editor.dispose(); tracker.dispose();}
    } finally {session.dispose();}
  }
});

const ruleCoverage = (session: WorkbookSession) => ({
  cf: (session.snapshot().workbook.sheet("sheet-1").conditionalFormats ?? []).map(rule => rule.ranges), dv: coverage(session),
});
async function seedWholeRules(session: WorkbookSession, target: ReturnType<typeof range>) {
  expect((await session.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: [target],
    condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bold: true}}})).status).toBe("committed");
  expect((await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [target],
    condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
}

it.each([
  {name: "D:D", header: {kind: "column", index: 3}, initial: range(0, 3, 1048575, 3), axis: "column", cells: range(0, 3, 99, 3),
    inserted: [range(0, 4, 99, 4), range(100, 3, 1048575, 3)], deleted: [range(100, 3, 1048575, 3)]},
  {name: "5:5", header: {kind: "row", index: 4}, initial: range(4, 0, 4, 16383), axis: "row", cells: range(4, 0, 4, 25),
    inserted: [range(4, 26, 4, 16383), range(5, 0, 5, 25)], deleted: [range(4, 26, 4, 16383)]},
  {name: "sheet shifted right", header: {kind: "all"}, initial: range(0, 0, 1048575, 16383), axis: "column", cells: range(0, 3, 99, 3),
    inserted: [range(0, 0, 1048575, 16383)], deleted: [range(0, 0, 1048575, 16383)]},
  {name: "sheet shifted down", header: {kind: "all"}, initial: range(0, 0, 1048575, 16383), axis: "row", cells: range(4, 0, 4, 25),
    inserted: [range(0, 0, 1048575, 16383)], deleted: [range(0, 0, 1048575, 16383)]},
] as const)("loses whole $name targets split by grid-sized shifts and restores them on undo", async target => {
  for (const operation of ["insert", "delete"] as const) {
    const session = createWorkbookSession({rows: 100, cols: 26}, error => {throw error;});
    try {
      await seedWholeRules(session, target.initial);
      await session.selectHeader("sheet-1", target.header);
      const editor = createWorkbookDataValidationEditor(session);
      try {
        const before = target.header.kind === "all" ? "1:1048576" : target.name;
        const command: WorkbookCommand = {kind: "range.shiftCells", sheetId: "sheet-1", range: target.cells, axis: target.axis, operation};
        expect((await session.execute(command)).status).toBe("committed");
        const expected = operation === "insert" ? target.inserted : target.deleted;
        const assertLost = async () => {
          expect(editor.read()).toMatchObject({targetLost: true, selectionRangeText: "#REF!", targetSheetId: "sheet-1"});
          expect(await editor.dispatchCommand({kind: "applyCheckboxRule"})).toEqual({ok: false, code: "targetLost"});
          expect(ruleCoverage(session)).toEqual({cf: [expected], dv: [expected]});
        };
        await assertLost();
        await session.undo();
        expect(editor.read()).toMatchObject({targetLost: false, selectionRangeText: before});
        expect(ruleCoverage(session)).toEqual({cf: [[target.initial]], dv: [[target.initial]]});
        await session.redo(); await assertLost();
      } finally {editor.dispose();}
    } finally {session.dispose();}
  }
});
