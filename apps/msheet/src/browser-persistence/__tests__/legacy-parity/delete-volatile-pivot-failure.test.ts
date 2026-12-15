import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import type {WorkbookSessionCommand, WorkbookSessionSnapshot} from "@msheet/session/runtime";
import {openPersistedWorkbookSession, type WorkbookPersistenceState} from "../../workbook-session-persistence";

// Saving is a host effect. An outage preserves the committed workbook and its
// history; retry serializes that version without replaying the edit or RAND.
it.each(["storage", "serialization"] as const)("recovers a %s failure after shifting the volatile workbook's Pivot report", async stage => {
  let saved: Uint8Array | null = null, fail = false, attempted: RuntimeWorkbookDocument | undefined, randomCall = 0;
  const random = vi.spyOn(Math, "random").mockImplementation(() => (++randomCall % 9) / 10);
  const error = Error("disk unavailable"), onError = vi.fn(), states: WorkbookPersistenceState[] = [], settings = {formulaFunctionPacks: fullPreset};
  const adapter = new RuntimeMsheetFormatAdapter(settings);
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {if (fail && stage === "storage") throw error; saved = raw;})};
  const owner = await openPersistedWorkbookSession({backend, runtime: {...settings, rows: 20, cols: 10}, onError, onState: state => states.push(state),
    exportDocument: async document => {attempted = document; if (fail && stage === "serialization") throw error; return (await adapter.export(document)).bytes;}});
  const session = owner.session, sheetId = "sheet-1", reportId = "sheet-2";
  const commit = async (command: WorkbookSessionCommand) => {const result = await session.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");};
  const reportValues = (snapshot: WorkbookSessionSnapshot) => {
    const range = snapshot.workbook.pivotReports()[0].range!, values = [];
    for (let row = range.start.row; row <= range.end.row; row++) for (let col = range.start.col; col <= range.end.col; col++)
      values.push(snapshot.workbook.cell(reportId, {row, col})?.value);
    return values;
  };
  const reopen = async (expected: WorkbookSessionSnapshot) => {
    const reopened = await openPersistedWorkbookSession({backend, runtime: settings, onError, onState: () => {}});
    try {
      expect(reopened.session.snapshot().workbook.document()).toEqual(expected.workbook.document());
      expect(reopened.session.snapshot().workbook.cell(sheetId, {row: 0, col: 3})?.value).toEqual(expected.workbook.cell(sheetId, {row: 0, col: 3})?.value);
      expect(reportValues(reopened.session.snapshot())).toEqual(reportValues(expected));
    } finally {reopened.dispose(); await reopened.flush();}
  };
  try {
    await commit({kind: "sheet.create", name: "Sheet2"});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "remove"}, {row: 1, col: 0, input: "survive"}, {row: 0, col: 3, input: "=RAND()"},
      ...[["Region", "Sales"], ["East", "10"], ["West", "20"]].flatMap((values, row) => values.map((input, col) => ({row: row + 4, col: col + 4, input})))]});
    const fields = ["delete-cells-pivot-source:field:1", "delete-cells-pivot-source:field:2"];
    await commit({kind: "pivot.create", sheetId: reportId, name: "Pivot", anchor: {row: 2, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 4, col: 4}, end: {row: 6, col: 5}}, refreshPolicy: "onSourceChange", fieldIds: fields},
      definition: {columnFieldIds: [], filters: [], rowFieldIds: [fields[0]], measures: [{caption: "Sum of Sales", id: "sales-sum", sourceFieldId: fields[1], summarizeBy: "sum"}]}});
    await owner.flush();
    const before = session.snapshot(), original = before.workbook.document(), savedBefore = saved, volatileBefore = before.workbook.cell(sheetId, {row: 0, col: 3})?.value;
    const values = reportValues(before);
    expect(volatileBefore).toMatchObject({kind: "number"});
    expect(values).toEqual(expect.arrayContaining(["East", "West", {kind: "number", value: 10}, {kind: "number", value: 20}]));
    const listener = vi.fn(), unsubscribe = session.subscribe(listener);
    try {
      fail = true;
      await commit({kind: "range.shiftCells", sheetId: reportId, operation: "delete", axis: "row", range: {start: {row: 0, col: 0}, end: {row: 0, col: 9}}});
      const after = session.snapshot(), shifted = after.workbook.document(), volatileAfter = after.workbook.cell(sheetId, {row: 0, col: 3})?.value;
      await owner.flush();
      expect(attempted).toEqual(shifted);
      expect(attempted?.pivotTables["pivot-1"].anchor).toEqual({row: 1, col: 0});
      expect(shifted.pivotTables["pivot-1"].anchor).toEqual({row: 1, col: 0});
      expect(volatileAfter).toMatchObject({kind: "number"}); expect(volatileAfter).not.toEqual(volatileBefore);
      expect(reportValues(after)).toEqual(values); expect(shifted.pivotSources).toEqual(original.pivotSources);
      expect(saved).toBe(savedBefore); expect(states.at(-1)).toBe("error"); expect(onError).toHaveBeenCalledExactlyOnceWith(error);
      expect(session.snapshot()).toBe(after); expect(after.workbook.revision).toBe(before.workbook.revision + 1);
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1); expect(listener).toHaveBeenCalledExactlyOnceWith(after);
      const entropy = random.mock.calls.length;
      fail = false; owner.retry(); owner.retry(); await owner.flush();
      expect(states.at(-1)).toBe("saved"); expect(session.snapshot()).toBe(after); expect(random).toHaveBeenCalledTimes(entropy);
      expect(listener).toHaveBeenCalledTimes(1); await reopen(after);
      // History restoration restores the exact captured volatile result and
      // report layout even if its own save fails, then retries that version.
      const savedShifted = saved;
      fail = true; expect((await session.undo())?.status).toBe("committed"); await owner.flush();
      expect(saved).toBe(savedShifted); expect(onError).toHaveBeenCalledTimes(2);
      const undone = session.snapshot(); expect(undone.workbook.document()).toEqual(original); expect(reportValues(undone)).toEqual(values);
      expect(undone.workbook.cell(sheetId, {row: 0, col: 3})?.value).toEqual(volatileBefore); expect(states.at(-1)).toBe("error");
      fail = false; owner.retry(); await owner.flush(); expect(session.snapshot()).toBe(undone); await reopen(undone);
      expect((await session.redo())?.status).toBe("committed"); await owner.flush();
      expect(session.snapshot().workbook.document()).toEqual(shifted); await reopen(session.snapshot());
      expect(before.workbook.document()).toEqual(original); expect(after.workbook.document()).toEqual(shifted);
    } finally {unsubscribe();}
  } finally {owner.dispose(); await owner.flush(); random.mockRestore();}
});
