import {expect, it, vi} from "vitest";
import type {WorkbookSessionCommand} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

it.each(["custom", "numeric"] as const)("translates %s validation anchors and removed table references through deletion and native history", async kind => {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})};
  const onError = vi.fn(), owner = await openPersistedWorkbookSession({backend, runtime: {rows: 8, cols: 8}, onError, onState: () => {}});
  const session = owner.session, sheetId = "sheet-1";
  const commit = async (command: WorkbookSessionCommand) => {
    const outcome = await session.execute(command);
    expect(outcome.status, JSON.stringify(outcome)).toBe("committed");
  };
  const point = {row: 2, col: 2};
  try {
    await commit({kind: "cells.write", sheetId, writes: [1, 4].flatMap(row =>
      ["First", "Removed", "Last"].map((input, index) => ({row, col: index + 1, input})))});
    for (const [row, name] of [[1, "T"], [4, "U"]] as const)
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 3}});
    await commit({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: point, end: {row: 2, col: 3}}], allowBlank: true, invalidBehavior: "reject",
      condition: kind === "custom" ? {kind: "customFormula", formula: "=[@Removed]+A1", formulaAnchor: point}
        : {kind: "number", mode: "wholeNumber", operator: "between", operand: {kind: "formula", formula: "=[@Removed]+A1"},
          operand2: {kind: "formula", formula: "=[@Removed]+B1"}, formulaAnchor: point},
    }});
    await owner.flush();
    const before = session.snapshot(), original = before.workbook.document(), saveCount = backend.save.mock.calls.length;
    const originalRule = before.workbook.dataValidation(sheetId, point)!.rule;
    const listener = vi.fn(), unsubscribe = session.subscribe(listener);
    try {
      await commit({kind: "range.shiftCells", sheetId, operation: "delete", axis: "column",
        range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}});
      await owner.flush();
      const after = session.snapshot(), rule = after.workbook.dataValidation(sheetId, point)!.rule;
      expect(rule.id).toBe(originalRule.id);
      expect(rule.ranges).toEqual([{start: point, end: point}]);
      expect(rule.condition).toEqual(kind === "custom"
        ? {kind: "customFormula", formula: "=#REF!+B1", formulaAnchor: point}
        : {kind: "number", mode: "wholeNumber", operator: "between", operand: {kind: "formula", formula: "=#REF!+B1"},
          operand2: {kind: "formula", formula: "=#REF!+C1"}, formulaAnchor: point});
      expect(after.workbook.dataValidation(sheetId, {row: 2, col: 3})).toBeNull();
      expect(after.workbook.revision).toBe(before.workbook.revision + 1);
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      expect(new Set(listener.mock.calls.map(([snapshot]) => snapshot.workbook.revision))).toEqual(new Set([after.workbook.revision]));
      expect(listener).toHaveBeenCalledTimes(1);
      expect(backend.save).toHaveBeenCalledTimes(saveCount + 1);
      const deleted = after.workbook.document();
      const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
      try {
        expect(reopened.session.snapshot().workbook.document()).toEqual(deleted);
        expect(reopened.session.snapshot().workbook.dataValidation(sheetId, point)!.rule).toEqual(rule);
      } finally {reopened.dispose(); await reopened.flush();}
      expect((await session.undo())?.status).toBe("committed");
      expect(session.snapshot().workbook.document()).toEqual(original);
      expect((await session.redo())?.status).toBe("committed");
      expect(session.snapshot().workbook.document()).toEqual(deleted);
      expect(before.workbook.document()).toEqual(original);
      expect(after.workbook.document()).toEqual(deleted);
      await owner.flush(); expect(onError).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  } finally {owner.dispose(); await owner.flush();}
});
