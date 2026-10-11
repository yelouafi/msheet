import {expect, it, vi} from "vitest";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";
import type {WorkbookSessionCommand} from "@msheet/session/runtime";

it("keeps deleted implicit references invalid after native reopen and a new table in the former gap", async () => {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})}, onError = vi.fn();
  const owner = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}}), sheetId = owner.session.snapshot().activeSheetId;
  const commit = async (command: WorkbookSessionCommand) => {
    const result = await owner.session.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  };
  try {
    for (const [col, headers, name] of [[1, ["First", "Removed", "Last"], "T"], [5, ["First", "Other", "Last"], "U"]] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.map((input, index) => ({row: 1, col: col + index, input}))});
      await commit({kind: "table.create", sheetId, name, start: {row: 1, col}, end: {row: 2, col: col + 2}});
    }
    await commit({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 2, col: 1}, end: {row: 2, col: 7}}], condition: {type: "formula", formula: "=[@Removed]>0"}, format: {bold: true}}});
    const before = owner.session.snapshot().workbook.document();
    await commit({kind: "range.shiftCells", sheetId, operation: "delete", axis: "column", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}});
    const deleted = owner.session.snapshot().workbook.document();
    await owner.flush();
    const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
    try {
      expect(reopened.session.snapshot().workbook.document()).toEqual(deleted);
      const execute = async (command: WorkbookSessionCommand) => {
        const result = await reopened.session.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
      };
      await execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 3, input: "Removed"}, {row: 2, col: 3, input: "1"}]});
      await execute({kind: "table.create", sheetId, name: "V", start: {row: 1, col: 3}, end: {row: 2, col: 3}});
      expect(reopened.session.snapshot().workbook.format(sheetId, {row: 2, col: 3}).format?.bold).not.toBe(true);
      // An explicitly replaced rule can use the new table, proving this cell's
      // normal implicit-reference evaluation is live after reopening.
      const rule = reopened.session.snapshot().workbook.sheet(sheetId).conditionalFormats![0];
      await execute({kind: "conditionalFormat.update", sheetId, ruleId: rule.id, definition: {
        ranges: [{start: {row: 2, col: 3}, end: {row: 2, col: 3}}], condition: {type: "formula", formula: "=[@Removed]>0"}, format: {bold: true}}});
      expect(reopened.session.snapshot().workbook.format(sheetId, {row: 2, col: 3}).format?.bold).toBe(true);
    } finally {reopened.dispose(); await reopened.flush();}
    expect((await owner.session.undo())?.status).toBe("committed"); expect(owner.session.snapshot().workbook.document()).toEqual(before);
    expect((await owner.session.redo())?.status).toBe("committed"); expect(owner.session.snapshot().workbook.document()).toEqual(deleted);
    expect(onError).not.toHaveBeenCalled();
  } finally {owner.dispose(); await owner.flush();}
});
