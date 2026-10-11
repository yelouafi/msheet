import {expect, it, vi} from "vitest";
import type {WorkbookSessionCommand} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

it.each((["conditional-format", "data-validation"] as const).flatMap(kind => (["stacked", "spanning"] as const).map(layout => ({kind, layout}))))("preserves independent $kind table contexts through native $layout deletion", async ({kind, layout}) => {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})}, onError = vi.fn();
  const owner = await openPersistedWorkbookSession({backend, runtime: layout === "stacked" ? {rows: 8, cols: 8} : {rows: 6, cols: 10}, onError, onState: () => {}}), session = owner.session, sheetId = "sheet-1";
  const commit = async (command: WorkbookSessionCommand) => {const result = await session.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");};
  const second = layout === "stacked" ? {row: 4, col: 1} : {row: 1, col: 5};
  const ranges = layout === "stacked" ? [2, 5].map(row => ({start: {row, col: 1}, end: {row, col: 3}})) : [{start: {row: 2, col: 1}, end: {row: 2, col: 7}}];
  try {
    for (const [start, name] of [[{row: 1, col: 1}, "T"], [second, "U"]] as const) {
      await commit({kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row: start.row, col: start.col + index, input}))});
      await commit({kind: "table.create", sheetId, name, start, end: {row: start.row + 1, col: start.col + 2}});
    }
    await commit(kind === "conditional-format" ? {kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "formula", formula: "=[@Removed]>0"}, format: {bold: true}}}
      : {kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula: "=[@Removed]>0", formulaAnchor: ranges[0].start}, allowBlank: true, invalidBehavior: "reject"}});
    await owner.flush();
    const before = session.snapshot(), original = before.workbook.document(), saveCount = backend.save.mock.calls.length, listener = vi.fn(), unsubscribe = session.subscribe(listener);
    try {
      await commit({kind: "range.shiftCells", sheetId, operation: "delete", axis: "column", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}});
      await owner.flush();
      const after = session.snapshot(), deleted = after.workbook.document(), sheet = after.workbook.sheet(sheetId);
      const rule = kind === "conditional-format" ? sheet.conditionalFormats![0] : sheet.dataValidationRules![0];
      expect(kind === "conditional-format" ? sheet.conditionalFormats : sheet.dataValidationRules).toHaveLength(1);
      expect(rule.id).toBe((kind === "conditional-format" ? original.sheets[sheetId].conditionalFormats : original.sheets[sheetId].dataValidationRules)![0].id);
      expect(rule.condition).toMatchObject({formula: "=#REF!>0"});
      expect(rule.ranges).toEqual(layout === "stacked" ? [{start: {row: 2, col: 1}, end: {row: 2, col: 2}}, ranges[1]] : [{start: {row: 2, col: 1}, end: {row: 2, col: 6}}]);
      expect(after.workbook.tables["table-1"].columns.map(column => column.name)).toEqual(["First", "Last"]);
      expect(after.workbook.tables["table-2"].columns.map(column => column.name)).toEqual(["First", "Removed", "Last"]);
      expect(listener).toHaveBeenCalledExactlyOnceWith(after); expect(backend.save).toHaveBeenCalledTimes(saveCount + 1);
      expect(after.workbook.revision).toBe(before.workbook.revision + 1); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
      try {
        expect(reopened.session.snapshot().workbook.document()).toEqual(deleted);
        const execute = async (command: WorkbookSessionCommand) => {const result = await reopened.session.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");};
        const dataRow = layout === "stacked" ? 5 : 2, firstCol = layout === "stacked" ? 1 : 4, valueCol = firstCol + 1;
        await execute({kind: "cells.write", sheetId, writes: [{row: dataRow, col: valueCol, input: "2"}]});
        if (kind === "conditional-format") {
          for (let col = firstCol; col <= firstCol + 2; col++) expect(reopened.session.snapshot().workbook.format(sheetId, {row: dataRow, col}).format?.bold).toBe(true);
          for (const col of [1, 2]) expect(reopened.session.snapshot().workbook.format(sheetId, {row: 2, col}).format?.bold).not.toBe(true);
          await execute({kind: "cells.write", sheetId, writes: [{row: dataRow, col: valueCol, input: "-1"}]});
          for (let col = firstCol; col <= firstCol + 2; col++) expect(reopened.session.snapshot().workbook.format(sheetId, {row: dataRow, col}).format?.bold).not.toBe(true);
        } else {
          await execute({kind: "cells.write", sheetId, writes: [{row: dataRow, col: firstCol, input: "9"}]});
          const accepted = reopened.session.snapshot();
          expect(await reopened.session.execute({kind: "cells.write", sheetId, writes: [{row: dataRow, col: valueCol, input: "-1"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
          expect(reopened.session.snapshot().workbook).toBe(accepted.workbook); expect(reopened.session.snapshot().history).toEqual(accepted.history);
        }
        // Recreating the removed header in T must not revive its invalidated
        // reference, while U retains the live behavior checked above.
        await execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "Removed"}, {row: 2, col: 2, input: "2"}]});
        if (kind === "conditional-format") for (const col of [1, 2]) expect(reopened.session.snapshot().workbook.format(sheetId, {row: 2, col}).format?.bold).not.toBe(true);
        else await execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "-1"}]});
        if (layout === "spanning") {
          await execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 3, input: "Removed"}, {row: 2, col: 3, input: "2"}]});
          await execute({kind: "table.create", sheetId, name: "V", start: {row: 1, col: 3}, end: {row: 2, col: 3}});
          if (kind === "conditional-format") expect(reopened.session.snapshot().workbook.format(sheetId, {row: 2, col: 3}).format?.bold).not.toBe(true);
          else await execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 3, input: "-1"}]});
        }
      } finally {reopened.dispose(); await reopened.flush();}
      expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(original);
      expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(deleted);
      expect(before.workbook.document()).toEqual(original); expect(after.workbook.document()).toEqual(deleted); expect(onError).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  } finally {owner.dispose(); await owner.flush();}
});
