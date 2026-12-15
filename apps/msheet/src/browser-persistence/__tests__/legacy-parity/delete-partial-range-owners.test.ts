import {expect, it, vi} from "vitest";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import type {WorkbookSessionCommand} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

const owners = ["cell formula", "conditional-format range", "data-validation range", "data-validation list source", "named range", "range hyperlink", "print area", "chart range"] as const;
it.each((["row", "column"] as const).flatMap(axis => owners.map(kind => ({axis, kind}))))("preserves exact $kind membership or rejects partial $axis deletion", async ({axis, kind}) => {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})}, onError = vi.fn();
  const owner = await openPersistedWorkbookSession({backend, runtime: {rows: 8, cols: 8}, onError, onState: () => {}}), session = owner.session, sheetId = "sheet-1";
  const partial = {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, target = {row: 0, col: 4};
  const commit = async (command: WorkbookSessionCommand) => {const result = await session.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");};
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "remove"}]});
    if (kind === "cell formula") await commit({kind: "cells.write", sheetId, writes: [{...target, input: "=SUM(A1:B3)"}]});
    else if (kind === "conditional-format range") await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges: [partial], condition: {type: "text", operator: "contains", value: "x"}, format: {bold: true}}});
    else if (kind === "data-validation range" || kind === "data-validation list source") await commit({kind: "dataValidation.create", sheetId, definition: {
      ranges: kind === "data-validation range" ? [partial] : [{start: target, end: target}],
      condition: {kind: "list", source: kind === "data-validation range" ? {kind: "literal", values: ["x"]} : {kind: "reference", formula: "=$A$1:$B$3"}, formulaAnchor: target}, allowBlank: true, invalidBehavior: "reject"}});
    else if (kind === "named range") await commit({kind: "name.setRange", name: "Partial", sheetId, ...partial});
    else if (kind === "range hyperlink") {
      await commit({kind: "cells.write", sheetId, writes: [{...target, input: "link"}]});
      await commit({kind: "cells.annotate", sheetId, writes: [{...target, hyperlink: {kind: "range", sheetId, range: partial}}]});
    } else if (kind === "print area") await commit({kind: "sheet.setPrintSettings", sheetId, settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS, printArea: [partial]}});
    else await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 0,
      anchor: {cell: {row: 5, col: 5}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {type: "column", source: {kind: "range", sheetId, range: partial, orientation: "columns"}}}});
    await owner.flush();
    const before = session.snapshot(), original = before.workbook.document(), savedBefore = saved, saveCount = backend.save.mock.calls.length, listener = vi.fn(), unsubscribe = session.subscribe(listener);
    try {
      const result = await session.execute({kind: "range.shiftCells", sheetId, operation: "delete", axis, range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}});
      await owner.flush();
      if (kind !== "conditional-format range" && kind !== "data-validation range") {
        expect(result).toMatchObject({status: "rejected", code: "invalidCellShift"});
        expect(session.snapshot()).toBe(before); expect(session.snapshot().workbook.document()).toEqual(original);
        expect(saved).toBe(savedBefore); expect(backend.save).toHaveBeenCalledTimes(saveCount); expect(listener).not.toHaveBeenCalled();
      } else {
        expect(result.status, JSON.stringify(result)).toBe("committed");
        const after = session.snapshot(), deleted = after.workbook.document();
        expect(listener).toHaveBeenCalledExactlyOnceWith(after); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
        expect(after.workbook.revision).toBe(before.workbook.revision + 1); expect(backend.save).toHaveBeenCalledTimes(saveCount + 1);
        const expected = new Set<string>();
        for (let row = 0; row <= 2; row++) for (let col = 0; col <= 1; col++) {
          if (row === 1 && col === 1) continue;
          const shiftedRow = axis === "row" && col === 1 && row > 1 ? row - 1 : row;
          const shiftedCol = axis === "column" && row === 1 && col > 1 ? col - 1 : col;
          expected.add(`${shiftedRow},${shiftedCol}`);
        }
        const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
        try {
          expect(reopened.session.snapshot().workbook.document()).toEqual(deleted);
          const sheet = reopened.session.snapshot().workbook.sheet(sheetId), rule = kind === "conditional-format range" ? sheet.conditionalFormats![0] : sheet.dataValidationRules![0];
          const actual = new Set<string>();
          for (const range of rule.ranges) for (let row = range.start.row; row <= range.end.row; row++) for (let col = range.start.col; col <= range.end.col; col++) actual.add(`${row},${col}`);
          expect(actual).toEqual(expected);
          const writes = Array.from({length: 3}, (_, row) => Array.from({length: 3}, (_, col) => ({row, col, input: kind === "conditional-format range" || expected.has(`${row},${col}`) ? "x" : "outside"}))).flat();
          expect((await reopened.session.execute({kind: "cells.write", sheetId, writes})).status).toBe("committed");
          for (const {row, col} of writes) {
            const snapshot = reopened.session.snapshot().workbook;
            if (kind === "conditional-format range") expect(snapshot.format(sheetId, {row, col}).format?.bold === true).toBe(expected.has(`${row},${col}`));
            else expect(snapshot.dataValidation(sheetId, {row, col}) !== null).toBe(expected.has(`${row},${col}`));
          }
          if (kind === "data-validation range") {
            const accepted = reopened.session.snapshot();
            expect(await reopened.session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "invalid"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
            expect(reopened.session.snapshot().workbook).toBe(accepted.workbook);
            expect(reopened.session.snapshot().history).toEqual(accepted.history);
          }
        } finally {reopened.dispose(); await reopened.flush();}
        expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(original);
        expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(deleted);
        expect(before.workbook.document()).toEqual(original); expect(after.workbook.document()).toEqual(deleted);
      }
      expect(onError).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  } finally {owner.dispose(); await owner.flush();}
});
