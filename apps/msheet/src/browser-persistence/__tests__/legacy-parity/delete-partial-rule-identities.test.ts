import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {importWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

it.each((["conditional-format", "data-validation"] as const).flatMap(kind => (["row", "column"] as const).map(axis => ({kind, axis}))))("rejects divergent identities and preserves exact partial $kind coverage on $axis deletion", async ({kind, axis}) => {
  const seed = createWorkbookSession({rows: 6, cols: 6}, () => {}), sheetId = "sheet-1";
  const range = {start: {row: 0, col: 0}, end: axis === "row" ? {row: 2, col: 1} : {row: 1, col: 2}};
  let saved: string | null = null;
  try {
    const result = await seed.execute(kind === "conditional-format" ? {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range], condition: {type: "formula", formula: "=1"}, format: {bold: true}}}
      : {kind: "dataValidation.create", sheetId, definition: {ranges: [range], condition: {kind: "customFormula", formula: "=1", formulaAnchor: range.start}, allowBlank: true, invalidBehavior: "reject"}});
    expect(result.status).toBe("committed");
    const document = seed.snapshot().workbook.document(), malformed = JSON.parse(JSON.stringify(document));
    malformed.sheets[sheetId].id = "divergent-internal-sheet-id";
    expect(loadWorkbookRuntime(malformed, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
    const {results, ...authored} = malformed;
    expect(importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(seed.snapshot().workbook.document()).toEqual(document);
    saved = new TextDecoder().decode((await new RuntimeMsheetFormatAdapter({}).export(document)).bytes);
  } finally {seed.dispose();}
  const backend = {load: async () => saved, save: vi.fn(async (raw: string) => {saved = raw;})}, onError = vi.fn();
  const owner = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}}), session = owner.session;
  try {
    const before = session.snapshot(), original = before.workbook.document(), listener = vi.fn(), unsubscribe = session.subscribe(listener);
    try {
      expect((await session.execute({kind: "range.shiftCells", sheetId, operation: "delete", axis, range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}})).status).toBe("committed");
      await owner.flush();
      const after = session.snapshot(), deleted = after.workbook.document();
      expect(after.workbook.revision).toBe(before.workbook.revision + 1); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      expect(listener).toHaveBeenCalledExactlyOnceWith(after); expect(backend.save).toHaveBeenCalledTimes(1);
      const expected = new Set<string>();
      for (let row = 0; row <= range.end.row; row++) for (let col = 0; col <= range.end.col; col++) {
        if (row === 1 && col === 1) continue;
        expected.add(`${axis === "row" && col === 1 && row > 1 ? row - 1 : row},${axis === "column" && row === 1 && col > 1 ? col - 1 : col}`);
      }
      const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
      try {
        expect(reopened.session.snapshot().workbook.document()).toEqual(deleted);
        for (const snapshot of [after.workbook, reopened.session.snapshot().workbook]) {
          const sheet = snapshot.sheet(sheetId), rule = kind === "conditional-format" ? sheet.conditionalFormats![0] : sheet.dataValidationRules![0];
          expect(rule.condition).toMatchObject({formula: "=1"});
          const actual = new Set<string>();
          for (const item of rule.ranges) for (let row = item.start.row; row <= item.end.row; row++) for (let col = item.start.col; col <= item.end.col; col++) actual.add(`${row},${col}`);
          expect(actual).toEqual(expected);
          for (let row = 0; row < 6; row++) for (let col = 0; col < 6; col++) {
            if (kind === "conditional-format") expect(snapshot.format(sheetId, {row, col}).format?.bold === true).toBe(expected.has(`${row},${col}`));
            else expect(snapshot.dataValidation(sheetId, {row, col}) !== null).toBe(expected.has(`${row},${col}`));
          }
        }
      } finally {reopened.dispose(); await reopened.flush();}
      expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(original);
      expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(deleted);
      expect(before.workbook.document()).toEqual(original); expect(after.workbook.document()).toEqual(deleted); expect(onError).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  } finally {owner.dispose(); await owner.flush();}
});
