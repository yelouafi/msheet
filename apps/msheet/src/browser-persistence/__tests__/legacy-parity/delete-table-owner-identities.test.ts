import {expect, it, vi} from "vitest";
import {createWorkbookSession, type WorkbookSessionCommand} from "@msheet/session/runtime";
import {importWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

async function verify(mode: "delimiter" | "table-duplicate" | "column-duplicate") {
  const seed = createWorkbookSession({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1", ownerId = "sheet-2";
  const commit = async (command: WorkbookSessionCommand) => {expect((await seed.execute(command)).status).toBe("committed");};
  let document;
  try {
    for (const [row, name] of [[1, "T"], [4, "U"]] as const) {
      await commit({kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row, col: index + 1, input}))});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 3}});
    }
    await commit({kind: "sheet.create", name: "Sheet2"});
    await commit({kind: "cells.write", sheetId: ownerId, writes: mode === "column-duplicate"
      ? [{row: 0, col: 0, input: "Unaffected"}, {row: 0, col: 1, input: "Affected"}]
      : [{row: 0, col: 0, input: "Unaffected"}, {row: 2, col: 0, input: "Affected"}]});
    if (mode === "column-duplicate") await commit({kind: "table.create", sheetId: ownerId, name: "DuplicateColumnOwners", start: {row: 0, col: 0}, end: {row: 1, col: 1}});
    else for (const [row, name] of [[0, mode === "delimiter" ? "UnaffectedOwners" : "UnaffectedDuplicateTableOwner"],
      [2, mode === "delimiter" ? "AffectedOwners" : "AffectedDuplicateTableOwner"]] as const)
      await commit({kind: "table.create", sheetId: ownerId, name, start: {row, col: 0}, end: {row: row + 1, col: 0}});
    for (const index of [0, 1]) {
      const tableId = mode === "column-duplicate" ? "table-3" : `table-${index + 3}`;
      await commit({kind: "table.setColumnFormula", tableId,
        columnId: seed.snapshot().workbook.tables[tableId].columns[mode === "column-duplicate" ? index : 0].id,
        formula: index === 0 ? "=1" : "=T[Removed]", overridePolicy: "replace"});
    }
    document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document()));
  } finally {seed.dispose();}
  const columns = [document.tables["table-3"].columns[0], document.tables[mode === "column-duplicate" ? "table-3" : "table-4"].columns[mode === "column-duplicate" ? 1 : 0]];
  for (const [index, column] of columns.entries()) {
    column.id = mode === "delimiter" ? index === 0 ? "c" : "b:c" : index === 0 ? "unaffected-column-id" : "affected-column-id";
    column.calculatedFormula = index === 0 ? "=1" : "=T[Removed]";
    column.total = {function: "sum", customFormula: column.calculatedFormula};
  }
  const ids = mode === "delimiter" ? ["a:b", "a"] : mode === "column-duplicate" ? ["table-3", "table-3"] : ["table-3", "table-4"];
  const importDocument = (input: typeof document) => {
    const {results, ...authored} = input;
    return importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, {}, () => {});
  };
  const missingFollowers = JSON.parse(JSON.stringify(document));
  missingFollowers.sheets[ownerId].cells = missingFollowers.sheets[ownerId].cells.filter((cell: {row: number; col: number}) =>
    mode === "column-duplicate" ? cell.row !== 1 || cell.col > 1 : cell.col !== 0 || cell.row !== 1 && cell.row !== 3);
  expect(importDocument(missingFollowers)).toMatchObject({status: "rejected", code: "invalidDocument",
    message: "Calculated-column cell disagrees with its definition without an override."});
  if (mode === "delimiter") for (const [index, id] of ids.entries()) {
    const old = `table-${index + 3}`, table = document.tables[old]; delete document.tables[old]; table.id = id; document.tables[id] = table;
  } else {
    const malformed = JSON.parse(JSON.stringify(document));
    if (mode === "table-duplicate") for (const id of ids) malformed.tables[id].id = "duplicate-internal-table-id";
    else malformed.tables[ids[0]].columns.forEach((column: {id: string}) => {column.id = "duplicate-column-id";});
    expect(importDocument(malformed)).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(loadWorkbookRuntime(malformed, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
  // Commands create consistent calculated followers before validating the
  // original metadata through authored import and native persistence.
  const imported = importDocument(document);
  expect(imported.status, JSON.stringify(imported)).toBe("loaded"); if (imported.status !== "loaded") throw Error(JSON.stringify(imported));
  let saved: string;
  try {saved = new TextDecoder().decode((await new RuntimeMsheetFormatAdapter({}).export(imported.runtime.snapshot().document())).bytes);}
  finally {imported.runtime.dispose();}
  const backend = {load: async () => saved, save: vi.fn(async (raw: string) => {saved = raw;})}, onError = vi.fn();
  const owner = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}}), session = owner.session;
  try {
    const before = session.snapshot(), original = before.workbook.document(), listener = vi.fn(), unsubscribe = session.subscribe(listener);
    try {
      expect((await session.execute({kind: "range.shiftCells", sheetId, axis: "column", operation: "delete",
        range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}})).status).toBe("committed");
      await owner.flush();
      const after = session.snapshot(), deleted = after.workbook.document();
      for (const [index, id] of ids.entries()) {
        const formula = index === 0 ? "=1" : "=#REF!";
        expect(after.workbook.tables[id].id).toBe(id);
        expect(after.workbook.tables[id].columns[mode === "column-duplicate" ? index : 0]).toMatchObject({id: columns[index].id,
          calculatedFormula: formula, total: {function: "sum", customFormula: formula}});
        expect(after.workbook.cellEditorInput(ownerId, mode === "column-duplicate" ? {row: 1, col: index} : {row: index * 2 + 1, col: 0})).toBe(formula);
      }
      expect(Object.keys(after.workbook.tables)).toEqual(expect.arrayContaining(ids));
      expect(after.workbook.revision).toBe(before.workbook.revision + 1); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      expect(listener).toHaveBeenCalledExactlyOnceWith(after); expect(backend.save).toHaveBeenCalledTimes(1);
      const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
      try {expect(reopened.session.snapshot().workbook.document()).toEqual(deleted);} finally {reopened.dispose(); await reopened.flush();}
      expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(original);
      expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(deleted);
      expect(before.workbook.document()).toEqual(original); expect(after.workbook.document()).toEqual(deleted);
      await owner.flush(); expect(onError).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  } finally {owner.dispose(); await owner.flush();}
}

it("keeps delimiter-bearing table and column formula owners distinct across native history", async () => {await verify("delimiter");});
it("rejects duplicate table identities and preserves valid table formula owners", async () => {await verify("table-duplicate");});
it("rejects duplicate column identities and preserves valid column formula owners", async () => {await verify("column-duplicate");});
