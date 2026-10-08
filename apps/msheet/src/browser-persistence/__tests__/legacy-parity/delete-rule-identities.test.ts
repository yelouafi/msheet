import {expect, it, vi} from "vitest";
import {createWorkbookSession, type WorkbookSessionCommand} from "@msheet/session/runtime";
import {loadWorkbookRuntime, importWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

type Kind = "conditional-format" | "data-validation";
async function verify(kind: Kind, ordering: "unaffected-first" | "affected-first", mode: "delimiter" | "duplicate") {
  const seed = createWorkbookSession({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1";
  const commitSeed = async (command: WorkbookSessionCommand) => {expect((await seed.execute(command)).status).toBe("committed");};
  let document;
  try {
    for (const [row, name] of [[1, "T"], [4, "U"]] as const) {
      await commitSeed({kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row, col: index + 1, input}))});
      await commitSeed({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 3}});
    }
    if (mode === "delimiter") {
      await commitSeed({kind: "sheet.create", name: "Sheet2"});
      await commitSeed({kind: "sheet.create", name: "Sheet3"});
    }
    const formulas = ordering === "unaffected-first" ? ["=1", "=T[Removed]>0"] : ["=T[Removed]>0", "=1"];
    for (const [index, formula] of formulas.entries()) {
      const host = mode === "delimiter" ? `sheet-${index + 2}` : sheetId, point = {row: 0, col: mode === "delimiter" ? 0 : index};
      await commitSeed(kind === "conditional-format" ? {kind: "conditionalFormat.create", sheetId: host, definition: {
        ranges: [{start: point, end: point}], condition: {type: "formula", formula}, format: {bold: true}}}
        : {kind: "dataValidation.create", sheetId: host, definition: {ranges: [{start: point, end: point}],
          condition: {kind: "customFormula", formula, formulaAnchor: point}, allowBlank: true, invalidBehavior: "reject"}});
    }
    document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document()));
  } finally {seed.dispose();}
  const collection = kind === "conditional-format" ? "conditionalFormats" : "dataValidationRules";
  const hosts = mode === "delimiter" ? ["a:b", "a"] : [sheetId, sheetId];
  if (mode === "delimiter") {
    for (const [index, id] of hosts.entries()) {
      const old = `sheet-${index + 2}`, sheet = document.sheets[old];
      delete document.sheets[old]; sheet.id = id; document.sheets[id] = sheet;
      document.sheetOrder[document.sheetOrder.indexOf(old)] = id;
      sheet[collection][0].id = index === 0 ? "c" : "b:c";
      for (const catalog of [document.results.cells, document.results.formulaEvaluations, document.results.filteredRows]) {
        if (!Object.hasOwn(catalog, old)) continue;
        catalog[id] = catalog[old]; delete catalog[old];
      }
    }
  } else {
    // Invalid identities cannot enter the replacement's published state.
    const malformed = JSON.parse(JSON.stringify(document));
    malformed.sheets[sheetId][collection].forEach((rule: {id: string}) => {rule.id = "duplicate-rule-id";});
    const reject = () => {
      expect(loadWorkbookRuntime(malformed, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
      const {results, ...authored} = malformed;
      expect(importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, {}, () => {}))
        .toMatchObject({status: "rejected", code: "invalidDocument"});
    };
    reject(); // Duplicate rule identities alone must reject.
    malformed.sheets[sheetId].id = "divergent-internal-sheet-id"; reject();
    malformed.sheets[sheetId][collection].forEach((rule: {id: string}, index: number) => {
      rule.id = document.sheets[sheetId][collection][index].id;
    });
    reject(); // A divergent sheet identity alone must reject too.
  }
  let saved = new TextDecoder().decode((await new RuntimeMsheetFormatAdapter({}).export(document)).bytes);
  const backend = {load: async () => saved, save: vi.fn(async (raw: string) => {saved = raw;})}, onError = vi.fn();
  const owner = await openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}}), session = owner.session;
  try {
    const before = session.snapshot(), original = before.workbook.document(), listener = vi.fn(), unsubscribe = session.subscribe(listener);
    const ruleIds = hosts.map((host, index) => before.workbook.sheet(host)[collection]![mode === "delimiter" ? 0 : index].id);
    try {
      expect((await session.execute({kind: "range.shiftCells", sheetId, axis: "column", operation: "delete",
        range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}})).status).toBe("committed");
      await owner.flush();
      const after = session.snapshot(), deleted = after.workbook.document();
      for (const [index, host] of hosts.entries()) {
        const rule = after.workbook.sheet(host)[collection]![mode === "delimiter" ? 0 : index];
        const affected = ordering === "unaffected-first" ? index === 1 : index === 0;
        expect(rule.id).toBe(ruleIds[index]);
        expect(rule.condition).toMatchObject({formula: affected ? "=#REF!>0" : "=1"});
      }
      expect(after.workbook.revision).toBe(before.workbook.revision + 1);
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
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

it.each(["conditional-format", "data-validation"] as const)("keeps delimiter-bearing %s owners distinct across native save and history", async kind => {
  await verify(kind, "unaffected-first", "delimiter");
});

it.each([
  ["conditional-format", "unaffected-first"], ["conditional-format", "affected-first"],
  ["data-validation", "unaffected-first"], ["data-validation", "affected-first"],
] as const)("rejects malformed %s owner identities and preserves valid %s ordering", async (kind, ordering) => {
  await verify(kind, ordering, "duplicate");
});
