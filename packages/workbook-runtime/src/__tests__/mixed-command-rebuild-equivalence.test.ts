import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, importWorkbookRuntime, type WorkbookCommand} from "../index";

it.each([7, 91, 2026])("matches fresh calculation after mixed edits and exact history (seed %i)", async initialSeed => {
  const options = {rows: 30, cols: 16, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime(options, () => {}), sheetId = "sheet-1", otherId = "sheet-2";
  let seed = initialSeed;
  const random = () => {seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed >>> 8;};
  try {
    for (const command of [
      {kind: "sheet.create", name: "Other"},
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, ...Array.from({length: 6}, (_, i) => ({row: i + 1, col: 0, input: String(i + 1)})),
        ...Array.from({length: 6}, (_, i) => ({row: i + 1, col: 1, input: `=A${i + 2}*2`})),
        {row: 0, col: 3, input: "=SUM(A2:A7)"}, {row: 1, col: 3, input: "=SUBTOTAL(109,A2:A7)"},
        {row: 5, col: 5, input: "=SEQUENCE(2,2,SUM(A2:A7))"}]},
      {kind: "name.setRange", name: "Amounts", sheetId, start: {row: 1, col: 0}, end: {row: 6, col: 0}},
      {kind: "cells.write", sheetId: otherId, writes: [{row: 0, col: 0, input: "=SUM(Amounts)"}, {row: 1, col: 0, input: "=Sheet1!D2"}]},
    ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
    const retained = runtime.snapshot(), retainedDocument = JSON.stringify(retained.document());
    for (let step = 0; step < 40; step++) {
      const row = 1 + random() % 6, value = random() % 20;
      // Cycle operation families so each seed exercises every family; generated
      // coordinates, values and modes produce different dependent timelines.
      const commands: WorkbookCommand[] = [
        {kind: "cells.write", sheetId, writes: [{row, col: 0, input: String(value)}]},
        {kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 7, col: 1}}, hasHeaders: true, criteria: {0: {type: "greaterThan", value: value % 8}}},
        {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: row, hidden: Boolean(value % 2)}]},
        {kind: "range.copy", sourceSheetId: sheetId, sourceRange: {start: {row: 1, col: 0}, end: {row: 2, col: 1}}, targetSheetId: otherId, targetStart: {row: 4, col: 3}},
        {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: value % 2 ? "insert" : "delete", index: row, count: 1},
        {kind: "name.setRange", name: "Amounts", sheetId, start: {row: 1, col: 0}, end: {row: row + 1, col: 0}},
        {kind: "sheet.rename", sheetId, name: `Data ${step}`},
        {kind: "filter.remove", target: {kind: "range", sheetId}},
        {kind: "range.move", sourceSheetId: otherId, sourceRange: {start: {row: 4, col: 3}, end: {row: 5, col: 4}}, targetSheetId: otherId, targetStart: {row: 8, col: 3}},
        {kind: "cells.clearContent", sheetId, ranges: [{start: {row, col: 0}, end: {row, col: 0}}]},
      ];
      const command = commands[step % commands.length], context = `seed ${initialSeed}, step ${step}: ${JSON.stringify(command)}`;
      const before = runtime.snapshot(), beforeDocument = before.document();
      const outcome = await runtime.execute(command);
      expect(["committed", "unchanged"], context).toContain(outcome.status);
      const after = runtime.snapshot(), document = after.document(), {results, ...authored} = document;
      const rebuilt = importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, options, () => {});
      expect(rebuilt.status, context).toBe("loaded");
      if (rebuilt.status !== "loaded") throw Error(rebuilt.message);
      try {
        const {results: freshResults, ...freshAuthored} = rebuilt.runtime.snapshot().document();
        expect(freshAuthored, context).toEqual(authored);
        // No volatile formulas are used: compare all values/spills and filter
        // results, independently reconstructed without cached cell results.
        expect(freshResults.cells, context).toEqual(results.cells);
        expect(rebuilt.runtime.snapshot().sheet(sheetId).filteredRows, context).toEqual(runtime.snapshot().sheet(sheetId).filteredRows);
      } finally {rebuilt.runtime.dispose();}
      if (outcome.status === "committed") {
        await runtime.restore(outcome.commit.history, "undo");
        expect(runtime.snapshot().document(), context).toEqual(beforeDocument);
        await runtime.restore(outcome.commit.history, "redo");
        expect(runtime.snapshot().document(), context).toEqual(document);
      } else expect(after, context).toBe(before);
      expect(before.document(), context).toEqual(beforeDocument);
      expect(JSON.stringify(retained.document()), context).toBe(retainedDocument);
    }
  } finally {runtime.dispose();}
});
