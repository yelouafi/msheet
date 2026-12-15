import {readSheetFilteredRows} from "../read-sheet-filtered-rows";
import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { loadWorkbookRuntime } from "@msheet/workbook-runtime";
import type { WorkbookCommand } from "../commands";
import { CellEditor, storedCells, type CellStore } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import { createEmptyWorkbook } from "../model/create-workbook";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { prepareCalculatedState } from "../prepare-calculated-state";
import { createFormulaEnvironment } from "../formula-environment";

const sheetId = "sheet-1", tableId = "table-1";
const entries = <T>(cells: CellStore<T>) => [...storedCells(cells)].sort((a, b) => a[0] - b[0] || a[1] - b[1]);

// Seeded history and fresh-derivation loops need headroom under full-suite CPU contention.
it("matches fresh derivation through repeated column ownership, formula and filter changes", async () => {
  const limits = resolveCalculationLimits(), registry = createFormulaEnvironment([aggregates]);
  for (const seed of [41, 503, 991]) {
    let random = seed;
    const draw = (max: number) => {random = (Math.imul(random, 1664525) + 1013904223) >>> 0; return (random >>> 16) % max;};
    const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
    expect(await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [
        ...["Amount", "Product", "Tax", "Extra"].map((input, col) => ({row: 0, col, input})),
        ...[1, 2, 3, 4].map(row => ({row, col: 0, input: String(row * 3)})),
        {row: 0, col: 6, input: "=SUM(Sales[Product])"},
        {row: 1, col: 6, input: "=SUBTOTAL(109,Sales[Amount])"},
      ]},
      {kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 4, col: 1}},
      {kind: "table.setColumnFormula", tableId, columnId: "column_2", formula: "=[@Amount]*2", overridePolicy: "replace"},
    ]})).toMatchObject({status: "committed"});
    const retired = new Set<string>();
    const widths = new Set<number>();
    let growth = 0, shrink = 0;
    for (let step = 0; step < 60; step++) {
      const before = runtime.read().state, table = before.document.tables[tableId];
      let command: WorkbookCommand;
      if (step % 3 === 0) command = {kind: "table.resizeColumns", tableId, columns: draw(4) + 1, totalsContentPolicy: "reject"};
      else if (step % 3 === 1) {
        const col = draw(4), row = draw(4) + 1;
        command = {kind: "cells.write", sheetId, writes: [{row, col, input: col === 0 ? String(draw(30)) : draw(2) === 0 ? "=[@Amount]+1" : "=SUM([Amount])"}]};
      } else if (step % 2 === 0 && table.columns.length > 1) command = {kind: "table.setColumnFormula", tableId,
        columnId: table.columns[1].id, formula: `=[@Amount]*${draw(5) + 1}`, overridePolicy: draw(2) === 0 ? "preserve" : "replace"};
      else command = {kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {[table.columns.length - 1]: {type: "greaterThan", value: draw(10)}}};
      const result = await runtime.execute(command), context = `seed ${seed}, step ${step}, ${JSON.stringify(command)}`;
      expect(result.status, context).not.toBe("rejected");
      const after = runtime.read().state, next = after.document.tables[tableId];
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: [aggregates]}, () => {});
      expect(loaded.status, `reload ${context}: ${JSON.stringify(loaded.status === "rejected" ? loaded : {})}`).toBe("loaded");
      if (loaded.status === "loaded") expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document());
      if (command.kind === "table.resizeColumns") {
        widths.add(next.columns.length);
        const retained = Math.min(table.columns.length, next.columns.length);
        for (let index = 0; index < retained; index++) expect(next.columns[index].id, context).toBe(table.columns[index].id);
        for (const column of table.columns.slice(next.columns.length)) retired.add(column.id);
        for (const column of next.columns.slice(table.columns.length)) expect(retired.has(column.id), context).toBe(false);
        if (next.columns.length > table.columns.length) growth++;
        if (next.columns.length < table.columns.length) shrink++;
      }
      // Start from authored cells with empty program/dependency/result indexes.
      // This verifies incremental derivation independently of its prior caches.
      const editor = new CellEditor<AuthoredCell>(null);
      for (const [row, col, cell] of storedCells<AuthoredCell>(after.document.sheets[sheetId].cells)) editor.set(row, col, cell);
      const all = editor.finish();
      const fresh = ownData({...after, calculation: createEmptyWorkbook().calculation});
      const rebuilt = prepareCalculatedState(fresh, {[sheetId]: all.changes}, registry, limits, createCommandBudget(limits));
      expect(rebuilt.status, context).toBe("prepared"); if (rebuilt.status !== "prepared") return;
      expect(entries(after.calculation.cells[sheetId]), context).toEqual(entries(rebuilt.state.calculation.cells[sheetId]));
      expect(entries(after.calculation.dependencies[sheetId]), context).toEqual(entries(rebuilt.state.calculation.dependencies[sheetId]));
      if (result.status === "committed") {
        await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
        await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
      }
    }
    expect(growth, `growth for seed ${seed}`).toBeGreaterThan(0);
    expect(shrink, `shrink for seed ${seed}`).toBeGreaterThan(0);
    expect(widths, `width coverage for seed ${seed}`).toEqual(new Set([1, 2, 3, 4]));
  }
}, 15_000);

it("F9 column resize retains snapshot with criteria, then clears it when one criterion is removed", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      ...["Amount", "Other", "Label", "Extra"].map((input, col) => ({row: 0, col, input})),
      ...[["3", "a", "yes"], ["6", "b", "no"], ["9", "c", "yes"]].flatMap((values, i) => values.map((input, col) => ({row: i + 1, col, input}))),
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 3}})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {
      0: {type: "greaterThan", value: 4}, 2: {type: "equals", value: "yes"},
    }})).status).toBe("committed");
    expect(readSheetFilteredRows(runtime.snapshot().document(), sheetId)).toEqual({1: true, 2: true});
    for (const columns of [3, 2]) {
      expect((await runtime.execute({kind: "table.resizeColumns", tableId, columns, totalsContentPolicy: "reject"})).status).toBe("committed");
      const document = runtime.snapshot().document();
      expect(document.tables[tableId].columns).toHaveLength(columns);
      expect(document.tables[tableId].filter?.criteria).toEqual(columns === 3 ? {
        0: {type: "greaterThan", value: 4}, 2: {type: "equals", value: "yes"},
      } : {0: {type: "greaterThan", value: 4}});
      expect(document.tables[tableId].filter?.hiddenRows).toEqual(columns === 3 ? {1: true, 2: true} : {});
      expect(readSheetFilteredRows(document, sheetId)).toEqual(columns === 3 ? {1: true, 2: true} : {});
    }
  } finally {runtime.dispose();}
});
