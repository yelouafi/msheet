import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { loadWorkbookRuntime } from "@msheet/workbook-runtime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import type { WorkbookCommand } from "../commands";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import type { AuthoredCell } from "../model/workbook";

type ModelCell = {kind: "blank"} | {kind: "literal"; value: number} | {kind: "formula"; factor: number; syntax: "structured" | "a1"};
const sheetId = "sheet-1", tableId = "table-1";

it("matches an independent model across repeated resizing, edits, formula changes and history", async () => {
  for (const seed of [19, 313, 7159]) {
    let random = seed;
    const draw = (max: number) => {random = (Math.imul(random, 1664525) + 1013904223) >>> 0; return random % max;};
    let bodyRows = 3, factor = 2;
    const amounts = Array.from({length: 8}, () => draw(20) + 1);
    const cells: ModelCell[] = amounts.map((_, index) => index < bodyRows ? {kind: "formula", factor, syntax: "structured"} : {kind: "blank"});
    const overrides = new Set<number>();
    const runtime = new WorkbookRuntime({}, () => {});
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 0, col: 1, input: "Product"},
      ...amounts.map((value, index) => ({row: index + 1, col: 0, input: String(value)})),
    ]});
    await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: bodyRows, col: 1}});
    await runtime.execute({kind: "table.setColumnFormula", tableId, columnId: "column_2", formula: "=[@Amount]*2", overridePolicy: "replace"});
    for (let step = 0; step < 80; step++) {
      const action = draw(7);
      let command: WorkbookCommand;
      if (action < 3) {
        const count = draw(8) + 1, replace = draw(3) === 0;
        command = {kind: "table.resizeRows", tableId, bodyRows: count, newRowsPolicy: replace ? "replace" : "preserve", totalsContentPolicy: "reject"};
        if (count < bodyRows) for (let row = count + 1; row <= bodyRows; row++) {
          overrides.delete(row);
          const cell = cells[row - 1];
          if (cell.kind === "formula") cells[row - 1] = {...cell, syntax: "a1"};
        }
        if (count > bodyRows) for (let row = bodyRows + 1; row <= count; row++) {
          const cell = cells[row - 1];
          if (replace || cell.kind === "blank" || cell.kind === "formula" && cell.syntax === "structured" && cell.factor === factor) {
            cells[row - 1] = {kind: "formula", factor, syntax: "structured"}; overrides.delete(row);
          } else overrides.add(row);
        }
        bodyRows = count;
      } else if (action < 5) {
        const row = draw(bodyRows) + 1, kind = draw(3);
        const cell: ModelCell = kind === 0 ? {kind: "blank"} : kind === 1 ? {kind: "literal", value: draw(50)} : {kind: "formula", factor, syntax: "structured"};
        cells[row - 1] = cell;
        if (cell.kind === "formula") overrides.delete(row); else overrides.add(row);
        command = {kind: "cells.write", sheetId, writes: [{row, col: 1, input: cell.kind === "blank" ? "" : cell.kind === "literal" ? String(cell.value) : `=[@Amount]*${factor}`}]};
      } else if (action === 5) {
        factor = draw(4) + 2;
        const replace = draw(3) === 0;
        if (replace) overrides.clear();
        for (let row = 1; row <= bodyRows; row++) if (!overrides.has(row)) cells[row - 1] = {kind: "formula", factor, syntax: "structured"};
        command = {kind: "table.setColumnFormula", tableId, columnId: "column_2", formula: `=[@Amount]*${factor}`, overridePolicy: replace ? "replace" : "preserve"};
      } else {
        const row = draw(8) + 1;
        amounts[row - 1] = draw(20) + 1;
        command = {kind: "cells.write", sheetId, writes: [{row, col: 0, input: String(amounts[row - 1])}]};
      }
      const before = runtime.read().state;
      const result = await runtime.execute(command);
      expect(result.status, `seed ${seed}, step ${step}, ${command.kind}`).not.toBe("rejected");
      const after = runtime.read().state;
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
      expect(loaded.status, `reload seed ${seed}, step ${step}: ${JSON.stringify(loaded.status === "rejected" ? loaded : {})}`).toBe("loaded");
      if (loaded.status === "loaded") expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document());
      expect(after.document.tables[tableId].range.end.row).toBe(bodyRows);
      expect(after.document.tables[tableId].columns[1].calculatedFormula).toBe(`=[@Amount]*${factor}`);
      expect(after.document.tables[tableId].columns[1].calculatedFormulaOverrides ?? {}).toEqual(Object.fromEntries([...overrides].map(row => [row, true])));
      for (let row = 1; row <= 8; row++) {
        const expected = cells[row - 1], actual = readStoredCell<CalculatedCell>(after.calculation.cells[sheetId], row, 1);
        if (expected.kind === "blank") expect(actual).toEqual({present: false});
        else expect(actual).toMatchObject({value: {value: {kind: "number", value: expected.kind === "literal" ? expected.value : amounts[row - 1] * expected.factor}}});
      }
      if (result.status === "committed") {
        await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
        await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
      }
    }
  }
});

it("keeps totals, released formulas and overrides coherent through empty-body and collision transitions", async () => {
  for (const seed of [73, 1907]) {
    let random = seed;
    const draw = (max: number) => {random = (Math.imul(random, 1664525) + 1013904223) >>> 0; return random % max;};
    let bodyRows = 3;
    const amounts: (number | null)[] = Array.from({length: 10}, (_, row) => row >= 1 && row <= 3 ? row * 3 : null);
    const products: ModelCell[] = amounts.map(amount => amount === null ? {kind: "blank"} : {kind: "formula", factor: 2, syntax: "structured"});
    const overrides = new Set<number>();
    const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
    expect(await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: "Amount"}, {row: 0, col: 1, input: "Product"},
        ...[1, 2, 3].map(row => ({row, col: 0, input: String(amounts[row])})),
        {row: 0, col: 4, input: "=SUM(Sales[[#Totals],[Product]])"},
      ]},
      {kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 3, col: 1}},
      {kind: "table.setColumnFormula", tableId, columnId: "column_2", formula: "=[@Amount]*2", overridePolicy: "replace"},
      {kind: "table.setColumnTotal", tableId, columnId: "column_2", total: {kind: "aggregate", function: "sum"}},
      {kind: "table.setTotalsVisible", tableId, visible: true},
    ]})).toMatchObject({status: "committed"});
    const coverage = {empty: 0, rejected: 0, grown: 0, shrunk: 0};
    let publications = 0;
    runtime.subscribe(() => publications++);
    for (let step = 0; step < 90; step++) {
      let command: WorkbookCommand;
      let reject = false;
      if (step % 3 !== 2) {
        const count = draw(9), replace = draw(3) === 0, overwrite = draw(2) === 0;
        command = {kind: "table.resizeRows", tableId, bodyRows: count, newRowsPolicy: replace ? "replace" : "preserve", totalsContentPolicy: overwrite ? "replace" : "reject"};
        const total = count + 1, oldTotal = bodyRows + 1;
        reject = count !== bodyRows && !overwrite && (amounts[total] !== null || products[total].kind !== "blank");
        if (!reject && count !== bodyRows) {
          if (count === 0) coverage.empty++;
          if (count < bodyRows) coverage.shrunk++; else coverage.grown++;
          // Totals own content at their old position; worksheet presentation is
          // separate. The displaced total becomes blank before admitting rows.
          amounts[oldTotal] = null; products[oldTotal] = {kind: "blank"};
          for (let row = count + 1; row <= bodyRows; row++) {
            overrides.delete(row);
            const product = products[row];
            if (product.kind === "formula") products[row] = {...product, syntax: "a1"};
          }
          for (let row = bodyRows + 1; row <= count; row++) {
            if (replace || products[row].kind === "blank") {
              products[row] = {kind: "formula", factor: 2, syntax: "structured"}; overrides.delete(row);
            } else overrides.add(row);
          }
          amounts[total] = null; products[total] = {kind: "blank"};
          bodyRows = count;
        }
      } else {
        let row = draw(9) + 1;
        if (row === bodyRows + 1) row = row === 9 ? 8 : row + 1;
        const amount = draw(20) + 1, product = draw(50);
        amounts[row] = amount; products[row] = {kind: "literal", value: product};
        if (row <= bodyRows) overrides.add(row);
        command = {kind: "cells.write", sheetId, writes: [{row, col: 0, input: String(amount)}, {row, col: 1, input: String(product)}]};
      }
      const before = runtime.read().state, publishedBefore = publications;
      const result = await runtime.execute(command);
      const context = `seed ${seed}, step ${step}, ${JSON.stringify(command)}`;
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: [aggregates]}, () => {});
      expect(loaded.status, `reload ${context}: ${JSON.stringify(loaded.status === "rejected" ? loaded : {})}`).toBe("loaded");
      if (loaded.status === "loaded") expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document());
      expect(result.status === "rejected", context).toBe(reject);
      expect(publications - publishedBefore, context).toBe(result.status === "committed" ? 1 : 0);
      const after = runtime.read().state;
      if (reject) {coverage.rejected++; expect(after).toBe(before);}
      expect(after.document.tables[tableId].range.end.row, context).toBe(bodyRows + 1);
      expect(after.document.tables[tableId].columns[1].calculatedFormulaOverrides ?? {}, context).toEqual(Object.fromEntries([...overrides].map(row => [row, true])));
      let total = 0;
      for (let row = 1; row <= 9; row++) {
        if (row === bodyRows + 1) continue;
        const product = products[row], actual = readStoredCell<CalculatedCell>(after.calculation.cells[sheetId], row, 1);
        if (product.kind === "blank") expect(actual, context).toEqual({present: false});
        else {
          const expected = product.kind === "literal" ? product.value : (amounts[row] ?? 0) * product.factor;
          expect(actual, context).toMatchObject({value: {value: {kind: "number", value: expected}}});
          if (row <= bodyRows) total += expected;
          if (product.kind === "formula") expect(readStoredCell<AuthoredCell>(after.document.sheets[sheetId].cells, row, 1), context)
            .toMatchObject({value: {content: {formula: product.syntax === "structured" ? "=[@Amount]*2" : `=$A${row + 1}*2`}}});
        }
      }
      expect(readStoredCell<CalculatedCell>(after.calculation.cells[sheetId], 0, 4), context).toMatchObject({value: {value: {kind: "number", value: total}}});
      if (result.status === "committed") {
        await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
        await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
      }
    }
    for (const count of Object.values(coverage)) expect(count, `coverage for seed ${seed}`).toBeGreaterThan(0);
  }
});
