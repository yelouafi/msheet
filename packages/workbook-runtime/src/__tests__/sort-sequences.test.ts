import {logicalStorageData} from "./helpers/logical-storage-data";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { loadWorkbookRuntime } from "@msheet/workbook-runtime";
import { readStoredCell } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import type { WorksheetFilterSort } from "@msheet/core/types";

const sheetId = "sheet-1";
function input(runtime: WorkbookRuntime, row: number, col: number) {
  const cell = readStoredCell<AuthoredCell>(runtime.read().state.document.sheets[sheetId].cells, row, col);
  return cell.present ? cell.value.content : undefined;
}
function number(runtime: WorkbookRuntime, row: number, col: number) {
  const cell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells[sheetId], row, col);
  return cell.present ? cell.value.value : undefined;
}

it("composes color and value keys with stable ties and retains formats on their original records", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  const rows = [{value: 2, color: "#ff0000"}, {value: 1}, {value: 2, color: "#ff0000"}, {value: 3, color: "#ff0000"}, {value: 1}];
  await runtime.execute({kind: "cells.write", sheetId, writes: rows.flatMap((record, row) => [
    {row, col: 0, input: String(record.value)}, {row, col: 1, input: String(row)},
  ])});
  await runtime.execute({kind: "cells.format", sheetId, writes: rows.flatMap((record, row) => record.color ? [{row, col: 0, format: {bgColor: record.color}}] : [])});
  const range = {start: {row: 0, col: 0}, end: {row: 4, col: 1}};
  // Color on the first column, then descending original identity on another.
  const keys: WorksheetFilterSort[] = [{kind: "color", col: 0, target: "bgColor", color: "#F00"}, {kind: "value", col: 1, order: "desc"}];
  expect(await runtime.execute({kind: "range.sort", sheetId, range, hasHeaders: false, keys})).toMatchObject({status: "committed"});
  expect([0, 1, 2, 3, 4].map(row => number(runtime, row, 1))).toEqual([3, 2, 0, 4, 1].map(value => ({kind: "number", value})));
  for (let row = 0; row < 5; row++) {
    const cell = readStoredCell<AuthoredCell>(runtime.read().state.document.sheets[sheetId].cells, row, 0);
    expect(cell.present && cell.value.format?.bgColor).toBe(row < 3 ? "#ff0000" : undefined);
  }
  expect(await runtime.execute({kind: "range.sort", sheetId, range, hasHeaders: false,
    keys: [{kind: "color", col: 0, target: "bgColor"}]})).toMatchObject({status: "committed"});
  expect([0, 1, 2, 3, 4].map(row => number(runtime, row, 1))).toEqual([4, 1, 3, 2, 0].map(value => ({kind: "number", value})));
});

// Seeded history and fresh-derivation loops need headroom under full-suite CPU contention.
it("matches an independent record model through seeded multikey sorts, repeated sorts and exact history", async () => {
  for (const seed of [17, 991, 48271]) {
    let random = seed;
    const draw = (max: number) => {random = (Math.imul(random, 1664525) + 1013904223) >>> 0; return random % max;};
    const records = Array.from({length: 24}, (_, id) => ({id, a: draw(7) - 3, b: draw(5) - 2}));
    let model = [...records];
    const runtime = new WorkbookRuntime({}, () => {});
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      ...records.flatMap((record, index) => {
        const row = index + 1;
        return [{row, col: 0, input: String(record.a)}, {row, col: 1, input: String(record.b)}, {row, col: 2, input: String(record.id)},
          {row, col: 3, input: `=A${row + 1}*100+B${row + 1}`}, {row, col: 5, input: `outside-${record.id}`}];
      }),
      {row: 0, col: 0, input: "Header"}, {row: 0, col: 6, input: "=D2+D25"},
    ]});
    const initial = runtime.read().state;
    for (let step = 0; step < 20; step++) {
      const first = draw(2) as 0 | 1, direction = draw(2) ? 1 : -1, secondaryDirection = draw(2) ? 1 : -1;
      const keys: WorksheetFilterSort[] = [{kind: "value", col: first, order: direction === 1 ? "asc" : "desc"},
        {kind: "value", col: 1 - first, order: secondaryDirection === 1 ? "asc" : "desc"}];
      // Independent stable insertion sort, deliberately not the production
      // comparator or Array.sort implementation.
      const ordered: typeof model = [];
      const compare = (left: typeof model[number], right: typeof model[number]) => {
        const a = first === 0 ? left.a - right.a : left.b - right.b;
        const b = first === 0 ? left.b - right.b : left.a - right.a;
        return a * direction || b * secondaryDirection;
      };
      for (const record of model) {
        const index = ordered.findIndex(other => compare(record, other) < 0);
        ordered.splice(index < 0 ? ordered.length : index, 0, record);
      }
      const before = runtime.read().state;
      const command = {kind: "range.sort" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 24, col: 3}}, hasHeaders: true, keys};
      const result = await runtime.execute(command);
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
      expect(loaded.status, `reload seed ${seed}, step ${step}: ${JSON.stringify(loaded.status === "rejected" ? loaded : {})}`).toBe("loaded");
      if (loaded.status === "loaded") expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document());
      expect(result.status).toBe(ordered.every((record, index) => record === model[index]) ? "unchanged" : "committed");
      model = ordered;
      for (const [index, record] of model.entries()) {
        const row = index + 1;
        expect(number(runtime, row, 2)).toEqual({kind: "number", value: record.id});
        expect(number(runtime, row, 3)).toEqual({kind: "number", value: record.a * 100 + record.b});
        expect(input(runtime, row, 3)).toEqual({kind: "formula", formula: `=A${row + 1}*100+B${row + 1}`});
        expect(input(runtime, row, 5)).toMatchObject({input: `outside-${index}`});
      }
      expect(number(runtime, 0, 6)).toEqual({kind: "number", value: model[0].a * 100 + model[0].b + model[23].a * 100 + model[23].b});
      if (result.status === "committed") {
        const after = runtime.read().state;
        await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
        await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
      }
      expect(await runtime.execute(command)).toMatchObject({status: "unchanged"});
    }
    await runtime.execute({kind: "range.sort", sheetId, range: {start: {row: 1, col: 0}, end: {row: 24, col: 3}}, hasHeaders: false,
      keys: [{kind: "value", col: 2, order: "asc"}]});
    expect(logicalStorageData(runtime.read().state.document.sheets[sheetId].cells)).toEqual(logicalStorageData(initial.document.sheets[sheetId].cells));
  }
}, 15_000);
