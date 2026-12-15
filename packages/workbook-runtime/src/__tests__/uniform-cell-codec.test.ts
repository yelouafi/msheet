import {expect, it} from "vitest";
import {UniformCellCodec} from "../internal/uniform-cell-codec";
import {CellEditor, readStoredCell, storedCells} from "../internal/cell-store";
import {ownData} from "../internal/owned-data";
import {decodeDocumentFormulaEvaluations} from "../features/document-formula-evaluations";
import {createUnmeteredBudget} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";

function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it("preserves ordinary identities through uniform, mixed and uniform-again blocks", () => {
  const held = ownData({timeZoneOffsetMinutes: 0, time: 1, randomSeed: 2}), distinct = ownData({timeZoneOffsetMinutes: 0, time: 1, randomSeed: 2});
  const initial = new CellEditor<typeof held>(null, new UniformCellCodec());
  for (let row = 0; row < 65; row++) initial.set(row, 0, held);
  const base = finish(initial.planFinishCells());
  for (const [, , value] of storedCells(base)) expect(value).toBe(held);
  const change = new CellEditor(base); change.set(32, 0, distinct); change.delete(63, 0);
  const mixed = change.finish(); expect(mixed.changes).toHaveLength(2);
  const at32 = readStoredCell(mixed.cells, 32, 0); if (!at32.present) throw Error("Missing mixed stamp");
  expect(at32.value).toBe(distinct); expect(readStoredCell(mixed.cells, 63, 0)).toEqual({present: false});
  const restore = new CellEditor(mixed.cells); restore.set(32, 0, held); restore.set(63, 0, held);
  const uniform = finish(restore.planFinishCells());
  expect([...storedCells(uniform)]).toHaveLength(65); for (const [, , value] of storedCells(uniform)) expect(value).toBe(held);
  const noOp = new CellEditor(uniform); noOp.set(32, 0, held); noOp.delete(100, 0);
  expect(finish(noOp.planFinishCells())).toBe(uniform);
  const old = readStoredCell(base, 32, 0); if (!old.present) throw Error("Missing old stamp"); expect(old.value).toBe(held);
});

it("does not merge distinct signed-zero evaluation stamps while sharing identical decoded stamps", () => {
  const authored = new CellEditor<AuthoredCell>(null);
  for (let row = 0; row < 5; row++) authored.set(row, 0, {content: {kind: "formula", formula: "=1"}});
  const cases = [{timeZoneOffsetMinutes: 0, time: 0, randomSeed: 0}, {timeZoneOffsetMinutes: 0, time: -0, randomSeed: 0}, {timeZoneOffsetMinutes: 0, time: 0, randomSeed: -0},
    {timeZoneOffsetMinutes: 0, time: -0, randomSeed: -0}, {timeZoneOffsetMinutes: 0, time: 0, randomSeed: 0}];
  const decoded = decodeDocumentFormulaEvaluations(cases.map((data, row) => ({row, col: 0, data})),
    finish(authored.planFinishCells()), {rows: 5, cols: 1}, createUnmeteredBudget());
  for (let row = 0; row < 5; row++) {
    const read = readStoredCell(decoded, row, 0); if (!read.present) throw Error("Missing decoded stamp");
    expect(read.value.time).toBe(cases[row].time); expect(read.value.randomSeed).toBe(cases[row].randomSeed);
  }
  const first = readStoredCell(decoded, 0, 0), last = readStoredCell(decoded, 4, 0);
  if (!first.present || !last.present) throw Error("Missing identical stamps");
  expect(first.value).toBe(last.value);
});

it("preserves present undefined, NaN, signed zero and absence independently of uniform packing", () => {
  const initial = new CellEditor<number | undefined>(null, new UniformCellCodec());
  for (let row = 0; row < 64; row++) initial.set(row, 0, undefined);
  const base = finish(initial.planFinishCells()); expect([...storedCells(base)]).toHaveLength(64);
  expect(readStoredCell(base, 32, 0)).toEqual({present: true, value: undefined});
  const change = new CellEditor(base); change.set(31, 0, -0); change.set(32, 0, NaN); change.delete(63, 0);
  const result = change.finish(); expect(result.changes).toHaveLength(3);
  expect(readStoredCell(result.cells, 31, 0)).toEqual({present: true, value: -0});
  expect(readStoredCell(result.cells, 32, 0)).toEqual({present: true, value: NaN});
  expect(readStoredCell(result.cells, 63, 0)).toEqual({present: false});
  const signed = new CellEditor(result.cells); signed.set(31, 0, 0); signed.set(32, 0, NaN);
  const changed = signed.finish(); expect(changed.changes).toHaveLength(1);
  expect(readStoredCell(changed.cells, 31, 0)).toEqual({present: true, value: 0});
});
