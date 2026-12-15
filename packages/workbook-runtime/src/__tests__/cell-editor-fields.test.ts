import {expect, it} from "vitest";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {objectField} from "../internal/cell-field";
import {calculatedScalarFields, scalarDomainValue} from "../internal/calculated-scalar-fields";
import {ErrorType} from "@msheet/core/errors";
import type {CalculatedCell} from "../model/workbook";

function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
type Value = {value: {kind: "number"; value: number}; optional?: undefined};
const number = (value: number): Value => ({value: {kind: "number", value}});

it("keeps field views exact across pending replacement, deletion, base restoration and later writes", () => {
  const builder = new CellStoreBuilder<Value>(new PackedCellCodec());
  for (let row = 0; row < 130; row++) builder.add(row, 0, number(row));
  const base = finish(builder.planFinish()), editor = new CellEditor(base);
  const original = editor.readFields(31, 0)!;
  expect(original(["value"])).toBe(objectField);
  expect(original(["value", "value"])).toBe(31);
  expect(editor.readFields(500, 0)).toBeUndefined();
  editor.set(31, 0, {...number(9), optional: undefined});
  const replacement = editor.readFields(31, 0)!;
  expect(replacement(["value", "value"])).toBe(9);
  expect(replacement.hasOnly([], ["value"], true)).toBe(false);
  expect(replacement.hasOnly([], ["value", "optional"], true)).toBe(true);
  editor.delete(31, 0);
  expect(editor.readFields(31, 0)).toBeUndefined();
  editor.revert(31, 0);
  expect(editor.readFields(31, 0)!(["value", "value"])).toBe(31);
  editor.set(31, 0, number(8));
  expect(original(["value", "value"])).toBe(31);
  expect(replacement(["value", "value"])).toBe(9);
  const result = editor.finish();
  expect(result.changes).toHaveLength(1);
  expect(readStoredCell(result.cells, 31, 0)).toEqual({present: true, value: number(8)});
  expect(editor.readFields(31, 0)!(["value", "value"])).toBe(8);
  expect(() => editor.revert(31, 0)).toThrow("closed");
});

it("restores exact base roots and removes provisional insertions at sparse block and coordinate boundaries", () => {
  const builder = new CellStoreBuilder<Value>(new PackedCellCodec());
  const coordinates = [[0, 0], [31, 0], [32, 0], [63, 0], [64, 0], [1048575, 16383]];
  for (const [row, col] of coordinates) builder.add(row, col, number(row));
  const base = finish(builder.planFinish()), editor = new CellEditor(base);
  for (const [row, col] of coordinates) {
    editor.delete(row, col);
    expect(editor.readFields(row, col)).toBeUndefined();
    editor.set(row, col, number(999)); editor.revert(row, col);
    expect(editor.readFields(row, col)!(["value", "value"])).toBe(row);
  }
  editor.set(100, 1, number(1)); editor.revert(100, 1);
  expect(editor.readFields(100, 1)).toBeUndefined();
  const result = editor.finish();
  expect(result.cells).toBe(base); expect(result.changes).toHaveLength(0);
  for (const coordinate of [[-1, 0], [0, -1], [1048576, 0], [0, 16384]])
    expect(() => new CellEditor(base).revert(coordinate[0], coordinate[1])).toThrow(RangeError);
});

it("keeps complete scalar shape, error field presence and detached evaluator values visible through pending reads", () => {
  const editor = new CellEditor<CalculatedCell>(null, new PackedCellCodec());
  const values = [
    {value: {kind: "error" as const, type: ErrorType.REF}},
    {value: {kind: "error" as const, type: ErrorType.REF, message: undefined}},
    {...number(7), spill: {kind: "anchor" as const, height: 2, width: 1}},
    {...number(7), optional: undefined},
    number(7),
  ];
  for (const [row, value] of values.entries()) editor.set(row, 0, value);
  expect(calculatedScalarFields(editor.readFields(0, 0)!)).toEqual(["error", ErrorType.REF, undefined]);
  for (const row of [1, 2, 3]) expect(calculatedScalarFields(editor.readFields(row, 0)!)).toBeUndefined();
  const fields = calculatedScalarFields(editor.readFields(4, 0)!)!;
  const scalar = scalarDomainValue(fields);
  if (!scalar || typeof scalar !== "object" || !("kind" in scalar) || scalar.kind !== "number") throw Error("Missing detached number");
  (scalar as {value: number}).value = 99;
  expect(editor.readFields(4, 0)!(["value", "value"])).toBe(7);
  const retained = editor.readFields(1, 0)!, plan = editor.planFinishCells();
  expect(() => editor.revert(1, 0)).toThrow("closed");
  expect(retained.hasOnly(["value"], ["kind", "type", "message"], true)).toBe(true);
  finish(plan);
  expect(retained.hasOnly(["value"], ["kind", "type", "message"], true)).toBe(true);
});
