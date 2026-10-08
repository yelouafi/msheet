import { expect, it, vi } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { decodeDocumentValue } from "../model/document-value";
import { prepareDocumentCellRecords } from "../features/document-cell-records";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { storedCells } from "../internal/cell-store";
import type { StoredValue } from "../model/value";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const grid = {rows: 10, cols: 10};

it("owns plain document numbers and errors while preserving blank/string/boolean values", () => {
  for (const value of [null, "text", true, false]) expect(decodeDocumentValue(value)).toBe(value);
  expect(decodeDocumentValue({kind: "number", value: -0})).toEqual({kind: "number", value: 0});
  const error = {kind: "error", type: ErrorType.REF, message: "Reference deleted"};
  const decoded = decodeDocumentValue(error);
  error.message = "Changed";
  expect(decoded).toEqual({kind: "error", type: ErrorType.REF, message: "Reference deleted"});
  expect(Object.isFrozen(decoded)).toBe(true);
});

it.each([undefined, 0, NaN, [], {kind: "number", value: Infinity}, {kind: "number", value: "1"},
  {kind: "number", value: 1, extra: true}, {kind: "error", type: "invented"}, {kind: "error", type: ErrorType.REF, message: 1},
  new SpreadsheetError(ErrorType.REF), {kind: "other"}].map(value => ({value})))("rejects malformed document values: $value", ({value}) => {
  expect(() => decodeDocumentValue(value)).toThrow(TypeError);
});

it("rebuilds logical cells in canonical sparse order and detaches decoded data", () => {
  const input = [{row: 8, col: 9, data: {kind: "number", value: 7}}, {row: 0, col: 1, data: {kind: "number", value: 2}}];
  const store = prepareDocumentCellRecords<StoredValue>(input, grid, decodeDocumentValue, budget());
  input[0].data.value = 99;
  expect([...storedCells(store)]).toEqual([[0, 1, {kind: "number", value: 2}], [8, 9, {kind: "number", value: 7}]]);
});

it.each([
  [{row: -1, col: 0, data: null}], [{row: 0.5, col: 0, data: null}], [{row: 10, col: 0, data: null}],
  [{row: 0, col: Infinity, data: null}], [{row: 0, col: 0}], [{row: 0, col: 0, data: null, extra: true}],
  [{row: 0, col: 0, data: null}, {row: 0, col: 0, data: true}], new Array(1),
].map(input => ({input})))("rejects invalid or duplicate logical records: $input", ({input}) => {
  expect(() => prepareDocumentCellRecords(input, grid, decodeDocumentValue, budget())).toThrow(TypeError);
});

it("does not invoke record accessors and checks allocation before decoding", () => {
  const getter = vi.fn(() => 0), item = {col: 0, data: null};
  const value = {kind: "number"};
  Object.defineProperty(value, "value", {get: getter});
  expect(() => decodeDocumentValue(value)).toThrow(TypeError);
  Object.defineProperty(item, "row", {get: getter});
  expect(() => prepareDocumentCellRecords([item], grid, decodeDocumentValue, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  const decode = vi.fn(decodeDocumentValue);
  const limited = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1}));
  expect(() => prepareDocumentCellRecords([{row: 0, col: 0, data: null}, {row: 1, col: 0, data: null}], grid, decode, limited)).toThrow("maxMaterializedCells");
  expect(decode).not.toHaveBeenCalled();
});

it("discards partial reconstruction after a late payload failure and permits an independent retry", () => {
  const input = [{row: 0, col: 0, data: {kind: "number", value: 7}}, {row: 1, col: 0, data: {kind: "number", value: Infinity}}];
  expect(() => prepareDocumentCellRecords(input, grid, decodeDocumentValue, budget())).toThrow(TypeError);
  input[1].data.value = 8;
  expect([...storedCells(prepareDocumentCellRecords(input, grid, decodeDocumentValue, budget()))]).toHaveLength(2);
});

it("rejects a duplicate coordinate before decoding its second payload", () => {
  const decode = vi.fn(value => value);
  expect(() => prepareDocumentCellRecords([
    {row: 0, col: 0, data: null}, {row: 0, col: 0, data: true},
  ], grid, decode, budget())).toThrow("Duplicate");
  expect(decode).toHaveBeenCalledTimes(1);
});
