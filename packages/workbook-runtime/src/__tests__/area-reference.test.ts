import { expect, it } from "vitest";
import { decodeDocumentAreaReference as decode } from "../features/document-area-reference";
import { projectStructuralAreaReference as project } from "../features/structural-area-reference";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const area = (top: number, left: number, bottom = top, right = left) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});

it("owns and canonicalizes exact area membership without filling gaps", () => {
  const input = {sheetId: "s", areas: [area(0, 0, 1, 1), area(1, 1, 2, 2), area(0, 0, 1, 1)]};
  const decoded = decode(input, budget());
  const cells = new Set<string>();
  for (const range of decoded.areas) for (let row = range.start.row; row <= range.end.row; row++)
    for (let col = range.start.col; col <= range.end.col; col++) {
      expect(cells.has(`${row}:${col}`)).toBe(false); cells.add(`${row}:${col}`);
    }
  expect([...cells].sort()).toEqual(["0:0", "0:1", "1:0", "1:1", "1:2", "2:1", "2:2"]);
  input.areas[0].start.row = 9;
  expect(decoded.areas[0].start.row).toBe(0);
  expect(Object.isFrozen(decoded.areas[0].start)).toBe(true);
  expect(decode(JSON.parse(JSON.stringify(decoded)), budget())).toEqual(decoded);
});

it("rejects accessors, holes, extra fields, unordered or unsafe coordinates", () => {
  let invoked = false;
  const accessor = [area(0, 0)];
  Object.defineProperty(accessor, "0", {get() {invoked = true; return area(0, 0);}});
  const extra = Object.assign([area(0, 0)], {surprise: 1});
  const symbol = [area(0, 0)]; Object.defineProperty(symbol, Symbol("extra"), {value: 1});
  for (const areas of [accessor, extra, symbol, new Array(1), [], [area(2, 0, 1, 0)], [area(-1, 0)], [area(Number.MAX_SAFE_INTEGER, 0)]])
    expect(() => decode({sheetId: "s", areas}, budget())).toThrow(TypeError);
  expect(invoked).toBe(false);
  expect(() => decode({sheetId: "", areas: [area(0, 0)]}, budget())).toThrow(TypeError);
  expect(() => decode({sheetId: "s", areas: [area(0, 0)], extra: true}, budget())).toThrow(TypeError);
});

it("retains a split generated/authored reference through successive edits and serialization", () => {
  const initial = decode({sheetId: "s", areas: [area(0, 0, 4, 0)]}, budget());
  const regions = [{id: "p", range: area(0, 0, 1, 0), destination: {row: 0, col: 0}}];
  const moved = project(initial, "s", "row", new AxisSplice("insert", 10, 1, 2), regions, budget());
  expect(moved?.areas).toEqual([area(0, 0, 1, 0), area(4, 0, 6, 0)]);
  const restored = decode(JSON.parse(JSON.stringify(moved)), budget());
  expect(project(restored, "s", "row", new AxisSplice("delete", 10, 1, 2), regions, budget())?.areas)
    .toEqual([area(0, 0, 4, 0)]);
  expect(project(initial, "other", "row", new AxisSplice("delete", 10, 0, 5), [], budget())).toBe(initial);
  expect(project(initial, "s", "row", new AxisSplice("delete", 10, 0, 5), [], budget())).toBeNull();
});

it("handles huge areas without cell enumeration and enforces preparation budgets", () => {
  const reference = decode({sheetId: "s", areas: [area(0, 0, 999_999, 16383)]}, budget({maxMaterializedCells: 20}));
  expect(project(reference, "s", "row", new AxisSplice("insert", 1_000_000, 5, 2), [], budget({maxMaterializedCells: 30}))?.areas)
    .toEqual([area(0, 0, 1_000_001, 16383)]);
  const hard = decode({sheetId: "s", areas: [area(0, 0, 1048575, 16383)]}, budget());
  expect(project(hard, "s", "row", new AxisSplice("insert", 1_000_000, 5, 2), [], budget())?.areas)
    .toEqual([area(0, 0, 1048575, 16383)]);
  expect(() => decode({sheetId: "s", areas: [area(0, 0), area(2, 2)]}, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});
