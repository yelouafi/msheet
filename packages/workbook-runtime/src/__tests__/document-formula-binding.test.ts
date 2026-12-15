import { expect, it } from "vitest";
import { decodeDocumentFormulaBindings, decodeDocumentFormulaBinding } from "../features/document-formula-binding";
import { prepareStructuralFormulaBindings, extendStructuralFormulaBindings, readStructuralFormulaBinding } from "../features/structural-formula-bindings";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "s", name: "Data"};
const basis = {formula: "=SUM(A6:$C$9)", anchor: {row: 0, col: 0}, host, target: host};
const grid = {rows: 20, cols: 10};
const bindings = () => prepareStructuralFormulaBindings(basis, [{start: {row: 0, col: 0}, end: {row: 14, col: 3}}],
  "row", new AxisSplice("insert", 20, 5, 2), budget());
const plain = () => JSON.parse(JSON.stringify(bindings()[0]));

it("round-trips structural and inherited programs after repeated edits", () => {
  const programs = extendStructuralFormulaBindings(bindings(), host, "row", new AxisSplice("delete", 22, 9, 2), budget());
  for (const program of programs) {
    const decoded = decodeDocumentFormulaBinding(JSON.parse(JSON.stringify(program)), host.id, grid, budget());
    expect(decoded).toEqual(program);
    expect(Object.isFrozen(decoded.transforms)).toBe(true);
    for (let row = program.range.start.row; row <= program.range.end.row; row++) for (let col = 0; col <= 3; col++)
      expect(readStructuralFormulaBinding(decoded, {row, col}, budget())).toBe(readStructuralFormulaBinding(program, {row, col}, budget()));
  }
});

it("rejects fabricated displacement, deleted instances, and intervals crossing a splice", () => {
  const shifted = plain(); shifted.transforms[0].destinationStart++;
  expect(() => decodeDocumentFormulaBinding(shifted, host.id, grid, budget())).toThrow();
  const crossing = plain(); crossing.range.end.row = 10;
  expect(() => decodeDocumentFormulaBinding(crossing, host.id, grid, budget())).toThrow("displacement");
  const deleted = plain(); deleted.range = {start: {row: 5, col: 0}, end: {row: 5, col: 0}};
  deleted.transforms[0].splice.kind = "delete";
  expect(() => decodeDocumentFormulaBinding(deleted, host.id, grid, budget())).toThrow("displacement");
  expect(() => decodeDocumentFormulaBinding(plain(), "wrong", grid, budget())).toThrow("host mismatch");
});

it("rejects accessor and malformed transform data without invoking it", () => {
  let calls = 0;
  const input = plain(); Object.defineProperty(input.transforms, "0", {get() { calls++; return {}; }});
  expect(() => decodeDocumentFormulaBinding(input, host.id, grid, budget())).toThrow("entry");
  expect(calls).toBe(0);
  for (const transform of [{kind: "copy", axis: "row", sourceIndex: -1}, {kind: "unknown", axis: "row"},
    {kind: "copy", axis: "row", sourceIndex: 0, splice: {}}, {kind: "copy", axis: "bad", sourceIndex: 0}]) {
    const bad = plain(); bad.transforms = [transform];
    expect(() => decodeDocumentFormulaBinding(bad, host.id, grid, budget())).toThrow();
  }
  expect(() => decodeDocumentFormulaBinding(plain(), host.id, grid, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});

it("allows historical anchors outside the current grid and owns caller data", () => {
  const input = plain(); input.basis.anchor.row = 100;
  const decoded = decodeDocumentFormulaBinding(input, host.id, grid, budget());
  input.basis.anchor.row = 0; input.transforms[0].splice.index = 0;
  expect(decoded.basis.anchor.row).toBe(100);
  expect(decoded.transforms[0]).toMatchObject({splice: {index: 5}});
  const external = plain(); external.basis.host.id = "other"; external.transforms[0].sourceStart = 1;
  expect(() => decodeDocumentFormulaBinding(external, "other", grid, budget())).toThrow("displacement");
});


it("validates a complete binding set independently of coverage partitioning and order", () => {
  const programs = bindings();
  const coverage = [{start: {row: 16, col: 3}, end: {row: 0, col: 0}},
    {start: {row: 0, col: 0}, end: {row: 2, col: 2}}];
  const input = JSON.parse(JSON.stringify([...programs].reverse()));
  expect(decodeDocumentFormulaBindings(input, host.id, coverage, {...grid, rows: 22}, budget())).toEqual([...programs].reverse());
  expect(() => decodeDocumentFormulaBindings(input.slice(1), host.id, coverage, {...grid, rows: 22}, budget())).toThrow("coverage");
  expect(() => decodeDocumentFormulaBindings([...input, input[0]], host.id, coverage, {...grid, rows: 22}, budget())).toThrow("Overlapping");
  const smaller = [{start: {row: 0, col: 0}, end: {row: 15, col: 3}}];
  expect(() => decodeDocumentFormulaBindings(input, host.id, smaller, {...grid, rows: 22}, budget())).toThrow("coverage");
});

it("detects a one-cell overlap within full-grid compact coverage", () => {
  // A worksheet now has at most 2**34 cells, so >2**53 area is unreachable.
  // Keep compact full-width coverage and the exact one-cell overlap oracle.
  const largeGrid = {rows: 1_000_000, cols: 16384};
  const range = {start: {row: 0, col: 0}, end: {row: largeGrid.rows - 1, col: largeGrid.cols - 1}};
  const program = {range, basis, transforms: []};
  expect(decodeDocumentFormulaBindings([program], host.id, [range], largeGrid, budget({maxMaterializedCells: 20}))).toHaveLength(1);
  const duplicate = {...program, range: {start: {row: 42, col: 42}, end: {row: 42, col: 42}}};
  expect(() => decodeDocumentFormulaBindings([program, duplicate], host.id, [range], largeGrid, budget())).toThrow("Overlapping");
});

it("rejects malformed or resource-exhausted binding lists without invoking accessors", () => {
  let calls = 0;
  const input = [plain()]; Object.defineProperty(input, "0", {get() { calls++; return {}; }});
  expect(() => decodeDocumentFormulaBindings(input, host.id, [], grid, budget())).toThrow("entry");
  expect(calls).toBe(0);
  expect(() => decodeDocumentFormulaBindings(bindings(), host.id, [], grid, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
  expect(() => decodeDocumentFormulaBindings([], host.id, [], {rows: 0, cols: 1}, budget())).toThrow("grid");
  expect(decodeDocumentFormulaBindings([], host.id, [], grid, budget())).toEqual([]);
});
