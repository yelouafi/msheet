import { expect, it } from "vitest";
import { translateFormulaReferences } from "@msheet/formula-language";
import { AxisSplice } from "../internal/axis-splice";
import { transformStructuralFormulaBindingTables, deleteStructuralFormulaBindingSheet, renameStructuralFormulaBindings, copyStructuralFormulaBinding, prepareStructuralFormulaBindings, readStructuralFormulaBinding, extendStructuralFormulaBindings } from "../features/structural-formula-bindings";
import { decodeDocumentFormulaBindings } from "../features/document-formula-binding";
import { projectStructuralFormulaInstance } from "../features/structural-formula-instance";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "s", name: "Data"};
const basis = {formula: "=A6", anchor: {row: 0, col: 0}, host, target: host};

it("matches pointwise projection for surviving cells, including clipped and reversed ranges", () => {
  const range = {start: {row: 0, col: 0}, end: {row: 14, col: 2}};
  for (const formula of ["=A6", "=SUM($A$4:A1)", "=SUM(A8:$A$3)", "=$A$6+A3"]) {
    for (const kind of ["insert", "delete"] as const) {
      const splice = new AxisSplice(kind, 20, 5, 2), input = {...basis, formula};
      const bindings = prepareStructuralFormulaBindings(input, [range, range], "row", splice, budget());
      for (let row = 0; row <= 14; row++) for (let col = 0; col <= 2; col++) {
        const expected = projectStructuralFormulaInstance({...input, cell: {row, col}}, "row", splice, budget());
        if (!expected) continue;
        const candidates = bindings.filter(binding => expected.cell.row >= binding.range.start.row && expected.cell.row <= binding.range.end.row
          && col >= binding.range.start.col && col <= binding.range.end.col);
        expect(candidates).toHaveLength(1);
        expect(readStructuralFormulaBinding(candidates[0], expected.cell, budget())).toBe(expected.formula);
      }
    }
  }
});

it("composes repeated edits on both axes exactly as sequential pointwise projection", () => {
  const input = {...basis, formula: "=SUM(A6:$C$9)"};
  const first = new AxisSplice("insert", 20, 5, 1), second = new AxisSplice("insert", 10, 2, 1), third = new AxisSplice("delete", 21, 7, 2);
  const initial = prepareStructuralFormulaBindings(input, [{start: {row: 0, col: 0}, end: {row: 14, col: 3}}], "row", first, budget());
  const extended = extendStructuralFormulaBindings(initial, host, "col", second, budget());
  const final = extendStructuralFormulaBindings(extended, host, "row", third, budget());
  for (let row = 0; row <= 14; row++) for (let col = 0; col <= 3; col++) {
    let expected = projectStructuralFormulaInstance({...input, cell: {row, col}}, "row", first, budget());
    for (const [axis, splice] of [["col", second], ["row", third]] as const) {
      if (!expected) break;
      expected = projectStructuralFormulaInstance({...input, formula: expected.formula, anchor: expected.cell, cell: expected.cell}, axis, splice, budget());
    }
    if (!expected) continue;
    const candidates = final.filter(binding => expected!.cell.row >= binding.range.start.row && expected!.cell.row <= binding.range.end.row
      && expected!.cell.col >= binding.range.start.col && expected!.cell.col <= binding.range.end.col);
    expect(candidates).toHaveLength(1);
    expect(readStructuralFormulaBinding(candidates[0], expected.cell, budget())).toBe(expected.formula);
  }
  expect(initial.some(binding => binding.transforms.length === 1)).toBe(true);
  expect(final).toHaveLength(18);
  expect(final.every(binding => binding.transforms.length >= 3)).toBe(true);
});

it("keeps edit chains flat and bounds iterative resolution", () => {
  let bindings = prepareStructuralFormulaBindings(basis, [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], "row", new AxisSplice("insert", 20, 10, 1), budget());
  for (let i = 0; i < 40; i++) bindings = extendStructuralFormulaBindings(bindings, host, "row", new AxisSplice("insert", 21 + i, 10, 1), budget());
  expect(bindings).toHaveLength(1);
  expect(bindings[0].transforms).toHaveLength(41);
  expect(readStructuralFormulaBinding(JSON.parse(JSON.stringify(bindings[0])), {row: 0, col: 0}, budget())).toBe("=A6");
  expect(() => readStructuralFormulaBinding(bindings[0], {row: 0, col: 0}, budget({maxDependencyEdges: 10}))).toThrow("Calculation limit");
});

it("keeps large rule coverage compact and round-trips binding data without closures", () => {
  const bindings = prepareStructuralFormulaBindings(basis, [{start: {row: 0, col: 0}, end: {row: 500_000, col: 0}}],
    "row", new AxisSplice("insert", 500_001, 5, 1), budget({maxMaterializedCells: 30}));
  expect(bindings).toHaveLength(3);
  expect(readStructuralFormulaBinding(JSON.parse(JSON.stringify(bindings[1])), {row: 11, col: 0}, budget())).toBe("=A17");
  expect(Object.isFrozen(bindings[0].basis)).toBe(true);
  expect(() => readStructuralFormulaBinding(bindings[0], {row: 5, col: 0}, budget())).toThrow("outside");
});

it("supports column and external-host bindings and rejects exhausted preparation budgets", () => {
  const input = {...basis, formula: "=Data!F1", host: {id: "other", name: "Other"}};
  const ranges = [{start: {row: 0, col: 0}, end: {row: 0, col: 15}}];
  const splice = new AxisSplice("insert", 20, 5, 1);
  const bindings = prepareStructuralFormulaBindings(input, ranges, "col", splice, budget());
  const binding = bindings.find(item => item.range.start.col <= 10 && item.range.end.col >= 10)!;
  expect(readStructuralFormulaBinding(binding, {row: 0, col: 10}, budget())).toBe("=Data!Q1");
  expect(() => prepareStructuralFormulaBindings(input, ranges, "col", splice, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});


it("copies a resolved donor into a large inserted band and survives subsequent edits", () => {
  const initial = prepareStructuralFormulaBindings(basis, [{start: {row: 0, col: 0}, end: {row: 14, col: 2}}],
    "row", new AxisSplice("insert", 100_020, 5, 100_000), budget());
  const donor = initial.find(binding => binding.range.start.row <= 4 && binding.range.end.row >= 4)!;
  const inherited = copyStructuralFormulaBinding(donor, {start: {row: 5, col: 0}, end: {row: 100_004, col: 2}},
    "row", 4, budget({maxMaterializedCells: 10}));
  expect(readStructuralFormulaBinding(inherited, {row: 5, col: 0}, budget())).toBe("=A100011");
  expect(readStructuralFormulaBinding(JSON.parse(JSON.stringify(inherited)), {row: 100_004, col: 2}, budget())).toBe("=C200010");
  const moved = extendStructuralFormulaBindings([inherited], host, "row", new AxisSplice("delete", 100_020, 6, 2), budget());
  const binding = moved.find(item => item.range.start.row <= 8 && item.range.end.row >= 8)!;
  expect(readStructuralFormulaBinding(binding, {row: 8, col: 1}, budget())).toBe("=B100014");
  expect(() => copyStructuralFormulaBinding(donor, inherited.range, "row", 5, budget())).toThrow("donor coverage");
  expect(() => copyStructuralFormulaBinding(donor, inherited.range, "row", 4, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});

it("preserves donor reference errors and supports successive column and row copies", () => {
  const initial = prepareStructuralFormulaBindings(basis, [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    "row", new AxisSplice("delete", 20, 5, 1), budget())[0];
  const columns = copyStructuralFormulaBinding(initial, {start: {row: 0, col: 1}, end: {row: 0, col: 20}}, "col", 0, budget());
  const rows = copyStructuralFormulaBinding(columns, {start: {row: 1, col: 1}, end: {row: 30, col: 20}}, "row", 0, budget());
  expect(readStructuralFormulaBinding(rows, {row: 30, col: 20}, budget())).toBe("=#REF!");
  expect(Object.isFrozen(rows.transforms)).toBe(true);
});


it("inherits only continuous logical coverage across insertion boundaries on either axis", () => {
  for (const axis of ["row", "col"] as const) {
    const other = axis === "row" ? "col" : "row";
    const range = (start: number, end: number, low: number, high: number) => ({
      start: {[axis]: start, [other]: low} as {row: number; col: number},
      end: {[axis]: end, [other]: high} as {row: number; col: number}});
    // The common strip crosses a rectangle boundary. The wider ends do not.
    const coverage = [range(0, 4, 0, 2), range(5, 10, 1, 3)];
    const input = {...basis, formula: "=A6+$C$3"};
    const splice = new AxisSplice("insert", 20, 5, 3);
    const bindings = prepareStructuralFormulaBindings(input, coverage, axis, splice, budget());
    for (let edited = 5; edited <= 7; edited++) for (let cross = 0; cross <= 3; cross++) {
      const cell = {[axis]: edited, [other]: cross} as {row: number; col: number};
      const matches = bindings.filter(binding => cell.row >= binding.range.start.row && cell.row <= binding.range.end.row
        && cell.col >= binding.range.start.col && cell.col <= binding.range.end.col);
      expect(matches).toHaveLength(cross === 1 || cross === 2 ? 1 : 0);
      if (!matches.length) continue;
      const donorCell = {...cell, [axis]: 4};
      const donor = projectStructuralFormulaInstance({...input, cell: donorCell}, axis, splice, budget())!;
      expect(readStructuralFormulaBinding(matches[0], cell, budget())).toBe(translateFormulaReferences(donor.formula,
        cell.row - donor.cell.row, cell.col - donor.cell.col));
    }
    const external = prepareStructuralFormulaBindings({...input, host: {id: "other", name: "Other"}}, coverage, axis, splice, budget());
    expect(external.length).toBeGreaterThan(0);
    expect(external.every(binding => binding.transforms.every(step => step.kind === "structural"))).toBe(true);
  }
});

it("inherits across an existing program boundary on a later insertion", () => {
  const initial = prepareStructuralFormulaBindings(basis, [{start: {row: 0, col: 0}, end: {row: 14, col: 0}}],
    "row", new AxisSplice("insert", 20, 5, 2), budget());
  const next = extendStructuralFormulaBindings(initial, host, "row", new AxisSplice("insert", 22, 5, 2), budget());
  for (let row = 0; row <= 18; row++) {
    const matches = next.filter(binding => binding.range.start.row <= row && binding.range.end.row >= row);
    expect(matches).toHaveLength(1);
    expect(() => readStructuralFormulaBinding(matches[0], {row, col: 0}, budget())).not.toThrow();
  }
  const inserted = next.find(binding => binding.range.start.row === 5)!;
  expect(readStructuralFormulaBinding(inserted, {row: 5, col: 0}, budget())).toBe("=A15");
});


it("replays sheet renames before subsequent edits for both local and external hosts", () => {
  for (const local of [true, false]) {
    const input = {...basis, formula: "=A6+Data!A6", host: local ? host : {id: "other", name: "Other"}};
    const coverage = [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}];
    const first = prepareStructuralFormulaBindings(input, coverage, "row", new AxisSplice("insert", 20, 5, 1), budget());
    const renamed = renameStructuralFormulaBindings(first, host.id, "Data", "New Data", budget());
    const final = extendStructuralFormulaBindings(renamed, {...host, name: "New Data"}, "row", new AxisSplice("insert", 21, 6, 1), budget());
    const decoded = decodeDocumentFormulaBindings(JSON.parse(JSON.stringify(final)), input.host.id, coverage, {rows: 22, cols: 10}, budget());
    expect(readStructuralFormulaBinding(decoded[0], {row: 0, col: 0}, budget())).toBe(local ? "=A8+'New Data'!A8" : "=A6+'New Data'!A8");
    expect(readStructuralFormulaBinding(first[0], {row: 0, col: 0}, budget())).toBe(local ? "=A7+Data!A7" : "=A6+Data!A7");
  }
});


it("keeps references broken after sheet deletion and display-name reuse", () => {
  const input = {...basis, formula: '=Data!A6+A1+LEN("Data!A6")', host: {id: "other", name: "Other"}};
  const coverage = [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}];
  const initial = prepareStructuralFormulaBindings(input, coverage, "row", new AxisSplice("insert", 20, 5, 1), budget());
  const renamed = renameStructuralFormulaBindings(initial, host.id, "Data", "New Data", budget());
  const removed = deleteStructuralFormulaBindingSheet(renamed, host.id, "New Data", budget());
  const reused = extendStructuralFormulaBindings(removed, {id: "replacement", name: "New Data"}, "row", new AxisSplice("insert", 21, 6, 1), budget());
  const final = renameStructuralFormulaBindings(reused, "replacement", "New Data", "Replacement", budget());
  const decoded = decodeDocumentFormulaBindings(JSON.parse(JSON.stringify(final)), input.host.id, coverage, {rows: 20, cols: 10}, budget());
  expect(readStructuralFormulaBinding(decoded[0], {row: 0, col: 0}, budget())).toBe('=#REF!+A1+LEN("Data!A6")');
  expect(readStructuralFormulaBinding(initial[0], {row: 0, col: 0}, budget())).toBe('=Data!A7+A1+LEN("Data!A6")');
});

it("retires deleted-host bindings and rejects persisted programs that retain them", () => {
  const coverage = [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}];
  const initial = prepareStructuralFormulaBindings(basis, coverage, "row", new AxisSplice("insert", 20, 5, 1), budget());
  expect(deleteStructuralFormulaBindingSheet(initial, host.id, host.name, budget())).toEqual([]);
  const fabricated = JSON.parse(JSON.stringify(initial));
  fabricated[0].transforms.push({kind: "deleteSheet", sheetId: host.id, sheetName: host.name});
  expect(() => decodeDocumentFormulaBindings(fabricated, host.id, coverage, {rows: 21, cols: 10}, budget())).toThrow("deleted host");
});


it("resolves implicit column renames using each instance's historical table membership", () => {
  const coverage = [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}];
  const initial = [{range: coverage[0], basis: {...basis, formula: "=[Value]+Other[Value]"}, transforms: []}];
  const renamed = transformStructuralFormulaBindingTables(initial, {kind: "renameTableColumns", tables: [{sheetId: host.id, tableName: "T",
    range: {start: {row: 1, col: 0}, end: {row: 1, col: 1}}, renames: [{oldColumnName: "Value", newColumnName: "Amount"}]}]}, budget());
  const decoded = decodeDocumentFormulaBindings(JSON.parse(JSON.stringify(renamed)), host.id, coverage, {rows: 10, cols: 10}, budget());
  expect(readStructuralFormulaBinding(decoded[0], {row: 1, col: 0}, budget())).toBe("=[Amount]+Other[Value]");
  expect(readStructuralFormulaBinding(decoded[0], {row: 2, col: 0}, budget())).toBe("=[Value]+Other[Value]");
});
it("persists distinct physical and reference hosts across repeated edits and decode", async () => {
  const {decodeDocumentFormulaBinding} = await import("../features/document-formula-binding");
  const caller = {id: "caller", name: "Caller"}, referenceHost = {id: "data", name: "Data"};
  let bindings = prepareStructuralFormulaBindings({formula: "=A6+Caller!A6", anchor: {row: 0, col: 0}, host: caller, referenceHost, target: referenceHost},
    [{start: {row: 0, col: 0}, end: {row: 19, col: 0}}], "row", new AxisSplice("insert", 30, 5, 1), budget());
  bindings = extendStructuralFormulaBindings(bindings, caller, "row", new AxisSplice("insert", 30, 5, 2), budget());
  const point = {row: 12, col: 0};
  const binding = bindings.find(item => item.range.start.row <= point.row && item.range.end.row >= point.row)!;
  expect(readStructuralFormulaBinding(binding, point, budget())).toBe("=A17+Caller!A18");
  const decoded = decodeDocumentFormulaBinding(JSON.parse(JSON.stringify(binding)), "caller", {rows: 32, cols: 10}, budget());
  expect(readStructuralFormulaBinding(decoded, point, budget())).toBe("=A17+Caller!A18");
});

it("does not extend rule coverage when insertion discards the complete suffix", () => {
  for (const index of [1, 3]) for (const count of [4, 6]) {
    const coverage = [{start: {row: 0, col: 0}, end: {row: 3, col: 1}}];
    const bindings = prepareStructuralFormulaBindings(basis, coverage, "row", new AxisSplice("insert", 4, index, count), budget());
    const retained = [{start: {row: 0, col: 0}, end: {row: index - 1, col: 1}}];
    expect(decodeDocumentFormulaBindings(JSON.parse(JSON.stringify(bindings)), host.id, retained, {rows: 4, cols: 2}, budget())).toEqual(bindings);
    // Caller coverage is physically clipped; its references still occupy worksheet space.
    expect(bindings).toHaveLength(1);
    for (const binding of bindings) expect(readStructuralFormulaBinding(binding, binding.range.start, budget())).toBe(count === 4 ? "=A10" : "=A12");
  }
});
