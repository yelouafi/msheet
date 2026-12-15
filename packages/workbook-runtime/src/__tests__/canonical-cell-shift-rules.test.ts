import {expandRuns} from "./helpers/expand-rule-runs";
import {CellShift} from "../internal/cell-shift";
import {shiftCapturedRangeSource} from "../features/shift-captured-range-source";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import type {StructuralFormulaBinding} from "../model/rule-formula-binding";
import {createUnmeteredBudget} from "../model/calculation-limits";
import {createFormulaFunctionRegistry, translateFormulaReferences} from "@msheet/formula-language";
import {describe, expect, it} from "vitest";
import type {CellRange} from "@msheet/core/types";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";

const sid = "sheet-1";
const area = (r: number, c: number, er = r, ec = c): CellRange => ({start: {row: r, col: c}, end: {row: er, col: ec}});
const column = (c: number) => area(0, c, 1048575);
const binding = (range: CellRange, formula: string) => ({range, basis: {formula, anchor: range.start,
  host: {id: sid, name: "Sheet1"}, target: {id: sid, name: "Sheet1"}}, transforms: []});
const shift = (operation: "insert" | "delete" = "insert", col = 2, axis: "row" | "col" = "row"): WorkbookCommand =>
  ({kind: "range.shiftCells", sheetId: sid, range: area(4, col), axis: axis === "col" ? "column" : "row", operation});
async function commit(rt: WorkbookRuntime, command: WorkbookCommand) {
  const result = await rt.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit.history;
}
async function cf(rt: WorkbookRuntime, formula: string, ranges = [column(2)]) {
  await commit(rt, {kind: "conditionalFormat.create", sheetId: sid,
    definition: {ranges, condition: {type: "formula", formula}, format: {bold: true}}});
}
const rules = (rt: WorkbookRuntime) => rt.snapshot().document().sheets[sid].conditionalFormats!;

describe.each([undefined, 200000])("canonical cell shifts maxCellReads=%s", maxCellReads => {
  const options = {rows: 100, cols: 26, formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})};
  const create = () => createWorkbookRuntime(options, () => {});
  async function history(rt: WorkbookRuntime, command: WorkbookCommand) {
    const before = rt.snapshot().document(), token = await commit(rt, command), after = rt.snapshot().document();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), options, () => {});
    expect(loaded.status, JSON.stringify(loaded.status === "loaded" ? null : loaded)).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(after);} finally {loaded.runtime.dispose();}
    expect((await rt.restore(token, "undo")).status).toBe("committed"); expect(rt.snapshot().document()).toEqual(before);
    expect((await rt.restore(token, "redo")).status).toBe("committed"); expect(rt.snapshot().document()).toEqual(after);
  }
  it("C1 collapses whole self-relative insertion", async () => {
    const rt = create();
    try {
      await cf(rt, "=C1>5"); await history(rt, shift());
      expect(rules(rt)).toHaveLength(1);
      expect(rules(rt)[0]).toMatchObject({ranges: [column(2)], condition: {type: "formula", formula: "=C1>5"}, formulaAnchor: {row: 0, col: 2}});
      expect(rules(rt)[0]).not.toHaveProperty("formulaBindings");
    } finally {rt.dispose();}
  });
  it("C2 retains three offset insertion bindings including donor and worksheet overflow", async () => {
    const rt = create();
    try {
      await cf(rt, "=C2>5"); await history(rt, shift());
      expect(rules(rt)).toHaveLength(1); const rule = rules(rt)[0];
      expect(rule.ranges).toEqual([column(2)]);
      const expected = [binding(area(0, 2, 2), "=C2>5"), binding(area(3, 2, 4), "=C6>5"), binding(area(5, 2, 1048575), "=C7>5")];
      expect(rule.formulaBindings).toEqual([{formula: "=C2>5", bindings: expected}]);
      expect(rt.snapshot().serializationReadModel().ruleFormulaRuns({sheetId: sid, ruleId: rule.id, family: "conditionalFormat", maxRuns: 3}))
        .toEqual(expected.map(b => ({range: b.range, formulas: [{formula: "=C2>5", input: b.basis.formula}]})));
      await commit(rt, {kind: "cells.write", sheetId: sid, writes: [{row: 5, col: 2, input: "9"}]});
      expect([3, 4].map(row => rt.snapshot().format(sid, {row, col: 2}).format?.bold)).toEqual([true, undefined]);
      // C5's donor checks C7; C4 checks C6.
      await commit(rt, {kind: "cells.write", sheetId: sid, writes: [{row: 6, col: 2, input: "9"}]});
      expect([3, 4].map(row => rt.snapshot().format(sid, {row, col: 2}).format?.bold)).toEqual([true, true]);
    } finally {rt.dispose();}
  });
  it("C3 retains deleted references and the inherited worksheet tail", async () => {
    const rt = create();
    try {
      await cf(rt, "=C2>5"); await history(rt, shift("delete"));
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)[0].ranges).toEqual([column(2)]);
      expect(rules(rt)[0].formulaBindings).toEqual([{formula: "=C2>5", bindings: [binding(area(0, 2, 2), "=C2>5"),
        binding(area(3, 2), "=#REF!>5"), binding(area(4, 2, 1048573), "=C6>5"), binding(area(1048574, 2, 1048575), "=#REF!>5")]}]);
    } finally {rt.dispose();}
  });
  it.each(["insert", "delete"] as const)("C4 leaves unrelated lane rules unbound after %s", async operation => {
    const rt = create();
    try {
      await cf(rt, "=C2>5"); const before = rules(rt); await history(rt, shift(operation, 0));
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)).toEqual(before); expect(rules(rt)[0]).not.toHaveProperty("formulaBindings");
    } finally {rt.dispose();}
  });
  it("C5 rewrites references without moving callers outside the lane", async () => {
    const rt = create();
    try {
      await cf(rt, "=B2>5"); await history(rt, shift("insert", 1));
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)[0].ranges).toEqual([column(2)]);
      expect(rules(rt)[0].formulaBindings).toEqual([{formula: "=B2>5", bindings: [binding(area(0, 2, 2), "=B2>5"), binding(area(3, 2, 1048575), "=B6>5")]}]);
    } finally {rt.dispose();}
  });
  it("C6 canonicalizes whole-row right shifts", async () => {
    const rt = create();
    try {
      await cf(rt, "=B5>0", [area(4, 0, 4, 16383)]); await history(rt, shift("insert", 2, "col"));
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)[0].ranges).toEqual([area(4, 0, 4, 16383)]);
      expect(rules(rt)[0].formulaBindings).toEqual([{formula: "=B5>0", bindings: [binding(area(4, 0), "=B5>0"), binding(area(4, 1, 4, 2), "=D5>0"), binding(area(4, 3, 4, 16383), "=E5>0")]}]);
    } finally {rt.dispose();}
  });
  it("C7 canonicalizes custom validation with donor semantics", async () => {
    const rt = create();
    try {
      await commit(rt, {kind: "dataValidation.create", sheetId: sid, definition: {ranges: [column(3)], condition: {kind: "customFormula", formula: "=D2>0", formulaAnchor: {row: 0, col: 3}}, allowBlank: false, invalidBehavior: "warn"}});
      await history(rt, shift("insert", 3));
      const list = rt.snapshot().document().sheets[sid].dataValidationRules!; expect(list).toHaveLength(1);
      expect(list[0].formulaBindings).toEqual([{formula: "=D2>0", bindings: [binding(area(0, 3, 2), "=D2>0"), binding(area(3, 3, 4), "=D6>0"), binding(area(5, 3, 1048575), "=D7>0")]}]);
      await commit(rt, {kind: "cells.write", sheetId: sid, writes: [{row: 6, col: 3, input: "-1"}]});
      const result = await rt.execute({kind: "cells.write", sheetId: sid, writes: [{row: 4, col: 3, input: "1"}]});
      expect(result.validation).toHaveLength(1); expect(result.validation).toMatchObject([{row: 4, col: 3, constraint: "customFormula", behavior: "warn"}]);
    } finally {rt.dispose();}
  });
  it("C8 accepts finite rule references beyond the materialized grid", async () => {
    const rt = create();
    try {
      await cf(rt, "=C2>5", [area(0, 2, 99)]); await history(rt, shift());
      expect(rules(rt)).toHaveLength(1); const rule = rules(rt)[0]; expect(rule.ranges).toEqual([area(0, 2, 100)]);
      const instances = expandRuns(rt.snapshot().ruleFormulaRuns({sheetId: sid, ruleId: rule.id, family: "conditionalFormat", maxRuns: 101}));
      expect(instances).toHaveLength(101);
      expect(instances!.filter(i => [3, 4, 99, 100].includes(i.cell.row)).map(i => i.formulas[0].input)).toEqual(["=C6>5", "=C7>5", "=C101>5", "=C102>5"]);
    } finally {rt.dispose();}
  });
  it.each([99, 1048575])("C9 ordinary detached capture retains its snapshot references after a later shift (end=%s)", async end => {
    const rt = create();
    try {
      await cf(rt, "=C2>5", [area(0, 2, end)]);
      const source = rt.snapshot().captureRange(sid, area(0, 2, end));
      await history(rt, shift());
      await history(rt, {kind: "range.paste", source, targetSheetId: sid, targetStart: {row: 0, col: 4}});
      expect(rules(rt)).toHaveLength(2);
      const pasted = rules(rt)[1]; expect(pasted.ranges).toEqual([area(0, 4, end)]);
      expect(pasted.formulaBindings).toHaveLength(1); expect(pasted.formulaBindings![0].bindings).toHaveLength(1);
      const b = pasted.formulaBindings![0].bindings[0], budget = createUnmeteredBudget();
      expect([3, 4, end].map(row => readStructuralFormulaBinding(b, {row, col: 4}, budget)))
        .toEqual(["=E5>5", "=E6>5", end === 99 ? "=E101>5" : "=#REF!>5"]);
      let checked = 0;
      for (let row = 0; row <= end; row++) {
        const expected = translateFormulaReferences("=C2>5", row, 2);
        const actual = readStructuralFormulaBinding(b, {row, col: 4}, budget);
        if (actual !== expected) expect({row, input: actual}).toEqual({row, input: expected});
        checked++;
      }
      expect(checked).toBe(end === 99 ? 100 : 1048576);
    } finally {rt.dispose();}
  }, 60000);
  it.each([99, 1048575])("C9 explicitly shifts captured references and pastes exact detached replay (finite oracle end=%s)", async end => {
    const rt = create();
    try {
      await cf(rt, "=C2>5", [area(0, 2, end)]);
      const capture = rt.snapshot().captureRange(sid, area(0, 2, end));
      const source = shiftCapturedRangeSource(capture, {id: sid, name: "Sheet1"}, new CellShift("insert", "row", 100, 4, 1, 2, 2),
        createUnmeteredBudget(), createFormulaFunctionRegistry([], {includeDefaultPacks: false}));
      await history(rt, shift()); await history(rt, {kind: "range.paste", source, targetSheetId: sid, targetStart: {row: 0, col: 4}});
      expect(rules(rt)).toHaveLength(2); const pasted = rules(rt)[1]; expect(pasted.ranges).toEqual([area(0, 4, end)]);
      expect(pasted.formulaBindings).toHaveLength(1);
      const bindings = pasted.formulaBindings![0].bindings;
      expect(bindings).toHaveLength(2);
      const read = (row: number) => {
        const matches = bindings.filter(b => row >= b.range.start.row && row <= b.range.end.row);
        expect(matches).toHaveLength(1);
        return readStructuralFormulaBinding(matches[0], {row, col: 4}, createUnmeteredBudget());
      };
      expect([3, 4, end].map(read)).toEqual(["=E6>5", "=E7>5", end === 99 ? "=E102>5" : "=#REF!>5"]);
      const exact: StructuralFormulaBinding = {range: area(0, 2, end), basis: {formula: "=C2>5", anchor: {row: 0, col: 2},
        host: {id: sid, name: "Sheet1"}, target: {id: sid, name: "Sheet1"}}, transforms: [{kind: "structural", relocate: false,
        axis: "row", sourceStart: 0, destinationStart: 0, target: {id: sid, name: "Sheet1"}, lane: {start: 2, end: 2},
        splice: {kind: "insert", size: 1048576, index: 4, count: 1}}]};
      let checked = 0;
      const budget = createUnmeteredBudget();
      for (const b of bindings) for (let row = b.range.start.row; row <= b.range.end.row; row++) {
        const expected = translateFormulaReferences(readStructuralFormulaBinding(exact, {row, col: 2}, budget), 0, 2);
        const actual = readStructuralFormulaBinding(b, {row, col: 4}, budget);
        if (actual !== expected) expect({row, input: actual}).toEqual({row, input: expected});
        checked++;
      }
      expect(checked).toBe(end === 99 ? 100 : 1048576);
    } finally {rt.dispose();}
  }, 60000);
  it("C10 rejects whole generated-region histories through the public shift command", async () => {
    const rt = create();
    try {
      await commit(rt, {kind: "cells.write", sheetId: sid, writes: [
        {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
        {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "10"}, {row: 2, col: 0, input: "South"}, {row: 2, col: 1, input: "20"},
      ]});
      await commit(rt, {kind: "pivot.create", sheetId: sid, name: "Sales", anchor: {row: 10, col: 6},
        source: {kind: "range", sheetId: sid, range: area(0, 0, 2, 1), fieldIds: ["region", "sales"]},
        definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
      await cf(rt, "=C2>5");
      await commit(rt, {kind: "sheet.spliceAxis", sheetId: sid, axis: "row", operation: "delete", index: 2, count: 1});
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)[0].formulaBindings).toHaveLength(1);
      expect(rules(rt)[0].formulaBindings![0].bindings).toHaveLength(6);
      const before = rt.snapshot();
      expect(await rt.execute(shift())).toEqual({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxCellReads"});
      expect(rt.snapshot()).toBe(before); expect(rt.snapshot().document()).toEqual(before.document());
    } finally {rt.dispose();}
  });
  it("C10 rejects captured partial-lane deletes atomically", async () => {
    const rt = create();
    try {
      await cf(rt, "=SUM(B1:D1)>5"); const source = rt.snapshot().captureRange(sid, column(2));
      await history(rt, shift("delete")); const before = rt.snapshot();
      expect(() => shiftCapturedRangeSource(source, {id: sid, name: "Sheet1"}, new CellShift("delete", "row", 100, 4, 1, 2, 2),
        createUnmeteredBudget(), createFormulaFunctionRegistry([], {includeDefaultPacks: false})))
        .toThrow("Cell deletion would partially affect a formula reference range.");
      expect(rt.snapshot()).toBe(before); expect(rt.snapshot().document()).toEqual(before.document());
    } finally {rt.dispose();}
  });
});
