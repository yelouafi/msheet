import {describe, expect, it} from "vitest";
import type {CellRange} from "@msheet/core/types";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookHistoryChange} from "../index";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createUnmeteredBudget} from "../model/calculation-limits";

const sheetId = "sheet-1";
const area = (row: number, col: number, endRow = row, endCol = col): CellRange =>
  ({start: {row, col}, end: {row: endRow, col: endCol}});
const column = (col: number) => area(0, col, 1048575, col);
const sheet = (runtime: WorkbookRuntime) => runtime.snapshot().document().sheets[sheetId];
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit.history;
}
async function cf(runtime: WorkbookRuntime, formula: string, ranges = [column(2)], formulaAnchor = ranges[0].start) {
  return commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges, formulaAnchor,
    condition: {type: "formula", formula}, format: {bold: true}}});
}
async function dv(runtime: WorkbookRuntime, formula: string) {
  return commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [column(3)],
    condition: {kind: "customFormula", formula, formulaAnchor: {row: 0, col: 3}}, allowBlank: true, invalidBehavior: "warn"}});
}
const splice = (index = 2, count = 1, operation: "delete" | "insert" = "delete", axis: "row" | "column" = "row", id = sheetId): WorkbookCommand =>
  ({kind: "sheet.spliceAxis", sheetId: id, axis, operation, index, count});
const shapes = (runtime: WorkbookRuntime, family: "cf" | "dv" = "cf") => {
  const rules = family === "cf" ? sheet(runtime).conditionalFormats! : sheet(runtime).dataValidationRules!;
  expect(rules).toHaveLength(1);
  expect(rules[0].formulaBindings).toHaveLength(1);
  return rules[0].formulaBindings![0].bindings.map(b => ({range: b.range, formula: b.basis.formula, anchor: b.basis.anchor, transforms: b.transforms}));
};
const binding = (range: CellRange, formula: string) => ({range, formula, anchor: range.start, transforms: []});

describe.each([undefined, 200000])("canonical rule bindings maxCellReads=%s", maxCellReads => {
  const options = {rows: 100, cols: 26, formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})};
  const create = () => createWorkbookRuntime(options, () => {});
  function reload(runtime: WorkbookRuntime) {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, options, () => {});
    expect(loaded.status, JSON.stringify(loaded.status === "loaded" ? null : loaded)).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
  }
  async function history(runtime: WorkbookRuntime, before: unknown, edits: WorkbookHistoryChange[]) {
    const after = runtime.snapshot().document(); reload(runtime);
    for (const edit of [...edits].reverse()) expect((await runtime.restore(edit, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    for (const edit of edits) expect((await runtime.restore(edit, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after); reload(runtime);
  }
  it.each(["cf", "dv"] as const)("L1 collapses self-relative %s after twenty deletes with exact history", async family => {
    const runtime = create();
    try {
      await (family === "cf" ? cf(runtime, "=C1>5") : dv(runtime, "=D1>0"));
      const before = runtime.snapshot().document(), edits = [];
      for (let i = 0; i < 20; i++) edits.push(await commit(runtime, splice()));
      const rules = family === "cf" ? sheet(runtime).conditionalFormats! : sheet(runtime).dataValidationRules!;
      expect(rules).toHaveLength(1);
      expect(rules[0].formulaBindings).toBeUndefined();
      expect(rules[0].ranges).toEqual([column(family === "cf" ? 2 : 3)]);
      expect(rules[0].condition).toEqual(family === "cf" ? {type: "formula", formula: "=C1>5"}
        : {kind: "customFormula", formula: "=D1>0", formulaAnchor: {row: 0, col: 3}});
      if (family === "cf") expect(sheet(runtime).conditionalFormats![0].formulaAnchor).toEqual({row: 0, col: 2});
      await history(runtime, before, edits);
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 99, col: family === "cf" ? 2 : 3, input: "9"}]});
      if (family === "cf") expect(runtime.snapshot().format(sheetId, {row: 99, col: 2}).format?.bold).toBe(true);
      else expect(runtime.snapshot().dataValidation(sheetId, {row: 99, col: 3})?.rule.condition)
        .toEqual({kind: "customFormula", formula: "=D1>0", formulaAnchor: {row: 0, col: 3}});
    } finally {runtime.dispose();}
  });
  it("L2 collapses edge coverage through insert and deletes", async () => {
    const runtime = create();
    try {
      await cf(runtime, "=C11>7", [area(10, 2, 1048575, 2)]);
      for (const edit of [splice(0, 1, "insert"), splice(2, 2), splice(0)]) await commit(runtime, edit);
      expect(sheet(runtime).conditionalFormats).toHaveLength(1);
      expect(sheet(runtime).conditionalFormats![0]).toMatchObject({ranges: [area(8, 2, 1048575, 2)],
        condition: {type: "formula", formula: "=C9>7"}, formulaAnchor: {row: 8, col: 2}});
      expect(sheet(runtime).conditionalFormats![0].formulaBindings).toBeUndefined();
    } finally {runtime.dispose();}
  });
  it("L3 collapses pinned absolute reference ranges", async () => {
    const runtime = create();
    try {
      await cf(runtime, "=SUM($F$11:$F$1048576)>0", [column(4)]);
      for (let i = 0; i < 20; i++) await commit(runtime, splice(0));
      expect(sheet(runtime).conditionalFormats).toHaveLength(1);
      expect(sheet(runtime).conditionalFormats![0].condition).toEqual({type: "formula", formula: "=SUM($F$1:$F$1048576)>0"});
      expect(sheet(runtime).conditionalFormats![0].formulaBindings).toBeUndefined();
    } finally {runtime.dispose();}
  });
  it.each(["cf", "dv"] as const)("L4/L7 rebases non-self %s to exactly four bindings and runs", async family => {
    const runtime = create();
    try {
      await (family === "cf" ? cf(runtime, "=C2>5") : dv(runtime, "=D2>0"));
      const before = runtime.snapshot().document(), edits = [];
      for (let i = 0; i < 20; i++) edits.push(await commit(runtime, splice()));
      const expected = family === "cf" ? [binding(area(0, 2), "=C2>5"), binding(area(1, 2), "=#REF!>5"),
        binding(area(2, 2, 1048554, 2), "=C4>5"), binding(area(1048555, 2, 1048575, 2), "=#REF!>5")]
        : [binding(area(0, 3), "=D2>0"), binding(area(1, 3), "=#REF!>0"),
          binding(area(2, 3, 1048554, 3), "=D4>0"), binding(area(1048555, 3, 1048575, 3), "=#REF!>0")];
      expect(shapes(runtime, family)).toEqual(expected);
      const rule = family === "cf" ? sheet(runtime).conditionalFormats![0] : sheet(runtime).dataValidationRules![0];
      expect(JSON.stringify(rule.formulaBindings).length).toBeLessThan(1500);
      const query = {sheetId, ruleId: rule.id, family: family === "cf" ? "conditionalFormat" as const : "validation" as const, maxRuns: 4};
      // The read model must expose compressed worksheet-space coverage.
      const view = runtime.snapshot().serializationReadModel();
      expect(view.ruleFormulaRuns(query)).toEqual(expected.map(b => ({range: b.range,
        formulas: [{formula: family === "cf" ? "=C2>5" : "=D2>0", input: b.formula}]})));
      expect(() => view.ruleFormulaRuns({...query, maxRuns: 3})).toThrow("Calculation limit exceeded: maxMaterializedCells");
      if (family === "cf") {
        const bs = rule.formulaBindings![0].bindings;
        expect(readStructuralFormulaBinding(bs[2], {row: 1048554, col: 2}, createUnmeteredBudget())).toBe("=C1048556>5");
        expect(readStructuralFormulaBinding(bs[3], {row: 1048555, col: 2}, createUnmeteredBudget())).toBe("=#REF!>5");
        expect(() => runtime.snapshot().ruleFormulaInstances({...query, maxCells: 2000000})).toThrow("Calculation limit exceeded: maxCellReads");
      }
      await history(runtime, before, edits);
    } finally {runtime.dispose();}
  });
  it("L5 permits forward-only merging after leading insertion", async () => {
    const runtime = create();
    try {
      await cf(runtime, "=C2>5"); await commit(runtime, splice(0, 1, "insert"));
      expect(sheet(runtime).conditionalFormats).toHaveLength(1);
      expect(sheet(runtime).conditionalFormats![0]).toMatchObject({ranges: [column(2)], formulaAnchor: {row: 0, col: 2}, condition: {type: "formula", formula: "=C2>5"}});
      expect(sheet(runtime).conditionalFormats![0].formulaBindings).toBeUndefined();
    } finally {runtime.dispose();}
  });
  it("L6 retains tombstones before the projected anchor", async () => {
    const runtime = create();
    try {
      await cf(runtime, "=C4>0", [area(4, 2, 9, 2), area(0, 2, 2, 2)]);
      await commit(runtime, splice(1));
      expect(sheet(runtime).conditionalFormats![0]).toMatchObject({ranges: [area(0, 2, 1, 2), area(3, 2, 8, 2)],
        formulaAnchor: {row: 3, col: 2}, condition: {type: "formula", formula: "=C3>0"}});
      expect(shapes(runtime)).toEqual([binding(area(0, 2, 1, 2), "=#REF!>0"), binding(area(3, 2, 8, 2), "=C3>0")]);
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "1"}]});
      expect(runtime.snapshot().format(sheetId, {row: 1, col: 2}).format?.bold).toBeUndefined();
    } finally {runtime.dispose();}
  });
  it.each(["=B5>0", "=A5>0"])("L8 canonicalizes horizontal %s with exact history", async formula => {
    const runtime = create();
    try {
      await cf(runtime, formula, [area(4, 0, 4, 16383)]);
      const before = runtime.snapshot().document(), edits = [];
      for (let i = 0; i < 20; i++) edits.push(await commit(runtime, splice(2, 1, "delete", "column")));
      expect(sheet(runtime).conditionalFormats).toHaveLength(1);
      if (formula === "=A5>0") expect(sheet(runtime).conditionalFormats![0].formulaBindings).toBeUndefined();
      else expect(shapes(runtime)).toEqual([binding(area(4, 0), "=B5>0"), binding(area(4, 1), "=#REF!>0"),
        binding(area(4, 2, 4, 16362), "=D5>0"), binding(area(4, 16363, 4, 16383), "=#REF!>0")]);
      await history(runtime, before, edits);
    } finally {runtime.dispose();}
  });
  it("L9 rebases cross-sheet histories with the current host and exact history", async () => {
    const runtime = create();
    try {
      await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
      await cf(runtime, "=Sheet2!A1>0");
      const before = runtime.snapshot().document(), edits = [];
      edits.push(await commit(runtime, splice(0, 1, "delete", "row", "sheet-2")));
      edits.push(await commit(runtime, {kind: "sheet.rename", sheetId, name: "Data"}));
      edits.push(await commit(runtime, splice(0, 1, "delete", "row", "sheet-2")));
      expect(shapes(runtime)).toEqual([binding(area(0, 2, 1, 2), "=#REF!>0"), binding(area(2, 2, 1048575, 2), "=Sheet2!A1>0")]);
      expect(sheet(runtime).conditionalFormats![0].formulaBindings![0].bindings.map(b => b.basis.host))
        .toEqual([{id: sheetId, name: "Data"}, {id: sheetId, name: "Data"}]);
      await history(runtime, before, edits);
    } finally {runtime.dispose();}
  });
  it("L10 retains current host names after canonical edit rename edit", async () => {
    const runtime = create();
    try {
      await cf(runtime, "=C2>5"); await commit(runtime, splice());
      await commit(runtime, {kind: "sheet.rename", sheetId, name: "Data"}); await commit(runtime, splice());
      expect(shapes(runtime)).toEqual([binding(area(0, 2), "=C2>5"), binding(area(1, 2), "=#REF!>5"),
        binding(area(2, 2, 1048572, 2), "=C4>5"), binding(area(1048573, 2, 1048575, 2), "=#REF!>5")]);
      expect(sheet(runtime).conditionalFormats![0].formulaBindings![0].bindings.map(b => b.basis.host))
        .toEqual(Array(4).fill({id: sheetId, name: "Data"})); reload(runtime);
    } finally {runtime.dispose();}
  });
  it("L13 fills C1 into C2:C3 from canonical whole-rule bindings", async () => {
    const runtime = create();
    try {
      await cf(runtime, "=C2>5"); for (let i = 0; i < 20; i++) await commit(runtime, splice());
      await commit(runtime, {kind: "range.fill", sheetId, range: area(0, 2, 2, 2), options: {kind: "copy", direction: "down"}});
      expect(sheet(runtime).conditionalFormats).toHaveLength(2);
      expect(sheet(runtime).conditionalFormats!.map(r => r.ranges)).toEqual([[area(0, 2), area(3, 2, 1048575, 2)], [area(1, 2, 2, 2)]]);
      expect(sheet(runtime).conditionalFormats![1].condition).toEqual({type: "formula", formula: "=C2>5"});
      const rule = sheet(runtime).conditionalFormats![1];
      expect(rule.formulaAnchor).toEqual({row: 0, col: 2});
      expect(runtime.snapshot().ruleFormulaInstances({sheetId, ruleId: rule.id, family: "conditionalFormat", maxCells: 2}))
        .toEqual([{cell: {row: 1, col: 2}, formulas: [{formula: "=C2>5", input: "=C3>5"}]},
          {cell: {row: 2, col: 2}, formulas: [{formula: "=C2>5", input: "=C4>5"}]}]);
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "9"}, {row: 3, col: 2, input: "9"}]});
      expect(runtime.snapshot().format(sheetId, {row: 1, col: 2}).format?.bold).toBe(true);
      expect(runtime.snapshot().format(sheetId, {row: 2, col: 2}).format?.bold).toBe(true); reload(runtime);
    } finally {runtime.dispose();}
  });
});

it.each([undefined, 200000])("L14 loads HEAD's five-partition program faithfully without canonicalization (maxCellReads=%s)", maxCellReads => {
  const options = maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}};
  const runtime = createWorkbookRuntime({rows: 100, cols: 26, ...options}, () => {});
  try {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const host = {id: sheetId, name: "Sheet1"};
    const basis = {formula: "=C2>5", anchor: {row: 0, col: 2}, host, target: host};
    const step = {kind: "structural", axis: "row", target: host, splice: {kind: "delete", size: 1048576, index: 2, count: 1}};
    const bindings = [
      {basis, range: area(0, 2), transforms: [{...step, sourceStart: 0, destinationStart: 0}]},
      {basis, range: area(1, 2), transforms: [{...step, sourceStart: 1, destinationStart: 1}]},
      {basis, range: area(2, 2, 1048573, 2), transforms: [{...step, sourceStart: 3, destinationStart: 2}]},
      {basis, range: area(1048574, 2), transforms: [{...step, sourceStart: 1048575, destinationStart: 1048574}]},
      {basis, range: area(1048575, 2), transforms: [{...step, sourceStart: 1048575, destinationStart: 1048574}, {kind: "copy", axis: "row", sourceIndex: 1048574}]},
    ];
    document.sheets[sheetId].conditionalFormats = [{id: "rule-1", priority: 0, ranges: [column(2)],
      formulaAnchor: {row: 0, col: 2}, condition: {type: "formula", formula: "=C2>5"}, format: {bold: true},
      formulaBindings: [{formula: "=C2>5", bindings}]}];
    const loaded = loadWorkbookRuntime(document, options, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      const rules = sheet(loaded.runtime).conditionalFormats!;
      expect(rules).toHaveLength(1); expect(rules[0].formulaBindings).toHaveLength(1);
      expect(rules[0].formulaBindings![0].bindings).toHaveLength(5);
      expect(rules[0].formulaBindings![0].bindings).toEqual(bindings);
      const second = loadWorkbookRuntime(JSON.parse(JSON.stringify(loaded.runtime.snapshot().document())), options, () => {});
      expect(second.status).toBe("loaded");
      if (second.status !== "loaded") throw Error(JSON.stringify(second));
      try {expect(JSON.stringify(second.runtime.snapshot().document())).toBe(JSON.stringify(loaded.runtime.snapshot().document()));}
      finally {second.runtime.dispose();}
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it.each([[true, undefined], [true, 200000], [false, undefined], [false, 200000]] as const)("L12 refuses whole pivot/table programs and preserves finite reads (pivot=%s maxCellReads=%s)", async (pivot, maxCellReads) => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26, ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
      {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "10"},
      {row: 2, col: 0, input: "South"}, {row: 2, col: 1, input: "20"},
    ]});
    if (pivot) await commit(runtime, {kind: "pivot.create", sheetId, name: "Sales", anchor: {row: 10, col: 6},
      source: {kind: "range", sheetId, range: area(0, 0, 2, 1), fieldIds: ["source:field:1", "source:field:2"]},
      definition: {rowFieldIds: ["source:field:1"], columnFieldIds: [], filters: [], measures: [
        {id: "sum", sourceFieldId: "source:field:2", caption: "Sales", summarizeBy: "sum"},
      ]}});
    else await commit(runtime, {kind: "table.create", sheetId, name: "T", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    const formula = pivot ? "=C1>5" : "=C2+SUM(T[Sales])>0";
    await cf(runtime, formula); await cf(runtime, formula, [area(20, 2, 21, 2)]);
    await commit(runtime, splice());
    const before = runtime.snapshot(), view = before.serializationReadModel();
    expect(sheet(runtime).conditionalFormats).toHaveLength(2);
    expect(() => view.ruleFormulaRuns({sheetId, ruleId: "rule-1", family: "conditionalFormat", maxRuns: 2000000}))
      .toThrow("Calculation limit exceeded: maxCellReads");
    const finite = view.ruleFormulaRuns({sheetId, ruleId: "rule-2", family: "conditionalFormat", maxRuns: 2});
    expect(finite).toEqual([
      {range: area(19, 2), formulas: [{formula, input: pivot ? "=C1>5" : "=C2+SUM(Sheet1!$B$2)>0"}]},
      {range: area(20, 2), formulas: [{formula, input: pivot ? "=C2>5" : "=#REF!+SUM(Sheet1!$B$2)>0"}]},
    ]);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
