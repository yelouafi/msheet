import {describe, expect, it} from "vitest";
import type {CellRange} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

const sid = "sheet-1", other = "sheet-2";
const area = (r: number, c: number, er = r, ec = c): CellRange => ({start: {row: r, col: c}, end: {row: er, col: ec}});
const column = (c: number) => area(0, c, 1048575);
async function commit(rt: WorkbookRuntime, command: WorkbookCommand) {
  const result = await rt.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit.history;
}
const cut = (sourceRange = area(0, 2, 4), targetStart = {row: 0, col: 4}, sourceSheetId = sid, targetSheetId = sourceSheetId): WorkbookCommand =>
  ({kind: "range.move", sourceSheetId, sourceRange, targetSheetId, targetStart});
async function cf(rt: WorkbookRuntime, formula: string, ranges = [column(2)]) {
  await commit(rt, {kind: "conditionalFormat.create", sheetId: sid, definition: {ranges, condition: {type: "formula", formula}, format: {bold: true}}});
}
function rules(rt: WorkbookRuntime, sheetId = sid) {return rt.snapshot().document().sheets[sheetId].conditionalFormats!;}
const binding = (range: CellRange, formula: string, sheetId = sid, name = "Sheet1") =>
  ({range, basis: {formula, anchor: range.start, host: {id: sheetId, name}, target: {id: sheetId, name}}, transforms: []});

describe.each([undefined, 200000])("canonical moved rules maxCellReads=%s", maxCellReads => {
  const options = {rows: 100, cols: 26, formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})};
  const create = () => createWorkbookRuntime(options, () => {});
  async function moveHistory(rt: WorkbookRuntime, command: WorkbookCommand) {
    const before = rt.snapshot().document(), history = await commit(rt, command), after = rt.snapshot().document();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), options, () => {});
    expect(loaded.status, JSON.stringify(loaded.status === "loaded" ? null : loaded)).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(after);} finally {loaded.runtime.dispose();}
    expect((await rt.restore(history, "undo")).status).toBe("committed"); expect(rt.snapshot().document()).toEqual(before);
    expect((await rt.restore(history, "redo")).status).toBe("committed"); expect(rt.snapshot().document()).toEqual(after);
  }
  it("M1 canonicalizes offset cut into three bindings and published runs", async () => {
    const rt = create();
    try {
      await cf(rt, "=C2>5"); await moveHistory(rt, cut());
      expect(rules(rt)).toHaveLength(1);
      const rule = rules(rt)[0], expected = [binding(area(0, 4, 3), "=E2>5"), binding(area(4, 4), "=C6>5"), binding(area(5, 2, 1048575), "=C7>5")];
      expect(rule.ranges).toEqual([area(0, 4, 4), area(5, 2, 1048575)]);
      expect(rule.formulaAnchor).toEqual({row: 0, col: 4}); expect(rule.condition).toEqual({type: "formula", formula: "=E2>5"});
      expect(rule.formulaBindings).toEqual([{formula: "=E2>5", bindings: expected}]);
      expect(rt.snapshot().serializationReadModel().ruleFormulaRuns({sheetId: sid, ruleId: rule.id, family: "conditionalFormat", maxRuns: 3}))
        .toEqual(expected.map(b => ({range: b.range, formulas: [{formula: "=E2>5", input: b.basis.formula}]})));
      await commit(rt, {kind: "cells.write", sheetId: sid, writes: [{row: 5, col: 2, input: "9"}]});
      expect(rt.snapshot().format(sid, {row: 4, col: 4}).format?.bold).toBe(true);
    } finally {rt.dispose();}
  });
  it("M2 collapses a self-relative cut", async () => {
    const rt = create();
    try {
      await cf(rt, "=C1>5"); await moveHistory(rt, cut());
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)[0]).toMatchObject({ranges: [area(0, 4, 4), area(5, 2, 1048575)],
        formulaAnchor: {row: 0, col: 4}, condition: {type: "formula", formula: "=E1>5"}});
      expect(rules(rt)[0].formulaBindings).toBeUndefined();
    } finally {rt.dispose();}
  });
  it("M3 retains overwritten-target tombstones", async () => {
    const rt = create();
    try {
      await cf(rt, "=E1>5"); await moveHistory(rt, cut(area(0, 0, 4)));
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)[0].condition).toEqual({type: "formula", formula: "=#REF!>5"});
      expect(rules(rt)[0].formulaBindings).toEqual([{formula: "=#REF!>5", bindings: [binding(area(0, 2, 4), "=#REF!>5"), binding(area(5, 2, 1048575), "=E6>5")]}]);
    } finally {rt.dispose();}
  });
  it("M3 isolates a displaced overwritten target into canonical tombstones and both tails", async () => {
    const rt = create();
    try {
      await cf(rt, "=E1>5"); await moveHistory(rt, cut(area(0, 0, 1), {row: 10, col: 4}));
      expect(rules(rt)).toHaveLength(1);
      expect(rules(rt)[0].formulaBindings).toEqual([{formula: "=E1>5", bindings: [
        binding(area(0, 2, 9), "=E1>5"), binding(area(10, 2, 11), "=#REF!>5"), binding(area(12, 2, 1048575), "=E13>5"),
      ]}]);
    } finally {rt.dispose();}
  });
  it.each([99, 1048575])("M4 preserves overwrite tombstones in seven bindings (finite oracle end=%s)", async end => {
    const rt = create();
    try {
      await cf(rt, "=C2>5", [area(0, 2, end)]); await moveHistory(rt, cut(area(2, 2, 3), {row: 49, col: 2}));
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)[0].ranges).toEqual([area(0, 2, 1), area(4, 2, end)]);
      expect(rules(rt)[0].formulaBindings).toEqual([{formula: "=C2>5", bindings: [binding(area(0, 2), "=C2>5"), binding(area(1, 2), "=C50>5"),
        binding(area(4, 2, 47), "=C6>5"), binding(area(48, 2), "=#REF!>5"), binding(area(49, 2), "=C51>5"),
        binding(area(50, 2), "=C5>5"), binding(area(51, 2, end), "=C53>5")]}]);
    } finally {rt.dispose();}
  });
  it.each([false, true])("M5 commits unrelated moves without changing whole rules (other sheet=%s)", async cross => {
    const rt = create();
    try {
      await commit(rt, {kind: "sheet.create", name: "Sheet2"}); await cf(rt, "=C2>5");
      const id = cross ? other : sid;
      await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "7"}]});
      const before = rt.snapshot().document(); await moveHistory(rt, cut(area(0, 0, 1), {row: 10, col: 1}, id));
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)).toEqual(before.sheets[sid].conditionalFormats);
      expect(rules(rt)[0].formulaBindings).toBeUndefined();
      // Cell content and grid extent are asserted through the public snapshot.
      expect(rt.snapshot().cell(id, {row: 0, col: 0})).toBeUndefined();
      expect(rt.snapshot().cell(id, {row: 10, col: 1})?.input).toBe("7");
      const after = rt.snapshot().document();
      expect(JSON.parse(JSON.stringify({...after, results: {...after.results, cells: before.results.cells, evaluation: before.results.evaluation},
        sheets: {...after.sheets, [id]: {...after.sheets[id], cells: before.sheets[id].cells}}}))).toEqual(JSON.parse(JSON.stringify(before)));
    } finally {rt.dispose();}
  });
  it("M4 merges canonical regions across retained and moved pieces in two dimensions", async () => {
    const rt = create();
    try {
      await cf(rt, "=$C2>5", [area(0, 0, 9, 5)]);
      await moveHistory(rt, cut(area(2, 2, 3), {row: 2, col: 4}));
      expect(rules(rt)).toHaveLength(1);
      expect(rules(rt)[0].formulaBindings).toEqual([{formula: "=$C2>5", bindings: [
        binding(area(0, 0, 0, 5), "=$C2>5"), binding(area(1, 0, 1, 5), "=$E3>5"),
        binding(area(2, 0, 2, 1), "=$E4>5"), binding(area(2, 3, 2, 5), "=$E4>5"),
        binding(area(3, 0, 3, 1), "=$C5>5"), binding(area(3, 3, 3, 5), "=$C5>5"), binding(area(4, 0, 9, 5), "=$C6>5"),
      ]}]);
    } finally {rt.dispose();}
  });
  it.each(["column", "row"] as const)("M6 collapses whole %s cuts using worksheet formula geometry", async axis => {
    const rt = create();
    try {
      const rows = axis === "row";
      await cf(rt, rows ? "=B5>0" : "=C2>5", [rows ? area(4, 0, 4, 16383) : column(2)]);
      await moveHistory(rt, cut(rows ? area(4, 0, 4, 16383) : column(2), rows ? {row: 7, col: 0} : {row: 0, col: 4}));
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)[0]).toMatchObject({ranges: [rows ? area(7, 0, 7, 16383) : column(4)],
        formulaAnchor: rows ? {row: 7, col: 0} : {row: 0, col: 4}, condition: {type: "formula", formula: rows ? "=B8>0" : "=E2>5"}});
      expect(rules(rt)[0].formulaBindings).toBeUndefined();
    } finally {rt.dispose();}
  });
  it.each([99, 1048575])("M7 cross-sheet cut agrees with the finite oracle (end=%s)", async end => {
    const rt = create();
    try {
      await commit(rt, {kind: "sheet.create", name: "Sheet2"}); await cf(rt, "=C2>5", [area(0, 2, end)]);
      await moveHistory(rt, cut(area(0, 2, 4), {row: 0, col: 4}, sid, other));
      expect(rules(rt)).toHaveLength(1); expect(rules(rt, other)).toHaveLength(1);
      expect(rules(rt)[0]).toMatchObject({ranges: [area(5, 2, end)], formulaAnchor: {row: 5, col: 2}, condition: {type: "formula", formula: "=C7>5"}});
      expect(rules(rt)[0].formulaBindings).toBeUndefined();
      expect(rules(rt, other)[0].formulaBindings).toEqual([{formula: "=E2>5", bindings: [binding(area(0, 4, 3), "=E2>5", other, "Sheet2"),
        binding(area(4, 4), "=Sheet1!C6>5", other, "Sheet2")]}]);
    } finally {rt.dispose();}
  });
  it("M8 canonicalizes custom validation and evaluates the relocated boundary", async () => {
    const rt = create();
    try {
      await commit(rt, {kind: "dataValidation.create", sheetId: sid, definition: {ranges: [column(3)], condition: {kind: "customFormula", formula: "=D2>0", formulaAnchor: {row: 0, col: 3}}, allowBlank: false, invalidBehavior: "warn"}});
      await moveHistory(rt, cut(area(0, 3, 4), {row: 0, col: 5}));
      const list = rt.snapshot().document().sheets[sid].dataValidationRules!; expect(list).toHaveLength(1);
      expect(list[0].ranges).toEqual([area(0, 5, 4), area(5, 3, 1048575)]);
      expect(list[0].condition).toEqual({kind: "customFormula", formula: "=F2>0", formulaAnchor: {row: 0, col: 5}});
      expect(list[0].formulaBindings).toEqual([{formula: "=F2>0", bindings: [binding(area(0, 5, 3), "=F2>0"), binding(area(4, 5), "=D6>0"), binding(area(5, 3, 1048575), "=D7>0")]}]);
      await commit(rt, {kind: "cells.write", sheetId: sid, writes: [{row: 5, col: 3, input: "-1"}]});
      const invalid = await rt.execute({kind: "cells.write", sheetId: sid, writes: [{row: 4, col: 5, input: "1"}]});
      expect(invalid.validation).toHaveLength(1);
      expect(invalid.validation).toMatchObject([{row: 4, col: 5, constraint: "customFormula", behavior: "warn"}]);
    } finally {rt.dispose();}
  });
  it.each([99, 1048575])("M7 reads the pre-move formula before cross-sheet overwrite loses its endpoint (end=%s)", async end => {
    const rt = create();
    try {
      await commit(rt, {kind: "sheet.create", name: "Sheet2"}); await cf(rt, "=Sheet2!E2>5", [area(0, 2, end)]);
      await moveHistory(rt, cut(area(0, 2, 4), {row: 0, col: 4}, sid, other));
      expect(rules(rt)).toHaveLength(1); expect(rules(rt, other)).toHaveLength(1);
      expect(rules(rt)[0].condition).toEqual({type: "formula", formula: "=Sheet2!E7>5"});
      expect(rules(rt)[0].formulaBindings).toBeUndefined();
      expect(rules(rt, other)[0].condition).toEqual({type: "formula", formula: "=#REF!>5"});
      expect(rules(rt, other)[0].formulaBindings).toEqual([{formula: "=#REF!>5", bindings: [
        binding(area(0, 4, 3), "=#REF!>5", other, "Sheet2"), binding(area(4, 4), "=Sheet2!E6>5", other, "Sheet2"),
      ]}]);
    } finally {rt.dispose();}
  });
  it("M9 rejects whole generated-region histories before enumeration", async () => {
    const rt = create();
    try {
      await commit(rt, {kind: "cells.write", sheetId: sid, writes: [
        {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
        {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "10"},
        {row: 2, col: 0, input: "South"}, {row: 2, col: 1, input: "20"},
      ]});
      await commit(rt, {kind: "pivot.create", sheetId: sid, name: "Sales", anchor: {row: 10, col: 6},
        source: {kind: "range", sheetId: sid, range: area(0, 0, 2, 1), fieldIds: ["source:field:1", "source:field:2"]},
        definition: {rowFieldIds: ["source:field:1"], columnFieldIds: [], filters: [], measures: [
          {id: "sum", sourceFieldId: "source:field:2", caption: "Sales", summarizeBy: "sum"},
        ]}});
      await cf(rt, "=C2>5");
      await commit(rt, {kind: "sheet.spliceAxis", sheetId: sid, axis: "row", operation: "delete", index: 2, count: 1});
      expect(rules(rt)).toHaveLength(1); expect(rules(rt)[0].formulaBindings).toHaveLength(1);
      expect(rules(rt)[0].formulaBindings![0].bindings).toHaveLength(6);
      const before = rt.snapshot();
      expect(await rt.execute(cut(area(0, 0, 1), {row: 10, col: 1})))
        .toEqual({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxCellReads"});
      expect(rt.snapshot()).toBe(before); expect(rt.snapshot().document()).toEqual(before.document());
    } finally {rt.dispose();}
  });
  it("M9 rejects an unsafe whole range rewrite atomically", async () => {
    const rt = create();
    try {
      await cf(rt, "=SUM($C$1:C1)>0"); const before = rt.snapshot();
      const result = await rt.execute(cut());
      expect(result).toMatchObject({status: "rejected", message: expect.stringContaining("Cannot safely update a formula range")});
      expect(rt.snapshot()).toBe(before); expect(rt.snapshot().document()).toEqual(before.document());
    } finally {rt.dispose();}
  });
});


it.each([
  {name: "probe9 off-start anchor", formula: "=SUM(A4:A13)>0", ranges: [area(4, 2, 9), area(0, 2, 3)], anchor: {row: 4, col: 2}, source: area(0, 0), target: {row: 0, col: 7}},
  {name: "mixed-sheet endpoints", formula: "=SUM(Sheet1!C1:Sheet2!C1)>0", ranges: [area(0, 0, 99)], anchor: {row: 0, col: 0}, source: area(19, 2, 20), target: {row: 19, col: 4}},
  {name: "strip containment equality", formula: "=SUM(C10:C$25)", ranges: [area(9, 0, 14)], anchor: {row: 9, col: 0}, source: area(19, 2, 24), target: {row: 9, col: 2}},
])("rejects $name atomically through the public move command", async ({name, formula, ranges, anchor, source, target}) => {
  const rt = createWorkbookRuntime({rows: name === "probe9 off-start anchor" ? 30 : 100, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await commit(rt, {kind: "sheet.create", name: "Sheet2"});
    await commit(rt, {kind: "conditionalFormat.create", sheetId: sid, definition: {ranges, formulaAnchor: anchor,
      condition: {type: "formula", formula}, format: {bold: true}}});
    const before = rt.snapshot();
    expect(await rt.execute(cut(source, target))).toMatchObject({status: "rejected", code: "invalidRangeMove",
      message: expect.stringContaining("Cannot safely update")});
    expect(rt.snapshot()).toBe(before); expect(rt.snapshot().document()).toEqual(before.document());
    expect(rules(rt)).toHaveLength(1);
    expect(rt.snapshot().ruleFormulaInstances({sheetId: sid, ruleId: rules(rt)[0].id, family: "conditionalFormat", maxCells: 100})).toBeNull();
    expect(() => rt.snapshot().format(sid, {row: 1, col: 2})).not.toThrow();
  } finally {rt.dispose();}
});

it("keeps an off-start whole rule and its format through an unrelated move, reload and exact history", async () => {
  const options = {rows: 100, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const rt = createWorkbookRuntime(options, () => {});
  try {
    await commit(rt, {kind: "cells.write", sheetId: sid, writes: [{row: 1, col: 2, input: "9"}]});
    await commit(rt, {kind: "conditionalFormat.create", sheetId: sid, definition: {ranges: [column(2)], formulaAnchor: {row: 1, col: 2},
      condition: {type: "formula", formula: "=SUM(C1:C3)>5"}, format: {bold: true}}});
    const before = rt.snapshot().document();
    expect(rt.snapshot().format(sid, {row: 1, col: 2}).format?.bold).toBe(true);
    const history = await commit(rt, cut(area(0, 0, 1), {row: 10, col: 1})), after = rt.snapshot().document();
    expect(rules(rt)).toHaveLength(1);
    expect(rules(rt)[0].condition).toEqual({type: "formula", formula: "=SUM(C1:C3)>5"});
    expect(rt.snapshot().format(sid, {row: 1, col: 2}).format?.bold).toBe(true);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(after); expect(loaded.runtime.snapshot().format(sid, {row: 1, col: 2}).format?.bold).toBe(true);}
    finally {loaded.runtime.dispose();}
    expect((await rt.restore(history, "undo")).status).toBe("committed"); expect(rt.snapshot().document()).toEqual(before);
    expect((await rt.restore(history, "redo")).status).toBe("committed"); expect(rt.snapshot().document()).toEqual(after);
  } finally {rt.dispose();}
});
