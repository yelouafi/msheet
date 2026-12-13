import {captureEvaluationClock} from "@msheet/core/temporal";
import {numberBackend} from "@msheet/core/numeric";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import { expect, it } from "vitest";
import { cellKey } from "@msheet/core/cell-address";
import type { CellData, ConditionalFormatCondition, Worksheet } from "@msheet/core/types";
import { createConditionalFormatEvaluationCache, evaluateConditionalFormatRule, getConditionalFormatPatch, getEffectiveCellData, normalizeConditionalFormatRule } from "../index";

function sheet(condition: ConditionalFormatCondition): Worksheet {
  const rule = normalizeConditionalFormatRule({id: "rule", ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
    condition, format: {bold: true, bgColor: "#ff0000"}}, 0);
  if (!rule) throw new Error("Invalid test rule");
  return {id: "s", name: "Sheet1", cells: {}, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {}, conditionalFormats: [rule]};
}
const cells = (values: number[]): Record<string, CellData> => Object.fromEntries(values.map((value, row) =>
  [cellKey(row, 0), {input: `${value}`, value: {kind: "number", value}}]));

it("propagates the original SUBTOTAL mode reader error as the only host callback", () => {
  const source = sheet({type: "formula", formula: "=SUBTOTAL(9,A1:A2)=3"});
  source.cells = cells([1, 2]);
  expect(source.conditionalFormats).toHaveLength(1);
  const failure = new Error("Filter mode read failed");
  const registry = createFormulaFunctionRegistry(FORMULA_FUNCTION_PACKS);
  let caught: unknown;
  try {
    getConditionalFormatPatch(source, {row: 0, col: 0}, {
      clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")),
      conversion: resolveValueConversion({locale: "en-US"}, numberBackend), functionRegistry: registry,
      isSheetFilterMode: () => {throw failure;},
    });
  } catch (error) {caught = error;}
  expect(caught).toBe(failure);
});

it.each([
  {type: "formula", formula: "=B1"},
  {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=B1"}},
  {type: "text", operator: "contains", value: {kind: "formula", formula: "=B1"}},
] satisfies ConditionalFormatCondition[])("identifies per-cell formula evaluation for %j", condition => {
  const source = sheet(condition); source.cells = cells([2, 5, 9]);
  const calls: unknown[] = [];
  getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), resolveFormula: owner => {
    calls.push(owner); expect(Object.isFrozen(owner)).toBe(true); return "=1";
  }});
  expect(calls).toEqual([{sheetId: "s", ruleId: "rule", cell: {row: 1, col: 0}, formula: "=B1", evaluation: "cell"}]);
});

it.each([
  {type: "dataBar", color: "#4285f4", min: {type: "formula", value: {kind: "formula", formula: "=B1"}}},
  {type: "colorScale", minColor: "#000000", maxColor: "#ffffff", midColor: "#ff0000",
    min: {type: "formula", value: {kind: "formula", formula: "=B1"}},
    mid: {type: "formula", value: {kind: "formula", formula: "=B2"}}},
  {type: "iconSet", iconSet: "3Arrows", thresholds: [
    {type: "number", value: {kind: "formula", formula: "=B1"}},
    {type: "number", value: {kind: "formula", formula: "=B2"}}]},
] satisfies ConditionalFormatCondition[])("identifies rule-wide thresholds outside coverage for %j", condition => {
  const source = sheet(condition); source.cells = cells([2, 5, 9]);
  source.conditionalFormats![0].formulaAnchor = {row: 10, col: 3};
  const calls: string[] = [];
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache: createConditionalFormatEvaluationCache(), resolveFormula: (owner: {evaluation: string; cell: Readonly<{row: number; col: number}>; formula: string}) => {
    expect(owner.evaluation).toBe("ruleThreshold");
    expect(owner.cell).toEqual({row: 10, col: 3});
    calls.push(owner.formula); return owner.formula === "=B1" ? "=0" : "=4";
  }};
  expect(getConditionalFormatPatch(source, {row: 1, col: 0}, options)).toBeDefined();
  const count = calls.length;
  expect(count).toBe(condition.type === "dataBar" ? 1 : 2);
  getConditionalFormatPatch(source, {row: 2, col: 0}, options);
  expect(calls).toHaveLength(count);
});

it.each([
  {type: "cellValue", operator: "greaterThan", value: 3},
  {type: "duplicateValues", operator: "duplicate"},
  {type: "rankedValues", direction: "top", mode: "count", value: 1},
  {type: "averageValues", operator: "aboveAverage"},
  {type: "colorScale", minColor: "#ff0000", maxColor: "#00ff00"},
  {type: "dataBar", color: "#4285f4"},
  {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "percent", value: 33}, {type: "percent", value: 67}]},
  {type: "formula", formula: "=A1>3"},
] satisfies ConditionalFormatCondition[])("evaluates %j through a reader without touching the legacy cell map", condition => {
  const source = sheet(condition), values = cells([2, 5, 5]);
  const legacy = {...source, cells: values};
  const captured = {...source, get cells(): Worksheet["cells"] { throw new Error("Legacy map was accessed"); }};
  const reads: string[] = [];
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache: createConditionalFormatEvaluationCache(), getCellData: (id: string, row: number, col: number) => {
    expect(id).toBe("s"); reads.push(cellKey(row, col)); return values[cellKey(row, col)];
  }};
  for (let row = 0; row < 3; row++) expect(getConditionalFormatPatch(captured, {row, col: 0}, options))
    .toEqual(getConditionalFormatPatch(legacy, {row, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)}));
  expect(reads.length).toBeGreaterThan(0);
});

it("separates cached statistics by snapshot reader identity", () => {
  const source = sheet({type: "duplicateValues", operator: "duplicate"}), cache = createConditionalFormatEvaluationCache();
  const first = cells([2, 5, 5]), second = cells([2, 5, 9]);
  const readerA = (_id: string, row: number, col: number) => first[cellKey(row, col)];
  const readerB = (_id: string, row: number, col: number) => second[cellKey(row, col)];
  expect(getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, getCellData: readerA})).toMatchObject({bold: true});
  expect(getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, getCellData: readerB})).toBeUndefined();
  expect(getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, getCellData: readerA})).toMatchObject({bold: true});
});

it("treats absent reader cells as authoritative and reads cross-sheet formula inputs through the same port", () => {
  const source = sheet({type: "formula", formula: "=Other!A1>3"});
  source.cells = cells([99]);
  const other = {...source, id: "other", name: "Other", cells: cells([0])};
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), sheets: {s: source, other}, sheetOrder: ["s", "other"], getCellData: (id: string) =>
    id === "other" ? {input: "8", value: {kind: "number" as const, value: 8}} : undefined};
  expect(getEffectiveCellData(source, {row: 0, col: 0}, options)).toMatchObject({input: "", value: null, format: {bold: true}});
});

it("does not install partial statistics when a reader fails", () => {
  const source = sheet({type: "duplicateValues", operator: "duplicate"}), cache = createConditionalFormatEvaluationCache();
  let fail = true;
  const getCellData = (_id: string, row: number) => {
    if (row === 1 && fail) throw new Error("Read budget exhausted");
    return {input: "5", value: {kind: "number" as const, value: 5}};
  };
  expect(() => getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, getCellData})).toThrow("Read budget exhausted");
  fail = false; // Retry the same snapshot with a restored test reader.
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, getCellData})).toMatchObject({bold: true});
});

it.each([new Error("Command read limit"), undefined])("propagates reader failures swallowed inside formula evaluation: %s", failure => {
  const source = sheet({type: "formula", formula: "=B1>3"});
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), getCellData: (_id: string, _row: number, col: number) => {
    if (col === 1) throw failure;
    return {input: "1", value: {kind: "number" as const, value: 1}};
  }};
  for (const evaluate of [
    () => getConditionalFormatPatch(source, {row: 0, col: 0}, options),
    () => evaluateConditionalFormatRule(source.conditionalFormats![0], source, {row: 0, col: 0}, options),
  ]) {
    let threw = false;
    try { evaluate(); } catch (error) { threw = true; expect(error).toBe(failure); }
    expect(threw).toBe(true);
  }
});

it("does not cache visual statistics derived from a swallowed formula read failure", () => {
  const source = sheet({type: "dataBar", color: "#4285f4", min: {type: "formula", value: {kind: "formula", formula: "=B1"}}});
  const cache = createConditionalFormatEvaluationCache(), failure = new Error("Command read limit");
  let fail = true, formulaReads = 0;
  const getCellData = (_id: string, row: number, col: number) => {
    if (col === 1) { formulaReads++; if (fail) throw failure; }
    const value = col === 1 ? 0 : (row + 1) * 5;
    return {input: `${value}`, value: {kind: "number" as const, value}};
  };
  expect(() => getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, getCellData})).toThrow(failure);
  fail = false;
  const patch = getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, getCellData});
  expect(formulaReads).toBe(2);
  expect(patch?.dataBar).toBeDefined();
  expect(patch).toEqual(getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), getCellData}));
});

it("propagates table-geometry reader failures even without a custom cell reader", () => {
  const source = sheet({type: "formula", formula: "=Sales[Amount]>3"}), failure = new Error("Table budget exhausted");
  expect(() => getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), resolveTableReference: () => {throw failure;}})).toThrow(failure);
});

it("keeps display names distinct from internal IDs regardless of worksheet order", () => {
  const source = {...sheet({type: "formula", formula: "='sheet-2'!A1=5"}), id: "sheet-1", name: "sheet-2", cells: cells([5])};
  const other = {...source, id: "sheet-2", name: "Other", cells: cells([9])};
  const sheets = {"sheet-1": source, "sheet-2": other};
  for (const sheetOrder of [["sheet-1", "sheet-2"], ["sheet-2", "sheet-1"]]) {
    expect(getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), sheets, sheetOrder})).toMatchObject({bold: true});
    const local = {...source, conditionalFormats: sheet({type: "formula", formula: "=A1=5"}).conditionalFormats};
    expect(getConditionalFormatPatch(local, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), sheets, sheetOrder})).toMatchObject({bold: true});
  }
});

it("resolves all supplied sheet names without an explicit order and does not expose internal IDs as formula aliases", () => {
  const source = {...sheet({type: "formula", formula: "=oThEr!A1=9"}), cells: cells([5])};
  const other = {...source, id: "other-id", name: "Other", cells: cells([9])};
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), sheets: {s: source, "other-id": other}};
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, options)).toMatchObject({bold: true});
  const invalidAlias = {...source, conditionalFormats: sheet({type: "formula", formula: "='other-id'!A1=9"}).conditionalFormats};
  expect(getConditionalFormatPatch(invalidAlias, {row: 0, col: 0}, options)).toBeUndefined();
});

it("reserves rectangular formula ranges before cell reads and propagates reservation failure", () => {
  const source = sheet({type: "formula", formula: "=A1:B3"});
  const failure = new Error("Range allocation exhausted"), reservations: number[][] = [];
  let reads = 0;
  expect(() => getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    getCellData: () => {reads++; return undefined;},
    reserveFormulaRange: (height, width) => {reservations.push([height, width]); throw failure;},
  })).toThrow(failure);
  expect(reservations).toEqual([[3, 2]]);
  expect(reads).toBe(1); // Rule target only; no range traversal.
  expect(() => getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), reserveFormulaRange: () => {throw failure;}})).toThrow(failure);
});

it("discards failed statistical reservations before retry and reserves all rule ranges together", () => {
  const source = sheet({type: "duplicateValues", operator: "duplicate"});
  source.cells = cells([5, 5, 5]);
  source.conditionalFormats![0].ranges.push({start: {row: 4, col: 0}, end: {row: 4, col: 0}});
  const failure = new Error("Statistics allocation exhausted"), cache = createConditionalFormatEvaluationCache();
  let fail = true, reservations = 0;
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, reserveStatistics: (ranges: readonly unknown[]) => {
    reservations++; expect(ranges).toHaveLength(2); if (fail) throw failure;
  }};
  expect(() => getConditionalFormatPatch(source, {row: 0, col: 0}, options)).toThrow(failure);
  fail = false;
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, options)).toMatchObject({bold: true});
  expect(reservations).toBe(2);
});

it("uses destination-local formulas for conditions and operands without shifting twice", () => {
  for (const condition of [
    {type: "formula", formula: "=A1>3"},
    {type: "cellValue", operator: "lessThan", value: {kind: "formula", formula: "=A1"}},
  ] satisfies ConditionalFormatCondition[]) {
    const source = sheet(condition); source.cells = cells([1, 2, 3]);
    source.cells[cellKey(2, 1)] = {input: "8", value: {kind: "number", value: 8}};
    source.cells[cellKey(3, 1)] = {input: "0", value: {kind: "number", value: 0}};
    const owners: unknown[] = [];
    const patch = getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), resolveFormula: owner => {
      owners.push(owner);
      expect(Object.isFrozen(owner)).toBe(true); expect(Object.isFrozen(owner.cell)).toBe(true);
      return condition.type === "formula" ? "=B3>3" : "=B3";
    }});
    expect(patch).toMatchObject({bold: true});
    expect(owners).toHaveLength(1);
    expect(owners[0]).toMatchObject({sheetId: "s", ruleId: "rule", cell: {row: 1, col: 0}});
    expect(getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), resolveFormula: () => undefined}))
      .toEqual(getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)}));
  }
});

it("isolates cached visual thresholds when formula bindings change but cells do not", () => {
  const source = sheet({type: "dataBar", color: "#4285f4", min: {type: "formula", value: {kind: "formula", formula: "=B1"}}});
  const values = cells([2, 5, 5]), cache = createConditionalFormatEvaluationCache();
  const getCellData = (_id: string, row: number, col: number) => values[cellKey(row, col)];
  const first = () => "=0", second = () => "=4";
  const a = getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, getCellData, resolveFormula: first});
  const b = getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, getCellData, resolveFormula: second});
  expect(a?.dataBar).toBeDefined(); expect(b?.dataBar).toBeDefined(); expect(a).not.toEqual(b);
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, getCellData, resolveFormula: first})).toEqual(a);
});

it("propagates formula resolver failures and never caches a failed visual threshold", () => {
  const source = sheet({type: "dataBar", color: "#4285f4", min: {type: "formula", value: {kind: "formula", formula: "=B1"}}});
  source.cells = cells([2, 5, 5]);
  const cache = createConditionalFormatEvaluationCache(), failure = new Error("Binding resource limit");
  let fail = true;
  const resolveFormula = () => { if (fail) throw failure; return "=0"; };
  expect(() => getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, resolveFormula})).toThrow(failure);
  fail = false;
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, resolveFormula})?.dataBar).toBeDefined();
});

const formulaNames = {LIMIT: {name: "Limit", sheetId: "s", start: {row: 0, col: 0}, end: {row: 0, col: 0}, refersTo: "=A2"}};

it("evaluates resolved threshold names and random context at the returned anchor", () => {
  const source = sheet({type: "dataBar", color: "#4285f4", min: {type: "formula", value: {kind: "formula", formula: "=Limit"}}});
  source.cells = cells([2, 5, 9]);
  const resolved = {formula: "=Limit", cell: {row: 10, col: 3}}, seen: unknown[] = [];
  const patch = getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), namedRanges: formulaNames,
    resolveFormula: () => resolved,
    createRandomSource: owner => {
      seen.push(owner.cell); resolved.cell.row = 99; return () => 0.5;
    },
    resolveNameFormula: (_name, owner) => {seen.push(owner.cell); return "=0";},
  });
  expect(patch?.dataBar).toBeDefined();
  expect(seen).toEqual([{row: 10, col: 3}, {row: 10, col: 3}]);
});

it("does not translate an already resolved threshold expression a second time", () => {
  const source = sheet({type: "dataBar", color: "#4285f4", min: {type: "formula", value: {kind: "formula", formula: "=B1"}}});
  source.cells = cells([2, 5, 9]);
  const reads: string[] = [];
  const patch = getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    resolveFormula: () => ({formula: "=B2", cell: {row: 10, col: 3}}),
    getCellData: (_id, row, col) => {reads.push(cellKey(row, col)); return col === 0 ? source.cells[cellKey(row, col)] : {input: "0", value: {kind: "number", value: 0}};},
  });
  expect(patch?.dataBar).toBeDefined();
  expect(reads.filter(key => key.endsWith(",1"))).toEqual([cellKey(1, 1)]);
});

it("rejects invalid resolved coordinates and per-cell relocation without poisoning threshold caches", () => {
  const source = sheet({type: "formula", formula: "=1"}); source.cells = cells([2, 5, 9]);
  expect(() => getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    resolveFormula: () => ({formula: "=1", cell: {row: 2, col: 0}}),
  })).toThrow("cell caller");
  const visual = sheet({type: "dataBar", color: "#4285f4", min: {type: "formula", value: {kind: "formula", formula: "=B1"}}});
  visual.cells = source.cells;
  let row = NaN;
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache: createConditionalFormatEvaluationCache(), resolveFormula: () => ({formula: "=0", cell: {row, col: 0}})};
  expect(() => getConditionalFormatPatch(visual, {row: 1, col: 0}, options)).toThrow("Invalid resolved");
  row = 10;
  expect(getConditionalFormatPatch(visual, {row: 1, col: 0}, options)?.dataBar).toBeDefined();
});
it("uses resolved named formulas without applying the relative base twice", () => {
  const source = sheet({type: "formula", formula: "=Limit>3"});
  source.cells = cells([0, 8, 0]);
  expect(getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), namedRanges: formulaNames, resolveNameFormula: (name, owner) => {
    expect(name.name).toBe("Limit"); expect(owner).toEqual({sheetId: "s", cell: {row: 1, col: 0}}); return "=A2";
  }})).toMatchObject({bold: true});
  expect(getConditionalFormatPatch(source, {row: 1, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), namedRanges: formulaNames, resolveNameFormula: () => undefined})).toBeUndefined();
});
it("isolates visual thresholds by named-formula snapshot identity", () => {
  const source = sheet({type: "dataBar", color: "#4285f4", min: {type: "formula", value: {kind: "formula", formula: "=Limit"}}});
  source.cells = cells([2, 5, 5]);
  const cache = createConditionalFormatEvaluationCache(), first = () => "=0", second = () => "=4";
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, namedRanges: formulaNames};
  const a = getConditionalFormatPatch(source, {row: 0, col: 0}, {...options, resolveNameFormula: first});
  const b = getConditionalFormatPatch(source, {row: 0, col: 0}, {...options, resolveNameFormula: second});
  expect(a?.dataBar).toBeDefined(); expect(b?.dataBar).toBeDefined(); expect(a).not.toEqual(b);
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, {...options, resolveNameFormula: first})).toEqual(a);
});
it("propagates named-formula resolver failures without caching a failed threshold", () => {
  const source = sheet({type: "dataBar", color: "#4285f4", min: {type: "formula", value: {kind: "formula", formula: "=Limit"}}});
  source.cells = cells([2, 5, 5]);
  const cache = createConditionalFormatEvaluationCache(), failure = new Error("Missing named caller binding");
  let fail = true;
  const resolveNameFormula = () => {if (fail) throw failure; return "=0";};
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache, namedRanges: formulaNames, resolveNameFormula};
  expect(() => getConditionalFormatPatch(source, {row: 0, col: 0}, options)).toThrow(failure);
  fail = false;
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, options)?.dataBar).toBeDefined();
});

it("resolves spill references and their relative colon endpoints through the snapshot reader", async () => {
  const {FORMULA_FUNCTION_PACKS} = await import("@msheet/formula-packs-full-preset");
  const {createFormulaFunctionRegistry} = await import("@msheet/formula/function-registry");
  const source = sheet({type: "formula", formula: "=SUM(B1#:B3)=6"});
  const entries: Record<string, CellData> = {
    "0,1": {input: "={1;2;3}", value: {kind: "number", value: 1}, spill: {kind: "anchor", height: 3, width: 1}},
    "1,1": {input: "", value: {kind: "number", value: 2}, spill: {kind: "child", anchor: {row: 0, col: 1}}},
    "2,1": {input: "", value: {kind: "number", value: 3}, spill: {kind: "child", anchor: {row: 0, col: 1}}},
  };
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry: createFormulaFunctionRegistry(FORMULA_FUNCTION_PACKS), getCellData: (_id: string, row: number, col: number) => entries[cellKey(row, col)]};
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, options)).toMatchObject({bold: true});
  expect(getConditionalFormatPatch(source, {row: 1, col: 0}, options)).toBeUndefined();
  const limited = {...options, reserveFormulaRange: (height: number) => {if (height > 2) throw Error("spill read limit");}};
  expect(() => getConditionalFormatPatch(source, {row: 0, col: 0}, limited)).toThrow("spill read limit");
});

it("rejects imported formula-looking text and spill children as # anchors", async () => {
  const {FORMULA_FUNCTION_PACKS} = await import("@msheet/formula-packs-full-preset");
  const {createFormulaFunctionRegistry} = await import("@msheet/formula/function-registry");
  const source = sheet({type: "formula", formula: "=ISREF($B$1#)"}), options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry: createFormulaFunctionRegistry(FORMULA_FUNCTION_PACKS)};
  source.cells["0,1"] = {input: "=7", value: "=7", source: {kind: "text"}};
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, options)).toBeUndefined();
  source.cells["0,1"] = {input: "", value: {kind: "number", value: 7}, source: {kind: "formula"}, spill: {kind: "child", anchor: {row: 0, col: 0}}};
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, options)).toBeUndefined();
  source.cells["0,1"] = {input: "=7", value: {kind: "number", value: 7}, source: {kind: "formula"}};
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, options)).toMatchObject({bold: true});
});

it('intersects @ references at the formatted cell using its formula anchor', async () => {
  const {FORMULA_FUNCTION_PACKS} = await import('@msheet/formula-packs-full-preset');
  const {createFormulaFunctionRegistry} = await import('@msheet/formula/function-registry');
  const source = sheet({type: 'formula', formula: '=@$B$1:$B$3=20'});
  source.cells['0,1'] = {input: '10', value: {kind: 'number', value: 10}};
  source.cells['1,1'] = {input: '20', value: {kind: 'number', value: 20}};
  source.cells['2,1'] = {input: '30', value: {kind: 'number', value: 30}};
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry: createFormulaFunctionRegistry(FORMULA_FUNCTION_PACKS)};
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, options)).toBeUndefined();
  expect(getConditionalFormatPatch(source, {row: 1, col: 0}, options)).toMatchObject({bold: true});
});

it('defers named reference values with a captured sheet and reserves only the selected cell', async () => {
  const {FORMULA_FUNCTION_PACKS} = await import('@msheet/formula-packs-full-preset');
  const {createFormulaFunctionRegistry} = await import('@msheet/formula/function-registry');
  const source = sheet({type: 'formula', formula: '=@Other!Local=20'});
  const other = {...sheet({type: 'formula', formula: '=FALSE'}), id: 'other', name: 'Other', cells: cells([10, 20, 30])};
  const reservations: number[][] = [], reads: string[] = [];
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    functionRegistry: createFormulaFunctionRegistry(FORMULA_FUNCTION_PACKS), sheets: {s: source, other},
    namedRanges: {'worksheet:other:LOCAL': {name: 'Local', sheetId: 'other', scope: {kind: 'worksheet' as const, sheetId: 'other'},
      start: {row: 0, col: 0}, end: {row: 0, col: 0}, baseCell: {row: 1, col: 0}, refersTo: '=$A$1:$A$3'}},
    getCellData: (sheetId: string, row: number, col: number) => {
      reads.push(`${sheetId}:${row},${col}`); return (sheetId === 'other' ? other : source).cells[cellKey(row, col)];
    },
    reserveFormulaRange: (height: number, width: number) => {reservations.push([height, width]);},
  };
  expect(getConditionalFormatPatch(source, {row: 1, col: 0}, options)).toMatchObject({bold: true});
  expect(reservations).toEqual([[1, 1]]);
  expect(reads).toEqual(['s:1,0', 'other:1,0']);
});
