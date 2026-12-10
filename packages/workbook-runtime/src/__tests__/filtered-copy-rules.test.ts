import {expect, it} from "vitest";
import type {ConditionalFormatCondition, DataValidationCondition} from "@msheet/core/types";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument, loadWorkbookRuntime} from "../index";
import {readRangeCopySource} from "../range-copy-source";

const id = "sheet-1", other = "sheet-2";
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const selected = area(1, 0, 5, 2);
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 40, cols: 12, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [
    {row: 0, col: 0, input: "h"}, {row: 0, col: 1, input: "b"}, {row: 0, col: 2, input: "c"},
    ...["x", "y", "x", "y", "x"].flatMap((input, index) => [
      {row: index + 1, col: 0, input}, {row: index + 1, col: 1, input: String(20 + index * 10)},
      {row: index + 1, col: 2, input: `=B${index + 2}+1`},
    ]),
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
  expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: area(0, 0, 5, 2), criteria: {0: {type: "equals", value: "x"}}})).status).toBe("committed");
  return runtime;
}
type Runtime = Awaited<ReturnType<typeof fixture>>;
const copy = (runtime: Runtime, range = selected) => runtime.snapshot().captureRange(id, range, {visibleCellsInFilterMode: true});
async function cf(runtime: Runtime, ranges: ReturnType<typeof area>[], condition: ConditionalFormatCondition, format: {bold?: boolean; italic?: boolean} = {bold: true}, stopIfTrue?: boolean) {
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition: {ranges, condition, format, ...(stopIfTrue === undefined ? {} : {stopIfTrue})}})).status).toBe("committed");
}
async function dv(runtime: Runtime, ranges: ReturnType<typeof area>[], condition: DataValidationCondition) {
  expect((await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges, condition, allowBlank: false, invalidBehavior: "reject", inputMessage: {message: "Packed prompt"}}})).status).toBe("committed");
}
const bold = (runtime: Runtime, range: ReturnType<typeof area>, sheetId = other) => runtime.snapshot().formats(sheetId, range).map(entry => entry.format?.bold ?? false);

it("FC2 O1/O2 carries one formula rule per owner, same-row evaluation and exact undo/redo", async () => {
  const runtime = await fixture();
  try {
    await cf(runtime, [selected], {type: "formula", formula: "=$B2>30"}, {bold: true}, true);
    await dv(runtime, [area(1, 2, 5, 2)], {kind: "customFormula", formula: "=C2>B2", formulaAnchor: {row: 1, col: 2}});
    const source = copy(runtime), captured = readRangeCopySource(source).sheet;
    expect(captured.conditionalFormats).toHaveLength(1);
    expect(captured.dataValidationRules).toHaveLength(1);
    expect(captured.conditionalFormats![0].stopIfTrue).toBe(true);
    expect(captured.conditionalFormats![0].condition).toEqual({type: "formula", formula: "=$B2>30"});
    expect(captured.conditionalFormats![0].formulaBindings).toHaveLength(1);
    expect(captured.conditionalFormats![0].formulaBindings![0].formula).toBe("=$B2>30");
    expect(captured.conditionalFormats![0].formulaBindings![0].bindings.map(binding => ({range: binding.range, transforms: binding.transforms}))).toEqual([
      {range: area(1, 0, 1, 2), transforms: []},
      {range: area(2, 0, 2, 2), transforms: [{kind: "translate", deferred: true, axis: "row", sourceStart: 3, destinationStart: 2}]},
      {range: area(3, 0, 3, 2), transforms: [{kind: "translate", deferred: true, axis: "row", sourceStart: 5, destinationStart: 3}]},
    ]);
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "range.paste", source, targetSheetId: other, targetStart: {row: 9, col: 0}});
    expect(result.status).toBe("committed");
    const sheet = runtime.snapshot().sheet(other);
    expect(sheet.conditionalFormats).toHaveLength(1);
    expect(sheet.conditionalFormats![0]).toMatchObject({ranges: [area(9, 0, 11, 2)], formulaAnchor: {row: 9, col: 0}, condition: {type: "formula", formula: "=$B10>30"}});
    expect(sheet.dataValidationRules).toHaveLength(1);
    expect(sheet.dataValidationRules![0]).toMatchObject({ranges: [area(9, 2, 11, 2)], condition: {kind: "customFormula", formula: "=C10>B10", formulaAnchor: {row: 9, col: 2}}, inputMessage: {message: "Packed prompt"}});
    expect(bold(runtime, area(9, 0, 11, 2))).toEqual([false, false, false, true, true, true, true, true, true]);
    expect([1, 3, 5].flatMap(row => bold(runtime, area(row, 0, row, 2), id))).toEqual([false, false, false, true, true, true, true, true, true]);
    const after = runtime.snapshot().document();
    if (result.status !== "committed") throw Error("Expected paste");
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    for (const [sheetId, rows] of [[id, [1, 3, 5]], [other, [9, 10, 11]]] as const) {
      for (const row of rows) {
        expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col: 2, input: "100"}]})).status).toBe("committed");
        const valid = runtime.snapshot();
        expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col: 2, input: "0"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
        expect(runtime.snapshot()).toBe(valid);
      }
    }
  } finally {runtime.dispose();}
});

it("FC2 O5/O6 clips partial coverage, drops hidden-only rules and anchors at the first covered image", async () => {
  const runtime = await fixture();
  try {
    await cf(runtime, [area(1, 1, 2, 1)], {type: "formula", formula: "=B2>0"});
    await cf(runtime, [area(3, 0, 5, 0)], {type: "formula", formula: '=A5<>""'});
    await cf(runtime, [area(5, 2)], {type: "formula", formula: "=C6>0"});
    await cf(runtime, [area(2, 0), area(4, 0)], {type: "formula", formula: "=TRUE"}, {italic: true});
    await dv(runtime, [area(5, 1)], {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "formula", formula: "=C6-2"}, formulaAnchor: {row: 5, col: 1}});
    await dv(runtime, [area(2, 2), area(4, 2)], {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 0}});
    const token = copy(runtime), captured = readRangeCopySource(token).sheet;
    expect(captured.conditionalFormats).toHaveLength(3);
    expect(captured.dataValidationRules).toHaveLength(1);
    expect((await runtime.execute({kind: "range.paste", source: token, targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(other).conditionalFormats?.map(rule => ({ranges: rule.ranges, condition: rule.condition}))).toEqual([
      {ranges: [area(9, 1)], condition: {type: "formula", formula: "=B10>0"}},
      {ranges: [area(10, 0, 11, 0)], condition: {type: "formula", formula: '=A12<>""'}},
      {ranges: [area(11, 2)], condition: {type: "formula", formula: "=C12>0"}},
    ]);
    expect(bold(runtime, area(10, 0, 11, 0))).toEqual([true, false]); // next destination row, then blank A13
    expect(bold(runtime, area(9, 1))).toEqual([true]);
    expect(bold(runtime, area(11, 2))).toEqual([true]);
    expect([9, 10].map(row => runtime.snapshot().dataValidation(other, {row, col: 1}))).toEqual([null, null]);
    expect(runtime.snapshot().dataValidation(other, {row: 11, col: 1})?.rule.condition).toEqual({kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "formula", formula: "=C12-2"}, formulaAnchor: {row: 11, col: 1}});
    expect(await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 11, col: 1, input: "0"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, criteria: {0: {type: "equals", value: "y"}}})).status).toBe("committed");
    const y = copy(runtime), yRules = readRangeCopySource(y).sheet.conditionalFormats!;
    expect(yRules).toHaveLength(3); // the formerly hidden-only rule now covers both rows
    expect(yRules[0].formulaAnchor).toEqual({row: 1, col: 1});
    expect(yRules[0].ranges).toEqual([area(1, 1)]);
    expect(yRules[1].formulaAnchor).toEqual({row: 2, col: 0});
    expect(yRules[1].ranges).toEqual([area(2, 0)]);
    expect((await runtime.execute({kind: "range.paste", source: y, targetSheetId: other, targetStart: {row: 19, col: 5}})).status).toBe("committed");
    const rules = runtime.snapshot().sheet(other).conditionalFormats!.slice(3);
    expect(rules).toHaveLength(3);
    expect(rules[0]).toMatchObject({ranges: [area(19, 6)], formulaAnchor: {row: 19, col: 6}, condition: {type: "formula", formula: "=G20>0"}});
    expect(rules[1]).toMatchObject({ranges: [area(20, 5)], formulaAnchor: {row: 20, col: 5}, condition: {type: "formula", formula: '=F22<>""'}});
    expect(bold(runtime, area(19, 6))).toEqual([true]);
    expect(bold(runtime, area(20, 5))).toEqual([false]);
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 21, col: 5, input: "next destination"}]})).status).toBe("committed");
    expect(bold(runtime, area(20, 5))).toEqual([true]);
  } finally {runtime.dispose();}
});

it("FC2 O3/O4 preserves fixed list sources and row-absolute CF operands", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 7, input: "x"}, {row: 1, col: 7, input: "y"}, {row: 2, col: 7, input: "z"}]})).status).toBe("committed");
    // Absolute source text stays unchanged and resolves on the destination worksheet.
    await dv(runtime, [area(1, 0, 5, 0)], {kind: "list", source: {kind: "reference", formula: "=$H$1:$H$3"}, formulaAnchor: {row: 0, col: 0}});
    await cf(runtime, [area(1, 1, 5, 1)], {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=B$2"}});
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 1, col: 1, input: "20"}, {row: 0, col: 7, input: "x"}, {row: 1, col: 7, input: "y"}, {row: 2, col: 7, input: "z"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "range.paste", source: copy(runtime), targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    const sheet = runtime.snapshot().sheet(other);
    expect(sheet.dataValidationRules).toHaveLength(1);
    expect(sheet.dataValidationRules![0]).toMatchObject({ranges: [area(9, 0, 11, 0)], condition: {kind: "list", source: {kind: "reference", formula: "=$H$1:$H$3"}, formulaAnchor: {row: 9, col: 0}}});
    expect(sheet.conditionalFormats).toHaveLength(1);
    expect(sheet.conditionalFormats![0]).toMatchObject({ranges: [area(9, 1, 11, 1)], condition: {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=B$2"}}});
    expect(bold(runtime, area(9, 1, 11, 1))).toEqual([false, true, true]);
    expect([1, 3, 5].flatMap(row => bold(runtime, area(row, 1), id))).toEqual([false, true, true]);
    for (const row of [9, 10, 11]) {
      expect(runtime.snapshot().dataValidation(other, {row, col: 0})?.list).toEqual({values: ["x", "y", "z"]});
      expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row, col: 0, input: "y"}]})).status).toBe("committed");
      expect(await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row, col: 0, input: "invalid"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
    }
  } finally {runtime.dispose();}
});

it.each([true, false])("FC2 hidden columns preserve per-cell reference offsets (absolute: %s)", async absolute => {
  const runtime = await fixture();
  try {
    await cf(runtime, [selected], {type: "formula", formula: absolute ? "=$C2>30" : "=C2>30"});
    expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 1, hidden: true}]})).status).toBe("committed");
    const source = copy(runtime);
    expect(source.range).toEqual(area(1, 0, 3, 1));
    expect((await runtime.execute({kind: "range.paste", source, targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    const rules = runtime.snapshot().sheet(other).conditionalFormats!;
    expect(rules).toHaveLength(1);
    expect(rules[0]).toMatchObject({ranges: [area(9, 0, 11, 1)], condition: {type: "formula", formula: absolute ? "=$C10>30" : "=C10>30"}});
    expect(bold(runtime, area(9, 0, 11, 1))).toEqual([false, false, false, false, false, false]);
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [
      {row: 9, col: 2, input: "100"}, {row: 9, col: 3, input: "0"},
      {row: 10, col: 2, input: "0"}, {row: 10, col: 3, input: "100"},
      {row: 11, col: 2, input: "100"}, {row: 11, col: 3, input: "100"},
    ]})).status).toBe("committed");
    expect(bold(runtime, area(9, 0, 11, 1))).toEqual(absolute ? [true, true, false, false, true, true] : [true, false, false, true, true, true]);
  } finally {runtime.dispose();}
});

it("FC2 retains one rule with disjoint visible images and one ranked population", async () => {
  const runtime = await fixture();
  try {
    await cf(runtime, [area(1, 0), area(3, 2, 5, 2)], {type: "formula", formula: "=TRUE"}, {italic: true});
    await cf(runtime, [area(1, 1, 5, 1)], {type: "rankedValues", direction: "top", mode: "count", value: 1});
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 2, col: 1, input: "1000"}]})).status).toBe("committed");
    const source = copy(runtime), captured = readRangeCopySource(source).sheet;
    expect(captured.conditionalFormats).toHaveLength(2);
    expect(captured.conditionalFormats!.map(rule => ({id: rule.id, priority: rule.priority, stopIfTrue: rule.stopIfTrue, format: rule.format})))
      .toEqual(runtime.snapshot().sheet(id).conditionalFormats!.map(rule => ({id: rule.id, priority: rule.priority, stopIfTrue: rule.stopIfTrue, format: rule.format})));
    expect((await runtime.execute({kind: "range.paste", source, targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    const rules = runtime.snapshot().sheet(other).conditionalFormats!;
    expect(rules).toHaveLength(2);
    expect(rules[0].ranges).toEqual([area(9, 0), area(10, 2, 11, 2)]);
    expect(rules[1].ranges).toEqual([area(9, 1, 11, 1)]);
    expect(bold(runtime, area(9, 1, 11, 1))).toEqual([false, false, true]);
    expect(runtime.snapshot().formats(other, area(9, 0, 11, 2)).map(entry => entry.format?.italic ?? false)).toEqual([true, false, false, false, false, true, false, false, true]);
  } finally {runtime.dispose();}
});

it("FC2 keeps historical CF and DV binding programs after a row insert", async () => {
  const runtime = await fixture();
  try {
    await cf(runtime, [selected], {type: "formula", formula: "=$B1>30"});
    await dv(runtime, [area(1, 2, 5, 2)], {kind: "customFormula", formula: "=C2<>B1", formulaAnchor: {row: 1, col: 2}});
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 1, count: 1})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 7, col: 1, input: "b"}]})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[id];
    expect(sheet.conditionalFormats![0].formulaBindings).toHaveLength(1);
    expect(sheet.dataValidationRules![0].formulaBindings).toHaveLength(1);
    expect(sheet.conditionalFormats![0].formulaBindings![0].bindings).toHaveLength(2);
    expect(sheet.dataValidationRules![0].formulaBindings![0].bindings).toHaveLength(2);
    expect((await runtime.execute({kind: "range.paste", source: copy(runtime, area(2, 0, 6, 2)), targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(other).conditionalFormats).toHaveLength(1);
    expect(runtime.snapshot().sheet(other).conditionalFormats![0].condition).toEqual({type: "formula", formula: "=$B8>30"});
    expect(runtime.snapshot().sheet(other).dataValidationRules).toHaveLength(1);
    expect(runtime.snapshot().sheet(other).dataValidationRules![0].condition).toEqual({kind: "customFormula", formula: "=C10<>B8", formulaAnchor: {row: 9, col: 2}});
    expect(bold(runtime, area(9, 0, 11, 2))).toEqual([true, true, true, false, false, false, true, true, true]);
    expect([2, 4, 6].flatMap(row => bold(runtime, area(row, 0, row, 2), id))).toEqual([true, true, true, false, false, false, true, true, true]);
    for (const [row, input] of [[9, "b"], [10, "20"], [11, "40"]] as const) {
      expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row, col: 2, input: "100"}]})).status).toBe("committed");
      expect(await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row, col: 2, input}]})).toMatchObject({status: "rejected", code: "dataValidation"});
    }
  } finally {runtime.dispose();}
});

it("FC2 portable round trip is an ordinary finite capture with identical rules, labels and evaluation", async () => {
  const runtime = await fixture();
  try {
    await cf(runtime, [selected], {type: "formula", formula: "=$B2>30"});
    await cf(runtime, [area(3, 0, 5, 0)], {type: "formula", formula: '=A5<>""'}, {italic: true});
    await dv(runtime, [area(1, 2, 5, 2)], {kind: "customFormula", formula: "=C2>B2", formulaAnchor: {row: 1, col: 2}});
    const source = copy(runtime), portable = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(source)));
    const decoded = importWorkbookRangeDocument(portable);
    expect(decoded.visibleSource).toBeUndefined(); expect(decoded.axis).toBeUndefined();
    expect(decoded.range).toEqual(area(1, 0, 3, 2));
    const result = await runtime.execute({kind: "range.paste", source, targetSheetId: other, targetStart: {row: 9, col: 0}});
    expect(result.status).toBe("committed");
    const expected = runtime.snapshot().document();
    expect(expected.sheets[other].conditionalFormats).toHaveLength(2);
    expect(expected.sheets[other].dataValidationRules).toHaveLength(1);
    if (result.status !== "committed") throw Error("Expected paste");
    await runtime.restore(result.commit.history, "undo");
    expect((await runtime.execute({kind: "range.paste", source: decoded, targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets).toEqual(expected.sheets);
    expect(bold(runtime, area(9, 0, 11, 2))).toEqual([false, false, false, true, true, true, true, true, true]);
    expect(runtime.snapshot().formats(other, area(10, 0, 11, 0)).map(entry => entry.format?.italic ?? false)).toEqual([true, false]);
  } finally {runtime.dispose();}
});

it.each(["formats", "validation"] as const)("FC2 Paste Special %s carries the ordinary packed rules and retains destination coverage outside", async mode => {
  const runtime = await fixture();
  try {
    await cf(runtime, [selected], {type: "formula", formula: "=$B2>30"});
    await dv(runtime, [area(1, 2, 5, 2)], {kind: "customFormula", formula: "=C2>B2", formulaAnchor: {row: 1, col: 2}});
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: other, definition: {ranges: [area(8, 0, 12, 2)], condition: {type: "formula", formula: "=TRUE"}, format: {italic: true}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId: other, definition: {ranges: [area(8, 2, 12, 2)], condition: {kind: "customFormula", formula: "=TRUE", formulaAnchor: {row: 8, col: 2}}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
    const source = copy(runtime), before = runtime.snapshot().document();
    const pasted = await runtime.execute({kind: "range.paste", source, targetSheetId: other, targetStart: {row: 9, col: 0}});
    expect(pasted.status).toBe("committed");
    const all = runtime.snapshot().sheet(other);
    expect(all.conditionalFormats).toHaveLength(2); expect(all.dataValidationRules).toHaveLength(2);
    expect(all.conditionalFormats![0].ranges).toEqual([area(8, 0, 8, 2), area(12, 0, 12, 2)]);
    expect(all.dataValidationRules![0].ranges).toEqual([area(8, 2), area(12, 2)]);
    if (pasted.status !== "committed") throw Error("Expected paste");
    await runtime.restore(pasted.commit.history, "undo");
    // Set valid values first: Formats and Validation each leave cell content intact.
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [
      {row: 9, col: 1, input: "20"}, {row: 9, col: 2, input: "21"}, {row: 10, col: 1, input: "40"},
      {row: 10, col: 2, input: "41"}, {row: 11, col: 1, input: "60"}, {row: 11, col: 2, input: "61"},
    ]})).status).toBe("committed");
    const cells = runtime.snapshot().document().sheets[other].cells;
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: other, targetRange: area(9, 0, 11, 2), options: {mode, operation: "none", skipBlanks: false, transpose: false}})).status).toBe("committed");
    const special = runtime.snapshot().sheet(other);
    const stripId = <T extends {readonly id: string}>(rules: readonly T[]) => rules.map(({id: _id, ...rule}) => rule);
    if (mode === "formats") {
      expect(stripId(special.conditionalFormats!)).toEqual(stripId(all.conditionalFormats!));
      expect(special.dataValidationRules).toEqual(before.sheets[other].dataValidationRules);
      expect(bold(runtime, area(9, 1, 11, 1))).toEqual([false, true, true]);
    } else {
      expect(stripId(special.dataValidationRules!)).toEqual(stripId(all.dataValidationRules!));
      expect(special.conditionalFormats).toEqual(before.sheets[other].conditionalFormats);
      expect(await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 10, col: 2, input: "0"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
    }
    expect(runtime.snapshot().document().sheets[other].cells).toEqual(cells);
  } finally {runtime.dispose();}
});

it("FC2 one rule across many runs consumes binding-piece budget without publishing state", async () => {
  const runtime = await fixture(), range = area(1, 0, 21, 0);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: Array.from({length: 21}, (_, i) => ({row: i + 1, col: 0, input: i % 2 ? "y" : "x"}))})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: area(0, 0, 21, 0), criteria: {0: {type: "equals", value: "x"}}})).status).toBe("committed");
    const baseline = loadWorkbookRuntime(runtime.snapshot().document(), {calculationLimits: {maxMaterializedCells: 200}}, error => {throw error;});
    expect(baseline.status).toBe("loaded");
    if (baseline.status !== "loaded") throw Error(baseline.message);
    try {expect(copy(baseline.runtime, range).rows).toBe(11);} finally {baseline.runtime.dispose();}
    await cf(runtime, [range], {type: "formula", formula: "=A2<>0"});
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {calculationLimits: {maxMaterializedCells: 200}}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const initial = loaded.runtime.snapshot().document();
      const marker = await loaded.runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 9, input: "prior clipboard"}]});
      expect(marker.status).toBe("committed");
      if (marker.status !== "committed") throw Error("Expected marker commit");
      const before = loaded.runtime.snapshot();
      expect(before.sheet(id).conditionalFormats).toHaveLength(1);
      const clipboard = before.captureRange(id, area(0, 9));
      const clipboardBefore = exportWorkbookRangeDocument(clipboard);
      expect(() => copy(loaded.runtime, range)).toThrow("Calculation limit exceeded: maxMaterializedCells");
      expect(loaded.runtime.snapshot()).toBe(before);
      expect(exportWorkbookRangeDocument(clipboard)).toEqual(clipboardBefore);
      await loaded.runtime.restore(marker.commit.history, "undo");
      expect(loaded.runtime.snapshot().document()).toEqual(initial);
      await loaded.runtime.restore(marker.commit.history, "redo");
      expect(loaded.runtime.snapshot().document()).toEqual(before.document());
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});


it.each([false, true])("FC2 final row boundary preserves CF/DV offsets through packing (portable: %s)", async portable => {
  const runtime = await fixture();
  try {
    await cf(runtime, [area(5, 2)], {type: "formula", formula: "=B1>0"});
    await dv(runtime, [area(5, 2)], {kind: "customFormula", formula: "=B1>0", formulaAnchor: {row: 5, col: 2}});
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 6, col: 1, input: "1"}]})).status).toBe("committed");
    const captured = copy(runtime);
    const source = portable ? importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(captured)))) : captured;
    expect((await runtime.execute({kind: "range.paste", source, targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    const sheet = runtime.snapshot().sheet(other);
    expect(sheet.conditionalFormats).toHaveLength(1); expect(sheet.dataValidationRules).toHaveLength(1);
    expect(sheet.conditionalFormats![0]).toMatchObject({ranges: [area(11, 2)], condition: {type: "formula", formula: "=B7>0"}});
    expect(sheet.dataValidationRules![0]).toMatchObject({ranges: [area(11, 2)], condition: {kind: "customFormula", formula: "=B7>0"}});
    const document = runtime.snapshot().document();
    expect(JSON.stringify(document)).not.toContain("deferred");
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      const reloaded = loaded.runtime.snapshot().document();
      expect(JSON.stringify(reloaded)).not.toContain("deferred");
      expect(reloaded.sheets[other].conditionalFormats).toHaveLength(1);
      expect(reloaded.sheets[other].dataValidationRules).toHaveLength(1);
      expect(reloaded.sheets[other].conditionalFormats).toEqual(document.sheets[other].conditionalFormats);
      expect(reloaded.sheets[other].dataValidationRules).toEqual(document.sheets[other].dataValidationRules);
    } finally {loaded.runtime.dispose();}
    expect(bold(runtime, area(11, 2))).toEqual([true]);
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 11, col: 2, input: "100"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 6, col: 1, input: "0"}]})).status).toBe("committed");
    expect(bold(runtime, area(11, 2))).toEqual([false]);
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 11, col: 2, input: "101"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it.each(["conditionalFormats", "dataValidationRules"] as const)("FC2 native load rejects deferred translations in %s", async family => {
  const runtime = await fixture();
  try {
    await cf(runtime, [selected], {type: "formula", formula: "=$B2>30"});
    await dv(runtime, [area(1, 2, 5, 2)], {kind: "customFormula", formula: "=C2>B2", formulaAnchor: {row: 1, col: 2}});
    expect((await runtime.execute({kind: "range.paste", source: copy(runtime), targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const rules = document.sheets[other][family];
    expect(rules).toHaveLength(1);
    expect(rules[0].formulaBindings).toHaveLength(1);
    expect(rules[0].formulaBindings[0].bindings).toHaveLength(3);
    const transforms = rules[0].formulaBindings[0].bindings[0].transforms;
    expect(transforms).toHaveLength(2);
    expect(transforms[0].kind).toBe("translate");
    transforms[0].deferred = true;
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
    if (loaded.status === "loaded") loaded.runtime.dispose();
    expect(loaded).toEqual({status: "rejected", code: "invalidDocument", message: "Invalid deferred formula translation."});
  } finally {runtime.dispose();}
});

it.each([false, true])("FC2 final column boundary preserves leftward CF/DV offsets (portable: %s)", async portable => {
  const runtime = await fixture();
  try {
    await cf(runtime, [area(5, 2)], {type: "formula", formula: "=A6>0"});
    await dv(runtime, [area(5, 2)], {kind: "customFormula", formula: "=A6>0", formulaAnchor: {row: 5, col: 2}});
    expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 1, hidden: true}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 11, col: 2, input: "1"}]})).status).toBe("committed");
    const captured = copy(runtime);
    const source = portable ? importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(captured)))) : captured;
    expect((await runtime.execute({kind: "range.paste", source, targetSheetId: other, targetStart: {row: 9, col: 3}})).status).toBe("committed");
    const sheet = runtime.snapshot().sheet(other);
    expect(sheet.conditionalFormats).toHaveLength(1); expect(sheet.dataValidationRules).toHaveLength(1);
    expect(sheet.conditionalFormats![0]).toMatchObject({ranges: [area(11, 4)], condition: {type: "formula", formula: "=C12>0"}});
    expect(sheet.dataValidationRules![0]).toMatchObject({ranges: [area(11, 4)], condition: {kind: "customFormula", formula: "=C12>0"}});
    expect(bold(runtime, area(11, 4))).toEqual([true]);
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 11, col: 2, input: "0"}]})).status).toBe("committed");
    expect(bold(runtime, area(11, 4))).toEqual([false]);
    expect(await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 11, col: 4, input: "100"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
  } finally {runtime.dispose();}
});

it.each([false, true])("FC2 final off-grid references stay REF like ordinary copy (packed: %s)", async packed => {
  const runtime = await fixture();
  try {
    await cf(runtime, [area(5, 2)], {type: "formula", formula: "=B1>0"});
    await dv(runtime, [area(5, 2)], {kind: "customFormula", formula: "=B1>0", formulaAnchor: {row: 5, col: 2}});
    const source = packed ? copy(runtime) : runtime.snapshot().captureRange(id, selected);
    expect((await runtime.execute({kind: "range.paste", source, targetSheetId: other, targetStart: {row: 0, col: 0}})).status).toBe("committed");
    const sheet = runtime.snapshot().sheet(other);
    expect(sheet.conditionalFormats).toHaveLength(1); expect(sheet.dataValidationRules).toHaveLength(1);
    expect(sheet.conditionalFormats![0].condition).toEqual({type: "formula", formula: "=#REF!>0"});
    expect(sheet.dataValidationRules![0].condition).toMatchObject({kind: "customFormula", formula: "=#REF!>0"});
    expect(bold(runtime, area(packed ? 2 : 4, 2))).toEqual([false]);
  } finally {runtime.dispose();}
});

it("FC2 multi-row visible runs carry complete CF/DV coverage and evaluate every row", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 2, col: 0, input: "x"}, {row: 3, col: 0, input: "y"}, {row: 4, col: 0, input: "x"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: area(0, 0, 5, 2), criteria: {0: {type: "equals", value: "x"}}})).status).toBe("committed");
    await cf(runtime, [selected], {type: "formula", formula: "=$B2>0"});
    await dv(runtime, [area(1, 2, 5, 2)], {kind: "customFormula", formula: "=C2>B2", formulaAnchor: {row: 1, col: 2}});
    const source = copy(runtime), captured = readRangeCopySource(source).sheet;
    expect(source.rows).toBe(4);
    expect(captured.conditionalFormats).toHaveLength(1); expect(captured.dataValidationRules).toHaveLength(1);
    expect(captured.conditionalFormats![0].ranges).toEqual([area(1, 0, 4, 2)]);
    expect(captured.dataValidationRules![0].ranges).toEqual([area(1, 2, 4, 2)]);
    expect((await runtime.execute({kind: "range.paste", source, targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    const sheet = runtime.snapshot().sheet(other);
    expect(sheet.conditionalFormats).toHaveLength(1); expect(sheet.dataValidationRules).toHaveLength(1);
    expect(sheet.conditionalFormats![0].ranges).toEqual([area(9, 0, 12, 2)]);
    expect(sheet.dataValidationRules![0].ranges).toEqual([area(9, 2, 12, 2)]);
    expect(bold(runtime, area(9, 0, 12, 2))).toEqual([true, true, true, true, true, true, true, true, true, true, true, true]);
    for (const row of [9, 10, 11, 12]) {
      expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row, col: 2, input: "100"}]})).status).toBe("committed");
      expect(await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row, col: 2, input: "0"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
    }
  } finally {runtime.dispose();}
});

const populationConditions: ConditionalFormatCondition[] = [
  {type: "averageValues", operator: "aboveAverage"},
  {type: "duplicateValues", operator: "duplicate"},
  {type: "dataBar", color: "#0000ff"},
];
it.each([false, true].flatMap(portable => populationConditions.map(condition => ({portable, condition}))))(
  "FC2 population $condition.type excludes hidden values (portable: $portable)", async ({portable, condition}) => {
  const runtime = await fixture();
  try {
    // Visible 20,40,60: average 40, no duplicates, automatic bar bounds 0..60.
    // Hidden 20,1000: changes all three populations if accidentally carried.
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 2, col: 1, input: "20"}, {row: 4, col: 1, input: "1000"}]})).status).toBe("committed");
    await cf(runtime, [area(1, 1, 5, 1)], condition);
    const captured = copy(runtime);
    const source = portable ? importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(captured)))) : captured;
    expect((await runtime.execute({kind: "range.paste", source, targetSheetId: other, targetStart: {row: 9, col: 0}})).status).toBe("committed");
    const rules = runtime.snapshot().sheet(other).conditionalFormats;
    expect(rules).toHaveLength(1); expect(rules![0].ranges).toEqual([area(9, 1, 11, 1)]);
    const formats = runtime.snapshot().formats(other, area(9, 1, 11, 1));
    expect(formats).toHaveLength(3);
    if (condition.type === "dataBar") {
      expect(formats.map(entry => ({color: entry.format?.dataBar?.color, ratio: entry.format?.dataBar?.ratio}))).toEqual([
        {color: "#0000ff", ratio: 0.3333333333333333}, {color: "#0000ff", ratio: 0.6666666666666666}, {color: "#0000ff", ratio: 1},
      ]);
    } else expect(formats.map(entry => entry.format?.bold ?? false)).toEqual(condition.type === "averageValues" ? [false, false, true] : [false, false, false]);
  } finally {runtime.dispose();}
});

it.each([false, "yes"])("FC2 portable capture rejects malformed deferred translation metadata (%s)", async deferred => {
  const runtime = await fixture();
  try {
    await cf(runtime, [area(5, 2)], {type: "formula", formula: "=B1>0"});
    const portable = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(copy(runtime))));
    expect(portable.sheet.conditionalFormats).toHaveLength(1);
    const slots = portable.sheet.conditionalFormats[0].formulaBindings;
    expect(slots).toHaveLength(1); expect(slots[0].bindings).toHaveLength(1);
    expect(slots[0].bindings[0].transforms).toHaveLength(1);
    slots[0].bindings[0].transforms[0].deferred = deferred;
    expect(() => importWorkbookRangeDocument(portable)).toThrow("Invalid deferred formula translation.");
  } finally {runtime.dispose();}
});
