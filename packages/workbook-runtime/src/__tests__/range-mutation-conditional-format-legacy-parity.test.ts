import {expect, it} from "vitest";
import type {ConditionalFormatCondition} from "@msheet/core/types";
import {translateFormulaReferences} from "@msheet/formula-language";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", a1 = {row: 0, col: 0}, e5 = {row: 4, col: 4};
const range = (start: {row: number; col: number}) => ({start, end: start});
const cases: {condition: ConditionalFormatCondition; expected: ConditionalFormatCondition; formulas: string[]}[] = [
  {condition: {type: "formula", formula: "=A1=1"}, expected: {type: "formula", formula: "=E5=1"}, formulas: ["=E5=1"]},
  {condition: {type: "cellValue", operator: "between", value: {kind: "formula", formula: "=A1"}, value2: {kind: "formula", formula: "=B1"}},
    expected: {type: "cellValue", operator: "between", value: {kind: "formula", formula: "=E5"}, value2: {kind: "formula", formula: "=F5"}}, formulas: ["=E5", "=F5"]},
  {condition: {type: "text", operator: "contains", value: {kind: "formula", formula: "=A1"}},
    expected: {type: "text", operator: "contains", value: {kind: "formula", formula: "=E5"}}, formulas: ["=E5"]},
  {condition: {type: "colorScale", minColor: "#000000", min: {type: "formula", value: {kind: "formula", formula: "=A1"}}, maxColor: "#ffffff", max: {type: "formula", value: {kind: "formula", formula: "=B1"}}},
    expected: {type: "colorScale", minColor: "#000000", min: {type: "formula", value: {kind: "formula", formula: "=E5"}}, maxColor: "#ffffff", max: {type: "formula", value: {kind: "formula", formula: "=F5"}}}, formulas: ["=E5", "=F5"]},
  {condition: {type: "dataBar", color: "#4f86f7", min: {type: "formula", value: {kind: "formula", formula: "=A1"}}, max: {type: "formula", value: {kind: "formula", formula: "=B1"}}},
    expected: {type: "dataBar", color: "#4f86f7", min: {type: "formula", value: {kind: "formula", formula: "=E5"}}, max: {type: "formula", value: {kind: "formula", formula: "=F5"}}}, formulas: ["=E5", "=F5"]},
  {condition: {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "formula", value: {kind: "formula", formula: "=A1"}}, {type: "percent", value: {kind: "formula", formula: "=B1"}}]},
    expected: {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "formula", value: {kind: "formula", formula: "=E5"}}, {type: "percent", value: {kind: "formula", formula: "=F5"}}]}, formulas: ["=E5", "=F5"]},
  {condition: {type: "date", operator: "dateAfter", value: {kind: "formula", formula: "=A1"}},
    expected: {type: "date", operator: "dateAfter", value: {kind: "formula", formula: "=E5"}}, formulas: ["=E5"]},
];
const create = () => createWorkbookRuntime({rows: 8, cols: 8}, () => {});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result.commit;
}
function formulas(value: unknown): string[] {
  if (!value || typeof value !== "object") return [];
  return Object.entries(value).flatMap(([key, child]) => key === "formula" && typeof child === "string" ? [child] : formulas(child));
}
async function history(runtime: WorkbookRuntime, result: Awaited<ReturnType<typeof commit>>) {
  expect((await runtime.restore(result.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(result.before.document());
  expect((await runtime.restore(result.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(result.after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(result.after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(result.after.document()); expect(loaded.runtime.snapshot().format(sheetId, e5)).toEqual(runtime.snapshot().format(sheetId, e5));}
  finally {loaded.runtime.dispose();}
}
it("rebases every conditional-format formula shape when range subtraction changes its anchor", async () => {
  const runtime = create();
  try {
    for (const {condition} of cases) await commit(runtime, {kind: "conditionalFormat.create", sheetId,
      definition: {ranges: [range(a1), range(e5)], condition, format: {bold: true}}});
    const literal = {type: "cellValue" as const, operator: "greaterThan" as const, value: 1};
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(a1), range(e5)], condition: literal, format: {italic: true}}});
    const before = runtime.snapshot().sheet(sheetId).conditionalFormats!;
    const result = await commit(runtime, {kind: "conditionalFormat.clearRanges", sheetId, ranges: [range(a1)]});
    const after = runtime.snapshot().sheet(sheetId).conditionalFormats!;
    expect(after).toHaveLength(8);
    for (const [index, rule] of after.entries()) {
      expect(rule.id).toBe(before[index].id); expect(rule.priority).toBe(before[index].priority); expect(rule.ranges).toEqual([range(e5)]);
      if (index === 7) expect(rule.condition).toEqual(literal);
      else {
        // Ordinary scalar rules retain a separate authored basis. Compare their
        // formula meaning at the surviving cell to the original explicit labels.
        const anchor = rule.formulaAnchor ?? rule.ranges[0].start;
        if (["colorScale", "dataBar", "iconSet"].includes(rule.condition.type)) {
          expect(anchor).toEqual(e5); expect(formulas(rule.condition)).toEqual(cases[index].formulas);
        }
        expect(formulas(rule.condition).map(formula => translateFormulaReferences(formula, e5.row - anchor.row, e5.col - anchor.col))).toEqual(cases[index].formulas);
      }
    }
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it.each(cases)("renders surviving $condition.type formulas like the original rebased condition", async test => {
  const runtime = create(), reference = create();
  try {
    const writes = [{...a1, input: "0"}, {row: 0, col: 1, input: "20"}, {...e5, input: "5"}, {row: 4, col: 5, input: "10"}];
    for (const target of [runtime, reference]) await commit(target, {kind: "cells.write", sheetId, writes});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(a1), range(e5)], condition: test.condition, format: {bold: true}}});
    await commit(reference, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(e5)], formulaAnchor: e5, condition: test.expected, format: {bold: true}}});
    const result = await commit(runtime, {kind: "conditionalFormat.clearRanges", sheetId, ranges: [range(a1)]});
    expect(runtime.snapshot().format(sheetId, e5)).toEqual(reference.snapshot().format(sheetId, e5));
    await history(runtime, result);
    // Change the former anchor while leaving surviving coverage untouched.
    for (const target of [runtime, reference]) await commit(target, {kind: "cells.write", sheetId, writes: [{...a1, input: "100"}, {row: 0, col: 1, input: "200"}]});
    expect(runtime.snapshot().format(sheetId, e5)).toEqual(reference.snapshot().format(sheetId, e5));
  } finally {runtime.dispose(); reference.dispose();}
});
it("rewrites moved references atomically instead of exposing a partial rewrite with pasted-target skips", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(e5)], condition: {type: "formula", formula: "=A1=1"}, format: {bold: true}}});
    const target = "sheet-2", b1 = {row: 0, col: 1};
    await commit(runtime, {kind: "conditionalFormat.create", sheetId: target, definition: {ranges: [range(b1)], condition: {type: "formula", formula: "=Sheet1!A1=1"}, format: {italic: true}}});
    const before = runtime.snapshot(), publications: unknown[] = [], stop = runtime.subscribe(() => publications.push(runtime.snapshot().document()));
    const command = {kind: "range.move" as const, sourceSheetId: sheetId, targetSheetId: target, sourceRange: range(a1), targetStart: b1};
    try {
      // The old method rewrote only existing references after a separate paste.
      // Public moves now own both placement and reference rewriting; caller skips
      // cannot publish that intermediate state or shield overwritten target rules.
      expect(await runtime.execute({...command, skipSheetId: target, skipRanges: [range(b1)]} as WorkbookCommand))
        .toMatchObject({status: "rejected", code: "invalidRangeMove"});
      expect(runtime.snapshot()).toBe(before); expect(publications).toEqual([]);
      const result = await commit(runtime, command);
      expect(runtime.snapshot().sheet(sheetId).conditionalFormats).toEqual([expect.objectContaining({id: "rule-1", ranges: [range(e5)], condition: {type: "formula", formula: "=Sheet2!B1=1"}, format: {bold: true}})]);
      expect(runtime.snapshot().sheet(target).conditionalFormats).toEqual([]);
      expect(publications).toEqual([runtime.snapshot().document()]); stop();
      await history(runtime, result);
    } finally {stop();}
  } finally {runtime.dispose();}
});
it("rewrites incoming conditional-format formulas once in the complete move", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{...a1, input: "1"}]});
    for (const [owner, coord, formula, format] of [
      [sheetId, e5, "=A1=1", {bold: true}],
      [sheetId, a1, "=$A$1+A1=2", {italic: true}],
      ["sheet-2", {row: 0, col: 1}, "=Sheet1!A1=1", {textColor: "#ff0000"}],
    ] as const) await commit(runtime, {kind: "conditionalFormat.create", sheetId: owner, definition: {ranges: [range(coord)], condition: {type: "formula", formula}, format}});
    const result = await commit(runtime, {kind: "range.move", sourceSheetId: sheetId, targetSheetId: "sheet-2", sourceRange: range(a1), targetStart: {row: 0, col: 1}});
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats).toEqual([expect.objectContaining({condition: {type: "formula", formula: "=Sheet2!B1=1"}})]);
    expect(runtime.snapshot().sheet("sheet-2").conditionalFormats).toEqual([expect.objectContaining({ranges: [range({row: 0, col: 1})], condition: {type: "formula", formula: "=$B$1+B1=2"}, format: {italic: true}})]);
    expect(runtime.snapshot().format(sheetId, e5).format?.bold).toBe(true);
    expect(runtime.snapshot().format("sheet-2", {row: 0, col: 1}).format).toEqual({italic: true, textColor: {hex: "#000000"}});
    await history(runtime, result);
  } finally {runtime.dispose();}
});
