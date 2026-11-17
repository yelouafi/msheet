import {expect, it, vi} from "vitest";
import {createBorderEdgeKey, getBorderContributionForOwner, getBorderEdgeOwnerForSide, getCellBorderEdgeRef} from "@msheet/core/borders";
import {translateFormulaReferences} from "@msheet/formula-language";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {RuleFormulaBindingSlot} from "../model/rule-formula-binding";
import type {Immutable} from "../internal/owned-data";
const id = "sheet-1", ranges = [{start: {row: 1, col: 1}, end: {row: 1, col: 3}}, {start: {row: 2, col: 1}, end: {row: 2, col: 1}}, {start: {row: 4, col: 3}, end: {row: 4, col: 3}}];
const sort = {kind: "range.sort" as const, sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, keys: [{kind: "value" as const, col: 0, order: "asc" as const}]};
const budget = () => createCalculationBudget(resolveCalculationLimits());
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result.commit;
}
async function fixture(family: "both" | "cf" | "dv") {
  const runtime = createWorkbookRuntime({rows: 10, cols: 8}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Key"}, ...(family === "both" ? [{row: 0, col: 1, input: "Payload"}] : []),
    ...["c", "a", "b"].flatMap((input, i) => [{row: i + 1, col: 0, input}, {row: i + 1, col: 1, input: String(i + 1)}]) ]});
  if (family !== "dv") await commit(runtime, {kind: "conditionalFormat.create", sheetId: id, definition: {ranges, condition: {type: "formula", formula: "=A2>0"}, format: {bold: true}}});
  if (family !== "cf") await commit(runtime, {kind: "dataValidation.create", sheetId: id, definition: {ranges, condition: {kind: "customFormula", formula: "=A2>0", formulaAnchor: {row: 1, col: 1}}, invalidBehavior: family === "both" ? "warn" : "reject", allowBlank: true}});
  return runtime;
}
function effective(runtime: WorkbookRuntime, row: number, col: number, family: "cf" | "dv") {
  const sheet = runtime.snapshot().document().sheets[id];
  const contains = (r: {start: {row: number; col: number}; end: {row: number; col: number}}) => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col;
  const rule = (family === "cf" ? sheet.conditionalFormats : sheet.dataValidationRules)?.find(rule => rule.ranges.some(contains));
  if (!rule) return null;
  const slots = rule.formulaBindings as readonly Immutable<RuleFormulaBindingSlot>[] | undefined;
  if (slots?.length) {
    expect(slots).toHaveLength(1); const bindings = slots[0].bindings.filter(binding => contains(binding.range));
    expect(bindings).toHaveLength(1); return readStructuralFormulaBinding(bindings[0], {row, col}, budget());
  }
  const condition = rule.condition;
  if ("type" in condition && condition.type === "formula") {
    const anchor = "formulaAnchor" in rule && rule.formulaAnchor || rule.ranges[0].start;
    return translateFormulaReferences(condition.formula, row - anchor.row, col - anchor.col);
  }
  if ("kind" in condition && condition.kind === "customFormula") return translateFormulaReferences(condition.formula, row - condition.formulaAnchor.row, col - condition.formulaAnchor.col);
  throw Error("Missing formula rule");
}
function checkFormulas(runtime: WorkbookRuntime, sorted: boolean, families: readonly ("cf" | "dv")[]) {
  for (const family of families) expect([
    effective(runtime, sorted && family === "cf" ? 3 : 1, 1, family), effective(runtime, sorted && family === "cf" ? 1 : 2, 1, family), effective(runtime, 1, 2, family), effective(runtime, 4, 3, family),
  ]).toEqual(sorted && family === "cf" ? ["=A4>0", "=A2>0", "=B2>0", "=C5>0"] : ["=A2>0", "=A3>0", "=B2>0", "=C5>0"]);
}
async function sortAndReplay(runtime: WorkbookRuntime, families: readonly ("cf" | "dv")[]) {
  const before = runtime.snapshot(); checkFormulas(runtime, false, families);
  const notify = vi.fn(), stop = runtime.subscribe(notify); const result = await commit(runtime, sort); stop(); expect(notify).toHaveBeenCalledTimes(1);
  checkFormulas(runtime, true, families);
  expect([1, 2, 3].map(row => runtime.snapshot().cell(id, {row, col: 0})?.input)).toEqual(["a", "b", "c"]);
  expect([1, 2, 3].map(row => runtime.snapshot().cell(id, {row, col: 1})?.input)).toEqual(["2", "3", "1"]);
  for (const side of ["top", "right", "bottom", "left"] as const) {
    const from = getCellBorderEdgeRef(1, 1, side), to = getCellBorderEdgeRef(3, 1, side), owner = getBorderEdgeOwnerForSide(side);
    expect(getBorderContributionForOwner(runtime.snapshot().document().sheets[id].borderEdges[createBorderEdgeKey(to.axis, to.line, to.offset)], owner)?.style)
      .toEqual(getBorderContributionForOwner(before.document().sheets[id].borderEdges[createBorderEdgeKey(from.axis, from.line, from.offset)], owner)?.style);
  }
  for (const family of families) {
    const key = family === "cf" ? "conditionalFormats" : "dataValidationRules";
    const rules = runtime.snapshot().document().sheets[id][key]; expect(rules).toHaveLength(1);
    expect(rules?.[0].id).toBe(before.document().sheets[id][key]?.[0].id);
    expect(rules?.[0].ranges).toEqual(family === "dv" ? [{start: {row: 1, col: 1}, end: {row: 1, col: 3}}, {start: {row: 2, col: 1}, end: {row: 2, col: 1}}, {start: {row: 4, col: 3}, end: {row: 4, col: 3}}] : [{start: {row: 1, col: 1}, end: {row: 1, col: 3}}, {start: {row: 3, col: 1}, end: {row: 3, col: 1}}, {start: {row: 4, col: 3}, end: {row: 4, col: 3}}]);
  }
  const after = runtime.snapshot().document();
  await runtime.restore(result.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document()); checkFormulas(runtime, false, families);
  await runtime.restore(result.history, "redo"); expect(runtime.snapshot().document()).toEqual(after); checkFormulas(runtime, true, families);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {}); expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); checkFormulas(loaded.runtime, true, families); loaded.runtime.dispose();}
}
it("preserves non-uniform formula DV/CF instances outside the sort without splitting rule identity", async () => {
  const runtime = await fixture("both"); try {await sortAndReplay(runtime, ["cf", "dv"]);} finally {runtime.dispose();}
});
it("sorts without consuming conditional-format IDs near the allocator limit", async () => {await limit("cf");});
it("sorts without consuming validation IDs near the allocator limit", async () => {await limit("dv");});
async function limit(family: "cf" | "dv") {
  const seed = await fixture(family);
  try {
    await commit(seed, {kind: "cells.borders", sheetId: id, writes: (["top", "right", "bottom", "left"] as const).map((side, i) => ({row: 1, col: 1, side,
      style: {color: ["#111111", "#222222", "#333333", "#444444"][i], width: i + 1, lineStyle: i % 2 === 0 ? "solid" : "dashed"}}))});
    const document = JSON.parse(JSON.stringify(seed.snapshot().document())), key = family === "cf" ? "conditionalFormats" : "dataValidationRules";
    document.sheets[id][key][0].id = `rule-${Number.MAX_SAFE_INTEGER - 2}`;
    const loaded = loadWorkbookRuntime(document, {}, () => {}); expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      const before = loaded.runtime.snapshot(), notify = vi.fn(), stop = loaded.runtime.subscribe(notify);
      expect((await loaded.runtime.execute({kind: "workbook.batch", commands: [sort, {...sort, sheetId: "missing"}]})).status).toBe("rejected");
      stop(); expect(notify).not.toHaveBeenCalled(); expect(loaded.runtime.snapshot()).toBe(before);
      expect(loaded.runtime.snapshot().document()).toEqual(before.document());
      await sortAndReplay(loaded.runtime, [family]);
      if (family === "cf") await commit(loaded.runtime, {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}], condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {italic: true}}});
      else await commit(loaded.runtime, {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}], condition: {kind: "list", source: {kind: "literal", values: ["yes"]}}, invalidBehavior: "reject", allowBlank: true}});
      expect(loaded.runtime.snapshot().document().sheets[id][key]?.at(-1)?.id).toBe(`rule-${Number.MAX_SAFE_INTEGER - 1}`);
    } finally {loaded.runtime.dispose();}
  } finally {seed.dispose();}
}
