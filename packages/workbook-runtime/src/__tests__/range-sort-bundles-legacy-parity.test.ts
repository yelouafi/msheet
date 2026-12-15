import {expect, it, vi} from "vitest";
import {createBorderEdgeKey, getBorderContributionForOwner, getBorderEdgeOwnerForSide, getCellBorderEdgeRef} from "@msheet/core/borders";
import {extractFormulaRefs, getFormulaExpression} from "@msheet/formula-language";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const id = "sheet-1", SIDES = ["top", "right", "bottom", "left"] as const;
const ROW_COLORS = ["#ccddff", "#ddffcc", "#ffddcc"] as const;
const BORDER_COLORS = [["#111111", "#222222", "#333333", "#444444"], ["#551111", "#662222", "#773333", "#884444"], ["#115511", "#226622", "#337733", "#448844"]] as const;
const range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
const sort = {kind: "range.sort" as const, sheetId: id, range, hasHeaders: true, keys: [{kind: "value" as const, col: 0, order: "asc" as const}]};
const thread = (label: string) => {const personId = `11111111-1111-4111-8111-11111111111${label.length}`; return {
  persons: [{id: personId, displayName: `${label} reviewer`}], comments: [{id: `22222222-2222-4222-8222-22222222222${label.length}`, personId, createdAt: "2026-08-21T10:00:00.000Z", text: `${label} comment`}],
};};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const outcome = await runtime.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed");
  if (outcome.status !== "committed") throw Error(JSON.stringify(outcome)); return outcome.commit;
}
async function borders(runtime: WorkbookRuntime, row: number, col: number, index: number) {
  await commit(runtime, {kind: "cells.borders", sheetId: id, writes: SIDES.map((side, s) => ({row, col, side,
    style: {color: BORDER_COLORS[index][s], width: s + 1, lineStyle: s % 2 === 0 ? "solid" : "dashed"}}))});
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 10, cols: 8}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Key"}, {row: 0, col: 1, input: "Payload"}]});
  for (const [index, key] of ["c", "a", "b"].entries()) {
    const row = index + 1, cell = {row, col: 1}, coverage = {start: cell, end: cell};
    await commit(runtime, {kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: id, writes: [{row, col: 0, input: key}, {...cell, input: `=A${row + 1}`}]},
      {kind: "cells.format", sheetId: id, writes: [{...cell, format: {bold: index % 2 === 0, italic: index % 2 === 1, bgColor: ROW_COLORS[index], displayFormat: `0.${index}0`}}]},
      {kind: "cells.annotate", sheetId: id, writes: [{...cell, hyperlink: {kind: "external", target: `https://example.com/${key}`, tooltip: `${key} link`}, note: {author: "Ada", text: `${key} note`}, commentThread: thread(key)}]},
      {kind: "dataValidation.create", sheetId: id, definition: {ranges: [coverage], condition: {kind: "list", source: {kind: "literal", values: [key]}}, invalidBehavior: "warn", allowBlank: true}},
      {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [coverage], condition: {type: "text", operator: "contains", value: key}, format: {textColor: BORDER_COLORS[index][0]}}},
    ]}); await borders(runtime, row, 1, index);
  }
  const outside = {row: 2, col: 4}, coverage = {start: outside, end: outside};
  await commit(runtime, {kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: id, writes: [{...outside, input: "outside"}]},
    {kind: "cells.format", sheetId: id, writes: [{...outside, format: {bgColor: "#abcdef"}}]},
    {kind: "cells.annotate", sheetId: id, writes: [{...outside, hyperlink: {kind: "external", target: "https://example.com/outside"}, note: {author: "Ada", text: "outside note"}, commentThread: thread("outside")}]},
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [coverage], condition: {kind: "list", source: {kind: "literal", values: ["outside"]}}, invalidBehavior: "warn", allowBlank: true}},
    {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [coverage], condition: {type: "text", operator: "contains", value: "outside"}, format: {underline: true}}},
  ]}); await borders(runtime, 2, 4, 0); return runtime;
}
function bundle(runtime: WorkbookRuntime, row: number, col: number) {
  const snapshot = runtime.snapshot(), sheet = snapshot.document().sheets[id], cell = snapshot.cell(id, {row, col});
  const applies = (rule: {ranges: readonly {start: {row: number; col: number}; end: {row: number; col: number}}[]}) => rule.ranges.some(r => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col);
  const expression = cell && getFormulaExpression(cell.input), spill = cell?.spill;
  expect(Object.keys(sheet.merges)).toHaveLength(0);
  return {input: cell?.input ?? null, formulaReferences: expression == null ? [] : extractFormulaRefs(expression).map(ref => ({label: ref.label, sheet: ref.sheet ?? null, cells: ref.cells})),
    typedValue: cell?.value ?? null, source: cell?.source ?? null, format: cell?.format ?? null,
    borders: Object.fromEntries(SIDES.map(side => {const ref = getCellBorderEdgeRef(row, col, side); return [side,
      getBorderContributionForOwner(sheet.borderEdges[createBorderEdgeKey(ref.axis, ref.line, ref.offset)], getBorderEdgeOwnerForSide(side))?.style ?? null];})),
    dataValidation: sheet.dataValidationRules?.filter(applies).map(({id: _, ranges: __, ...semantics}) => semantics) ?? [],
    conditionalFormats: sheet.conditionalFormats?.filter(applies).map(({id: _, ranges: __, ...semantics}) => semantics) ?? [],
    hyperlink: cell?.hyperlink ?? null, note: cell?.note ?? null, commentThread: cell?.commentThread ?? null, merge: null,
    spill: !spill ? null : spill.kind === "anchor" ? spill : {kind: "child", anchorOffset: {row: spill.anchor.row - row, col: spill.anchor.col - col}},
  };
}
async function verify(kind: "range" | "table" | "color") {
  const runtime = await fixture();
  try {
    if (kind === "table") await commit(runtime, {kind: "table.create", sheetId: id, ...range, name: "RichRows"});
    if (kind === "color") await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{row: 3, col: 0, format: {bgColor: "#00ff00"}}]});
    const originals = new Map(["c", "a", "b"].map((key, i) => [key, bundle(runtime, i + 1, 1)])), outside = bundle(runtime, 2, 4), before = runtime.snapshot();
    const notify = vi.fn(), stop = runtime.subscribe(notify);
    const outcome = await commit(runtime, kind === "table" ? {kind: "table.sort", tableId: "table-1", keys: [{kind: "value", col: 0, order: "desc"}]}
      : kind === "color" ? {...sort, keys: [{kind: "color", col: 0, target: "bgColor", color: "#00ff00"}]} : sort);
    stop(); expect(notify).toHaveBeenCalledTimes(1);
    const keys = kind === "range" ? ["a", "b", "c"] : kind === "table" ? ["c", "b", "a"] : ["b", "c", "a"];
    for (const [index, key] of keys.entries()) {
      const row = index + 1, destination = bundle(runtime, row, 1);
      expect(runtime.snapshot().cell(id, {row, col: 0})?.input).toBe(key); expect(destination.input).toBe(`=A${row + 1}`);
      expect(destination.formulaReferences).toEqual([{label: `A${row + 1}`, sheet: null, cells: [{row, col: 0}]}]);
      expect(destination.dataValidation).toEqual([{condition: {kind: "list", source: {kind: "literal", values: [["c", "a", "b"][index]]}}, invalidBehavior: "warn", allowBlank: true}]);
      expect(destination.conditionalFormats).toEqual([{priority: index, condition: {type: "text", operator: "contains", value: ["c", "a", "b"][index]}, format: {textColor: BORDER_COLORS[index][0]}, formulaAnchor: {row: index + 1, col: 1}}]);
      expect({...destination, input: null, formulaReferences: [], dataValidation: null, conditionalFormats: null}).toEqual({...originals.get(key), input: null, formulaReferences: [], dataValidation: null, conditionalFormats: null});
    }
    expect(bundle(runtime, 2, 4)).toEqual(outside);
    const after = runtime.snapshot().document();
    await runtime.restore(outcome.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(outcome.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {}); expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
  } finally {runtime.dispose();}
}
it("range ascending sort permutes formulas, formats, annotations and owned borders while CF and DV stay in place", async () => {await verify("range");});
it("table descending sort uses the same exact row-bundle permutation", async () => {await verify("table");});
it("color sort follows the same bundle-preserving row path", async () => {await verify("color");});
it("does not add a formula anchor to literal-only numeric validation during sort", async () => {
  const runtime = createWorkbookRuntime({rows: 6, cols: 4}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Key"}, {row: 1, col: 0, input: "b"}, {row: 2, col: 0, input: "a"}, {row: 1, col: 1, input: "2"}, {row: 2, col: 1, input: "3"}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 1}}],
      condition: {kind: "number", mode: "wholeNumber", operator: "between", operand: {kind: "literal", value: 1}, operand2: {kind: "literal", value: 10}}, allowBlank: true, invalidBehavior: "reject"}});
    const before = runtime.snapshot().document().sheets[id].dataValidationRules;
    await commit(runtime, {...sort, range: {...range, end: {row: 2, col: 1}}});
    expect(runtime.snapshot().document().sheets[id].dataValidationRules).toEqual(before);
  } finally {runtime.dispose();}
});
it("rejects sorting a spill footprint without changing its anchor or children", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 6, formulaFunctionPacks: fullPreset}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Key"}, {row: 0, col: 1, input: "Spill"}, {row: 1, col: 0, input: "b"}, {row: 2, col: 0, input: "a"}, {row: 1, col: 1, input: "=SEQUENCE(2)"}]});
    const before = [bundle(runtime, 1, 1), bundle(runtime, 2, 1)], snapshot = runtime.snapshot();
    expect(before.map(value => value.spill)).toEqual([{kind: "anchor", height: 2, width: 1}, {kind: "child", anchorOffset: {row: -1, col: 0}}]);
    expect((await runtime.execute({...sort, range: {...range, end: {row: 2, col: 1}}})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(snapshot); expect([bundle(runtime, 1, 1), bundle(runtime, 2, 1)]).toEqual(before);
  } finally {runtime.dispose();}
});
