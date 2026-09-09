import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-logical";
import {getCellBorderStyle} from "@msheet/core/borders";
const sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand, committed?: () => void) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  committed?.();
  const after = runtime.snapshot();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: [aggregates]}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const create = () => createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: [aggregates]}, () => {});
async function edit(runtime: WorkbookRuntime, row: number, col: number, input: string) {
  await commit(runtime, {kind: "cells.edit", sheetId, row, col, input});
}
// Authored formula text retains its basis; the binding resolves each copied instance.
function formulaAt(runtime: WorkbookRuntime, row: number) {
  const rule = runtime.snapshot().document().sheets[sheetId].conditionalFormats?.find(rule => rule.ranges.some(range =>
    range.start.row <= row && range.end.row >= row && range.start.col <= 0 && range.end.col >= 0));
  const slot = rule?.formulaBindings?.[0];
  const binding = slot?.bindings.find(binding => binding.range.start.row <= row && binding.range.end.row >= row);
  if (!binding) throw Error("Expected a copied formula binding");
  return readStructuralFormulaBinding(binding, {row, col: 0}, createCalculationBudget(resolveCalculationLimits()),
    createFormulaFunctionRegistry([aggregates], {includeDefaultPacks: false}));
}
const copy = (endRow: number): WorkbookCommand => ({kind: "range.fill", sheetId, range: range(0, 0, endRow, 0), options: {kind: "copy", direction: "down"}});
async function list(runtime: WorkbookRuntime, row: number, values: string[]) {
  await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(row, 0)],
    condition: {kind: "list", source: {kind: "literal", values}}, invalidBehavior: "reject", allowBlank: false}});
}
async function reload(runtime: WorkbookRuntime, verify: (runtime: WorkbookRuntime) => void) {
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: [aggregates]}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {verify(loaded.runtime);} finally {loaded.runtime.dispose();}
}
it("copies and clears cell-owned borders in the same persisted mutation", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.borders", sheetId, writes: [
      {row: 0, col: 0, side: "top", style: {color: "#ef4444", width: 3, lineStyle: "solid"}},
      {row: 1, col: 0, side: "right", style: {color: "#2563eb", width: 1, lineStyle: "dashed"}},
    ]});
    const notify = vi.fn(), unsubscribe = runtime.subscribe(notify);
    try {await commit(runtime, copy(1), () => {expect(notify).toHaveBeenCalledTimes(1); unsubscribe();});}
    finally {unsubscribe();}
    const verify = (target: WorkbookRuntime) => {
      const edges = target.snapshot().sheet(sheetId).borderEdges;
      expect(getCellBorderStyle(edges, 1, 0, "top")).toMatchObject({color: "#ef4444", width: 3, lineStyle: "solid"});
      expect(getCellBorderStyle(edges, 1, 0, "right")).toBeUndefined();
      expect(target.snapshot().cell(sheetId, {row: 1, col: 0})).toBeUndefined();
    };
    verify(runtime); await reload(runtime, verify);
  } finally {runtime.dispose();}
});
it("copies source formatting and validation through persistence", async () => {
  const runtime = create();
  try {
    await edit(runtime, 0, 0, "Allowed");
    await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true, bgColor: "#d1fae5"}}]});
    await list(runtime, 0, ["Allowed"]); await list(runtime, 2, ["Other"]);
    await commit(runtime, copy(2));
    const verify = (target: WorkbookRuntime) => {
      expect(target.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toBe("Allowed");
      expect(target.snapshot().cell(sheetId, {row: 2, col: 0})?.value).toBe("Allowed");
      expect(target.snapshot().cell(sheetId, {row: 2, col: 0})?.format).toMatchObject({bold: true, bgColor: "#d1fae5"});
      expect(target.snapshot().dataValidation(sheetId, {row: 2, col: 0})?.rule.condition)
        .toMatchObject({kind: "list", source: {kind: "literal", values: ["Allowed"]}});
    };
    verify(runtime); await reload(runtime, verify);
  } finally {runtime.dispose();}
});
it("replaces stale conditional formats and reanchors copied formulas", async () => {
  const runtime = create();
  try {
    await edit(runtime, 0, 0, "1"); await edit(runtime, 1, 0, "stale");
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(0, 0)],
      condition: {type: "formula", formula: "=A1>0"}, format: {bgColor: "#dcfce7"}}});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(1, 0)],
      condition: {type: "formula", formula: "=FALSE"}, format: {italic: true}}});
    await commit(runtime, copy(1));
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats?.filter(rule => rule.ranges.some(range => range.start.row === 1)))
      .toMatchObject([{ranges: [range(1, 0)], condition: {type: "formula"}, format: {bgColor: "#dcfce7"}}]);
    expect(formulaAt(runtime, 1)).toBe("=A2>0");
    await reload(runtime, loaded => expect(formulaAt(loaded, 1)).toBe("=A2>0"));
  } finally {runtime.dispose();}
});
it("rolls back conditional formats with every other fill store on rejection", async () => {
  const runtime = create();
  try {
    await edit(runtime, 0, 0, "Blocked"); await edit(runtime, 1, 0, "Destination");
    await list(runtime, 0, ["Allowed"]);
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(0, 0)],
      condition: {type: "formula", formula: '=A1="Blocked"'}, format: {bold: true}}});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(1, 0)],
      condition: {type: "formula", formula: "=FALSE"}, format: {italic: true}}});
    const before = runtime.snapshot(), rules = JSON.stringify(before.sheet(sheetId).conditionalFormats);
    const notify = vi.fn(), unsubscribe = runtime.subscribe(notify);
    try {
      expect(await runtime.execute(copy(1))).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(runtime.snapshot()).toBe(before);
      expect(JSON.stringify(runtime.snapshot().sheet(sheetId).conditionalFormats)).toBe(rules);
      expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.input).toBe("Destination");
      expect(notify).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  } finally {runtime.dispose();}
});
it("splits copied conditional-format owners at non-reversible formula boundaries", async () => {
  const runtime = create();
  try {
    await edit(runtime, 5, 0, "1");
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(5, 0)],
      condition: {type: "formula", formula: "=AND(A6=1,A4=1)"}, format: {bold: true}}});
    await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 0, 5, 0), options: {kind: "copy", direction: "up"}});
    const rules = runtime.snapshot().sheet(sheetId).conditionalFormats ?? [];
    expect(rules).toHaveLength(3);
    expect(rules.find(rule => rule.ranges.some(range => range.start.row === 0)))
      .toMatchObject({ranges: [range(0, 0, 1, 0)], condition: {type: "formula", formula: "=AND(A1=1,#REF!=1)"}});
    expect(rules.find(rule => rule.ranges.some(range => range.start.row === 2)))
      .toMatchObject({ranges: [range(2, 0, 4, 0)], condition: {type: "formula", formula: "=AND(A3=1,A1=1)"}});
    const verify = (target: WorkbookRuntime) => {
      expect(formulaAt(target, 0)).toContain("#REF!");
      expect(formulaAt(target, 1)).toContain("#REF!");
      for (let row = 2; row <= 4; row++) expect(formulaAt(target, row)).toBe(`=AND(A${row + 1}=1,A${row - 1}=1)`);
      for (let row = 0; row < 6; row++) expect(target.snapshot().format(sheetId, {row, col: 0}).format?.bold).toBe(row < 2 ? undefined : true);
    };
    verify(runtime); await reload(runtime, verify);
    const broken = rules.find(rule => rule.ranges.some(range => range.start.row === 0))!;
    await commit(runtime, {kind: "conditionalFormat.update", sheetId, ruleId: broken.id,
      definition: {ranges: broken.ranges, condition: {type: "formula", formula: "=A1=1"}, format: {italic: true}}});
    const verifyEdit = (target: WorkbookRuntime) => {
      for (let row = 0; row < 6; row++) {
        const format = target.snapshot().format(sheetId, {row, col: 0}).format;
        expect(format?.italic).toBe(row < 2 ? true : undefined);
        expect(format?.bold).toBe(row < 2 ? undefined : true);
      }
    };
    verifyEdit(runtime); await reload(runtime, verifyEdit);
  } finally {runtime.dispose();}
});
