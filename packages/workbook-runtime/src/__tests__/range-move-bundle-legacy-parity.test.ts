import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const source = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const create = (size = 12, workbookName: string | null = null) => createWorkbookRuntime({rows: size, cols: size, settings: {workbookName}, formulaFunctionPacks: [aggregates]}, () => {});
const write = (sheetId: string, row: number, col: number, input: string): WorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col, input}]});
const move = (targetSheetId = source, targetStart = {row: 3, col: 3}, sourceRange = range(0, 0, 1, 1)): WorkbookCommand =>
  ({kind: "range.move", sourceSheetId: source, targetSheetId, sourceRange, targetStart});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit;
}
async function history(runtime: WorkbookRuntime, result: Awaited<ReturnType<typeof commit>>) {
  expect((await runtime.restore(result.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(result.before.document());
  expect((await runtime.restore(result.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(result.after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(result.after.document())), {formulaFunctionPacks: [aggregates]}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(result.after.document());} finally {loaded.runtime.dispose();}
}
async function seed(runtime: WorkbookRuntime, cols = 2) {
  for (let row = 0; row < 2; row++) for (let col = 0; col < cols; col++) await commit(runtime, write(source, row, col, `${row},${col}`));
}
async function sheets(runtime: WorkbookRuntime, scope: string, sourceName = "Inputs") {
  await commit(runtime, {kind: "sheet.rename", sheetId: source, name: sourceName});
  if (scope === "same-sheet") return source;
  await commit(runtime, {kind: "sheet.create", name: "Report"}); return "sheet-2";
}
async function rule(runtime: WorkbookRuntime, family: "conditional-format" | "data-validation", ranges: ReturnType<typeof range>[], formula: string) {
  await commit(runtime, family === "conditional-format" ? {kind: "conditionalFormat.create", sheetId: source,
    definition: {ranges, condition: {type: "formula", formula}, format: {bold: true}}}
    : {kind: "dataValidation.create", sheetId: source, definition: {ranges, allowBlank: true, invalidBehavior: "reject", condition: {kind: "customFormula", formula, formulaAnchor: ranges[0].start}}});
  const sheet = runtime.snapshot().sheet(source);
  return (family === "conditional-format" ? sheet.conditionalFormats : sheet.dataValidationRules)!.at(-1)!.id;
}
async function reject(runtime: WorkbookRuntime, command: WorkbookCommand, code = "invalidRangeMove", ownerId?: string) {
  const before = runtime.snapshot(), notify = vi.fn(), save = vi.fn(), stops = [runtime.subscribe(notify), runtime.subscribe(save)];
  try {
    const result = await runtime.execute(command); expect(result).toMatchObject({status: "rejected", code});
    if (ownerId) expect(result).toMatchObject({owner: {id: ownerId}});
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
    expect(notify).not.toHaveBeenCalled(); expect(save).not.toHaveBeenCalled();
  } finally {stops.forEach(stop => stop());}
}
it.each(["same-sheet", "cross-sheet"])("%s rewrites differently-cased qualified cell and range references", async scope => {
  const runtime = create();
  try {
    const target = await sheets(runtime, scope); await seed(runtime);
    await commit(runtime, write(source, 1, 1, "=inputs!A1"));
    await commit(runtime, write(source, 2, 7, "=inputs!A1+SUM('INPUTS'!A1:'inputs'!B2)"));
    const result = await commit(runtime, move(target));
    expect(runtime.snapshot().cell(target, {row: 4, col: 4})?.input).toBe("=D4");
    const qualifier = scope === "same-sheet" ? "" : "Report!";
    expect(runtime.snapshot().cell(source, {row: 2, col: 7})?.input).toBe(`=${qualifier}D4+SUM(${qualifier}D4:E5)`);
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it.each(["same-sheet", "cross-sheet"])("%s preserves worksheet-scoped names in moved cell, CF, and DV formulas", async scope => {
  const runtime = create();
  try {
    const target = await sheets(runtime, scope, "Input Data");
    await commit(runtime, write(source, 8, 8, "7"));
    await commit(runtime, {kind: "name.setRange", name: "LocalRate", sheetId: source, start: {row: 8, col: 8}, scope: {kind: "worksheet", sheetId: source}});
    await commit(runtime, write(source, 0, 0, "=LocalRate"));
    await rule(runtime, "conditional-format", [range(0, 0)], "=LocalRate>0");
    await rule(runtime, "data-validation", [range(0, 0)], "=LocalRate>0");
    const result = await commit(runtime, move(target, {row: 3, col: 3}, range(0, 0)));
    const qualifier = scope === "same-sheet" ? "" : "'Input Data'!";
    expect(runtime.snapshot().cell(target, {row: 3, col: 3})).toMatchObject({input: `=${qualifier}LocalRate`, value: {kind: "number", value: 7}});
    expect(runtime.snapshot().sheet(target).conditionalFormats).toEqual(expect.arrayContaining([expect.objectContaining({ranges: [range(3, 3)], condition: {type: "formula", formula: `=${qualifier}LocalRate>0`}})]));
    expect(runtime.snapshot().sheet(target).dataValidationRules).toEqual(expect.arrayContaining([expect.objectContaining({ranges: [range(3, 3)], condition: expect.objectContaining({kind: "customFormula", formula: `=${qualifier}LocalRate>0`})})]));
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it("qualifies workbook names captured by a target-local shadow in moved cell, CF, and DV formulas", async () => {
  const runtime = create(12, "Planning Book");
  try {
    const target = await sheets(runtime, "cross-sheet");
    await commit(runtime, write(source, 8, 0, "7"));
    await commit(runtime, {kind: "name.setRange", name: "Rate", sheetId: source, start: {row: 8, col: 0}, scope: {kind: "workbook"}});
    await commit(runtime, write(target, 8, 0, "99"));
    await commit(runtime, {kind: "name.setRange", name: "Rate", sheetId: target, start: {row: 8, col: 0}, scope: {kind: "worksheet", sheetId: target}});
    await commit(runtime, write(source, 0, 0, "=Rate"));
    await rule(runtime, "conditional-format", [range(0, 0)], "=Rate>0"); await rule(runtime, "data-validation", [range(0, 0)], "=Rate>0");
    const result = await commit(runtime, move(target, {row: 3, col: 3}, range(0, 0)));
    expect(runtime.snapshot().cell(target, {row: 3, col: 3})).toMatchObject({input: "='Planning Book'!Rate", value: {kind: "number", value: 7}});
    expect(runtime.snapshot().sheet(target).conditionalFormats).toEqual(expect.arrayContaining([expect.objectContaining({ranges: [range(3, 3)], condition: {type: "formula", formula: "='Planning Book'!Rate>0"}})]));
    expect(runtime.snapshot().sheet(target).dataValidationRules).toEqual(expect.arrayContaining([expect.objectContaining({ranges: [range(3, 3)], condition: expect.objectContaining({kind: "customFormula", formula: "='Planning Book'!Rate>0"})})]));
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it.each(["same-sheet", "cross-sheet"])("%s ignores partial references owned by destination cells that are overwritten", async scope => {
  const runtime = create();
  try {
    const target = await sheets(runtime, scope); await seed(runtime);
    await commit(runtime, write(target, 3, 3, scope === "same-sheet" ? "=SUM(A1:C2)" : "=SUM(Inputs!A1:C2)"));
    const result = await commit(runtime, move(target)); expect(runtime.snapshot().cell(target, {row: 3, col: 3})?.input).toBe("0,0");
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it.each(["conditional-format", "data-validation"] as const)("ignores a partial reference in a fully overwritten destination %s owner", async family => {
  const runtime = create();
  try {
    await seed(runtime); const id = await rule(runtime, family, [range(3, 3, 4, 4)], "=SUM(A1:C2)>0");
    const result = await commit(runtime, move()); const sheet = runtime.snapshot().sheet(source);
    expect(sheet.conditionalFormats?.some(rule => rule.id === id) ?? false).toBe(false);
    expect(sheet.dataValidationRules?.some(rule => rule.id === id) ?? false).toBe(false);
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it.each([
  {name: "multi-range owner with an outside survivor", ranges: [range(3, 3), range(7, 7)], targetStart: {row: 3, col: 3}},
  {name: "partially covered destination owner", ranges: [range(3, 3, 3, 5)], targetStart: {row: 3, col: 3}},
  {name: "destination owner that overlaps the source", ranges: [range(0, 1, 1, 1)], targetStart: {row: 0, col: 1}},
].flatMap(fixture => (["conditional-format", "data-validation"] as const).map(ownerKind => ({...fixture, ownerKind}))))(
  "keeps the partial guard for a $ownerKind $name", async ({ownerKind, ranges, targetStart}) => {
    const runtime = create();
    try {
      await seed(runtime); const id = await rule(runtime, ownerKind, ranges, "=SUM(A1:C2)>0");
      await reject(runtime, move(source, targetStart), "invalidRangeMove", id);
    } finally {runtime.dispose();}
  });
it("rejects a repeated-qualified partial reference range atomically", async () => {
  const runtime = create();
  try {
    const target = await sheets(runtime, "cross-sheet", "Input Data"); await commit(runtime, {kind: "sheet.create", name: "Refs"});
    await seed(runtime, 3); await commit(runtime, write("sheet-3", 0, 0, "='Input Data'!A1:'Input Data'!C2"));
    await reject(runtime, move(target));
    expect(runtime.snapshot().cell("sheet-3", {row: 0, col: 0})?.input).toBe("='Input Data'!A1:'Input Data'!C2");
  } finally {runtime.dispose();}
});
it("does not exempt a destination-overlap cell whose source payload survives", async () => {
  const runtime = create(8);
  try {
    await commit(runtime, write(source, 0, 0, "1")); await commit(runtime, write(source, 0, 1, "=SUM(A1:C1)"));
    await reject(runtime, move(source, {row: 0, col: 1}, range(0, 0, 0, 1)));
  } finally {runtime.dispose();}
});
it("publishes source clear, target write, and reference rewrite exactly once", async () => {
  const runtime = create();
  try {
    await commit(runtime, write(source, 0, 0, "=A1+1")); await commit(runtime, write(source, 3, 3, "=A1"));
    const before = runtime.snapshot(), notify = vi.fn(), save = vi.fn(), stops = [runtime.subscribe(notify), runtime.subscribe(save)];
    let result;
    try {
      result = await commit(runtime, move(source, {row: 0, col: 1}, range(0, 0)));
      expect(runtime.snapshot().cell(source, {row: 0, col: 0})).toBeUndefined();
      expect(runtime.snapshot().cell(source, {row: 0, col: 1})?.input).toBe("=B1+1");
      expect(runtime.snapshot().cell(source, {row: 3, col: 3})?.input).toBe("=B1");
      expect(runtime.snapshot().revision).toBe(before.revision + 1);
      expect(notify).toHaveBeenCalledExactlyOnceWith(result); expect(save).toHaveBeenCalledExactlyOnceWith(result);
    } finally {stops.forEach(stop => stop());}
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it("rolls back state, counters, revision, subscribers, and persistence when prospective validation rejects", async () => {
  const runtime = create();
  try {
    await commit(runtime, write(source, 0, 0, "blocked"));
    await commit(runtime, {kind: "dataValidation.create", sheetId: source, definition: {ranges: [range(0, 0)], allowBlank: true,
      invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["allowed"]}}}});
    await reject(runtime, move(source, {row: 0, col: 1}, range(0, 0)), "dataValidation");
  } finally {runtime.dispose();}
});
it("moves a range hyperlink exactly once across a same-sheet overlap", async () => {
  const runtime = create();
  try {
    await seed(runtime); await commit(runtime, {kind: "cells.annotate", sheetId: source, writes: [{row: 0, col: 0,
      hyperlink: {kind: "range", sheetId: source, range: range(0, 0)}}]});
    const result = await commit(runtime, move(source, {row: 1, col: 1}));
    expect(runtime.snapshot().cell(source, {row: 1, col: 1})?.hyperlink).toEqual({kind: "range", sheetId: source, range: range(1, 1)});
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it("rejects destination writes outside the declared target before publication", async () => {
  const runtime = create();
  try {
    await commit(runtime, write(source, 0, 0, "source"));
    await reject(runtime, {...move(source, {row: 1, col: 1}, range(0, 0)), targetWrites: [{kind: "delete", sheetId: source, row: 9, col: 9}]} as unknown as WorkbookCommand);
  } finally {runtime.dispose();}
});
it("rejects destination metadata outside the declared target before publication", async () => {
  const runtime = create();
  try {
    await commit(runtime, write(source, 0, 0, "source"));
    await reject(runtime, {...move(source, {row: 1, col: 1}, range(0, 0)), targetMetadataPlan: {borderPatches: [], conditionalFormats: [], dataValidationRules: [], targetCoords: [], targetRanges: [range(9, 9)]}} as unknown as WorkbookCommand);
  } finally {runtime.dispose();}
});
it("rejects guarded reference owners before any publication", async () => {
  const runtime = create();
  try {
    await commit(runtime, write(source, 0, 0, "Header")); await commit(runtime, write(source, 1, 0, "1"));
    await commit(runtime, {kind: "table.create", sheetId: source, name: "T", start: {row: 0, col: 0}, end: {row: 1, col: 0}});
    await reject(runtime, move(source, {row: 3, col: 3}, range(0, 0)));
  } finally {runtime.dispose();}
});
