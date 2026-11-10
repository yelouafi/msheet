import {expandRuns} from "./helpers/expand-rule-runs";
import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument,
  type WorkbookRuntime, type WorkbookCommand, type WorkbookRangeCopySource} from "../index";
const id = "sheet-1", a1 = {row: 0, col: 0}, e5 = {row: 4, col: 4}, range = (start = a1) => ({start, end: start});
const create = () => createWorkbookRuntime({rows: 12, cols: 12}, () => {});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result.commit;
}
async function seed(runtime: WorkbookRuntime, sheetId = id) {
  await commit(runtime, {kind: "sheet.rename", sheetId, name: "Copy Origin"});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{...a1, input: "='Copy Origin'!E5"}]});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range()], condition: {type: "formula", formula: "='Copy Origin'!E5>0"}, format: {bold: true}}});
  await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range()], condition: {kind: "customFormula", formula: "='Copy Origin'!E5>0", formulaAnchor: a1}, allowBlank: true, invalidBehavior: "allow"}});
}
const paste = (source: WorkbookRangeCopySource, targetSheetId = id, targetStart = e5): WorkbookCommand => ({kind: "range.paste", source, targetSheetId, targetStart});
async function history(runtime: WorkbookRuntime, result: Awaited<ReturnType<typeof commit>>) {
  expect((await runtime.restore(result.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(result.before.document());
  expect((await runtime.restore(result.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(result.after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(result.after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(result.after.document());} finally {loaded.runtime.dispose();}
}
it.each([false, true])("follows the original sheet rename in captured cell, CF and DV formulas (cross-sheet: %s)", async cross => {
  const runtime = create();
  try {
    await seed(runtime); if (cross) await commit(runtime, {kind: "sheet.create", name: "Report"});
    const source = runtime.snapshot().captureRange(id, range()), captured = exportWorkbookRangeDocument(source);
    await commit(runtime, {kind: "sheet.rename", sheetId: id, name: "Renamed Origin"});
    const target = cross ? "sheet-2" : id, result = await commit(runtime, paste(source, target));
    expect(runtime.snapshot().cell(target, e5)?.input).toBe("='Renamed Origin'!I9");
    const sheet = runtime.snapshot().sheet(target);
    expect(sheet.conditionalFormats).toContainEqual(expect.objectContaining({ranges: [range(e5)], condition: {type: "formula", formula: "='Renamed Origin'!I9>0"}}));
    expect(sheet.dataValidationRules).toContainEqual(expect.objectContaining({ranges: [range(e5)], condition: expect.objectContaining({formula: "='Renamed Origin'!I9>0"})}));
    expect(exportWorkbookRangeDocument(source)).toEqual(captured);
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it("does not adopt a foreign or serialized capture through matching worksheet IDs", async () => {
  const runtime = create(), foreign = create();
  try {
    await seed(foreign); await commit(runtime, {kind: "sheet.rename", sheetId: id, name: "Local"});
    const captured = foreign.snapshot().captureRange(id, range());
    for (const source of [captured, importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(captured))))]) {
      const result = await commit(runtime, paste(source));
      expect(runtime.snapshot().cell(id, e5)?.input).toBe("='Copy Origin'!I9"); await history(runtime, result);
      await commit(runtime, {kind: "cells.clearAll", sheetId: id, ranges: [range(e5)]});
    }
    expect(foreign.snapshot().cell(id, a1)?.input).toBe("='Copy Origin'!E5");
  } finally {runtime.dispose(); foreign.dispose();}
});
it("keeps a discarded future capture detached when undo reuses its worksheet ID", async () => {
  const runtime = create();
  try {
    const creation = await commit(runtime, {kind: "sheet.create", name: "Future"});
    const write = await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{...a1, input: "=Future!E5"}]});
    const source = runtime.snapshot().captureRange("sheet-2", range());
    expect((await runtime.restore(write.history, "undo")).status).toBe("committed");
    expect((await runtime.restore(creation.history, "undo")).status).toBe("committed");
    await commit(runtime, {kind: "sheet.create", name: "Replacement"});
    expect(runtime.snapshot().sheets[1].id).toBe("sheet-2");
    const result = await commit(runtime, paste(source));
    expect(runtime.snapshot().cell(id, e5)?.input).toBe("=Future!I9"); await history(runtime, result);
  } finally {runtime.dispose();}
});
it("restores original lineage with history and resolves a rename earlier in the same batch", async () => {
  const runtime = create();
  try {
    await seed(runtime); const source = runtime.snapshot().captureRange(id, range());
    const rename = await commit(runtime, {kind: "sheet.rename", sheetId: id, name: "Temporary"});
    expect((await runtime.restore(rename.history, "undo")).status).toBe("committed");
    const notify = vi.fn(), stop = runtime.subscribe(notify);
    try {
      const result = await commit(runtime, {kind: "workbook.batch", commands: [
        {kind: "sheet.rename", sheetId: id, name: "Final Name"},
        {kind: "range.paste", source, targetSheetId: id, targetStart: e5},
      ]});
      expect(runtime.snapshot().cell(id, e5)?.input).toBe("='Final Name'!I9"); expect(notify).toHaveBeenCalledTimes(1); stop();
      await history(runtime, result);
    } finally {stop();}
  } finally {runtime.dispose();}
});
it.each(["regions", "special"] as const)("uses the same lineage for %s paste", async mode => {
  const runtime = create();
  try {
    await seed(runtime); const source = runtime.snapshot().captureRange(id, range());
    await commit(runtime, {kind: "sheet.rename", sheetId: id, name: "Renamed Origin"});
    const result = await commit(runtime, mode === "regions" ? {kind: "range.pasteRegions", sources: [source], targetSheetId: id, targetStart: e5}
      : {kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(e5), options: {mode: "formula", operation: "none", transpose: false, skipBlanks: false}});
    expect(runtime.snapshot().cell(id, e5)?.input).toBe("='Renamed Origin'!I9"); await history(runtime, result);
  } finally {runtime.dispose();}
});
it("keeps prior rule programs when a captured source is renamed and pasted", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: id, name: "Copy Origin"});
    const coverage = {start: a1, end: {row: 1, col: 0}};
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [
      {...a1, input: "='Copy Origin'!B1"}, {row: 1, col: 0, input: "='Copy Origin'!B2"},
      {row: 0, col: 1, input: "1"}, {row: 1, col: 1, input: "0"},
    ]});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [coverage], condition: {type: "formula", formula: "='Copy Origin'!B1>0"}, format: {bold: true}}});
    await commit(runtime, {kind: "dataValidation.create", sheetId: id, definition: {ranges: [coverage], condition: {kind: "customFormula", formula: "='Copy Origin'!B1>0", formulaAnchor: a1}, allowBlank: true, invalidBehavior: "allow"}});
    await commit(runtime, {kind: "range.shiftCells", sheetId: id, range: range({row: 0, col: 1}), axis: "row", operation: "insert"});
    const source = runtime.snapshot().captureRange(id, coverage);
    await commit(runtime, {kind: "sheet.rename", sheetId: id, name: "Renamed Origin"});
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 5, col: 5, input: "1"}, {row: 6, col: 5, input: "0"}]});
    const result = await commit(runtime, paste(source));
    expect(runtime.snapshot().cell(id, e5)?.input).toBe("='Renamed Origin'!F6");
    expect(runtime.snapshot().cell(id, {row: 5, col: 4})?.input).toBe("='Renamed Origin'!F7");
    expect([4, 5].map(row => runtime.snapshot().format(id, {row, col: 4}).format?.bold)).toEqual([true, undefined]);
    const sheet = runtime.snapshot().document().sheets[id];
    const pasted = [...sheet.conditionalFormats!, ...sheet.dataValidationRules!].filter(rule => rule.ranges[0].start.row === 4);
    expect(pasted).toHaveLength(2);
    for (const rule of pasted) {
      const instances = expandRuns(runtime.snapshot().ruleFormulaRuns({sheetId: id, ruleId: rule.id,
        family: "type" in rule.condition ? "conditionalFormat" : "validation", maxRuns: 2}));
      expect(instances).toHaveLength(2);
      expect(instances!.map(i => ({cell: i.cell, input: i.formulas[0].input}))).toEqual([
        {cell: {row: 4, col: 4}, input: "='Renamed Origin'!F6>0"}, {cell: {row: 5, col: 4}, input: "='Renamed Origin'!F7>0"},
      ]);
    }
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it("resolves queued captures against their command base with asynchronous preparation", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 12, preparationScheduler: async () => {}}, () => {});
  try {
    await seed(runtime); const source = runtime.snapshot().captureRange(id, range());
    const rename = runtime.execute({kind: "sheet.rename", sheetId: id, name: "Queued Name"});
    const pending = runtime.execute(paste(source));
    expect((await rename).status).toBe("committed");
    const result = await pending; expect(result.status, JSON.stringify(result)).toBe("committed");
    expect(runtime.snapshot().cell(id, e5)?.input).toBe("='Queued Name'!I9");
    if (result.status !== "committed") throw Error(JSON.stringify(result)); await history(runtime, result.commit);
  } finally {runtime.dispose();}
});
