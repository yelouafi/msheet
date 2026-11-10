import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRangeCopySource} from "../index";
const sheetId = "sheet-1", range = {start: {row: 1, col: 1}, end: {row: 1, col: 1}};
const definition = (row: number) => ({ranges: [range], condition: {kind: "customFormula" as const,
  formula: "=A1>0", formulaAnchor: {row, col: row === 4 ? 0 : 3}}, allowBlank: true, invalidBehavior: "reject" as const});
function reload(runtime: ReturnType<typeof createWorkbookRuntime>) {
  const document = runtime.snapshot().document(), loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(document); loaded.runtime.dispose();}
}
it("rejects forged copy metadata with an out-of-worksheet formula anchor before accepting the validated capture", async () => {
  const source = createWorkbookRuntime({rows: 4, cols: 4}, () => {}), target = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    expect((await source.execute({kind: "dataValidation.create", sheetId, definition: definition(3)})).status).toBe("committed");
    const malformed = JSON.parse(JSON.stringify(source.snapshot().document()));
    malformed.sheets[sheetId].dataValidationRules[0].condition.formulaAnchor = {row: 1048576, col: 0};
    expect(loadWorkbookRuntime(malformed, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
    const capture = source.snapshot().captureRange(sheetId, range), before = target.snapshot();
    const forged = {...capture, rules: [{id: "captured-rule", ...definition(1048576)}]} as unknown as WorkbookRangeCopySource;
    expect((await target.execute({kind: "range.paste", source: forged, targetSheetId: sheetId, targetStart: range.start})).status).toBe("rejected");
    expect(target.snapshot().document()).toEqual(before.document()); expect(target.snapshot().revision).toBe(before.revision);
    expect((await target.execute({kind: "range.paste", source: capture, targetSheetId: sheetId, targetStart: range.start})).status).toBe("committed");
    expect(target.snapshot().sheet(sheetId).dataValidationRules).toMatchObject([{id: "rule-2", ranges: [range],
      condition: {kind: "customFormula", formulaAnchor: range.start}}]);
    reload(target);
  } finally {source.dispose(); target.dispose();}
});
it("prevents invalid formula-anchor injection before semantic fill and preserves rule allocation", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "dataValidation.apply", sheetId, definition: definition(1048576)})).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(before.document()); expect(runtime.snapshot().revision).toBe(before.revision);
    expect((await runtime.execute({kind: "dataValidation.apply", sheetId, definition: definition(3)})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.[0].id).toBe("rule-1");
    const source = runtime.snapshot().document(), result = await runtime.execute({kind: "range.fill", sheetId,
      range: {start: range.start, end: {row: 2, col: 1}}, options: {kind: "copy", direction: "down"}});
    if (result.status !== "committed") throw new Error(`Expected fill: ${JSON.stringify(result)}`);
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.find(rule => rule.id === "rule-2")).toMatchObject({
      ranges: [{start: {row: 2, col: 1}, end: {row: 2, col: 1}}], condition: {kind: "customFormula", formula: "=#REF!>0", formulaAnchor: {row: 2, col: 1}}});
    // At source B2, the D4-based A1 reference is already out of bounds; projection retains that error.
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(source);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after); reload(runtime);
  } finally {runtime.dispose();}
});
