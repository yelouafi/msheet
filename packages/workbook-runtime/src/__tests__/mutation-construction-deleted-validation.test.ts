import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRangeCopySource} from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
const definition = (broken: unknown) => ({ranges: [range], condition: {kind: "list", source: {
  kind: "range", sheetId: "missing-sheet", range, broken}}, allowBlank: true, invalidBehavior: "reject"});
it("accepts only the exact deleted-range marker through mutation, loading and captured transfers", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    const before = runtime.snapshot();
    for (const broken of [{code: "bogus"}, "deletedRange", {code: "deletedRange", extra: true}]) {
      for (const kind of ["dataValidation.create", "dataValidation.apply"] as const) {
        expect((await runtime.execute({kind, sheetId, definition: definition(broken)} as WorkbookCommand)).status).toBe("rejected");
        expect(runtime.snapshot().document()).toEqual(before.document()); expect(runtime.snapshot().revision).toBe(before.revision);
      }
    }
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: definition({code: "deletedRange"})} as WorkbookCommand)).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
      condition: {kind: "list", source: {kind: "range", sheetId, range: {start: {row: 3, col: 3}, end: {row: 3, col: 3}}}},
      allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.map(rule => rule.id)).toEqual(["rule-1", "rule-2"]);
    const saved = runtime.snapshot().document(), capture = runtime.snapshot().captureRange(sheetId, range);
    for (const broken of [{code: "bogus"}, "deletedRange", {code: "deletedRange", extra: true}]) {
      const document = JSON.parse(JSON.stringify(saved)); document.sheets[sheetId].dataValidationRules[0].condition.source.broken = broken;
      expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
      const forged = {...capture, rules: [definition(broken)]} as unknown as WorkbookRangeCopySource;
      expect((await runtime.execute({kind: "range.paste", source: forged, targetSheetId: sheetId, targetStart: {row: 2, col: 0}})).status).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(saved);
    }
    expect((await runtime.execute({kind: "range.paste", source: capture, targetSheetId: sheetId, targetStart: {row: 2, col: 0}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.find(rule => rule.id === "rule-3")).toMatchObject({condition: {source: {broken: {code: "deletedRange"}}}});
    expect((await runtime.execute({kind: "range.fill", sheetId, range: {start: {row: 2, col: 0}, end: {row: 3, col: 0}}, options: {kind: "copy", direction: "down"}})).status).toBe("committed");
    const after = runtime.snapshot().document();
    expect(after.sheets[sheetId].dataValidationRules?.find(rule => rule.id === "rule-4")).toMatchObject({condition: {source: {broken: {code: "deletedRange"}}}});
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
