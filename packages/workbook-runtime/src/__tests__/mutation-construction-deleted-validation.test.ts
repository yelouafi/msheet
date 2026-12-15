import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, exportWorkbookRangeDocument, importWorkbookRangeDocument} from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
const definition = (formula: string) => ({ranges: [range], condition: {kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"});
it("accepts only the exact deleted-range marker through mutation, loading and captured transfers", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    const before = runtime.snapshot();
    for (const formula of ["=#VALUE!", "=1", "=A1+B1", "=SUM(A1)"]) {
      for (const kind of ["dataValidation.create", "dataValidation.apply"] as const) {
        expect((await runtime.execute({kind, sheetId, definition: definition(formula)} as WorkbookCommand)).status).toBe("rejected");
        expect(runtime.snapshot().document()).toEqual(before.document()); expect(runtime.snapshot().revision).toBe(before.revision);
      }
    }
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: definition("=#REF!")} as WorkbookCommand)).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
      condition: {kind: "list", source: {kind: "reference", formula: "=$D$4:$D$4"}, formulaAnchor: {row: 1, col: 0}},
      allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.map(rule => rule.id)).toEqual(["rule-1", "rule-2"]);
    const saved = runtime.snapshot().document(), capture = runtime.snapshot().captureRange(sheetId, range);
    for (const formula of ["=#VALUE!", "=1", "=A1+B1", "=SUM(A1)"]) {
      const document = JSON.parse(JSON.stringify(saved)); document.sheets[sheetId].dataValidationRules[0].condition.source.formula = formula;
      expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
      expect(runtime.snapshot().document()).toEqual(saved);
    }
    expect((await runtime.execute({kind: "range.paste", source: capture, targetSheetId: sheetId, targetStart: {row: 2, col: 0}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.find(rule => rule.id === "rule-3")).toMatchObject({condition: {source: {kind: "reference", formula: "=#REF!"}}});
    expect((await runtime.execute({kind: "range.fill", sheetId, range: {start: {row: 2, col: 0}, end: {row: 3, col: 0}}, options: {kind: "copy", direction: "down"}})).status).toBe("committed");
    const after = runtime.snapshot().document();
    expect(after.sheets[sheetId].dataValidationRules?.find(rule => rule.id === "rule-4")).toMatchObject({condition: {source: {kind: "reference", formula: "=#REF!"}}});
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("rejects functions at the real range-document boundary and accepts an absolute reference", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId,
      definition: definition("=$D$4:$D$4")} as WorkbookCommand)).status).toBe("committed");
    const before = runtime.snapshot();
    const portable = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(before.captureRange(sheetId, range))));
    expect(portable.sheet.dataValidationRules).toHaveLength(1);
    portable.sheet.dataValidationRules[0].condition.source.formula = "=SUM(A1)";
    expect(() => importWorkbookRangeDocument(portable)).toThrow("Invalid validation range source.");
    expect(runtime.snapshot()).toBe(before);
    portable.sheet.dataValidationRules[0].condition.source.formula = "=$D$4:$D$4";
    const accepted = importWorkbookRangeDocument(portable);
    const rules = exportWorkbookRangeDocument(accepted).sheet.dataValidationRules;
    expect(rules).toHaveLength(1);
    expect(rules?.[0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$D$4:$D$4"}, formulaAnchor: {row: 0, col: 0}});
    expect((await runtime.execute({kind: "range.paste", source: accepted, targetSheetId: sheetId, targetStart: {row: 2, col: 0}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules).toHaveLength(2);
    expect(runtime.snapshot().dataValidation(sheetId, {row: 2, col: 0})?.rule.condition).toEqual({kind: "list",
      source: {kind: "reference", formula: "=$D$4:$D$4"}, formulaAnchor: {row: 2, col: 0}});
  } finally {runtime.dispose();}
});
