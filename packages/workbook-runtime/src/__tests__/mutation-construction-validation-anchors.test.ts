import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", ranges = [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}];
const custom = (row: number, col: number) => ({ranges, condition: {kind: "customFormula" as const,
  formula: "=A1>0", formulaAnchor: {row, col}}, allowBlank: true, invalidBehavior: "reject" as const});
function reload(runtime: ReturnType<typeof createWorkbookRuntime>) {
  const document = runtime.snapshot().document(), loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(document); loaded.runtime.dispose();}
}
it("rejects direct custom and numeric formula anchors outside the worksheet before allocation", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    const before = runtime.snapshot();
    const numeric = {ranges, condition: {kind: "number" as const, mode: "decimal" as const, operator: "greaterThan" as const,
      operand: {kind: "formula" as const, formula: "=A1"}, formulaAnchor: {row: 0, col: 16384}}, allowBlank: true, invalidBehavior: "reject" as const};
    for (const definition of [custom(1048576, 0), numeric]) {
      expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition})).status).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(before.document()); expect(runtime.snapshot().revision).toBe(before.revision);
    }
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: custom(3, 3)})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.[0]).toMatchObject({id: "rule-1", condition: {formulaAnchor: {row: 3, col: 3}}});
    reload(runtime);
  } finally {runtime.dispose();}
});
it("rejects replacement formula anchors before clearing coverage or reserving an identity", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "dataValidation.apply", sheetId, definition: custom(1048576, 0)})).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(before.document()); expect(runtime.snapshot().revision).toBe(before.revision);
    const result = await runtime.execute({kind: "dataValidation.apply", sheetId, definition: custom(3, 3)});
    if (result.status !== "committed") throw new Error("Expected valid replacement");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.[0]).toMatchObject({id: "rule-1", condition: {formulaAnchor: {row: 3, col: 3}}});
    const after = runtime.snapshot().document();
    expect((await runtime.execute({kind: "dataValidation.apply", sheetId, sourceRuleId: "rule-1", definition: custom(1048576, 0)})).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(after);
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after); reload(runtime);
  } finally {runtime.dispose();}
});
