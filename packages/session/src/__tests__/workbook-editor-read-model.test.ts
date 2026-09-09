import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookEditorReadModel } from "../workbook-editor-read-model";
it("preserves exact editor text and colors a multi-area name only once", async () => {
  const session = createWorkbookSession({}, () => {}), sheetId = "sheet-1";
  await session.execute({kind: "name.setFormula", sheetId, name: "Areas", baseCell: {row: 0, col: 0},
    refersTo: "=(Sheet1!$A$1,Sheet1!$C$3)"});
  expect(getWorkbookEditorReadModel(session.snapshot())).toBeNull();
  session.beginEdit("  +Areas+B2");
  const before = session.snapshot(), model = getWorkbookEditorReadModel(before)!;
  expect(model.formulaAssist.refTextSegments.map(segment => segment.text).join("")).toBe("  +Areas+B2");
  expect(model.formulaAssist.refTextSegments.filter(segment => segment.color).map(segment => segment.text)).toEqual(["Areas", "B2"]);
  expect(Object.isFrozen(model.formulaAssist.refTextSegments)).toBe(true);
  session.setEditInput("plain text");
  expect(getWorkbookEditorReadModel(session.snapshot())?.formulaAssist.refTextSegments).toEqual([{text: "plain text"}]);
  expect(getWorkbookEditorReadModel(before)).toEqual(model);
  session.dispose();
});
it("keeps a budget-limited draft visible with uncolored text", () => {
  const session = createWorkbookSession({calculationLimits: {maxExpressionSteps: 4, maxCellReads: 10}}, () => {});
  session.beginEdit("=A1:B3");
  expect(getWorkbookEditorReadModel(session.snapshot())).toMatchObject({referencesStatus: "calculationLimit",
    formulaAssist: {refTextSegments: [{text: "=A1:B3"}]}});
  session.dispose();
});
