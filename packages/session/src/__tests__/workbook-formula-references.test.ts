import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookFormulaReferencesReadModel } from "../workbook-formula-references";

it("reads captured drafts, including selected text, without changing session state", async () => {
  const session = createWorkbookSession({}, () => {});
  expect(getWorkbookFormulaReferencesReadModel(session.snapshot()).status).toBe("inactive");
  session.beginEdit("=A1:B3"); session.setEditSelection(1, 6);
  const before = session.snapshot(), model = getWorkbookFormulaReferencesReadModel(before);
  expect(model).toMatchObject({status: "available", refs: [{cells: [{row: 0, col: 0}, {row: 2, col: 1}]}]});
  expect(session.snapshot()).toBe(before);
  session.setEditInput("=C4");
  expect(getWorkbookFormulaReferencesReadModel(before)).toEqual(model);
  expect(getWorkbookFormulaReferencesReadModel(session.snapshot())).toMatchObject({refs: [{label: "C4"}]});
  session.setEditInput("1"); const pending = session.commitEdit();
  expect(getWorkbookFormulaReferencesReadModel(session.snapshot()).status).toBe("inactive");
  await pending; session.dispose();
});

it("reports exhausted highlight budgets while preserving the draft and allowing later reads", () => {
  const session = createWorkbookSession({calculationLimits: {maxExpressionSteps: 4}}, () => {});
  session.beginEdit("=A1:B3"); const before = session.snapshot();
  expect(getWorkbookFormulaReferencesReadModel(before)).toEqual({status: "calculationLimit"});
  expect(session.snapshot()).toBe(before);
  session.setEditInput("=A1");
  expect(getWorkbookFormulaReferencesReadModel(session.snapshot())).toMatchObject({status: "available", refs: [{label: "A1"}]});
  session.dispose();
});
