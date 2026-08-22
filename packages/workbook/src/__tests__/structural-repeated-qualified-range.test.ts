import { describe, expect, it } from "vitest";
import {
  formulaHasReferencesInvalidatedByStructuralEdit,
  formulaHasRangesPartiallyAffectedByStructuralEdit,
  rewriteFormulaReferencesForStructuralEdit,
  type StructuralEdit,
} from "../structural";

const insertDownAtE5: StructuralEdit = {
  axis: "row",
  kind: "insert",
  start: 4,
  count: 1,
  limit: 20,
  targetSheetId: "target",
  targetSheetName: "Target Sheet",
  orthogonalStart: 4,
  orthogonalEnd: 4,
};

const deleteUpAtE5: StructuralEdit = {
  ...insertDownAtE5,
  kind: "delete",
};

describe("structural repeated-qualified formula ranges", () => {
  it("expands quoted case-variant endpoints as one partial-lane range", () => {
    expect(rewriteFormulaReferencesForStructuralEdit(
      "=SUM('Target Sheet'!D5:'TARGET SHEET'!F7)",
      insertDownAtE5,
      "Observer",
    )).toBe("=SUM('Target Sheet'!D5:'TARGET SHEET'!F8)");
  });

  it("preserves reversed endpoint direction while expanding the range", () => {
    expect(rewriteFormulaReferencesForStructuralEdit(
      "=SUM('target sheet'!F7:'Target Sheet'!D5)",
      insertDownAtE5,
      "Observer",
    )).toBe("=SUM('target sheet'!F8:'Target Sheet'!D5)");
  });

  it.each([
    "=SUM('Target Sheet'!D5:Other!F7)",
    "=SUM(Other!D5:'Target Sheet'!F7)",
    "=SUM(D5:Other!F7)",
  ])("preserves a mixed-sheet range instead of rewriting one endpoint: %s", (formula) => {
    expect(rewriteFormulaReferencesForStructuralEdit(
      formula,
      insertDownAtE5,
      "Target Sheet",
    )).toBe(formula);
  });

  it.each([
    "=SUM('Target Sheet'!E20:'TARGET SHEET'!E19)",
    "=SUM('target sheet'!E19:'Target Sheet'!E20)",
  ])("detects case-variant repeated-qualified reversed ranges invalidated off-grid: %s", (formula) => {
    expect(formulaHasReferencesInvalidatedByStructuralEdit(
      formula,
      { ...insertDownAtE5, count: 2 },
      "Observer",
    )).toBe(true);
  });

  it("ignores pre-existing errors and mixed-sheet ranges that are not structurally invalidated", () => {
    expect(formulaHasReferencesInvalidatedByStructuralEdit(
      "=#REF!+SUM('Target Sheet'!E20:Other!E20)",
      insertDownAtE5,
      "Observer",
    )).toBe(false);
  });

  it.each([
    "=SUM('Target Sheet'!D5:F7)",
    "=SUM('Target Sheet'!D5:'TARGET SHEET'!F7)",
    "=SUM('target sheet'!F7:'Target Sheet'!D5)",
    "=SUM(D5:F7)",
  ])("detects a quoted/case/repeated/reversed range that partly crosses a delete lane: %s", (
    formula,
  ) => {
    expect(formulaHasRangesPartiallyAffectedByStructuralEdit(
      formula,
      deleteUpAtE5,
      "Target Sheet",
    )).toBe(true);
  });

  it.each([
    "=SUM('Target Sheet'!E5:E7)",
    "=SUM('Target Sheet'!D5:D7)",
    "=SUM('Target Sheet'!D1:F4)",
    "=#REF!",
    "=SUM('Target Sheet'!D5:Other!F7)",
  ])("allows exact, unaffected, pre-broken, or mixed-sheet delete references: %s", (
    formula,
  ) => {
    expect(formulaHasRangesPartiallyAffectedByStructuralEdit(
      formula,
      deleteUpAtE5,
      "Observer",
    )).toBe(false);
  });
});
