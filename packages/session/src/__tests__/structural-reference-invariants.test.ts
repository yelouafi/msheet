import { ErrorType } from "@msheet/core/errors";
import { describe, expect, it } from "vitest";
import {
  createSheetRenameReferenceScenario,
  createStructuralInvalidationScenario,
  createStructuralTranslationScenario,
  STRUCTURAL_AXES,
} from "./helpers/structural-reference-invariants";

describe("structural reference invariants", () => {
  it.each(STRUCTURAL_AXES)(
    "%s insertion and inverse deletion transform every supported reference exactly",
    (axis) => {
      const scenario = createStructuralTranslationScenario(axis);
      const { baseline, capture, expectedShifted, session } = scenario;

      expect(scenario.insertLane()).toBe(true);
      expect(capture()).toEqual(expectedShifted);
      session.undo();
      expect(capture()).toEqual(baseline);
      session.redo();
      expect(capture()).toEqual(expectedShifted);

      expect(scenario.deleteInsertedLane()).toBe(true);
      expect(capture()).toEqual(baseline);
      session.undo();
      expect(capture()).toEqual(expectedShifted);
      session.redo();
      expect(capture()).toEqual(baseline);
    },
  );

  it.each(STRUCTURAL_AXES)(
    "%s deletion invalidates fully removed references without rebinding",
    (axis) => {
      const scenario = createStructuralInvalidationScenario(axis);
      const { baseline, capture, engine, session, sheetId } = scenario;

      expect(scenario.deleteTarget()).toBe(true);
      const invalidated = capture();
      expect(invalidated.formula).toBe("=SUM(#REF!)");
      expect(invalidated.namedRange).toMatchObject({
        referenceError: ErrorType.REF,
        sheetId,
      });
      expect(invalidated.conditionalFormat).toMatchObject({
        condition: { type: "formula", formula: "=SUM(#REF!)>0" },
      });
      expect(invalidated.dataValidation).toMatchObject({
        condition: {
          kind: "list",
          source: { broken: { code: "deletedRange" }, kind: "range", sheetId },
        },
      });
      expect(invalidated.merges).toEqual([]);
      expect(engine.getNamedRange("Tracked")?.referenceError).toBe(ErrorType.REF);

      session.undo();
      expect(capture()).toEqual(baseline);
      session.redo();
      expect(capture()).toEqual(invalidated);
    },
  );

  it("renames every supported sheet-qualified reference with history", () => {
    const scenario = createSheetRenameReferenceScenario();
    const { baseline, capture, expectedRenamed, session } = scenario;

    expect(scenario.rename()).toBe(true);
    expect(capture()).toEqual(expectedRenamed);
    session.undo();
    expect(capture()).toEqual(baseline);
    session.redo();
    expect(capture()).toEqual(expectedRenamed);
  });
});
