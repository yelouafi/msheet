import { describe, expect, it, vi } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import {
  createCutPasteReferenceHarness,
  CUT_PASTE_MOVE_SCOPES,
  CUT_TARGET_RANGE,
  expectedMovedReference,
  type CutPasteMoveScope,
} from "./helpers/cut-paste-reference-graph-invariants";

function movedSheetId(
  scope: CutPasteMoveScope,
  sourceSheetId: string,
  targetSheetId: string,
): string {
  return scope === "same-sheet" ? sourceSheetId : targetSheetId;
}

describe("contiguous Cut -> Paste All rule reference owners", () => {
  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s rewrites differently-cased qualified CF and DV formula ranges",
    (scope) => {
      let conditionalFormatId: string | null = null;
      let dataValidationId: string | null = null;
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        conditionalFormatId = engine.addConditionalFormatRule(sourceSheetId, {
          ranges: [{ start: { row: 2, col: 7 }, end: { row: 2, col: 7 } }],
          condition: {
            type: "formula",
            formula: "=SUM('inputs'!A1:'INPUTS'!B2)>0",
          },
          format: { bold: true },
        });
        dataValidationId = engine.addCustomFormulaDataValidationRule(sourceSheetId, {
          ranges: [{ start: { row: 2, col: 8 }, end: { row: 2, col: 8 } }],
          formula: "=SUM('INPUTS'!A1:'inputs'!B2)>0",
        });
      });

      expect(harness.move()).toEqual({ ok: true });
      const targetQualifier = scope === "same-sheet" ? "" : "Report!";
      expect(harness.engine.getSheet(harness.sourceSheetId)?.conditionalFormats
        ?.find((rule) => rule.id === conditionalFormatId)?.condition).toEqual({
          type: "formula",
          formula: `=SUM(${targetQualifier}D4:E5)>0`,
        });
      expect(harness.engine.getDataValidationRules(harness.sourceSheetId)
        .find((rule) => rule.id === dataValidationId)?.condition).toMatchObject({
          kind: "customFormula",
          formula: `=SUM(${targetQualifier}D4:E5)>0`,
        });
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s preserves worksheet-scoped names in moved cell and rule formulas",
    (scope) => {
      const harness = createCutPasteReferenceHarness(scope, ({
        engine,
        sourceSheetId,
      }) => {
        expect(engine.renameSheet(sourceSheetId, "Input Data")).toBe(true);
        expect(engine.setCellInput(sourceSheetId, 8, 8, "7")).toEqual({ ok: true });
        expect(engine.defineNamedRange("LocalRate", {
          sheetId: sourceSheetId,
          start: { row: 8, col: 8 },
          scope: { kind: "worksheet", sheetId: sourceSheetId },
        })).toBe(true);
        expect(engine.setCellInput(sourceSheetId, 0, 0, "=LocalRate"))
          .toEqual({ ok: true });
        expect(engine.addConditionalFormatRule(sourceSheetId, {
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          condition: { type: "formula", formula: "=LocalRate>0" },
          format: { bold: true },
        })).not.toBeNull();
        expect(engine.addCustomFormulaDataValidationRule(sourceSheetId, {
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          formula: "=LocalRate>0",
        })).not.toBeNull();
      });

      expect(harness.move()).toEqual({ ok: true });
      const qualifier = scope === "cross-sheet" ? "'Input Data'!" : "";
      expect(harness.engine.getCellData(harness.targetSheetId, 3, 3)).toMatchObject({
        input: `=${qualifier}LocalRate`,
        value: { kind: "number", value: 7 },
      });
      expect(harness.engine.getSheet(harness.targetSheetId)?.conditionalFormats)
        .toEqual(expect.arrayContaining([
          expect.objectContaining({
            condition: {
              type: "formula",
              formula: `=${qualifier}LocalRate>0`,
            },
            ranges: [{ start: { row: 3, col: 3 }, end: { row: 3, col: 3 } }],
          }),
        ]));
      expect(harness.engine.getDataValidationRules(harness.targetSheetId))
        .toEqual(expect.arrayContaining([
          expect.objectContaining({
            condition: expect.objectContaining({
              kind: "customFormula",
              formula: `=${qualifier}LocalRate>0`,
            }),
            ranges: [{ start: { row: 3, col: 3 }, end: { row: 3, col: 3 } }],
          }),
        ]));
    },
  );

  it.each(["cell", "conditional-format", "data-validation"] as const)(
    "rejects an unqualifiable workbook-name shadow in a moved %s formula atomically",
    (owner) => {
      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
      const targetSheetId = engine.addSheet();
      expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
      expect(engine.setCellInput(sourceSheetId, 8, 0, "7")).toEqual({ ok: true });
      expect(engine.defineNamedRange("Rate", {
        sheetId: sourceSheetId,
        start: { row: 8, col: 0 },
        scope: { kind: "workbook" },
      })).toBe(true);
      expect(engine.setCellInput(targetSheetId, 8, 0, "99"))
        .toEqual({ ok: true });
      expect(engine.defineNamedRange("Rate", {
        sheetId: targetSheetId,
        start: { row: 8, col: 0 },
        scope: { kind: "worksheet", sheetId: targetSheetId },
      })).toBe(true);
      expect(engine.setCellInput(sourceSheetId, 0, 0, owner === "cell" ? "=Rate" : "1"))
        .toEqual({ ok: true });
      if (owner === "conditional-format") {
        expect(engine.addConditionalFormatRule(sourceSheetId, {
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          condition: { type: "formula", formula: "=Rate>0" },
          format: { bold: true },
        })).not.toBeNull();
      }
      if (owner === "data-validation") {
        expect(engine.addCustomFormulaDataValidationRule(sourceSheetId, {
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          formula: "=Rate>0",
        })).not.toBeNull();
      }
      const session = new SpreadsheetSession(engine);
      session.sheets.setActiveSheet(sourceSheetId);
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.cut();
      session.sheets.setActiveSheet(targetSheetId);
      session.selection.setActiveCell({ row: 3, col: 3 });
      const documentBefore = engine.createDocumentSnapshot();
      const revisionBefore = engine.getRuntimeRevision();
      const historyBefore = session.getState().undoStack;
      const clipboardBefore = session.clipboard.getPayload();
      const listener = vi.fn();
      const unsubscribe = engine.subscribe(listener);

      expect(session.clipboard.paste()).toMatchObject({
        ok: false,
        error: {
          code: "nameScopeConflict",
          owner: { kind: "namedRange", sheetId: sourceSheetId, id: "RATE" },
        },
      });

      unsubscribe();
      expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
      expect(engine.getRuntimeRevision()).toBe(revisionBefore);
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input)
        .toBe(owner === "cell" ? "=Rate" : "1");
      expect(engine.getCellData(targetSheetId, 3, 3)).toBeUndefined();
      expect(session.getState().undoStack).toBe(historyBefore);
      expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
      expect(listener).not.toHaveBeenCalled();
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s rewrites conditional-format formulas that depend on the source",
    (scope) => {
      let ruleId: string | null = null;
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        ruleId = engine.addConditionalFormatRule(sourceSheetId, {
          ranges: [{ start: { row: 2, col: 7 }, end: { row: 2, col: 7 } }],
          condition: { type: "formula", formula: "=SUM(A1:B2)>0" },
          format: { bgColor: "#abcdef" },
        });
      });

      expect(harness.move()).toEqual({ ok: true });
      const rule = harness.engine.getState().sheets[harness.sourceSheetId]
        ?.conditionalFormats?.find((candidate) => candidate.id === ruleId);
      expect(rule?.condition).toEqual({
        type: "formula",
        formula: `=SUM(${expectedMovedReference(scope, "D4:E5")})>0`,
      });
      expect(rule?.ranges).toEqual([
        { start: { row: 2, col: 7 }, end: { row: 2, col: 7 } },
      ]);
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s rewrites custom data-validation formulas that depend on the source",
    (scope) => {
      let ruleId: string | null = null;
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        ruleId = engine.addCustomFormulaDataValidationRule(sourceSheetId, {
          ranges: [{ start: { row: 2, col: 7 }, end: { row: 2, col: 7 } }],
          formula: "=SUM(A1:B2)>0",
          allowBlank: true,
        });
      });

      expect(harness.move()).toEqual({ ok: true });
      const rule = harness.engine.getDataValidationRules(harness.sourceSheetId)
        .find((candidate) => candidate.id === ruleId);
      expect(rule?.condition).toMatchObject({
        kind: "customFormula",
        formula: `=SUM(${expectedMovedReference(scope, "D4:E5")})>0`,
      });
      expect(rule?.ranges).toEqual([
        { start: { row: 2, col: 7 }, end: { row: 2, col: 7 } },
      ]);
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s retargets data-validation range-list sources",
    (scope) => {
      let ruleId: string | null = null;
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        ruleId = engine.addListDataValidationRule(sourceSheetId, {
          ranges: [{ start: { row: 2, col: 7 }, end: { row: 2, col: 7 } }],
          source: {
            kind: "range",
            sheetId: sourceSheetId,
            range: {
              start: { row: 0, col: 0 },
              end: { row: 1, col: 1 },
            },
          },
          allowBlank: true,
        });
      });

      expect(harness.move()).toEqual({ ok: true });
      const rule = harness.engine.getDataValidationRules(harness.sourceSheetId)
        .find((candidate) => candidate.id === ruleId);
      expect(rule?.condition).toMatchObject({
        kind: "list",
        source: {
          kind: "range",
          sheetId: movedSheetId(
            scope,
            harness.sourceSheetId,
            harness.targetSheetId,
          ),
          range: CUT_TARGET_RANGE,
        },
      });
    },
  );
});

describe("contiguous Cut -> Paste All document transaction and history", () => {
  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s publishes the move as exactly one runtime revision",
    (scope) => {
      const harness = createCutPasteReferenceHarness(scope);
      const revisionBefore = harness.engine.getRuntimeRevision();

      expect(harness.move()).toEqual({ ok: true });
      expect(harness.engine.getRuntimeRevision()).toBe(revisionBefore + 1);
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s records one exact snapshot and restores it through undo and redo",
    (scope) => {
      const harness = createCutPasteReferenceHarness(scope);
      const revisionBefore = harness.engine.getRuntimeRevision();
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 0,
        undoStack: [],
        redoStack: [],
      });

      expect(harness.move()).toEqual({ ok: true });
      const movedDocument = harness.engine.createDocumentSnapshot();
      const revisionAfterMove = harness.engine.getRuntimeRevision();
      const entry = harness.session.getState().undoStack[0];
      expect(entry).toMatchObject({
        kind: "snapshot",
        before: expect.any(Object),
        after: expect.any(Object),
      });
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 1,
        undoStack: [entry],
        redoStack: [],
      });

      harness.session.undo();
      expect(harness.engine.createDocumentSnapshot()).toEqual(harness.baselineDocument);
      expect(harness.engine.getRuntimeRevision()).toBe(revisionAfterMove + 1);
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 2,
        undoStack: [],
        redoStack: [entry],
      });

      harness.session.redo();
      expect(harness.engine.createDocumentSnapshot()).toEqual(movedDocument);
      expect(harness.engine.getRuntimeRevision()).toBe(revisionAfterMove + 2);
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 3,
        undoStack: [entry],
        redoStack: [],
      });
      expect(revisionAfterMove).toBeGreaterThan(revisionBefore);
    },
  );
});
