import {
  createPivotRangeSource,
  type SpreadsheetEngine,
} from "@msheet/workbook";
import { describe, expect, it, vi } from "vitest";
import {
  createCutPasteReferenceHarness,
  CUT_PASTE_MOVE_SCOPES,
} from "./helpers/cut-paste-reference-graph-invariants";

function expectExplicitAtomicGuard(
  harness: ReturnType<typeof createCutPasteReferenceHarness>,
  code?: string,
): void {
  const revisionBefore = harness.engine.getRuntimeRevision();
  const historyBefore = {
    head: harness.session.getState().historyHeadVersion,
    undo: [...harness.session.getState().undoStack],
    redo: [...harness.session.getState().redoStack],
  };
  const subscriber = vi.fn();
  const unsubscribe = harness.engine.subscribe(subscriber);
  const result = harness.move();
  unsubscribe();
  expect(result).toMatchObject({
    ok: false,
    error: { code: code ?? expect.any(String) },
  });
  expect(harness.engine.createDocumentSnapshot()).toEqual(harness.baselineDocument);
  expect(harness.engine.getRuntimeRevision()).toBe(revisionBefore);
  expect(subscriber).not.toHaveBeenCalled();
  expect(harness.session.getState()).toMatchObject({
    historyHeadVersion: historyBefore.head,
    undoStack: historyBefore.undo,
    redoStack: historyBefore.redo,
  });
  expect(harness.session.clipboard.getPayload()?.clipboardMode).toBe("cut");
}

type PartialOwnerFixture = {
  name: string;
  setup(engine: SpreadsheetEngine, sourceSheetId: string): void;
};

const PARTIAL_OWNER_FIXTURES: readonly PartialOwnerFixture[] = [
  {
    name: "cell formula range token",
    setup: (engine, sheetId) => {
      engine.setCellInput(sheetId, 2, 7, "=SUM(A1:C2)");
    },
  },
  {
    name: "repeated-qualified cell formula reference range",
    setup: (engine, sheetId) => {
      engine.setCellInput(sheetId, 2, 7, "=Inputs!A1:Inputs!C2");
    },
  },
  {
    name: "range hyperlink target",
    setup: (engine, sheetId) => {
      engine.setCellInput(sheetId, 2, 7, "Jump");
      expect(engine.setCellHyperlink(sheetId, 2, 7, {
        kind: "range",
        sheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 1, col: 2 } },
      })).toBe(true);
    },
  },
  {
    name: "rectangular named range",
    setup: (engine, sheetId) => {
      expect(engine.defineNamedRange("PartialBlock", {
        sheetId,
        start: { row: 0, col: 0 },
        end: { row: 1, col: 2 },
      })).toBe(true);
    },
  },
  {
    name: "general defined-name formula range token",
    setup: (engine, sheetId) => {
      const snapshot = engine.createDocumentSnapshot();
      snapshot.namedRanges.PartialFormula = {
        name: "PartialFormula",
        sheetId,
        start: { row: 8, col: 8 },
        end: { row: 8, col: 8 },
        refersTo: "=SUM(A1:C2)",
        baseCell: { row: 8, col: 8 },
      };
      engine.replaceDocument(snapshot);
    },
  },
  {
    name: "pivot-backed named result range",
    setup: (engine, sheetId) => {
      const snapshot = engine.createDocumentSnapshot();
      snapshot.namedRanges.PivotResult = {
        name: "PivotResult",
        sheetId,
        start: { row: 0, col: 0 },
        end: { row: 1, col: 2 },
        source: { kind: "pivotTableResult", pivotTableId: "pivot-table" },
      };
      engine.replaceDocument(snapshot);
    },
  },
  {
    name: "conditional-format formula range token",
    setup: (engine, sheetId) => {
      expect(engine.addConditionalFormatRule(sheetId, {
        ranges: [{ start: { row: 2, col: 7 }, end: { row: 2, col: 7 } }],
        condition: { type: "formula", formula: "=SUM(A1:C2)>0" },
        format: { bold: true },
      })).not.toBeNull();
    },
  },
  {
    name: "data-validation formula range token",
    setup: (engine, sheetId) => {
      expect(engine.addCustomFormulaDataValidationRule(sheetId, {
        ranges: [{ start: { row: 2, col: 7 }, end: { row: 2, col: 7 } }],
        formula: "=SUM(A1:C2)>0",
      })).not.toBeNull();
    },
  },
  {
    name: "data-validation list range",
    setup: (engine, sheetId) => {
      expect(engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 2, col: 7 }, end: { row: 2, col: 7 } }],
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 1, col: 2 } },
        },
      })).not.toBeNull();
    },
  },
  {
    name: "table calculated-column formula range token",
    setup: (engine, sheetId) => {
      engine.setCellInput(sheetId, 0, 6, "Label");
      engine.setCellInput(sheetId, 0, 7, "Derived");
      engine.setCellInput(sheetId, 1, 6, "One");
      const table = engine.createTableFromRange(sheetId, {
        topLeft: { row: 0, col: 6 },
        bottomRight: { row: 2, col: 7 },
      });
      if (!table) throw new Error("Expected table fixture creation to succeed.");
      expect(engine.setCellInput(sheetId, 1, 7, "=SUM(A1:C2)"))
        .toEqual({ ok: true });
    },
  },
  {
    name: "table custom-total formula range token",
    setup: (engine, sheetId) => {
      engine.setCellInput(sheetId, 0, 6, "Label");
      engine.setCellInput(sheetId, 0, 7, "Total");
      engine.setCellInput(sheetId, 1, 6, "One");
      engine.setCellInput(sheetId, 1, 7, "1");
      const table = engine.createTableFromRange(sheetId, {
        topLeft: { row: 0, col: 6 },
        bottomRight: { row: 1, col: 7 },
      });
      if (!table) throw new Error("Expected table fixture creation to succeed.");
      const snapshot = engine.createDocumentSnapshot();
      snapshot.tables[table.id]!.columns[1]!.total = {
        function: "sum",
        customFormula: "=SUM(A1:C2)",
      };
      engine.replaceDocument(snapshot);
    },
  },
  {
    name: "Pivot range source",
    setup: (engine, sheetId) => {
      engine.setCellInput(sheetId, 0, 2, "Extra");
      engine.setCellInput(sheetId, 1, 2, "50");
      expect(engine.addPivotSource(createPivotRangeSource({
        id: "partial-source",
        sheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 1, col: 2 } },
      }))).not.toBeNull();
    },
  },
  {
    name: "chart range source",
    setup: (engine, sheetId) => {
      expect(engine.createChartSheetObject(sheetId, {
        anchor: { cell: { row: 6, col: 6 } },
        chart: {
          type: "column",
          source: {
            kind: "range",
            orientation: "columns",
            sheetId,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 2 } },
          },
        },
      })).not.toBeNull();
    },
  },
];

describe("contiguous Cut -> Paste All partial-owner guards", () => {
  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s ignores a partial cell reference in a destination cell that Paste All overwrites",
    (scope) => {
      const harness = createCutPasteReferenceHarness(scope, ({
        engine,
        targetSheetId,
      }) => {
        expect(engine.setCellInput(
          targetSheetId,
          3,
          3,
          scope === "same-sheet"
            ? "=SUM(A1:C2)"
            : "=SUM(Inputs!A1:C2)",
        )).toEqual({ ok: true });
      });

      expect(harness.move()).toEqual({ ok: true });
      expect(harness.engine.getCellData(harness.targetSheetId, 3, 3)?.input)
        .toBe("10");
      expect(harness.engine.getCellData(harness.sourceSheetId, 0, 0))
        .toBeUndefined();
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES.flatMap((scope) => (
    ["conditional-format", "data-validation"] as const
  ).map((ownerKind) => ({ ownerKind, scope }))))(
    "$scope ignores a partial reference in a fully overwritten destination $ownerKind owner",
    ({ ownerKind, scope }) => {
      let ownerId: string | null = null;
      const harness = createCutPasteReferenceHarness(scope, ({
        engine,
        targetSheetId,
      }) => {
        const formula = scope === "same-sheet"
          ? "=SUM(A1:C2)>0"
          : "=SUM(Inputs!A1:C2)>0";
        ownerId = ownerKind === "conditional-format"
          ? engine.addConditionalFormatRule(targetSheetId, {
              ranges: [{ start: { row: 3, col: 3 }, end: { row: 4, col: 4 } }],
              condition: { type: "formula", formula },
              format: { bold: true },
            })
          : engine.addCustomFormulaDataValidationRule(targetSheetId, {
              ranges: [{ start: { row: 3, col: 3 }, end: { row: 4, col: 4 } }],
              formula,
            });
      });
      expect(ownerId).not.toBeNull();

      expect(harness.move()).toEqual({ ok: true });
      expect(harness.engine.getSheet(harness.targetSheetId)?.conditionalFormats
        ?.some((rule) => rule.id === ownerId) ?? false).toBe(false);
      expect(harness.engine.getDataValidationRules(harness.targetSheetId)
        .some((rule) => rule.id === ownerId)).toBe(false);
    },
  );

  it.each([
    {
      name: "multi-range owner with an outside survivor",
      ranges: [
        { start: { row: 3, col: 3 }, end: { row: 3, col: 3 } },
        { start: { row: 7, col: 7 }, end: { row: 7, col: 7 } },
      ],
    },
    {
      name: "partially covered destination owner",
      ranges: [{ start: { row: 3, col: 3 }, end: { row: 3, col: 5 } }],
    },
    {
      name: "destination owner that overlaps the source",
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 1, col: 1 } }],
    },
  ].flatMap((fixture) => (
    ["conditional-format", "data-validation"] as const
  ).map((ownerKind) => ({ ...fixture, ownerKind }))))(
    "keeps the partial guard for a destination $ownerKind $name",
    ({ ownerKind, ranges }) => {
      const overlapsSource = ranges[0]?.start.row === 0;
      const harness = createCutPasteReferenceHarness(
        "same-sheet",
        ({ engine, targetSheetId }) => {
          const ownerId = ownerKind === "conditional-format"
            ? engine.addConditionalFormatRule(targetSheetId, {
                ranges,
                condition: { type: "formula", formula: "=SUM(A1:C2)>0" },
                format: { bold: true },
              })
            : engine.addCustomFormulaDataValidationRule(targetSheetId, {
                ranges,
                formula: "=SUM(A1:C2)>0",
              });
          expect(ownerId).not.toBeNull();
        },
      );
      if (overlapsSource) {
        harness.move = () => {
          harness.session.sheets.setActiveSheet(harness.sourceSheetId);
          harness.session.selection.setRange(
            { row: 0, col: 0 },
            { row: 1, col: 1 },
          );
          harness.session.clipboard.cut();
          harness.session.selection.setActiveCell({ row: 0, col: 1 });
          return harness.session.clipboard.paste();
        };
      }

      expectExplicitAtomicGuard(harness, "partialReferenceIntersection");
    },
  );

  for (const fixture of PARTIAL_OWNER_FIXTURES) {
    it.each(CUT_PASTE_MOVE_SCOPES)(
      `%s rejects a partially intersecting ${fixture.name} atomically`,
      (scope) => {
        const harness = createCutPasteReferenceHarness(
          scope,
          ({ engine, sourceSheetId }) => fixture.setup(engine, sourceSheetId),
        );

        expectExplicitAtomicGuard(harness, "partialReferenceIntersection");
      },
    );
  }

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s rejects a source that only partially covers a table",
    (scope) => {
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        engine.setCellInput(sourceSheetId, 0, 2, "Extra");
        engine.setCellInput(sourceSheetId, 1, 2, "50");
        engine.setCellInput(sourceSheetId, 2, 0, "60");
        engine.setCellInput(sourceSheetId, 2, 1, "70");
        engine.setCellInput(sourceSheetId, 2, 2, "80");
        const table = engine.createTableFromRange(sourceSheetId, {
          topLeft: { row: 0, col: 0 },
          bottomRight: { row: 2, col: 2 },
        }, { name: "PartiallyCutTable" });
        if (!table) throw new Error("Expected partial table fixture creation to succeed.");
        expect(engine.setFilterTargetColumnCriterion(
          { kind: "table", sheetId: sourceSheetId, tableId: table.id },
          0,
          { type: "equals", value: "30" },
        )).toBe(true);
        expect(engine.getTable(table.id)?.filter?.criteria[0]).toEqual({
          type: "equals",
          value: "30",
        });
      });

      expectExplicitAtomicGuard(harness);
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s rejects a source that only partially covers a worksheet range filter",
    (scope) => {
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        engine.setCellInput(sourceSheetId, 0, 2, "Extra");
        engine.setCellInput(sourceSheetId, 1, 2, "50");
        engine.setCellInput(sourceSheetId, 2, 0, "60");
        engine.setCellInput(sourceSheetId, 2, 1, "70");
        engine.setCellInput(sourceSheetId, 2, 2, "80");
        expect(engine.applyRangeFilter(sourceSheetId, {
          topLeft: { row: 0, col: 0 },
          bottomRight: { row: 2, col: 2 },
        }, {
          0: { type: "equals", value: "30" },
        })).toBe(true);
        expect(engine.getState().sheets[sourceSheetId]?.filters).toMatchObject({
          criteria: { 0: { type: "equals", value: "30" } },
        });
      });

      expectExplicitAtomicGuard(harness);
    },
  );
});
