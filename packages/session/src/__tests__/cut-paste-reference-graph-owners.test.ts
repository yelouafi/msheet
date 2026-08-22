import { createPivotRangeSource } from "@msheet/workbook";
import { describe, expect, it } from "vitest";
import {
  createCutPasteReferenceHarness,
  CUT_PASTE_MOVE_SCOPES,
  CUT_TARGET_RANGE,
  expectMovedOwner,
  expectedMovedReference,
  type CutPasteMoveScope,
} from "./helpers/cut-paste-reference-graph-invariants";

function expectedSheetId(
  scope: CutPasteMoveScope,
  sourceSheetId: string,
  targetSheetId: string,
): string {
  return scope === "same-sheet" ? sourceSheetId : targetSheetId;
}

describe("contiguous Cut -> Paste All reference-graph owners", () => {
  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s rewrites differently-cased qualified cell and repeated range references",
    (scope) => {
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        expect(engine.setCellInput(sourceSheetId, 1, 1, "=inputs!A1"))
          .toEqual({ ok: true });
        expect(engine.setCellInput(
          sourceSheetId,
          2,
          7,
          "=inputs!A1+SUM('INPUTS'!A1:'inputs'!B2)",
        )).toEqual({ ok: true });
      });

      expect(harness.move()).toEqual({ ok: true });
      expect(harness.engine.getCellData(harness.targetSheetId, 4, 4)?.input)
        .toBe("=D4");
      const targetQualifier = scope === "same-sheet" ? "" : "Report!";
      expect(harness.engine.getCellData(harness.sourceSheetId, 2, 7)?.input)
        .toBe(`=${targetQualifier}D4+SUM(${targetQualifier}D4:E5)`);
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s rewrites moved formulas and formulas that depend on the source",
    (scope) => {
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        engine.setCellInput(sourceSheetId, 1, 1, "=A1*2");
        engine.setCellInput(sourceSheetId, 2, 7, "=B2");
      });

      expect(harness.move()).toEqual({ ok: true });
      expect(harness.engine.getCellData(harness.targetSheetId, 4, 4)?.input)
        .toBe("=D4*2");
      expect(harness.engine.getCellData(harness.sourceSheetId, 2, 7)?.input)
        .toBe(`=${expectedMovedReference(scope, "E5")}`);
      expect(harness.engine.getCellData(harness.sourceSheetId, 0, 0)).toBeUndefined();
      expect(harness.engine.getCellData(harness.sourceSheetId, 1, 1)).toBeUndefined();
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s rewrites range hyperlinks that target the moved source",
    (scope) => {
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        engine.setCellInput(sourceSheetId, 2, 7, "Jump");
        expect(engine.setCellHyperlink(sourceSheetId, 2, 7, {
          kind: "range",
          sheetId: sourceSheetId,
          range: {
            start: { row: 0, col: 0 },
            end: { row: 1, col: 1 },
          },
        })).toBe(true);
      });

      expect(harness.move()).toEqual({ ok: true });
      expect(harness.engine.getCellData(harness.sourceSheetId, 2, 7)?.hyperlink).toEqual({
        kind: "range",
        sheetId: expectedSheetId(
          scope,
          harness.sourceSheetId,
          harness.targetSheetId,
        ),
        range: CUT_TARGET_RANGE,
      });
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s retargets a rectangular named range that owns the moved source",
    (scope) => {
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        expect(engine.defineNamedRange("MovedBlock", {
          sheetId: sourceSheetId,
          start: { row: 0, col: 0 },
          end: { row: 1, col: 1 },
        })).toBe(true);
      });

      expect(harness.move()).toEqual({ ok: true });
      expect(harness.engine.getNamedRange("MovedBlock")).toMatchObject({
        sheetId: expectedSheetId(
          scope,
          harness.sourceSheetId,
          harness.targetSheetId,
        ),
        start: CUT_TARGET_RANGE.start,
        end: CUT_TARGET_RANGE.end,
      });
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s rewrites durable table calculated-column formulas",
    (scope) => {
      let tableId = "";
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        engine.setCellInput(sourceSheetId, 0, 6, "Label");
        engine.setCellInput(sourceSheetId, 0, 7, "Derived");
        engine.setCellInput(sourceSheetId, 1, 6, "One");
        engine.setCellInput(sourceSheetId, 2, 6, "Two");
        const table = engine.createTableFromRange(sourceSheetId, {
          topLeft: { row: 0, col: 6 },
          bottomRight: { row: 2, col: 7 },
        }, { name: "MoveDependents" });
        if (!table) throw new Error("Expected table fixture creation to succeed.");
        tableId = table.id;
        expect(engine.setCellInput(sourceSheetId, 1, 7, "=SUM($A$1:$B$2)"))
          .toEqual({ ok: true });
        expect(engine.getTable(tableId)?.columns[1]?.calculatedFormula)
          .toBe("=SUM($A$1:$B$2)");
      });

      const result = harness.move();
      expectMovedOwner(
        harness,
        result,
        () => harness.engine.getTable(tableId)?.columns[1]?.calculatedFormula,
        `=SUM(${expectedMovedReference(scope, "$D$4:$E$5")})`,
      );
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s rewrites durable table custom-total formulas",
    (scope) => {
      let tableId = "";
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        engine.setCellInput(sourceSheetId, 0, 6, "Label");
        engine.setCellInput(sourceSheetId, 0, 7, "Total");
        engine.setCellInput(sourceSheetId, 1, 6, "One");
        engine.setCellInput(sourceSheetId, 1, 7, "1");
        const table = engine.createTableFromRange(sourceSheetId, {
          topLeft: { row: 0, col: 6 },
          bottomRight: { row: 1, col: 7 },
        }, { name: "MoveTotals" });
        if (!table) throw new Error("Expected table fixture creation to succeed.");
        tableId = table.id;
        expect(engine.setTableTotalRow(tableId, true)).not.toBeNull();
        expect(engine.setTableColumnTotal(tableId, 1, "sum")).not.toBeNull();

        // Custom totals are durable but currently have no dedicated authoring
        // method. Seed that public document shape through the public snapshot
        // replacement boundary so the reference owner is still non-vacuous.
        const snapshot = engine.createDocumentSnapshot();
        snapshot.tables[tableId]!.columns[1]!.total = {
          function: "sum",
          customFormula: "=SUM(A1:B2)",
        };
        engine.replaceDocument(snapshot);
        expect(engine.getTable(tableId)?.columns[1]?.total?.customFormula)
          .toBe("=SUM(A1:B2)");
      });

      const result = harness.move();
      expectMovedOwner(
        harness,
        result,
        () => harness.engine.getTable(tableId)?.columns[1]?.total?.customFormula,
        `=SUM(${expectedMovedReference(scope, "D4:E5")})`,
      );
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s retargets Pivot range sources",
    (scope) => {
      const sourceId = `cut-move-pivot-${scope}`;
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        expect(engine.addPivotSource(createPivotRangeSource({
          id: sourceId,
          sheetId: sourceSheetId,
          range: {
            start: { row: 0, col: 0 },
            end: { row: 1, col: 1 },
          },
        }))).not.toBeNull();
      });

      const result = harness.move();
      expectMovedOwner(
        harness,
        result,
        () => {
          const source = harness.engine.getPivotSource(sourceId);
          return source?.kind === "range"
            ? { sheetId: source.sheetId, range: source.range }
            : null;
        },
        {
          sheetId: expectedSheetId(
            scope,
            harness.sourceSheetId,
            harness.targetSheetId,
          ),
          range: CUT_TARGET_RANGE,
        },
      );
    },
  );

  it.each(CUT_PASTE_MOVE_SCOPES)(
    "%s retargets every direct chart range reference",
    (scope) => {
      let objectId = "";
      const harness = createCutPasteReferenceHarness(scope, ({ engine, sourceSheetId }) => {
        const object = engine.createChartSheetObject(sourceSheetId, {
          anchor: { cell: { row: 6, col: 6 } },
          chart: {
            type: "bubble",
            titleOptions: {
              source: { sheetId: sourceSheetId, cell: { row: 0, col: 0 } },
            },
            axes: {
              primaryCategory: {
                title: { source: { sheetId: sourceSheetId, cell: { row: 0, col: 0 } } },
              },
              primaryValue: {
                title: { source: { sheetId: sourceSheetId, cell: { row: 0, col: 1 } } },
              },
              secondaryCategory: {
                title: { source: { sheetId: sourceSheetId, cell: { row: 1, col: 0 } } },
              },
              secondaryValue: {
                title: { source: { sheetId: sourceSheetId, cell: { row: 1, col: 1 } } },
              },
            },
            source: {
              kind: "range",
              orientation: "columns",
              sheetId: sourceSheetId,
              range: {
                start: { row: 0, col: 0 },
                end: { row: 1, col: 1 },
              },
            },
            categorySource: {
              sheetId: sourceSheetId,
              range: {
                start: { row: 0, col: 0 },
                end: { row: 1, col: 0 },
              },
            },
            series: [{
              nameSource: { sheetId: sourceSheetId, cell: { row: 0, col: 1 } },
              xValuesSource: {
                sheetId: sourceSheetId,
                range: {
                  start: { row: 0, col: 0 },
                  end: { row: 1, col: 0 },
                },
              },
              valuesSource: {
                sheetId: sourceSheetId,
                range: {
                  start: { row: 0, col: 1 },
                  end: { row: 1, col: 1 },
                },
              },
              bubbleSizeSource: {
                sheetId: sourceSheetId,
                range: {
                  start: { row: 0, col: 1 },
                  end: { row: 1, col: 1 },
                },
              },
            }],
          },
        });
        if (!object) throw new Error("Expected chart fixture creation to succeed.");
        objectId = object.id;
      });

      const movedSheetId = expectedSheetId(
        scope,
        harness.sourceSheetId,
        harness.targetSheetId,
      );
      const result = harness.move();
      expectMovedOwner(
        harness,
        result,
        () => {
          const chart = harness.engine.getSheetObject(objectId)?.chart;
          return {
            axes: chart?.axes,
            categorySource: chart?.categorySource,
            series: chart?.series,
            source: chart?.source,
            titleOptions: chart?.titleOptions,
          };
        },
        {
          axes: {
            primaryCategory: {
              title: { source: { sheetId: movedSheetId, cell: { row: 3, col: 3 } } },
            },
            primaryValue: {
              title: { source: { sheetId: movedSheetId, cell: { row: 3, col: 4 } } },
            },
            secondaryCategory: {
              title: { source: { sheetId: movedSheetId, cell: { row: 4, col: 3 } } },
            },
            secondaryValue: {
              title: { source: { sheetId: movedSheetId, cell: { row: 4, col: 4 } } },
            },
          },
          source: {
            kind: "range",
            orientation: "columns",
            sheetId: movedSheetId,
            range: CUT_TARGET_RANGE,
          },
          categorySource: {
            sheetId: movedSheetId,
            range: {
              start: { row: 3, col: 3 },
              end: { row: 4, col: 3 },
            },
          },
          series: [{
            nameSource: { sheetId: movedSheetId, cell: { row: 3, col: 4 } },
            xValuesSource: {
              sheetId: movedSheetId,
              range: {
                start: { row: 3, col: 3 },
                end: { row: 4, col: 3 },
              },
            },
            valuesSource: {
              sheetId: movedSheetId,
              range: {
                start: { row: 3, col: 4 },
                end: { row: 4, col: 4 },
              },
            },
            bubbleSizeSource: {
              sheetId: movedSheetId,
              range: {
                start: { row: 3, col: 4 },
                end: { row: 4, col: 4 },
              },
            },
          }],
          titleOptions: {
            source: { sheetId: movedSheetId, cell: { row: 3, col: 3 } },
          },
        },
      );
    },
  );
});
