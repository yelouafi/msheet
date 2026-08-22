import { describe, expect, expectTypeOf, it } from "vitest";
import type {
  ChartRangeReference,
  ChartSheetObjectSpec,
  ConditionalFormatRule,
  DataValidationRule,
  SheetObject,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import {
  preflightWorkbookReferenceMove,
  rewriteWorkbookCellReferenceFieldsForMove,
  rewriteWorkbookConditionalFormatRuleFormulasForMove,
  rewriteWorkbookDataValidationRuleReferencesForMove,
  rewriteWorkbookReferencesForMove,
  type SpreadsheetDocumentState,
  type WorkbookDocument,
  type WorkbookRangeMutationOperation,
  type WorkbookReferenceMoveError,
  type WorkbookReferenceMoveInput,
  WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY,
  WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY,
} from "../index";

function worksheet(id: string, name: string): Worksheet {
  return {
    id,
    name,
    cells: {},
    borderEdges: {},
    merges: {},
    columnWidths: {},
    rowHeights: {},
  };
}

function document(): SpreadsheetDocumentState {
  return {
    sheets: {
      source: worksheet("source", "Source"),
      target: worksheet("target", "Target"),
      refs: worksheet("refs", "Refs"),
    },
    sheetOrder: ["source", "target", "refs"],
    namedRanges: {},
    tables: {},
    pivotSources: {},
    pivotTables: {},
    sheetObjects: {},
    config: { rows: 100, cols: 50 },
  };
}

const move: WorkbookReferenceMoveInput = {
  sourceSheetId: "source",
  targetSheetId: "target",
  sourceRange: {
    start: { row: 0, col: 0 },
    end: { row: 1, col: 1 },
  },
  targetStart: { row: 4, col: 3 },
};

describe("Workbook reference move", () => {
  it("keeps the top-level reference-move policy exhaustive and fail-closed", () => {
    expectTypeOf<keyof typeof WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY>()
      .toEqualTypeOf<keyof Worksheet>();
    expectTypeOf<keyof typeof WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY>()
      .toEqualTypeOf<keyof WorkbookDocument>();
    expectTypeOf<
      keyof typeof WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY.tables.operations
    >().toEqualTypeOf<WorkbookRangeMutationOperation>();

    expect(WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY.cells.operations.referenceMove)
      .toBe("rewrite");
    expect(WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY.merges.operations.referenceMove)
      .toBe("guard");
    expect(WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY.filters.operations.referenceMove)
      .toBe("guard");
    expect(WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY.tables.operations.referenceMove)
      .toBe("rewrite-with-guard");
    expect(WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY.pivotTables.operations.referenceMove)
      .toBe("exclude");
    expect(WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY.sheetObjects.operations.referenceMove)
      .toBe("rewrite");
  });

  it.each([
    {
      code: "tableIntersection" as const,
      prepare: (state: SpreadsheetDocumentState) => {
        state.tables.table = {
          id: "table",
          name: "Table1",
          sheetId: "source",
          range: {
            start: { row: 1, col: 1 },
            end: { row: 3, col: 3 },
          },
          hasHeaders: true,
          columns: [],
        };
      },
    },
    {
      code: "rangeFilterIntersection" as const,
      prepare: (state: SpreadsheetDocumentState) => {
        state.sheets.source!.filters = {
          range: {
            start: { row: 0, col: 1 },
            end: { row: 5, col: 2 },
          },
          criteria: {},
        };
      },
    },
    {
      code: "mergeIntersection" as const,
      prepare: (state: SpreadsheetDocumentState) => {
        state.sheets.source!.merges["0,1"] = {
          start: { row: 0, col: 1 },
          end: { row: 0, col: 2 },
        };
      },
    },
  ])("rejects $code before mutating the detached document", ({ code, prepare }) => {
    const state = document();
    state.sheets.refs!.cells["0,0"] = {
      input: "=Source!A1",
      value: null,
    };
    prepare(state);
    const before = JSON.stringify(state);

    const preflight = preflightWorkbookReferenceMove(state, move);
    expect(preflight).toMatchObject({ ok: false, error: { code } });
    const rewritten = rewriteWorkbookReferencesForMove(state, move);
    expect(rewritten).toMatchObject({ ok: false, error: { code } });
    expect(JSON.stringify(state)).toBe(before);
  });

  const partialChartRange: ChartRangeReference = {
    sheetId: "source",
    range: {
      start: { row: 0, col: 0 },
      end: { row: 1, col: 2 },
    },
  };
  const partialChartReferenceFixtures: ReadonlyArray<{
    id: string;
    prepare(chart: ChartSheetObjectSpec): void;
  }> = [
    {
      id: "source",
      prepare: (chart) => {
        chart.source = {
          kind: "range",
          orientation: "columns",
          ...partialChartRange,
        };
      },
    },
    {
      id: "categorySource",
      prepare: (chart) => {
        chart.categorySource = partialChartRange;
      },
    },
    {
      id: "series[0].valuesSource",
      prepare: (chart) => {
        chart.series = [{ valuesSource: partialChartRange }];
      },
    },
    {
      id: "series[0].xValuesSource",
      prepare: (chart) => {
        chart.series = [{ xValuesSource: partialChartRange }];
      },
    },
    {
      id: "series[0].bubbleSizeSource",
      prepare: (chart) => {
        chart.series = [{ bubbleSizeSource: partialChartRange }];
      },
    },
  ];

  it.each([
    { scope: "same-sheet", input: { ...move, targetSheetId: "source" } },
    { scope: "cross-sheet", input: move },
  ].flatMap(({ scope, input }) => partialChartReferenceFixtures.map(
    (fixture) => ({ ...fixture, scope, input }),
  )))(
    "rejects a partial chart $id during a $scope move without mutation",
    ({ id, input, prepare }) => {
      const state = document();
      const chart: ChartSheetObjectSpec = { type: "bubble" };
      prepare(chart);
      state.sheetObjects.chart = {
        id: "chart",
        kind: "chart",
        name: "Partial chart owner",
        sheetId: "refs",
        anchor: {
          cell: { row: 10, col: 10 },
          offsetX: 0,
          offsetY: 0,
          width: 300,
          height: 200,
        },
        zIndex: 0,
        chart,
      };
      const before = JSON.stringify(state);

      expect(preflightWorkbookReferenceMove(state, input)).toEqual({
        ok: false,
        error: {
          code: "partialReferenceIntersection",
          message: "Cut cannot safely split the partially intersecting chart range reference.",
          owner: {
            kind: "partialReference",
            sheetId: "refs",
            id: `chart:${id}`,
          },
        },
      });
      expect(rewriteWorkbookReferencesForMove(state, input)).toMatchObject({
        ok: false,
        error: {
          code: "partialReferenceIntersection",
          owner: { id: `chart:${id}` },
        },
      });
      expect(JSON.stringify(state)).toBe(before);
    },
  );

  it("reports missing sheets through the typed guard result", () => {
    const state = document();
    const result = preflightWorkbookReferenceMove(state, {
      ...move,
      sourceSheetId: "missing",
    });
    expect(result).toEqual({
      ok: false,
      error: {
        code: "missingSourceSheet",
        message: "The cut source worksheet no longer exists.",
      },
    });
    if (!result.ok) {
      expectTypeOf(result.error).toEqualTypeOf<WorkbookReferenceMoveError>();
    }
  });

  it("rewrites the durable reference graph while keeping disjoint refs and anchors fixed", () => {
    const state = document();
    state.sheets.refs!.cells = {
      "0,0": {
        input: "=Source!A1+Source!C1",
        value: null,
        hyperlink: {
          kind: "range",
          sheetId: "source",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 1, col: 1 },
          },
        },
      },
      "1,0": { input: "=Source!B2", value: null },
    };
    state.sheets.refs!.conditionalFormats = [{
      id: "cf",
      ranges: [{ start: { row: 5, col: 5 }, end: { row: 5, col: 5 } }],
      priority: 0,
      condition: { type: "formula", formula: "=Source!A1" },
      format: { bold: true },
    }];
    state.sheets.refs!.dataValidationRules = [
      {
        id: "dv-formula",
        ranges: [{ start: { row: 6, col: 5 }, end: { row: 6, col: 5 } }],
        condition: {
          kind: "number",
          mode: "decimal",
          operator: "greaterThan",
          operand: { kind: "formula", formula: "=Source!B2" },
        },
        invalidBehavior: "reject",
        allowBlank: true,
      },
      {
        id: "dv-list",
        ranges: [{ start: { row: 7, col: 5 }, end: { row: 7, col: 5 } }],
        condition: {
          kind: "list",
          source: {
            kind: "range",
            sheetId: "source",
            range: {
              start: { row: 0, col: 0 },
              end: { row: 1, col: 1 },
            },
          },
        },
        invalidBehavior: "reject",
        allowBlank: true,
      },
    ];

    state.namedRanges = {
      moved: {
        name: "Moved",
        sheetId: "source",
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
        scope: { kind: "worksheet", sheetId: "source" },
      },
      disjoint: {
        name: "Disjoint",
        sheetId: "source",
        start: { row: 0, col: 2 },
        end: { row: 0, col: 3 },
      },
      formula: {
        name: "FormulaName",
        sheetId: "refs",
        start: { row: 9, col: 9 },
        end: { row: 9, col: 9 },
        baseCell: { row: 9, col: 9 },
        scope: { kind: "workbook" },
        refersTo: "=Source!A1",
      },
      pivotResult: {
        name: "PivotResult",
        sheetId: "source",
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
        source: { kind: "pivotTableResult", pivotTableId: "pivot-table" },
      },
    };

    const table: SpreadsheetTable = {
      id: "table",
      name: "Table1",
      sheetId: "refs",
      range: {
        start: { row: 10, col: 10 },
        end: { row: 12, col: 11 },
      },
      hasHeaders: true,
      columns: [{
        id: "column",
        name: "Amount",
        index: 0,
        calculatedFormula: "=Source!A1",
        total: { function: "sum", customFormula: "=Source!B2" },
      }],
    };
    state.tables.table = table;
    state.pivotSources.range = {
      id: "range",
      kind: "range",
      revision: 1,
      sheetId: "source",
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
      fieldIds: [],
    };
    state.pivotSources.disjoint = {
      id: "disjoint",
      kind: "range",
      revision: 1,
      sheetId: "source",
      range: { start: { row: 0, col: 2 }, end: { row: 0, col: 3 } },
      fieldIds: [],
    };

    const movedRange = {
      sheetId: "source",
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
    };
    const disjointRange = {
      sheetId: "source",
      range: { start: { row: 0, col: 2 }, end: { row: 0, col: 3 } },
    };
    const chart: SheetObject = {
      id: "chart",
      kind: "chart",
      name: "Chart",
      sheetId: "refs",
      anchor: {
        cell: { row: 20, col: 10 },
        offsetX: 1,
        offsetY: 2,
        width: 300,
        height: 200,
      },
      zIndex: 1,
      chart: {
        type: "bubble",
        source: { kind: "range", orientation: "columns", ...movedRange },
        categorySource: movedRange,
        series: [{
          nameSource: { sheetId: "source", cell: { row: 0, col: 0 } },
          valuesSource: movedRange,
          xValuesSource: movedRange,
          bubbleSizeSource: movedRange,
        }, {
          valuesSource: disjointRange,
        }],
        titleOptions: {
          source: { sheetId: "source", cell: { row: 1, col: 1 } },
        },
        axes: {
          primaryCategory: {
            title: { source: { sheetId: "source", cell: { row: 0, col: 0 } } },
          },
          primaryValue: {
            title: { source: { sheetId: "source", cell: { row: 0, col: 1 } } },
          },
          secondaryCategory: {
            title: { source: { sheetId: "source", cell: { row: 1, col: 0 } } },
          },
          secondaryValue: {
            title: { source: { sheetId: "source", cell: { row: 1, col: 1 } } },
          },
        },
      },
    };
    state.sheetObjects.chart = chart;

    expect(rewriteWorkbookReferencesForMove(state, move, {
      skipFormulaRanges: [{
        sheetId: "refs",
        range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
      }],
    })).toEqual({ ok: true });

    expect(state.sheets.refs!.cells["0,0"]!.input)
      .toBe("=Target!D5+Source!C1");
    expect(state.sheets.refs!.cells["0,0"]!.hyperlink).toMatchObject({
      kind: "range",
      sheetId: "target",
      range: { start: { row: 4, col: 3 }, end: { row: 5, col: 4 } },
    });
    expect(state.sheets.refs!.cells["1,0"]!.input).toBe("=Source!B2");
    expect(state.namedRanges.moved).toMatchObject({
      sheetId: "target",
      start: { row: 4, col: 3 },
      end: { row: 5, col: 4 },
      scope: { kind: "worksheet", sheetId: "source" },
    });
    expect(state.namedRanges.disjoint).toMatchObject({
      sheetId: "source",
      start: { row: 0, col: 2 },
      end: { row: 0, col: 3 },
    });
    expect(state.namedRanges.formula).toMatchObject({
      refersTo: "=Target!D5",
      baseCell: { row: 9, col: 9 },
    });
    expect(state.namedRanges.pivotResult).toMatchObject({
      sheetId: "source",
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
    expect(state.tables.table!.columns[0]).toMatchObject({
      calculatedFormula: "=Target!D5",
      total: { customFormula: "=Target!E6" },
    });
    expect(state.pivotSources.range).toMatchObject({
      revision: 2,
      sheetId: "target",
      range: { start: { row: 4, col: 3 }, end: { row: 5, col: 4 } },
    });
    expect(state.pivotSources.disjoint).toMatchObject({
      sheetId: "source",
      range: { start: { row: 0, col: 2 }, end: { row: 0, col: 3 } },
    });

    const rewrittenChart = state.sheetObjects.chart;
    expect(rewrittenChart).toMatchObject({
      sheetId: "refs",
      anchor: { cell: { row: 20, col: 10 } },
      chart: {
        source: {
          kind: "range",
          sheetId: "target",
          range: { start: { row: 4, col: 3 }, end: { row: 5, col: 4 } },
        },
        categorySource: {
          sheetId: "target",
          range: { start: { row: 4, col: 3 }, end: { row: 5, col: 4 } },
        },
        series: [
          {
            nameSource: { sheetId: "target", cell: { row: 4, col: 3 } },
            valuesSource: { sheetId: "target" },
            xValuesSource: { sheetId: "target" },
            bubbleSizeSource: { sheetId: "target" },
          },
          { valuesSource: { sheetId: "source", range: disjointRange.range } },
        ],
        titleOptions: {
          source: { sheetId: "target", cell: { row: 5, col: 4 } },
        },
        axes: {
          primaryCategory: {
            title: { source: { sheetId: "target", cell: { row: 4, col: 3 } } },
          },
          primaryValue: {
            title: { source: { sheetId: "target", cell: { row: 4, col: 4 } } },
          },
          secondaryCategory: {
            title: { source: { sheetId: "target", cell: { row: 5, col: 3 } } },
          },
          secondaryValue: {
            title: { source: { sheetId: "target", cell: { row: 5, col: 4 } } },
          },
        },
      },
    });
    expect(state.sheets.refs!.conditionalFormats![0]!.condition).toEqual({
      type: "formula",
      formula: "=Target!D5",
    });
    expect(state.sheets.refs!.dataValidationRules![0]!.condition).toMatchObject({
      operand: { kind: "formula", formula: "=Target!E6" },
    });
    expect(state.sheets.refs!.dataValidationRules![1]!.condition).toMatchObject({
      source: {
        kind: "range",
        sheetId: "target",
        range: { start: { row: 4, col: 3 }, end: { row: 5, col: 4 } },
      },
    });
  });

  it("rewrites moved payload formulas against their original and output hosts", () => {
    const state = document();
    const cell = {
      input: "=C1+A1",
      hyperlink: {
        kind: "range" as const,
        sheetId: "source",
        range: {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
      },
    };
    rewriteWorkbookCellReferenceFieldsForMove(state, move, cell, {
      referenceHostSheetId: "source",
      outputHostSheetId: "target",
    });
    expect(cell).toEqual({
      input: "=Source!C1+D5",
      hyperlink: {
        kind: "range",
        sheetId: "target",
        range: {
          start: { row: 4, col: 3 },
          end: { row: 4, col: 3 },
        },
      },
    });

    const cf: ConditionalFormatRule = {
      id: "cf",
      ranges: [{ start: { row: 4, col: 3 }, end: { row: 4, col: 3 } }],
      priority: 0,
      condition: { type: "formula", formula: "=C1+A1" },
      format: {},
    };
    rewriteWorkbookConditionalFormatRuleFormulasForMove(state, move, cf, {
      referenceHostSheetId: "source",
      outputHostSheetId: "target",
    });
    expect(cf.condition).toEqual({
      type: "formula",
      formula: "=Source!C1+D5",
    });

    const dv: DataValidationRule = {
      id: "dv",
      ranges: [{ start: { row: 4, col: 3 }, end: { row: 4, col: 3 } }],
      condition: {
        kind: "list",
        source: {
          kind: "range",
          sheetId: "source",
          range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
        },
      },
      invalidBehavior: "reject",
      allowBlank: true,
    };
    rewriteWorkbookDataValidationRuleReferencesForMove(state, move, dv, {
      referenceHostSheetId: "source",
      outputHostSheetId: "target",
    });
    expect(dv.condition).toMatchObject({
      source: {
        kind: "range",
        sheetId: "target",
        range: { start: { row: 4, col: 3 }, end: { row: 5, col: 4 } },
      },
    });
  });
});
