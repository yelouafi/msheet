import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { describe, expect, it } from "vitest";
import { cellKey } from "@msheet/core/cell-address";
import { numberBackend } from "@msheet/core/numeric";
import { buildDateSerial } from "@msheet/core/temporal";
import type {
  CellFormat,
  CellRange,
  ConditionalFormatCondition,
  ConditionalFormatRule,
  NamedRange,
  Worksheet,
} from "@msheet/core/types";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import {
  cloneConditionalFormatRule,
  getEffectiveCellData,
  getEffectiveCellFormat,
  normalizeConditionalFormatRule,
  normalizeConditionalFormatRules,
  type ConditionalFormatEvaluationOptions,
  type ConditionalFormatRuleInput,
} from "../index";

describe("conditional format clone policy", () => {
  it("preserves escaped trailing-space number-format source in normalized rules and clones", () => {
    const displayFormat = "#,##0.00_ ;[Red]\\-#,##0.00\\ ";
    const rule = normalizeConditionalFormatRule({id: "format-source",
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
      condition: {type: "formula", formula: "=A1<0"}, format: {displayFormat}});
    expect(rule?.format).toEqual({displayFormat});
    expect(rule?.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]);
    expect(rule).not.toBeNull();
    if (!rule) throw Error("Expected normalized rule");
    expect(cloneConditionalFormatRule(rule).format).toEqual({displayFormat});
  });

  it("deeply clones every formula-bearing condition shape through the field registries", () => {
    const conditions: ConditionalFormatCondition[] = [
      {
        type: "cellValue",
        operator: "between",
        value: { kind: "formula", formula: "=A1" },
        value2: { kind: "formula", formula: "=B1" },
      },
      { type: "text", operator: "contains", value: { kind: "formula", formula: "=C1" } },
      {
        type: "colorScale",
        minColor: "#000000",
        min: { type: "formula", value: { kind: "formula", formula: "=D1" } },
        midColor: "#777777",
        mid: { type: "formula", value: { kind: "formula", formula: "=E1" } },
        maxColor: "#ffffff",
        max: { type: "formula", value: { kind: "formula", formula: "=F1" } },
      },
      {
        type: "dataBar",
        color: "#336699",
        min: { type: "formula", value: { kind: "formula", formula: "=G1" } },
        max: { type: "formula", value: { kind: "formula", formula: "=H1" } },
      },
      {
        type: "iconSet",
        iconSet: "3Arrows",
        thresholds: [
          { type: "percent", value: { kind: "formula", formula: "=I1" } },
          { type: "formula", value: { kind: "formula", formula: "=J1" }, inclusive: false },
        ],
      },
      { type: "formula", formula: "=K1>0" },
      { type: "date", operator: "dateAfter", value: { kind: "formula", formula: "=L1" } },
    ];

    for (const [index, condition] of conditions.entries()) {
      const rule: ConditionalFormatRule = {
        id: `clone-${index}`,
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
        priority: index,
        condition,
        format: { bold: true },
      };
      const clone = cloneConditionalFormatRule(rule);
      expect(clone).toEqual(rule);
      expect(clone).not.toBe(rule);
      expect(clone.condition).not.toBe(rule.condition);
    }
  });
});

const functionRegistry = createFormulaFunctionRegistry(FORMULA_FUNCTION_PACKS);
const columnRange: CellRange = {
  start: { row: 0, col: 0 },
  end: { row: 2, col: 0 },
};

let nextRuleId = 1;

function numeric(value: number) {
  return numberBackend.fromNumber(value);
}

function createSheet(overrides: Partial<Worksheet> = {}): Worksheet {
  return {
    id: "sheet-1",
    name: "Sheet1",
    cells: {},
    borderEdges: {},
    merges: {},
    columnWidths: {},
    rowHeights: {},
    ...overrides,
  };
}

function setCell(
  sheet: Worksheet,
  row: number,
  col: number,
  value: number | string | boolean | null,
  format?: CellFormat,
): void {
  sheet.cells[cellKey(row, col)] = {
    input: value === null ? "" : String(value),
    value: typeof value === "number" ? numeric(value) : value,
    ...(format ? { format } : {}),
  };
}

function createRule(
  input: Omit<ConditionalFormatRuleInput, "id"> & { id?: string },
  fallbackPriority = 0,
): ConditionalFormatRule {
  const rule = normalizeConditionalFormatRule(
    {
      ...input,
      id: input.id ?? `rule-${nextRuleId++}`,
    },
    fallbackPriority,
    { functionRegistry },
  );
  if (!rule) throw new Error("Expected conditional format rule to normalize.");
  return rule;
}

function evaluateOptions(
  sheet: Worksheet,
  options: Partial<ConditionalFormatEvaluationOptions> = {},
): ConditionalFormatEvaluationOptions {
  const sheets = options.sheets ?? { [sheet.id]: sheet };
  return {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")),
    conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    sheets,
    sheetOrder: options.sheetOrder ?? Object.keys(sheets),
    functionRegistry,
    ...options,
  };
}

function effectiveFormat(
  sheet: Worksheet,
  row: number,
  col: number,
  options: Partial<ConditionalFormatEvaluationOptions> = {},
): CellFormat | undefined {
  const cell = sheet.cells[cellKey(row, col)];
  return getEffectiveCellFormat(
    sheet,
    { row, col },
    cell?.format,
    evaluateOptions(sheet, options),
  );
}

describe("conditional formatting evaluator", () => {
  it("preserves cell and format identity when no conditional format applies", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 4, { bold: true });
    const storedCell = sheet.cells[cellKey(0, 0)];

    expect(getEffectiveCellData(sheet, { row: 0, col: 0 }, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe(storedCell);
    expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, storedCell?.format, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe(
      storedCell?.format,
    );
    sheet.conditionalFormats = [createRule({ranges: [columnRange], condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#fce8e6"}})];
    expect(getEffectiveCellData(sheet, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe(storedCell);
    expect(getEffectiveCellFormat(sheet, {row: 0, col: 0}, storedCell?.format, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe(storedCell?.format);
  });

  it("applies cell-value formatting without mutating stored cell formatting", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 4);
    setCell(sheet, 1, 0, 8, { bold: true });
    sheet.conditionalFormats = [
      createRule({
        ranges: [columnRange],
        condition: { type: "cellValue", operator: "greaterThan", value: 5 },
        format: { bgColor: "#fce8e6", textColor: "#a50e0e" },
      }),
    ];

    expect(effectiveFormat(sheet, 0, 0)?.bgColor).toBeUndefined();
    expect(sheet.cells[cellKey(1, 0)]?.format).toEqual({ bold: true });
    expect(effectiveFormat(sheet, 1, 0)).toMatchObject({
      bold: true,
      bgColor: "#fce8e6",
      textColor: "#a50e0e",
    });
  });

  it("honors priority and stop-if-true when multiple rules match", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 10);
    sheet.conditionalFormats = [
      createRule({
        ranges: [columnRange],
        stopIfTrue: true,
        condition: { type: "cellValue", operator: "greaterThan", value: 5 },
        format: { bgColor: "#ff0000" },
      }),
      createRule({
        ranges: [columnRange],
        condition: { type: "cellValue", operator: "greaterThan", value: 1 },
        format: { bgColor: "#00ff00", textColor: "#ffffff" },
      }, 1),
    ];

    expect(effectiveFormat(sheet, 0, 0)).toEqual({ bgColor: "#ff0000" });
  });

  it.each([
    [true, true, undefined],
    [false, undefined, {bold: true}],
  ] as const)("preserves empty-format rule order and evaluates stopIfTrue=%s", (stopIfTrue, expectedStop, expected) => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 10);
    const rules = normalizeConditionalFormatRules([
      {id: "empty", priority: 4, ranges: [columnRange], stopIfTrue,
        condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {}},
      {id: "bold", priority: 8, ranges: [columnRange],
        condition: {type: "cellValue", operator: "greaterThan", value: 1}, format: {bold: true}},
    ], {functionRegistry});
    expect(rules).toHaveLength(2);
    expect(rules.map(rule => [rule.id, rule.priority, rule.format, rule.stopIfTrue])).toEqual([
      ["empty", 0, {}, expectedStop], ["bold", 1, {bold: true}, undefined],
    ]);
    sheet.conditionalFormats = rules;
    expect(effectiveFormat(sheet, 0, 0)).toEqual(expected);
  });

  it("rejects an undefined format on a cell-value rule", () => {
    expect(normalizeConditionalFormatRule({id: "missing-format", ranges: [columnRange], condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: undefined as unknown as ConditionalFormatRuleInput["format"]})).toBeNull();
  });

  it("shifts formula conditions relative to the rule anchor", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 4);
    setCell(sheet, 1, 0, 8);
    sheet.conditionalFormats = [
      createRule({
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
        condition: { type: "formula", formula: "=A1>5" },
        format: { bgColor: "#e6f4ea" },
      }),
    ];

    expect(effectiveFormat(sheet, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(sheet, 1, 0)?.bgColor).toBe("#e6f4ea");
  });

  it("evaluates explicit formula anchors independently of coverage order and preserves them through normalization and cloning", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 4);
    setCell(sheet, 1, 0, 8);
    const input = {id: "anchored", ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
      formulaAnchor: {row: 0, col: 0}, condition: {type: "formula" as const, formula: "=A1>5"}, format: {bgColor: "#e6f4ea"}};
    const normalized = normalizeConditionalFormatRule(input)!;
    expect(normalized.formulaAnchor).toEqual({row: 0, col: 0});
    expect(normalized.formulaAnchor).not.toBe(input.formulaAnchor);
    const cloned = cloneConditionalFormatRule(normalized);
    expect(cloned.formulaAnchor).toEqual(normalized.formulaAnchor);
    expect(cloned.formulaAnchor).not.toBe(normalized.formulaAnchor);
    input.formulaAnchor.row = 10;
    sheet.conditionalFormats = [cloned];
    expect(effectiveFormat(sheet, 1, 0)?.bgColor).toBe("#e6f4ea");
    // Reordering coverage must not rebase the retained formula.
    cloned.ranges.push({start: {row: 0, col: 0}, end: {row: 0, col: 0}});
    cloned.ranges.reverse();
    expect(effectiveFormat(sheet, 1, 0)?.bgColor).toBe("#e6f4ea");
    expect(effectiveFormat(sheet, 0, 0)?.bgColor).toBeUndefined();
    expect(normalizeConditionalFormatRule({...input, formulaAnchor: {row: -1, col: 0}})).toBeNull();
    expect(normalizeConditionalFormatRule({...input, formulaAnchor: {row: 0.5, col: 0}})).toBeNull();
  });

  it("treats outline-collapsed rows as hidden in conditional formulas", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 1);
    setCell(sheet, 1, 0, 2);
    setCell(sheet, 2, 0, 0);
    sheet.conditionalFormats = [
      createRule({
        ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
        condition: { type: "formula", formula: "=SUBTOTAL(109,A1:A2)=2" },
        format: { bgColor: "#e6f4ea" },
      }),
    ];

    expect(effectiveFormat(sheet, 2, 0)?.bgColor).toBeUndefined();
    sheet.rowGroups = [{
      id: "row-group:1",
      start: 0,
      end: 0,
      collapsed: true,
    }];
    expect(effectiveFormat(sheet, 2, 0)?.bgColor).toBe("#e6f4ea");
  });

  it("resolves formula operands through named ranges on other sheets", () => {
    const sheet = createSheet();
    const otherSheet = createSheet({ id: "sheet-2", name: "Sheet2" });
    setCell(sheet, 0, 0, 10);
    setCell(sheet, 1, 0, 7);
    setCell(otherSheet, 0, 1, 6);
    setCell(otherSheet, 1, 1, 2);
    sheet.conditionalFormats = [
      createRule({
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
        condition: {
          type: "cellValue",
          operator: "greaterThan",
          value: { kind: "formula", formula: "=SUM(Limit)" },
        },
        format: { bgColor: "#d2e3fc" },
      }),
    ];
    const namedRanges: Record<string, NamedRange> = {
      LIMIT: {
        name: "Limit",
        sheetId: otherSheet.id,
        start: { row: 0, col: 1 },
        end: { row: 1, col: 1 },
      },
    };

    const options = {
      sheets: { [sheet.id]: sheet, [otherSheet.id]: otherSheet },
      sheetOrder: [sheet.id, otherSheet.id],
      namedRanges,
    };
    expect(effectiveFormat(sheet, 0, 0, options)?.bgColor).toBe("#d2e3fc");
    expect(effectiveFormat(sheet, 1, 0, options)?.bgColor).toBeUndefined();
  });

  it("resolves formula-defined names in conditional-format operands", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 10);
    setCell(sheet, 1, 0, 7);
    sheet.conditionalFormats = [
      createRule({
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
        condition: {
          type: "cellValue",
          operator: "greaterThan",
          value: { kind: "formula", formula: "=Threshold" },
        },
        format: { bgColor: "#d2e3fc" },
      }),
    ];
    const namedRanges: Record<string, NamedRange> = {
      THRESHOLD: {
        name: "Threshold",
        sheetId: sheet.id,
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
        refersTo: "=8",
        baseCell: { row: 0, col: 0 },
      },
    };

    expect(effectiveFormat(sheet, 0, 0, { namedRanges })?.bgColor).toBe("#d2e3fc");
    expect(effectiveFormat(sheet, 1, 0, { namedRanges })?.bgColor).toBeUndefined();
  });

  it("evaluates duplicate and unique value rules over the target range", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, "North");
    setCell(sheet, 1, 0, "north");
    setCell(sheet, 2, 0, "South");
    sheet.conditionalFormats = [
      createRule({
        ranges: [columnRange],
        condition: { type: "duplicateValues", operator: "duplicate" },
        format: { bgColor: "#fff2cc" },
      }),
      createRule({
        ranges: [columnRange],
        condition: { type: "duplicateValues", operator: "unique" },
        format: { textColor: "#0b8043" },
      }, 1),
    ];

    expect(effectiveFormat(sheet, 0, 0)?.bgColor).toBe("#fff2cc");
    expect(effectiveFormat(sheet, 1, 0)?.bgColor).toBe("#fff2cc");
    expect(effectiveFormat(sheet, 2, 0)?.textColor).toBe("#0b8043");
  });

  it("computes color-scale and data-bar patches from range values", () => {
    const colorSheet = createSheet();
    setCell(colorSheet, 0, 0, 0);
    setCell(colorSheet, 1, 0, 50);
    setCell(colorSheet, 2, 0, 100);
    colorSheet.conditionalFormats = [
      createRule({
        ranges: [columnRange],
        condition: {
          type: "colorScale",
          minColor: "#ff0000",
          maxColor: "#00ff00",
        },
        format: {},
      }),
    ];

    expect(effectiveFormat(colorSheet, 0, 0)?.bgColor).toBe("#ff0000");
    expect(effectiveFormat(colorSheet, 2, 0)?.bgColor).toBe("#00ff00");

    const barSheet = createSheet();
    setCell(barSheet, 0, 0, -10);
    setCell(barSheet, 1, 0, 0);
    setCell(barSheet, 2, 0, 30);
    barSheet.conditionalFormats = [
      createRule({
        ranges: [columnRange],
        condition: {
          type: "dataBar",
          color: "#4285f4",
          negativeColor: "#ea4335",
          axisColor: "#666666",
          showValue: false,
        },
        format: {},
      }),
    ];

    expect(effectiveFormat(barSheet, 0, 0)?.dataBar).toMatchObject({
      color: "#ea4335",
      direction: "negative",
      ratio: 1,
      axisRatio: 0.25,
      axisColor: "#666666",
      showValue: false,
    });
    expect(effectiveFormat(barSheet, 2, 0)?.dataBar).toMatchObject({
      color: "#4285f4",
      direction: "positive",
      ratio: 1,
      axisRatio: 0.25,
    });
  });

  it("assigns icon sets from numeric, percentile, and formula thresholds", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 10);
    setCell(sheet, 1, 0, 20);
    setCell(sheet, 2, 0, 30);
    sheet.conditionalFormats = [
      createRule({
        ranges: [columnRange],
        condition: {
          type: "iconSet",
          iconSet: "3Arrows",
          thresholds: [
            { type: "percentile", value: 50 },
            { type: "formula", value: { kind: "formula", formula: "=25" } },
          ],
          showValue: false,
        },
        format: {},
      }),
    ];

    expect(effectiveFormat(sheet, 0, 0)?.iconSet).toEqual({
      iconSet: "3Arrows",
      iconIndex: 0,
      showValue: false,
    });
    expect(effectiveFormat(sheet, 1, 0)?.iconSet?.iconIndex).toBe(1);
    expect(effectiveFormat(sheet, 2, 0)?.iconSet?.iconIndex).toBe(2);
  });

  it("interprets a formula-backed percent threshold without changing its type", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 20);
    setCell(sheet, 1, 0, 60);
    setCell(sheet, 2, 0, 120);
    setCell(sheet, 0, 1, 50);
    sheet.conditionalFormats = [
      createRule({
        ranges: [columnRange],
        condition: {
          type: "iconSet",
          iconSet: "3Arrows",
          thresholds: [
            { type: "number", value: 30 },
            {
              type: "percent",
              value: { kind: "formula", formula: "=$B$1" },
            },
          ],
        },
        format: {},
      }),
    ];

    expect(effectiveFormat(sheet, 0, 0)?.iconSet?.iconIndex).toBe(0);
    expect(effectiveFormat(sheet, 1, 0)?.iconSet?.iconIndex).toBe(1);
    expect(effectiveFormat(sheet, 2, 0)?.iconSet?.iconIndex).toBe(2);
  });

  it("honors exclusive cutoffs and reverse order for icon sets", () => {
    const sheet = createSheet();
    setCell(sheet, 0, 0, 10);
    setCell(sheet, 1, 0, 20);
    setCell(sheet, 2, 0, 30);
    sheet.conditionalFormats = [
      createRule({
        ranges: [columnRange],
        condition: {
          type: "iconSet",
          iconSet: "3TrafficLights1",
          thresholds: [
            { type: "number", value: 10, inclusive: false },
            { type: "number", value: 20, inclusive: false },
          ],
          reverse: true,
        },
        format: {},
      }),
    ];

    expect(effectiveFormat(sheet, 0, 0)?.iconSet?.iconIndex).toBe(2);
    expect(effectiveFormat(sheet, 1, 0)?.iconSet?.iconIndex).toBe(1);
    expect(effectiveFormat(sheet, 2, 0)?.iconSet?.iconIndex).toBe(0);
  });

  it("evaluates ranked, average, and relative date rules", () => {
    const rankSheet = createSheet();
    setCell(rankSheet, 0, 0, 1);
    setCell(rankSheet, 1, 0, 5);
    setCell(rankSheet, 2, 0, 9);
    rankSheet.conditionalFormats = [
      createRule({
        ranges: [columnRange],
        condition: { type: "rankedValues", direction: "top", mode: "count", value: 1 },
        format: { bold: true },
      }),
      createRule({
        ranges: [columnRange],
        condition: { type: "averageValues", operator: "aboveAverage" },
        format: { italic: true },
      }, 1),
    ];

    expect(effectiveFormat(rankSheet, 0, 0)).toBeUndefined();
    expect(effectiveFormat(rankSheet, 1, 0)).toBeUndefined();
    expect(effectiveFormat(rankSheet, 2, 0)).toMatchObject({ bold: true, italic: true });

    const dateSheet = createSheet();
    setCell(dateSheet, 0, 0, buildDateSerial(2026, 4, 30));
    setCell(dateSheet, 1, 0, buildDateSerial(2026, 4, 29));
    dateSheet.conditionalFormats = [
      createRule({
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
        condition: { type: "date", operator: "today" },
        format: { bgColor: "#fce8e6" },
      }),
    ];

    const now = new Date(2026, 3, 30, 12);
    expect(effectiveFormat(dateSheet, 0, 0, { clock: captureEvaluationClock(now) })?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(dateSheet, 1, 0, { clock: captureEvaluationClock(now) })?.bgColor).toBeUndefined();
  });

  it("rejects invalid rules and normalizes rule priority and color values", () => {
    expect(normalizeConditionalFormatRule({
      id: "bad-formula",
      ranges: [columnRange],
      condition: { type: "formula", formula: "=SUM(" },
      format: { bgColor: "#ffffff" },
    }, 0, { functionRegistry })).toBeNull();

    expect(normalizeConditionalFormatRule({
      id: "bad-number",
      ranges: [columnRange],
      condition: { type: "cellValue", operator: "greaterThan", value: Number.NaN },
      format: { bgColor: "#ffffff" },
    }, 0, { functionRegistry })).toBeNull();

    const rules = normalizeConditionalFormatRules([
      createRule({
        id: "later",
        ranges: [columnRange],
        priority: 10,
        condition: { type: "colorScale", minColor: "#abc", maxColor: "#fff" },
        format: {},
      }),
      createRule({
        id: "first",
        ranges: [columnRange],
        priority: 5,
        condition: { type: "colorScale", minColor: "#def", maxColor: "#000" },
        format: {},
      }),
    ], { functionRegistry });

    expect(rules.map((rule) => [
      rule.id,
      rule.priority,
      rule.condition.type === "colorScale" ? rule.condition.minColor : null,
      rule.format.bgColor,
    ])).toEqual([
      ["first", 0, "#ddeeff", "#ddeeff"],
      ["later", 1, "#aabbcc", "#aabbcc"],
    ]);
  });

  it("accepts empty materialized ranges only for a valid PivotTable value scope", () => {
    const scoped = normalizeConditionalFormatRule({
      id: "pivot-values",
      ranges: [],
      scope: {
        kind: "pivotTableValues",
        pivotTableId: " pivot-1 ",
        measureId: " sales ",
      },
      condition: { type: "cellValue", operator: "greaterThan", value: 100 },
      format: { bgColor: "#ffffff" },
    }, 0, { functionRegistry });

    expect(scoped).toMatchObject({
      ranges: [],
      scope: {
        kind: "pivotTableValues",
        pivotTableId: "pivot-1",
        measureId: "sales",
      },
    });
    expect(normalizeConditionalFormatRule({
      id: "invalid-pivot-values",
      ranges: [],
      scope: {
        kind: "pivotTableValues",
        pivotTableId: "pivot-1",
        measureId: " ",
      },
      condition: { type: "cellValue", operator: "greaterThan", value: 100 },
      format: { bgColor: "#ffffff" },
    }, 0, { functionRegistry })).toBeNull();
  });
});

it.each([
  ["yesterday", 46386, 46386], ["today", 46387, 46387], ["tomorrow", 46388, 46388],
  ["last7Days", 46381, 46387], ["lastWeek", 46376, 46382], ["thisWeek", 46383, 46389],
  ["nextWeek", 46390, 46396], ["lastMonth", 46327, 46356], ["thisMonth", 46357, 46387],
  ["nextMonth", 46388, 46418],
] as const)("relative date %s uses captured serial boundaries across New Year", (operator, start, end) => {
  const sheet = createSheet();
  [start - 1, start, end, end + 1].forEach((value, row) => setCell(sheet, row, 0, value));
  sheet.conditionalFormats = [createRule({ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 0}}],
    condition: {type: "date", operator}, format: {bold: true}})];
  const options = {clock: {time: 1798763400000, timeZoneOffsetMinutes: -480}};
  expect(sheet.conditionalFormats).toHaveLength(1);
  expect([0, 1, 2, 3].map(row => effectiveFormat(sheet, row, 0, options)?.bold === true)).toEqual([false, true, true, false]);
});

it.each([
  ["lastWeek", [46376, 46377, 46383, 46384]],
  ["thisWeek", [46383, 46384, 46390, 46391]],
  ["nextWeek", [46390, 46391, 46397, 46398]],
] as const)("fr-FR %s includes Monday through Sunday and excludes adjacent days", (operator, days) => {
  const sheet = createSheet();
  days.forEach((value, row) => setCell(sheet, row, 0, value));
  sheet.conditionalFormats = [createRule({ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 0}}],
    condition: {type: "date", operator}, format: {bold: true}})];
  const options = {clock: {time: 1798763400000, timeZoneOffsetMinutes: -480},
    conversion: resolveValueConversion({locale: "fr-FR"}, numberBackend)};
  expect(sheet.conditionalFormats).toHaveLength(1);
  expect([0, 1, 2, 3].map(row => effectiveFormat(sheet, row, 0, options)?.bold === true)).toEqual([false, true, true, false]);
});
