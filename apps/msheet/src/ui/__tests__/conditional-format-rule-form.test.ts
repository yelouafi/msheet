import { describe, expect, it } from "vitest";
import {
  buildDateSerial,
  type ConditionalFormatRule,
  type SelectionRange,
} from "../spreadsheet-ui-session";
import { buildConditionalFormatRuleDraft } from "../conditional-format-rule-draft";
import { deriveConditionalFormatRuleFormState } from "../conditional-format-rule-form-derived";
import { hydrateConditionalFormatRuleForm } from "../conditional-format-rule-form-hydration";
import { createDefaultConditionalFormatRuleFormValues } from "../conditional-format-rule-form-state";

const range: SelectionRange = {
  start: { row: 0, col: 0 },
  end: { row: 1, col: 1 },
};

function values(overrides: Partial<ReturnType<typeof createDefaultConditionalFormatRuleFormValues>> = {}) {
  return {
    ...createDefaultConditionalFormatRuleFormValues({
      dateValue: "2026-04-28",
      rangeText: "A1:B2",
    }),
    ...overrides,
  };
}

function derive(overrides: Partial<ReturnType<typeof createDefaultConditionalFormatRuleFormValues>> = {}) {
  return deriveConditionalFormatRuleFormState({
    editingRegularFormat: undefined,
    parsedRanges: [range],
    values: values(overrides),
  });
}

function rule(overrides: Omit<ConditionalFormatRule, "id" | "priority" | "ranges">): ConditionalFormatRule {
  return {
    id: "rule-1",
    priority: 0,
    ranges: [range],
    ...overrides,
  };
}

describe("conditional format rule form derivation", () => {
  it("accepts the default greater-than form values", () => {
    const state = derive();

    expect(state.canApply).toBe(true);
    expect(state.derived).toMatchObject({
      needsNumericValue: true,
      needsSecondThreshold: false,
      needsTextValue: false,
    });
    expect(state.validation).toMatchObject({
      rangeInvalid: false,
      regularStyleOutputInvalid: false,
      thresholdErrorVisible: false,
    });
  });

  it("requires an output style for regular rules", () => {
    const state = derive({
      fillColor: undefined,
      textColor: undefined,
    });

    expect(state.canApply).toBe(false);
    expect(state.validation.regularStyleOutputInvalid).toBe(true);
  });

  it("reports operand errors only when invalid inputs are visible", () => {
    const state = derive({
      operator: "between",
      threshold: "abc",
      threshold2: "=",
    });

    expect(state.canApply).toBe(false);
    expect(state.derived.needsSecondThreshold).toBe(true);
    expect(state.validation.thresholdErrorVisible).toBe(true);
    expect(state.validation.threshold2ErrorVisible).toBe(false);
  });

  it("validates color scale and data bar stops", () => {
    const colorScale = derive({
      operator: "colorScale",
      colorScaleStops: "3",
      midStopType: "percent",
      midStopValue: "101",
    });
    const dataBar = derive({
      operator: "dataBar",
      maxStopType: "number",
      maxStopValue: "",
    });

    expect(colorScale.canApply).toBe(false);
    expect(colorScale.derived.needsColorScale).toBe(true);
    expect(colorScale.validation.midStopInvalid).toBe(true);
    expect(dataBar.canApply).toBe(false);
    expect(dataBar.derived.needsDataBar).toBe(true);
    expect(dataBar.validation.maxStopInvalid).toBe(true);
  });
});

describe("conditional format rule form hydration", () => {
  it("hydrates cell-value and text rules", () => {
    const cellValue = hydrateConditionalFormatRuleForm({
      fallbackDateValue: "2026-04-28",
      rangeSeparator: ",",
      rule: rule({
        condition: { type: "cellValue", operator: "between", value: 1, value2: 5 },
        format: { bgColor: "#ffeeee", bold: true },
      }),
    });
    const text = hydrateConditionalFormatRuleForm({
      fallbackDateValue: "2026-04-28",
      rangeSeparator: ",",
      rule: rule({
        condition: { type: "text", operator: "contains", value: "late" },
        format: { textColor: "#990000" },
      }),
    });

    expect(cellValue).toMatchObject({
      operator: "between",
      threshold: "1",
      threshold2: "5",
      rangeText: "A1:B2",
      styleBold: true,
    });
    expect(text).toMatchObject({
      operator: "textContains",
      textValue: "late",
      textColor: "#990000",
    });
  });

  it("hydrates visual, formula, and date rules", () => {
    const colorScale = hydrateConditionalFormatRuleForm({
      fallbackDateValue: "2026-04-28",
      rangeSeparator: ",",
      rule: rule({
        condition: {
          type: "colorScale",
          minColor: "#111111",
          min: { type: "percent", value: 10 },
          midColor: "#222222",
          mid: { type: "formula", value: { kind: "formula", formula: "=A1" } },
          maxColor: "#333333",
        },
        format: {},
      }),
    });
    const dataBar = hydrateConditionalFormatRuleForm({
      fallbackDateValue: "2026-04-28",
      rangeSeparator: ",",
      rule: rule({
        condition: {
          type: "dataBar",
          color: "#123456",
          negativeColor: "#654321",
          axisColor: "#111111",
          showValue: false,
          min: { type: "number", value: 0 },
          max: { type: "number", value: 10 },
        },
        format: {},
      }),
    });
    const formula = hydrateConditionalFormatRuleForm({
      fallbackDateValue: "2026-04-28",
      rangeSeparator: ",",
      rule: rule({
        condition: { type: "formula", formula: "=A1>0" },
        format: { bgColor: "#abcdef" },
      }),
    });
    const date = hydrateConditionalFormatRuleForm({
      fallbackDateValue: "2026-04-28",
      rangeSeparator: ",",
      rule: rule({
        condition: { type: "date", operator: "dateIs", value: buildDateSerial(2026, 4, 30) },
        format: { bgColor: "#abcdef" },
      }),
    });

    expect(colorScale).toMatchObject({
      operator: "colorScale",
      colorScaleStops: "3",
      minColor: "#111111",
      minStopType: "percent",
      minStopValue: "10",
      midStopType: "formula",
      midStopValue: "=A1",
      maxColor: "#333333",
    });
    expect(dataBar).toMatchObject({
      operator: "dataBar",
      dataBarColor: "#123456",
      dataBarNegativeColor: "#654321",
      dataBarAxisColor: "#111111",
      dataBarShowValue: false,
      minStopType: "number",
      maxStopValue: "10",
    });
    expect(formula).toMatchObject({
      operator: "customFormula",
      formulaValue: "=A1>0",
    });
    expect(date).toMatchObject({
      operator: "dateIs",
      dateValue: "2026-04-30",
    });
  });
});

describe("conditional format rule draft building", () => {
  it("builds regular rule drafts with preserved explicit false text styles", () => {
    const draft = buildConditionalFormatRuleDraft({
      canApply: true,
      editingRegularFormat: { italic: false, bgColor: "#old" },
      parsedRanges: [range],
      values: values({
        operator: "greaterThan",
        threshold: "=A1",
        fillColor: undefined,
        textColor: "#111111",
      }),
    });

    expect(draft).toMatchObject({
      condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=A1" },
      },
      format: {
        italic: false,
        textColor: "#111111",
      },
      ranges: [range],
      stopIfTrue: false,
    });
    expect(draft?.format.bgColor).toBeUndefined();
  });

  it("builds color scale and data bar rule drafts", () => {
    const colorScale = buildConditionalFormatRuleDraft({
      canApply: true,
      editingRegularFormat: undefined,
      parsedRanges: [range],
      values: values({
        operator: "colorScale",
        colorScaleStops: "3",
        minColor: "#111111",
        minStopType: "number",
        minStopValue: "0",
        midColor: "#222222",
        midStopType: "percentile",
        midStopValue: "50",
        maxColor: "#333333",
        maxStopType: "max",
      }),
    });
    const dataBar = buildConditionalFormatRuleDraft({
      canApply: true,
      editingRegularFormat: undefined,
      parsedRanges: [range],
      values: values({
        operator: "dataBar",
        dataBarColor: "#123456",
        dataBarNegativeColor: "#654321",
        dataBarAxisColor: "#111111",
        dataBarShowValue: false,
        minStopType: "min",
        maxStopType: "formula",
        maxStopValue: "=A1",
      }),
    });

    expect(colorScale).toMatchObject({
      condition: {
        type: "colorScale",
        minColor: "#111111",
        min: { type: "number", value: 0 },
        midColor: "#222222",
        mid: { type: "percentile", value: 50 },
        maxColor: "#333333",
      },
      format: { bgColor: "#111111" },
    });
    expect("max" in (colorScale?.condition ?? {})).toBe(false);
    expect(dataBar).toMatchObject({
      condition: {
        type: "dataBar",
        color: "#123456",
        negativeColor: "#654321",
        axisColor: "#111111",
        showValue: false,
        max: { type: "formula", value: { kind: "formula", formula: "=A1" } },
      },
      format: {},
    });
  });
});
