import type { Dispatch, SetStateAction } from "react";
import { describe, expect, it } from "vitest";
import {
  buildDateSerial,
  type ConditionalFormatRule,
  type CellCoord,
  type SelectionRange,
} from "../spreadsheet-ui-session";
import type { ConditionalFormatSessionBridge } from "../conditional-format-session-bridge";
import {
  buildConditionalFormatRuleDraft,
  type ConditionalFormatRuleDraftValues,
} from "../conditional-format-rule-draft";
import { createConditionalFormatRuleFormActions } from "../conditional-format-rule-form-actions";
import { deriveConditionalFormatRuleFormState } from "../conditional-format-rule-form-derived";
import { hydrateConditionalFormatRuleForm } from "../conditional-format-rule-form-hydration";
import { createDefaultConditionalFormatRuleFormValues } from "../conditional-format-rule-form-state";

const range: SelectionRange = {
  start: { row: 0, col: 0 },
  end: { row: 1, col: 1 },
};

function coordLabel(coord: CellCoord): string {
  return `${String.fromCharCode(65 + coord.col)}${coord.row + 1}`;
}

function rangeLabel(selectionRange: Pick<SelectionRange, "start" | "end">): string {
  const start = coordLabel(selectionRange.start);
  const end = coordLabel(selectionRange.end);
  return start === end ? start : `${start}:${end}`;
}

const conditionalFormatSession: ConditionalFormatSessionBridge = {
  getPivotScopeReadModel: () => null,
  formatFormulaReferenceRanges: (ranges, _refSheetId, separator = ",") => (
    ranges.map(rangeLabel).join(`${separator} `)
  ),
  formatRanges: (ranges, separator = ",") => ranges.map(rangeLabel).join(`${separator} `),
  isFormulaOperandInput: (value) => {
    const trimmed = value.trim();
    return trimmed.startsWith("=") || trimmed.startsWith("+");
  },
  isValidFormulaOperandInput: (value) => {
    const trimmed = value.trim();
    return (trimmed.startsWith("=") || trimmed.startsWith("+")) && trimmed.length > 1;
  },
  localizeFormulaForUi: (formula) => formula,
  normalizeFormulaInputForUi: (value) => {
    const trimmed = value.trim();
    if (["", "=", "+"].includes(trimmed)) return null;
    return trimmed.startsWith("=") || trimmed.startsWith("+") ? trimmed : `=${trimmed}`;
  },
  parseRangeText: (text) => (text.trim() === "A1:B2" ? [range] : null),
  rulesIntersectRanges: (rules, ranges) => rules.length > 0 && ranges.length > 0,
  createSetReferenceHighlightCommand: (source) => ({
    kind: "setReferenceHighlightSource",
    source,
  }),
  clearReferenceHighlightCommand: {
    kind: "clearReferenceHighlightSource",
    sourceKind: "conditionalFormat",
  },
  dispatchReferenceHighlightCommand: () => true,
  startFormulaReferenceEdit: (input) => ({
    value: input.value,
    cursor: input.selectionEnd,
    referenceState: {
      anchor: input.target,
      current: input.current,
      sheetId: input.sheetId,
      refStart: input.selectionStart,
      refLength: input.selectionEnd - input.selectionStart,
    },
  }),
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
    formulaInput: conditionalFormatSession,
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

function actionHarness(initial: ConditionalFormatRuleDraftValues = values()) {
  let current = initial;
  const setValues: Dispatch<SetStateAction<ConditionalFormatRuleDraftValues>> = (update) => {
    current = typeof update === "function"
      ? (update as (currentValues: ConditionalFormatRuleDraftValues) => ConditionalFormatRuleDraftValues)(current)
      : update;
  };

  return {
    get api() {
      return createConditionalFormatRuleFormActions({
        formulaInput: conditionalFormatSession,
        setValues,
        values: current,
      });
    },
    get values() {
      return current;
    },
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

  it("requires concrete icon-set thresholds", () => {
    const invalid = derive({
      operator: "iconSet",
      minStopType: "min",
      maxStopType: "percent",
      maxStopValue: "67",
    });
    const valid = derive({
      operator: "iconSet",
      minStopType: "percent",
      minStopValue: "33",
      maxStopType: "formula",
      maxStopValue: "=A1",
    });

    expect(invalid.canApply).toBe(false);
    expect(invalid.validation.minStopInvalid).toBe(true);
    expect(valid.canApply).toBe(true);
    expect(valid.derived.needsIconSet).toBe(true);
  });
});

describe("conditional format rule form actions", () => {
  it("updates reference targets and promotes formula stop references", () => {
    const form = actionHarness(values({
      minStopType: "number",
      minStopValue: "5",
    }));

    form.api.setReferenceTargetValue("applyRange", "C1:D4");
    form.api.setReferenceTargetValue("threshold", "=A1");
    form.api.setReferenceTargetValue("minStopValue", "=B1");

    expect(form.values.rangeText).toBe("C1:D4");
    expect(form.values.threshold).toBe("=A1");
    expect(form.values.minStopType).toBe("formula");
    expect(form.values.minStopValue).toBe("=B1");
    expect(form.api.getReferenceTargetValue("minStopValue")).toBe("=B1");
  });

  it("normalizes color scale stop values when the stop type changes", () => {
    const form = actionHarness(values({
      maxStopValue: "not-number",
      midStopValue: "101",
      minStopValue: "A1",
    }));

    form.api.actions.selectColorScaleStopType("min", "formula");
    form.api.actions.selectColorScaleStopType("mid", "percentile");
    form.api.actions.selectColorScaleStopType("max", "number");

    expect(form.values.minStopType).toBe("formula");
    expect(form.values.minStopValue).toBe("=");
    expect(form.values.midStopType).toBe("percentile");
    expect(form.values.midStopValue).toBe("50");
    expect(form.values.maxStopType).toBe("number");
    expect(form.values.maxStopValue).toBe("0");
  });

  it("toggles align values through form actions", () => {
    const form = actionHarness();

    form.api.actions.toggleHorizontalAlign("center");
    expect(form.values.horizontalAlign).toBe("center");

    form.api.actions.toggleHorizontalAlign("center");
    expect(form.values.horizontalAlign).toBeUndefined();

    form.api.actions.toggleVerticalAlign("bottom");
    expect(form.values.verticalAlign).toBe("bottom");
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
      sessionBridge: conditionalFormatSession,
    });
    const text = hydrateConditionalFormatRuleForm({
      fallbackDateValue: "2026-04-28",
      rangeSeparator: ",",
      rule: rule({
        condition: { type: "text", operator: "contains", value: "late" },
        format: { textColor: "#990000" },
      }),
      sessionBridge: conditionalFormatSession,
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
      sessionBridge: conditionalFormatSession,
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
      sessionBridge: conditionalFormatSession,
    });
    const iconSet = hydrateConditionalFormatRuleForm({
      fallbackDateValue: "2026-04-28",
      rangeSeparator: ",",
      rule: rule({
        condition: {
          type: "iconSet",
          iconSet: "3TrafficLights2",
          thresholds: [
            { type: "percent", value: 33 },
            { type: "formula", value: { kind: "formula", formula: "=A1" } },
          ],
          reverse: true,
          showValue: false,
        },
        format: {},
      }),
      sessionBridge: conditionalFormatSession,
    });
    const formula = hydrateConditionalFormatRuleForm({
      fallbackDateValue: "2026-04-28",
      rangeSeparator: ",",
      rule: rule({
        condition: { type: "formula", formula: "=A1>0" },
        format: { bgColor: "#abcdef" },
      }),
      sessionBridge: conditionalFormatSession,
    });
    const date = hydrateConditionalFormatRuleForm({
      fallbackDateValue: "2026-04-28",
      rangeSeparator: ",",
      rule: rule({
        condition: { type: "date", operator: "dateIs", value: buildDateSerial(2026, 4, 30) },
        format: { bgColor: "#abcdef" },
      }),
      sessionBridge: conditionalFormatSession,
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
    expect(iconSet).toMatchObject({
      operator: "iconSet",
      iconSet: "3TrafficLights2",
      iconSetReverse: true,
      iconSetShowValue: false,
      minStopType: "percent",
      minStopValue: "33",
      maxStopType: "formula",
      maxStopValue: "=A1",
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
  it("builds a semantic PivotTable value scope without a materialized range draft", () => {
    const pivotScope = {
      kind: "pivotTableValues" as const,
      pivotTableId: "pivot-1",
      measureId: "sales",
    };
    const formValues = values({ pivotScope, rangeText: "" });
    const derived = deriveConditionalFormatRuleFormState({
      editingRegularFormat: undefined,
      formulaInput: conditionalFormatSession,
      parsedRanges: null,
      values: formValues,
    });
    const draft = buildConditionalFormatRuleDraft({
      canApply: derived.canApply,
      editingRegularFormat: undefined,
      formulaInput: conditionalFormatSession,
      parsedRanges: null,
      values: formValues,
    });

    expect(derived.validation.rangeInvalid).toBe(false);
    expect(draft).toMatchObject({
      ranges: [],
      scope: pivotScope,
    });
  });

  it("builds regular rule drafts with preserved explicit false text styles", () => {
    const draft = buildConditionalFormatRuleDraft({
      canApply: true,
      editingRegularFormat: { italic: false, bgColor: "#old" },
      formulaInput: conditionalFormatSession,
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
      formulaInput: conditionalFormatSession,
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
      formulaInput: conditionalFormatSession,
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

  it("builds an icon-set rule draft", () => {
    const draft = buildConditionalFormatRuleDraft({
      canApply: true,
      editingRegularFormat: undefined,
      formulaInput: conditionalFormatSession,
      parsedRanges: [range],
      values: values({
        operator: "iconSet",
        iconSet: "3ArrowsGray",
        iconSetReverse: true,
        iconSetShowValue: false,
        minStopType: "percentile",
        minStopValue: "33",
        maxStopType: "formula",
        maxStopValue: "=A1",
      }),
    });

    expect(draft).toEqual({
      condition: {
        type: "iconSet",
        iconSet: "3ArrowsGray",
        thresholds: [
          { type: "percentile", value: 33 },
          { type: "formula", value: { kind: "formula", formula: "=A1" } },
        ],
        reverse: true,
        showValue: false,
      },
      format: {},
      ranges: [range],
      stopIfTrue: false,
    });
  });
});
