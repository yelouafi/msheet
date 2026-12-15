import { describe, expect, it } from "vitest";
import {
  areFilterCriteriaEqual,
  buildDefaultFilterMenuSelection,
  buildFilterMenuCriterionFromDraft,
  filterMenuConditionOperatorNeedsValue,
  getDefaultFilterMenuConditionValueOperator,
  getFilterMenuConditionOperators,
  getInitialFilterMenuDraftState,
  isFilterMenuConditionReady,
  type FilterHeaderColorOption,
  type FilterHeaderOption,
} from "../filter-menu";

const numberOptions: FilterHeaderOption[] = [
  { key: "equals:1.5", label: "1,5", count: 1, criterion: { type: "equals", value: 1.5 } },
  { key: "equals:3", label: "3", count: 1, criterion: { type: "equals", value: 3 } },
  { key: "equals:12.5", label: "12,5", count: 1, criterion: { type: "equals", value: 12.5 } },
];

describe("filter menu draft helpers", () => {
  it("builds localized numeric condition criteria", () => {
    const selectedKeys = buildDefaultFilterMenuSelection(numberOptions);
    const criterion = buildFilterMenuCriterionFromDraft(
      {
        mode: "conditions",
        relation: "and",
        firstCondition: { operator: "greaterThan", value: "2,5" },
        secondCondition: { operator: "chooseOne", value: "" },
        selectedKeys,
        selectedFilterColorKey: "",
      },
      numberOptions,
      [],
      "number",
      "fr-FR",
      "dmy",
      ",",
      ".",
    );

    expect(criterion).toEqual({ type: "greaterThan", value: 2.5 });
    expect(isFilterMenuConditionReady({ operator: "greaterThan", value: "2,5" })).toBe(true);
    expect(areFilterCriteriaEqual(criterion, { type: "greaterThan", value: 2.5 })).toBe(true);

    const activeDraft = getInitialFilterMenuDraftState(
      numberOptions,
      [],
      "number",
      "fr-FR",
      "dmy",
      criterion ?? undefined,
      ",",
    );
    expect(activeDraft.firstCondition).toEqual({ operator: "greaterThan", value: "2,5" });
  });

  it("initializes active color criteria as color draft state", () => {
    const colorOptions: FilterHeaderColorOption[] = [
      { key: "bgColor:#34a853", target: "bgColor", color: "#34a853" },
    ];

    const draft = getInitialFilterMenuDraftState(
      numberOptions,
      colorOptions,
      "number",
      "en-US",
      "mdy",
      { type: "color", target: "bgColor", color: "#34a853" },
    );

    expect(draft.mode).toBe("color");
    expect(draft.selectedFilterColorKey).toBe("bgColor:#34a853");
    expect(draft.selectedKeys).toEqual(buildDefaultFilterMenuSelection(numberOptions));
  });

  it("reports condition operators by column value type", () => {
    expect(getFilterMenuConditionOperators("text")).toContain("beginsWith");
    expect(getFilterMenuConditionOperators("number")).toContain("greaterThan");
    expect(getFilterMenuConditionOperators("date")).toContain("dateBefore");
    expect(getFilterMenuConditionOperators("boolean")).toEqual([
      "equals",
      "notEquals",
      "blank",
      "nonBlank",
    ]);
    expect(filterMenuConditionOperatorNeedsValue("blank")).toBe(false);
    expect(getDefaultFilterMenuConditionValueOperator("date")).toBe("dateEquals");
  });
});

it.each([
  ["31.12.2022", {type: "dateEquals", value: 44926}], ["1/2", undefined], ["2/2022", undefined],
  ["25:00", undefined], ["Feb-2", undefined],
] as const)("filter menu retains input grammar for %s", (value, expected) => {
  expect(buildFilterMenuCriterionFromDraft({mode: "conditions", relation: "and",
    firstCondition: {operator: "dateEquals", value}, secondCondition: {operator: "chooseOne", value: ""},
    selectedKeys: new Set(), selectedFilterColorKey: ""}, [], [], "date", "fr-FR", "dmy", ",", ".")).toEqual(expected);
});

it('DUR-b date filter fractions use the explicit workbook decimal separator', () => {
  const draft = (value: string) => ({mode: 'conditions' as const, relation: 'and' as const,
    firstCondition: {operator: 'dateEquals' as const, value}, secondCondition: {operator: 'chooseOne' as const, value: ''},
    selectedKeys: new Set<string>(), selectedFilterColorKey: ''});
  expect(buildFilterMenuCriterionFromDraft(draft('1/2/2024 12:30:15,5'), [], [], 'date', 'en-US', 'mdy', ',', '.'))
    .toEqual({type: 'dateEquals', value: 45293 + 45015.5/86400});
  expect(buildFilterMenuCriterionFromDraft(draft('1/2/2024 12:30:15.5'), [], [], 'date', 'en-US', 'mdy', ',', '.')).toBeUndefined();
});
