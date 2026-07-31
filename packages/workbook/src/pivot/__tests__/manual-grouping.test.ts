import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import { describe, expect, it } from "vitest";
import {
  computePivotResult,
  computePivotTabularLayout,
  getPivotManualGroupingFieldId,
  getPivotManualGroupingMemberValue,
  materializePivotManualGroupings,
  type PivotDefinition,
  type ResolvedPivotSource,
} from "../../index";

const sourceId = "orders";
const regionFieldId = `${sourceId}:field:1`;
const salesFieldId = `${sourceId}:field:2`;

function numeric(value: number) {
  return numberBackend.fromNumber(value);
}

function createResolvedSource(): ResolvedPivotSource {
  const regions = ["East", "North", "South", "West"];
  return {
    source: {
      id: sourceId,
      kind: "range",
      revision: 1,
      sheetId: "sheet-1",
      range: {
        start: { row: 0, col: 0 },
        end: { row: regions.length, col: 1 },
      },
      fieldIds: [regionFieldId, salesFieldId],
    },
    sheetId: "sheet-1",
    fields: [
      {
        id: regionFieldId,
        name: "Region",
        kind: "text",
        sourceColumn: 0,
      },
      {
        id: salesFieldId,
        name: "Sales",
        kind: "number",
        sourceColumn: 1,
      },
    ],
    records: regions.map((region, index) => ({
      [regionFieldId]: region,
      [salesFieldId]: numeric(index + 1),
    })),
    sourceRows: regions.map((_, index) => index + 1),
    headerRow: 0,
    dataRange: {
      start: { row: 1, col: 0 },
      end: { row: regions.length, col: 1 },
    },
  };
}

function createDefinition(
  axis: "row" | "column" = "row",
): PivotDefinition {
  return {
    rowFieldIds: axis === "row" ? [regionFieldId] : [],
    columnFieldIds: axis === "column" ? [regionFieldId] : [],
    filters: [],
    measures: [{
      id: "sales-sum",
      sourceFieldId: salesFieldId,
      caption: "Sum of Sales",
      summarizeBy: "sum",
    }],
    manualGroupings: [{
      fieldId: regionFieldId,
      fieldName: "Region Groups",
      groups: [{
        id: `${regionFieldId}:manual-group:1`,
        name: "Group1",
        items: ["East", "North"],
      }],
    }],
  };
}

describe("PivotTable manual item grouping", () => {
  it("rolls selected source members into a durable derived axis member", () => {
    const source = createResolvedSource();
    const definition = createDefinition();
    const materialized = materializePivotManualGroupings(
      source,
      definition,
      numberBackend,
    );
    const groupedFieldId = getPivotManualGroupingFieldId(regionFieldId);
    const groupValue = getPivotManualGroupingMemberValue(
      `${regionFieldId}:manual-group:1`,
    );

    expect(materialized.definition.rowFieldIds).toEqual([groupedFieldId]);
    expect(materialized.fields[materialized.fields.length - 1]).toMatchObject({
      id: groupedFieldId,
      name: "Region Groups",
      kind: "text",
      manualGrouping: {
        sourceFieldId: regionFieldId,
        groups: [{
          id: `${regionFieldId}:manual-group:1`,
          name: "Group1",
        }],
      },
    });
    expect(materialized.records.map((record) => record[groupedFieldId]))
      .toEqual([groupValue, groupValue, "South", "West"]);

    const result = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
    });
    expect(result.rowTree.map((member) => member.value)).toEqual([
      groupValue,
      "South",
      "West",
    ]);
    expect(result.rowTree.map((member) => member.displayValue)).toEqual([
      "Group1",
      "South",
      "West",
    ]);
    expect(result.rowTree[0]).toMatchObject({
      memberKey: expect.stringContaining("manual-group:"),
    });
    expect(result.cells.map((cell) => (
      isNumericValue(cell.value)
        ? numericToApproxNumber(cell.value)
        : cell.value
    ))).toEqual([3, 3, 4, 10]);

    const layout = computePivotTabularLayout({
      fields: materialized.fields,
      definition: materialized.definition,
      result,
    });
    expect(layout.cells.find((cell) => (
      cell.role === "rowFieldHeader"
    ))?.value).toBe("Region Groups");
    expect(layout.cells.some((cell) => (
      cell.role === "rowMember" && cell.value === "Group1"
    ))).toBe(true);
  });

  it("preserves generated member identity when group captions are renamed", () => {
    const source = createResolvedSource();
    const originalResult = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition: createDefinition(),
    });
    const originalGroupId = originalResult.rowTree[0]?.id;

    const renamedDefinition = {
      ...createDefinition(),
      manualGroupings: [{
        fieldId: regionFieldId,
        fieldName: "Territories",
        groups: [{
          id: `${regionFieldId}:manual-group:1`,
          name: "Atlantic",
          items: ["East", "North"],
        }],
      }],
    };
    const renamed = materializePivotManualGroupings(
      source,
      renamedDefinition,
      numberBackend,
    );
    const renamedResult = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition: renamedDefinition,
    });

    expect(renamed.fields[renamed.fields.length - 1]?.name)
      .toBe("Territories");
    expect(renamedResult.rowTree[0]).toMatchObject({
      id: originalGroupId,
      value: getPivotManualGroupingMemberValue(
        `${regionFieldId}:manual-group:1`,
      ),
      displayValue: "Atlantic",
    });
    const renamedLayout = computePivotTabularLayout({
      fields: renamed.fields,
      definition: renamed.definition,
      result: renamedResult,
    });
    expect(renamedLayout.cells.some((cell) => (
      cell.role === "rowMember" && cell.value === "Atlantic"
    ))).toBe(true);
  });

  it("translates explicit base items into stable manual-group members", () => {
    const source = createResolvedSource();
    const definition: PivotDefinition = {
      ...createDefinition(),
      measures: [{
        ...createDefinition().measures[0]!,
        valueCalculation: {
          kind: "differenceFrom",
          baseFieldId: regionFieldId,
          baseItem: { kind: "item", value: "East" },
        },
      }],
    };
    const materialized = materializePivotManualGroupings(
      source,
      definition,
      numberBackend,
    );
    const groupValue = getPivotManualGroupingMemberValue(
      `${regionFieldId}:manual-group:1`,
    );

    expect(materialized.definition.measures[0]?.valueCalculation).toEqual({
      kind: "differenceFrom",
      baseFieldId: getPivotManualGroupingFieldId(regionFieldId),
      baseItem: { kind: "item", value: groupValue },
    });
    expect(computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
    }).cells.some((cell) => cell.value !== null)).toBe(true);
  });

  it("groups column axes and remaps derived-axis features", () => {
    const definition = {
      ...createDefinition("column"),
      subtotals: [{ fieldId: regionFieldId, mode: "automatic" as const }],
      showItemsWithNoDataFieldIds: [regionFieldId],
      sort: [{
        fieldId: regionFieldId,
        direction: "descending" as const,
        by: { kind: "label" as const },
      }],
    };
    const materialized = materializePivotManualGroupings(
      createResolvedSource(),
      definition,
      numberBackend,
    );
    const groupedFieldId = getPivotManualGroupingFieldId(regionFieldId);

    expect(materialized.definition.columnFieldIds).toEqual([groupedFieldId]);
    expect(materialized.definition.subtotals).toEqual([{
      fieldId: groupedFieldId,
      mode: "automatic",
    }]);
    expect(materialized.definition.showItemsWithNoDataFieldIds)
      .toEqual([groupedFieldId]);
    expect(materialized.definition.sort[0]?.fieldId).toBe(groupedFieldId);
  });

  it("retains dormant group items when source members temporarily disappear", () => {
    const source = createResolvedSource();
    const materialized = materializePivotManualGroupings(
      {
        ...source,
        records: source.records.filter((record) => (
          record[regionFieldId] !== "North"
        )),
      },
      createDefinition(),
      numberBackend,
    );
    const groupedFieldId = getPivotManualGroupingFieldId(regionFieldId);
    const groupValue = getPivotManualGroupingMemberValue(
      `${regionFieldId}:manual-group:1`,
    );

    expect(materialized.records.map((record) => record[groupedFieldId]))
      .toEqual([groupValue, "South", "West"]);
    expect(materialized.definition.manualGroupings[0]?.groups[0]?.items)
      .toEqual(["East", "North"]);
  });

  it("filters grouped axes with stable group keys instead of raw members", () => {
    const source = createResolvedSource();
    const groupValue = getPivotManualGroupingMemberValue(
      `${regionFieldId}:manual-group:1`,
    );
    const definition: PivotDefinition = {
      ...createDefinition(),
      filters: [{
        id: "region-items",
        kind: "axisItems",
        fieldId: regionFieldId,
        mode: "include",
        items: ["East"],
      }],
    };
    const materialized = materializePivotManualGroupings(
      source,
      definition,
      numberBackend,
    );

    expect(materialized.definition.filters).toEqual([{
      id: "region-items",
      kind: "axisItems",
      fieldId: getPivotManualGroupingFieldId(regionFieldId),
      mode: "include",
      items: [groupValue],
    }]);
    const result = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
    });
    expect(result.rowTree.map((member) => member.value)).toEqual([groupValue]);
    expect(result.cells.map((cell) => (
      isNumericValue(cell.value)
        ? numericToApproxNumber(cell.value)
        : cell.value
    ))).toEqual([3, 3]);
  });

  it("rejects undersized, overlapping, colliding, and automatic-grouped items", () => {
    const source = createResolvedSource();
    const definitions: PivotDefinition[] = [
      {
        ...createDefinition(),
        manualGroupings: [{
          fieldId: regionFieldId,
          fieldName: "Region Groups",
          groups: [{
            id: "group-1",
            name: "Group1",
            items: ["East"],
          }],
        }],
      },
      {
        ...createDefinition(),
        manualGroupings: [{
          fieldId: regionFieldId,
          fieldName: "Region Groups",
          groups: [
            { id: "group-1", name: "Group1", items: ["East", "North"] },
            { id: "group-2", name: "Group2", items: ["North", "South"] },
          ],
        }],
      },
      {
        ...createDefinition(),
        manualGroupings: [{
          fieldId: regionFieldId,
          fieldName: "Region Groups",
          groups: [{
            id: "group-1",
            name: "West",
            items: ["East", "North"],
          }],
        }],
      },
      {
        ...createDefinition(),
        dateGroupings: [{
          fieldId: regionFieldId,
          levels: ["year"],
        }],
      },
    ];

    for (const definition of definitions) {
      expect(() => materializePivotManualGroupings(
        source,
        definition,
        numberBackend,
      )).toThrowError(expect.objectContaining({
        code: "invalidDefinition",
      }));
    }
  });
});
