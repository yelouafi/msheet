import { describe, expect, it } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import {
  createPersistedPivotDefinition,
  normalizePivotDefinition,
  PIVOT_DEFINITION_SCHEMA_VERSION,
  restorePersistedSpreadsheetPivotTable,
  type PersistedSpreadsheetPivotTableV6,
  type PivotDefinition,
} from "../index";

function sparseDefinition(): PivotDefinition {
  return {
    rowFieldIds: ["region"],
    columnFieldIds: [],
    filters: [],
    measures: [{
      id: "sales-sum",
      sourceFieldId: "sales",
      caption: "Sum of Sales",
      summarizeBy: "sum",
    }],
  };
}

describe("PivotDefinition normalization and persistence", () => {
  it("normalizes sparse authoring definitions into a complete runtime shape", () => {
    expect(normalizePivotDefinition(sparseDefinition())).toEqual({
      rowFieldIds: ["region"],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: "sales",
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
      collapsedRowMemberIds: [],
      collapsedColumnMemberIds: [],
      grandTotalMode: "rowsAndColumns",
      subtotals: [],
      reportLayout: "tabular",
      repeatItemLabels: true,
      dateGroupings: [],
      numericGroupings: [],
      manualGroupings: [],
      showItemsWithNoDataFieldIds: [],
      sort: [],
      style: {
        styleId: "none",
        showRowHeaders: true,
        showColumnHeaders: true,
        bandedRows: false,
        bandedColumns: false,
      },
    });
  });

  it("emits a versioned durable shape and removes persistence metadata on restore", () => {
    const persisted = createPersistedPivotDefinition({
      ...sparseDefinition(),
      measures: [{
        ...sparseDefinition().measures[0]!,
        valueCalculation: {
          kind: "percentDifferenceFrom",
          baseFieldId: "region",
          baseItem: { kind: "item", value: "North" },
        },
      }],
      collapsedRowMemberIds: ["region:north"],
      sort: [{
        fieldId: "region",
        direction: "descending",
        by: { kind: "label" },
      }],
      numericGroupings: [{
        fieldId: "amount",
        start: numberBackend.fromNumber(0),
        end: numberBackend.fromNumber(100),
        step: numberBackend.fromNumber(10),
      }],
      manualGroupings: [{
        fieldId: "region",
        fieldName: "Region Groups",
        groups: [{
          id: "region:manual-group:1",
          name: "Group1",
          items: ["East", "North"],
        }],
      }],
    });

    expect(persisted).toMatchObject({
      schemaVersion: PIVOT_DEFINITION_SCHEMA_VERSION,
      collapsedRowMemberIds: ["region:north"],
      grandTotalMode: "rowsAndColumns",
      reportLayout: "tabular",
      repeatItemLabels: true,
      measures: [{
        valueCalculation: {
          kind: "percentDifferenceFrom",
          baseFieldId: "region",
          baseItem: { kind: "item", value: "North" },
        },
      }],
      sort: [{
        fieldId: "region",
        direction: "descending",
        by: { kind: "label" },
      }],
      numericGroupings: [{
        fieldId: "amount",
        start: { kind: "number", value: 0 },
        end: { kind: "number", value: 100 },
        step: { kind: "number", value: 10 },
      }],
      manualGroupings: [{
        fieldId: "region",
        fieldName: "Region Groups",
        groups: [{
          id: "region:manual-group:1",
          name: "Group1",
          items: ["East", "North"],
        }],
      }],
    });

    const restored = restorePersistedSpreadsheetPivotTable({
      id: "pivot-1",
      name: "PivotTable1",
      sourceId: "source-1",
      sheetId: "sheet-1",
      anchor: { row: 0, col: 0 },
      definition: persisted,
      resultRevision: 1,
    }).definition;
    expect(restored).not.toHaveProperty("schemaVersion");
    expect(restored.collapsedRowMemberIds).not.toBe(
      persisted.collapsedRowMemberIds,
    );
    expect(restored.sort[0]).not.toBe(persisted.sort[0]);
    expect(restored.sort[0]?.by).not.toBe(persisted.sort[0]?.by);
    expect(restored.measures[0]?.valueCalculation).toEqual(
      persisted.measures[0]?.valueCalculation,
    );
    expect(restored.measures[0]?.valueCalculation).not.toBe(
      persisted.measures[0]?.valueCalculation,
    );
    expect(restored.numericGroupings).toEqual(persisted.numericGroupings);
    expect(restored.numericGroupings[0]).not.toBe(
      persisted.numericGroupings[0],
    );
    expect(restored.numericGroupings[0]?.start).not.toBe(
      persisted.numericGroupings[0]?.start,
    );
    expect(restored.manualGroupings).toEqual(persisted.manualGroupings);
    expect(restored.manualGroupings[0]).not.toBe(
      persisted.manualGroupings[0],
    );
    expect(restored.manualGroupings[0]?.groups[0]?.items).not.toBe(
      persisted.manualGroupings[0]?.groups[0]?.items,
    );
  });

  it("rejects unversioned and unknown persisted definitions", () => {
    const current = createPersistedPivotDefinition(sparseDefinition());
    const { schemaVersion: _schemaVersion, ...unversioned } = current;
    const createPersistedTable = (
      definition: unknown,
    ): PersistedSpreadsheetPivotTableV6 => ({
      id: "pivot-1",
      name: "PivotTable1",
      sourceId: "source-1",
      sheetId: "sheet-1",
      anchor: { row: 0, col: 0 },
      definition: definition as PersistedSpreadsheetPivotTableV6["definition"],
      resultRevision: 1,
    });

    expect(() => restorePersistedSpreadsheetPivotTable(
      createPersistedTable(unversioned),
    )).toThrow(
      "Unsupported persisted PivotDefinition schema version: undefined.",
    );
    expect(() => restorePersistedSpreadsheetPivotTable(
      createPersistedTable({ ...current, schemaVersion: 7 }),
    )).toThrow(
      "Unsupported persisted PivotDefinition schema version: 7.",
    );
  });
});
