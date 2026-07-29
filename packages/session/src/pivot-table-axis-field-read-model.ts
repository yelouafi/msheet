import type {
  PivotDefinition,
  PivotLabelFilter,
  PivotSortRule,
  SpreadsheetPivotTable,
} from "@msheet/workbook";
import type {
  SpreadsheetPivotTableLabelFilterReadModel,
  SpreadsheetPivotTableSortCommandOption,
} from "./pivot-table-session";

export interface SpreadsheetPivotTableAxisFieldReadModel {
  labelFilter: SpreadsheetPivotTableLabelFilterReadModel;
  sortOptionId: string;
  sortOptions: readonly SpreadsheetPivotTableSortCommandOption[];
}

export function createPivotTableAxisFieldReadModel(
  pivotTable: SpreadsheetPivotTable,
  definition: PivotDefinition,
  fieldId: string,
): SpreadsheetPivotTableAxisFieldReadModel {
  const currentRule = (definition.sort ?? []).find(
    (rule) => rule.fieldId === fieldId,
  );
  const sortOptions: SpreadsheetPivotTableSortCommandOption[] = [{
    id: "none",
    kind: "none",
    command: {
      kind: "clearPivotTableFieldSort",
      pivotTableId: pivotTable.id,
      fieldId,
    },
  }];

  for (const direction of ["ascending", "descending"] as const) {
    sortOptions.push({
      id: `label:${direction}`,
      kind: "label",
      direction,
      command: {
        kind: "setPivotTableFieldSort",
        pivotTableId: pivotTable.id,
        fieldId,
        direction,
        by: { kind: "label" },
      },
    });
  }
  for (const measure of definition.measures) {
    for (const direction of ["descending", "ascending"] as const) {
      sortOptions.push({
        id: `value:${measure.id}:${direction}`,
        kind: "value",
        direction,
        measureCaption: measure.caption,
        measureId: measure.id,
        command: {
          kind: "setPivotTableFieldSort",
          pivotTableId: pivotTable.id,
          fieldId,
          direction,
          by: {
            kind: "value",
            measureId: measure.id,
          },
        },
      });
    }
  }

  const filter = definition.filters.find((candidate) => (
    candidate.kind === "label" && candidate.fieldId === fieldId
  )) as PivotLabelFilter | undefined;
  const operator = filter?.operator ?? "contains";
  const value = filter?.value ?? "";

  return {
    labelFilter: {
      isActive: Boolean(filter),
      operator,
      value,
      applyCommand: {
        kind: "setPivotTableFieldLabelFilter",
        pivotTableId: pivotTable.id,
        fieldId,
        operator,
        value,
      },
      clearCommand: {
        kind: "clearPivotTableFieldLabelFilter",
        pivotTableId: pivotTable.id,
        fieldId,
      },
    },
    sortOptionId: currentRule
      ? getPivotSortOptionId(currentRule)
      : "none",
    sortOptions,
  };
}

function getPivotSortOptionId(rule: PivotSortRule): string {
  return rule.by.kind === "label"
    ? `label:${rule.direction}`
    : `value:${rule.by.measureId}:${rule.direction}`;
}
