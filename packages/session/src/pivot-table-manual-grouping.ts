import { normalizeBounds } from "@msheet/core/bounds";
import type { NumericBackend } from "@msheet/core/numeric";
import type {
  CellCoord,
  CellValue,
  SelectionState,
} from "@msheet/core/types";
import {
  arePivotCellValuesEqual,
  clonePivotCellValue,
  createPivotCellValueKey,
  getPivotManualGroupingFieldId,
  getPivotManualGroupingMemberId,
  isPivotBaseFieldValueCalculation,
} from "@msheet/pivot";
import type {
  PivotDefinition,
  PivotManualGroupingRule,
} from "@msheet/core/pivot-definition";
import type {
  PivotGeneratedCellMatch,
  SpreadsheetEngine,
  SpreadsheetPivotTable,
} from "@msheet/workbook";
import type {
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableManualGroupingReadModel,
  SpreadsheetPivotTableManualGroupingSettingsReadModel,
} from "./pivot-table-session";
import { createPivotFilterMembers } from "./pivot-table-filter-read-model";

type ManualGroupingCommand = Extract<
  SpreadsheetPivotTableCommand,
  {
    kind:
      | "configurePivotTableManualGrouping"
      | "groupPivotTableItems"
      | "ungroupPivotTableItems";
  }
>;

export type PreparedPivotTableManualGroupingCommand =
  | {
      ok: true;
      changed: false;
    }
  | {
      ok: true;
      changed: true;
      definition: PivotDefinition;
    }
  | {
      ok: false;
    };

export function createPivotTableManualGroupingReadModel(
  engine: SpreadsheetEngine,
  state: {
    activeSheetId: string;
    editingCell: CellCoord | null;
    selection: SelectionState;
  },
): SpreadsheetPivotTableManualGroupingReadModel | null {
  if (state.editingCell || state.selection.ranges.length === 0) return null;
  const activeMatch = engine.getPivotGeneratedCell(
    state.activeSheetId,
    state.selection.activeCell.row,
    state.selection.activeCell.col,
  );
  if (!activeMatch) return null;
  const pivotTable = engine.getPivotTable(activeMatch.pivotTableId);
  if (!pivotTable) return null;

  const selectedCells = getSelectedPivotMemberCells(
    engine,
    state.activeSheetId,
    state.selection,
    activeMatch,
  );
  if (!selectedCells || selectedCells.length === 0) return null;
  const role = selectedCells[0]!.role;
  const selectedFieldId = selectedCells[0]!.fieldId!;
  if (selectedCells.some((cell) => (
    cell.role !== role || cell.fieldId !== selectedFieldId
  ))) {
    return null;
  }

  const existingRule = pivotTable.definition.manualGroupings.find((rule) => (
    getPivotManualGroupingFieldId(rule.fieldId) === selectedFieldId
  ));
  const sourceFieldId = existingRule?.fieldId ?? selectedFieldId;
  if (!canManuallyGroupField(pivotTable, sourceFieldId)) return null;

  const numericBackend = engine.getNumericBackend();
  const selectedValues = deduplicatePivotCellValues(
    selectedCells.map((cell) => cell.value),
    numericBackend,
  );
  const selectedGroupIds = existingRule
    ? selectedValues.flatMap((value) => {
        const group = existingRule.groups.find((candidate) => (
          typeof value === "string" && candidate.name === value
        ));
        return group ? [group.id] : [];
      })
    : [];
  if (
    existingRule
    && selectedGroupIds.length === selectedValues.length
    && selectedGroupIds.length > 0
  ) {
    return {
      ungroupCommand: {
        kind: "ungroupPivotTableItems",
        pivotTableId: pivotTable.id,
        fieldId: sourceFieldId,
        groupIds: selectedGroupIds,
      },
    };
  }
  if (
    selectedValues.length < 2
    || selectedGroupIds.length > 0
    || existingRule?.groups.some((group) => (
      group.items.some((item) => selectedValues.some((selected) => (
        arePivotCellValuesEqual(item, selected, numericBackend)
      )))
    ))
  ) {
    return null;
  }

  const groupIdentity = createNextPivotManualGroupIdentity(
    pivotTable,
    sourceFieldId,
    engine.getPivotTableResultState(pivotTable.id)?.sourceMembers ?? [],
  );
  return {
    groupCommand: {
      kind: "groupPivotTableItems",
      pivotTableId: pivotTable.id,
      fieldId: sourceFieldId,
      groupId: groupIdentity.id,
      name: groupIdentity.name,
      items: selectedValues,
    },
  };
}

export function preparePivotTableManualGroupingCommand(
  engine: SpreadsheetEngine,
  pivotTable: SpreadsheetPivotTable,
  command: ManualGroupingCommand,
): PreparedPivotTableManualGroupingCommand {
  if (command.kind === "groupPivotTableItems") {
    return prepareGroupCommand(engine, pivotTable, command);
  }
  if (command.kind === "ungroupPivotTableItems") {
    return prepareUngroupCommand(pivotTable, command);
  }
  return prepareConfigureCommand(engine, pivotTable, command);
}

export function clonePivotManualGroupingRule(
  rule: PivotManualGroupingRule,
): PivotManualGroupingRule {
  return {
    fieldId: rule.fieldId,
    fieldName: rule.fieldName,
    groups: rule.groups.map(clonePivotManualGroup),
  };
}

export function createPivotTableManualGroupingSettingsReadModel(
  pivotTable: SpreadsheetPivotTable,
  rule: PivotManualGroupingRule,
  resolved: Parameters<typeof createPivotFilterMembers>[0],
  numericBackend: NumericBackend,
): SpreadsheetPivotTableManualGroupingSettingsReadModel {
  const memberLabelByKey = new Map(
    createPivotFilterMembers(
      resolved,
      rule.fieldId,
      numericBackend,
    ).map((member) => [
      createPivotCellValueKey(member.value, numericBackend),
      member.label,
    ]),
  );
  const groups = rule.groups.map((group) => ({
    id: group.id,
    name: group.name,
    itemLabels: group.items.map((item) => (
      memberLabelByKey.get(createPivotCellValueKey(item, numericBackend))
      ?? String(item ?? "")
    )),
  }));
  return {
    fieldName: rule.fieldName,
    groups,
    applyCommand: {
      kind: "configurePivotTableManualGrouping",
      pivotTableId: pivotTable.id,
      fieldId: rule.fieldId,
      fieldName: rule.fieldName,
      groups: groups.map(({ id, name }) => ({ id, name })),
    },
  };
}

function getSelectedPivotMemberCells(
  engine: SpreadsheetEngine,
  sheetId: string,
  selection: SelectionState,
  activeMatch: PivotGeneratedCellMatch,
): PivotGeneratedCellMatch["cell"][] | null {
  const selectedCells: PivotGeneratedCellMatch["cell"][] = [];
  const seenMemberIds = new Set<string>();
  for (const range of selection.ranges) {
    const bounds = normalizeBounds(range);
    const top = Math.max(bounds.topLeft.row, activeMatch.region.range.start.row);
    const left = Math.max(bounds.topLeft.col, activeMatch.region.range.start.col);
    const bottom = Math.min(
      bounds.bottomRight.row,
      activeMatch.region.range.end.row,
    );
    const right = Math.min(
      bounds.bottomRight.col,
      activeMatch.region.range.end.col,
    );
    if (top > bottom || left > right) continue;
    if ((bottom - top + 1) * (right - left + 1) > 10_000) return null;
    for (let row = top; row <= bottom; row += 1) {
      for (let col = left; col <= right; col += 1) {
        const match = engine.getPivotGeneratedCell(sheetId, row, col);
        if (
          !match
          || match.pivotTableId !== activeMatch.pivotTableId
          || (
            match.cell.role !== "rowMember"
            && match.cell.role !== "columnMember"
          )
          || !match.cell.fieldId
          || !match.cell.memberId
          || seenMemberIds.has(match.cell.memberId)
        ) {
          continue;
        }
        seenMemberIds.add(match.cell.memberId);
        selectedCells.push(match.cell);
      }
    }
  }
  return selectedCells;
}

function canManuallyGroupField(
  pivotTable: SpreadsheetPivotTable,
  fieldId: string,
): boolean {
  const definition = pivotTable.definition;
  return (
    definition.rowFieldIds.includes(fieldId)
    || definition.columnFieldIds.includes(fieldId)
  )
    && !definition.dateGroupings.some((rule) => rule.fieldId === fieldId)
    && !definition.numericGroupings.some((rule) => rule.fieldId === fieldId);
}

function prepareGroupCommand(
  engine: SpreadsheetEngine,
  pivotTable: SpreadsheetPivotTable,
  command: Extract<ManualGroupingCommand, { kind: "groupPivotTableItems" }>,
): PreparedPivotTableManualGroupingCommand {
  const definition = pivotTable.definition;
  if (!canManuallyGroupField(pivotTable, command.fieldId)) {
    return { ok: false };
  }
  const numericBackend = engine.getNumericBackend();
  const items = deduplicatePivotCellValues(command.items, numericBackend);
  const groupingIndex = definition.manualGroupings.findIndex((rule) => (
    rule.fieldId === command.fieldId
  ));
  const currentRule = groupingIndex >= 0
    ? definition.manualGroupings[groupingIndex]
    : undefined;
  const name = command.name.trim();
  const groupedItemKeys = new Set(
    currentRule?.groups.flatMap((group) => (
      group.items.map((item) => createPivotCellValueKey(
        item,
        numericBackend,
      ))
    )) ?? [],
  );
  if (
    items.length < 2
    || command.groupId.length === 0
    || name.length === 0
    || name.length > 255
    || currentRule?.groups.some((group) => (
      group.id === command.groupId || group.name === name
    ))
    || items.some((item) => (
      groupedItemKeys.has(createPivotCellValueKey(item, numericBackend))
    ))
  ) {
    return { ok: false };
  }

  const nextRule: PivotManualGroupingRule = {
    fieldId: command.fieldId,
    fieldName: currentRule?.fieldName
      ?? `${getPivotSourceFieldName(engine, pivotTable, command.fieldId)} Groups`,
    groups: [
      ...(currentRule?.groups ?? []).map(clonePivotManualGroup),
      {
        id: command.groupId,
        name,
        items,
      },
    ],
  };
  const manualGroupings = definition.manualGroupings.map(
    clonePivotManualGroupingRule,
  );
  if (groupingIndex >= 0) {
    manualGroupings[groupingIndex] = nextRule;
  } else {
    manualGroupings.push(nextRule);
  }
  return {
    ok: true,
    changed: true,
    definition: {
      ...definition,
      manualGroupings,
      collapsedRowMemberIds: [],
      collapsedColumnMemberIds: [],
      filters: definition.filters.filter((filter) => (
        filter.kind === "items"
        || filter.kind === "slicerItems"
        || filter.fieldId !== command.fieldId
      )),
      sort: definition.sort.filter((rule) => (
        rule.fieldId !== command.fieldId
      )),
      subtotals: definition.subtotals.filter((rule) => (
        rule.fieldId !== command.fieldId
      )),
      showItemsWithNoDataFieldIds:
        definition.showItemsWithNoDataFieldIds.filter((fieldId) => (
          fieldId !== command.fieldId
        )),
    },
  };
}

function prepareUngroupCommand(
  pivotTable: SpreadsheetPivotTable,
  command: Extract<ManualGroupingCommand, { kind: "ungroupPivotTableItems" }>,
): PreparedPivotTableManualGroupingCommand {
  const groupingIndex = pivotTable.definition.manualGroupings.findIndex(
    (rule) => rule.fieldId === command.fieldId,
  );
  if (groupingIndex < 0) return { ok: true, changed: false };
  const groupIds = new Set(command.groupIds);
  if (groupIds.size === 0) return { ok: false };
  const currentRule = pivotTable.definition.manualGroupings[groupingIndex]!;
  const groups = currentRule.groups.filter((group) => (
    !groupIds.has(group.id)
  ));
  if (groups.length === currentRule.groups.length) return { ok: false };

  const manualGroupings = pivotTable.definition.manualGroupings.map(
    clonePivotManualGroupingRule,
  );
  if (groups.length === 0) {
    manualGroupings.splice(groupingIndex, 1);
  } else {
    manualGroupings[groupingIndex] = {
      fieldId: currentRule.fieldId,
      fieldName: currentRule.fieldName,
      groups: groups.map(clonePivotManualGroup),
    };
  }
  const groupedFieldId = getPivotManualGroupingFieldId(currentRule.fieldId);
  const removingGrouping = groups.length === 0;
  return {
    ok: true,
    changed: true,
    definition: {
      ...pivotTable.definition,
      manualGroupings,
      collapsedRowMemberIds: [],
      collapsedColumnMemberIds: [],
      measures: pivotTable.definition.measures.map((measure) => (
        reconcileManualGroupingValueCalculation(
          measure,
          currentRule.fieldId,
          groupedFieldId,
          groupIds,
          removingGrouping,
        )
      )),
      ...(removingGrouping
        ? {
            filters: pivotTable.definition.filters.filter((filter) => (
              filter.kind === "items"
              || filter.kind === "slicerItems"
              || filter.fieldId !== groupedFieldId
            )),
            sort: pivotTable.definition.sort.filter(
              (rule) => rule.fieldId !== groupedFieldId,
            ),
            subtotals: pivotTable.definition.subtotals.filter(
              (rule) => rule.fieldId !== groupedFieldId,
            ),
            showItemsWithNoDataFieldIds:
              pivotTable.definition.showItemsWithNoDataFieldIds.filter(
                (fieldId) => fieldId !== groupedFieldId,
              ),
          }
        : {}),
    },
  };
}

function reconcileManualGroupingValueCalculation(
  measure: PivotDefinition["measures"][number],
  sourceFieldId: string,
  groupedFieldId: string,
  removedGroupIds: ReadonlySet<string>,
  removingGrouping: boolean,
): PivotDefinition["measures"][number] {
  const valueCalculation = measure.valueCalculation;
  if (
    !isPivotBaseFieldValueCalculation(valueCalculation)
    || valueCalculation.baseFieldId !== groupedFieldId
  ) {
    return measure;
  }
  if (
    (valueCalculation.kind === "differenceFrom"
      || valueCalculation.kind === "percentDifferenceFrom")
    && valueCalculation.baseItem.kind === "item"
  ) {
    const groupId = getPivotManualGroupingMemberId(
      valueCalculation.baseItem.value,
    );
    if (groupId && removedGroupIds.has(groupId)) {
      return removePivotMeasureValueCalculation(measure);
    }
  }
  if (!removingGrouping) return measure;
  return {
    ...measure,
    valueCalculation: {
      ...valueCalculation,
      baseFieldId: sourceFieldId,
    },
  };
}

function removePivotMeasureValueCalculation(
  measure: PivotDefinition["measures"][number],
): PivotDefinition["measures"][number] {
  const { valueCalculation: _valueCalculation, ...baseMeasure } = measure;
  return baseMeasure;
}

function prepareConfigureCommand(
  engine: SpreadsheetEngine,
  pivotTable: SpreadsheetPivotTable,
  command: Extract<
    ManualGroupingCommand,
    { kind: "configurePivotTableManualGrouping" }
  >,
): PreparedPivotTableManualGroupingCommand {
  const groupingIndex = pivotTable.definition.manualGroupings.findIndex(
    (rule) => rule.fieldId === command.fieldId,
  );
  if (groupingIndex < 0) return { ok: false };
  const currentRule = pivotTable.definition.manualGroupings[groupingIndex]!;
  if (
    command.groups.length !== currentRule.groups.length
    || command.groups.some((group, index) => (
      group.id !== currentRule.groups[index]?.id
    ))
  ) {
    return { ok: false };
  }

  const fieldName = command.fieldName.trim();
  const names = command.groups.map((group) => group.name.trim());
  if (
    fieldName.length === 0
    || fieldName.length > 255
    || names.some((name) => name.length === 0 || name.length > 255)
    || new Set(names).size !== names.length
  ) {
    return { ok: false };
  }

  const numericBackend = engine.getNumericBackend();
  const groupedItemKeys = new Set(currentRule.groups.flatMap((group) => (
    group.items.map((item) => createPivotCellValueKey(item, numericBackend))
  )));
  const sourceMemberKeys = new Set(
    (engine.getPivotTableResultState(pivotTable.id)?.sourceMembers ?? [])
      .filter((member) => member.fieldId === command.fieldId)
      .map((member) => createPivotCellValueKey(member.value, numericBackend)),
  );
  if (names.some((name) => {
    const key = createPivotCellValueKey(name, numericBackend);
    return sourceMemberKeys.has(key) && !groupedItemKeys.has(key);
  })) {
    return { ok: false };
  }

  if (
    fieldName === currentRule.fieldName
    && names.every((name, index) => name === currentRule.groups[index]?.name)
  ) {
    return { ok: true, changed: false };
  }

  const manualGroupings = pivotTable.definition.manualGroupings.map(
    clonePivotManualGroupingRule,
  );
  manualGroupings[groupingIndex] = {
    fieldId: currentRule.fieldId,
    fieldName,
    groups: currentRule.groups.map((group, index) => ({
      ...clonePivotManualGroup(group),
      name: names[index]!,
    })),
  };
  return {
    ok: true,
    changed: true,
    definition: {
      ...pivotTable.definition,
      manualGroupings,
    },
  };
}

function deduplicatePivotCellValues(
  values: readonly CellValue[],
  numericBackend: NumericBackend,
): CellValue[] {
  const seen = new Set<string>();
  const result: CellValue[] = [];
  for (const value of values) {
    const key = createPivotCellValueKey(value, numericBackend);
    if (seen.has(key)) continue;
    seen.add(key);
    result.push(clonePivotCellValue(value));
  }
  return result;
}

function clonePivotManualGroup(
  group: PivotManualGroupingRule["groups"][number],
): PivotManualGroupingRule["groups"][number] {
  return {
    id: group.id,
    name: group.name,
    items: group.items.map(clonePivotCellValue),
  };
}

function createNextPivotManualGroupIdentity(
  pivotTable: SpreadsheetPivotTable,
  fieldId: string,
  sourceMembers: readonly {
    fieldId: string;
    value: CellValue;
  }[],
): { id: string; name: string } {
  const existingGroups = pivotTable.definition.manualGroupings.find((rule) => (
    rule.fieldId === fieldId
  ))?.groups ?? [];
  const usedIds = new Set(existingGroups.map((group) => group.id));
  const usedNames = new Set([
    ...existingGroups.map((group) => group.name),
    ...sourceMembers.flatMap((member) => (
      member.fieldId === fieldId && typeof member.value === "string"
        ? [member.value]
        : []
    )),
  ]);
  for (let index = 1; ; index += 1) {
    const id = `${fieldId}:manual-group:${index}`;
    const name = `Group${index}`;
    if (!usedIds.has(id) && !usedNames.has(name)) return { id, name };
  }
}

function getPivotSourceFieldName(
  engine: SpreadsheetEngine,
  pivotTable: SpreadsheetPivotTable,
  fieldId: string,
): string {
  return engine.getPivotTableResultState(pivotTable.id)
    ?.sourceFields?.find((field) => field.id === fieldId)?.name
    ?? fieldId;
}
