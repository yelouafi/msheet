import {pivotNameKey} from "@msheet/core";
import {getWorkbookNumberFormatSettings} from "./workbook-format-options";
import {
  readWorkbookPivotSourceSettings,
  prepareWorkbookPivotSourceEdit,
  type WorkbookPivotSourceEdit,
} from "./workbook-pivot-source-edit";
import {coordToLabel} from "@msheet/core/cell-address";
import {resolveWorkbookReferenceInput} from "./workbook-reference-input";
import {
  prepareWorkbookPivotManualGrouping,
  type WorkbookPivotManualGroupingEdit,
} from "./workbook-pivot-manual-grouping";
import {numericToApproxNumber, resolveNumericSeparators} from "@msheet/core/numeric";
import {
  prepareWorkbookPivotGrouping,
  WORKBOOK_PIVOT_DATE_GROUPINGS,
  type WorkbookPivotGroupingEdit,
} from "./workbook-pivot-grouping";
import {
  prepareWorkbookPivotAxisPresentation,
  type WorkbookPivotAxisPresentationEdit,
} from "./workbook-pivot-axis-presentation";
import {getWorkbookPivotAxisFields} from "./workbook-pivot-axis-fields";
import {prepareWorkbookPivotAxisFilter, type WorkbookPivotAxisFilterEdit} from "./workbook-pivot-axis-filter";
import {prepareWorkbookPivotItemFilter, type WorkbookPivotItemFilterEdit} from "./workbook-pivot-item-filter";
import {
  prepareWorkbookPivotMeasure,
  WORKBOOK_PIVOT_AGGREGATIONS,
  type WorkbookPivotMeasurePatch,
} from "./workbook-pivot-measure";
import {
  prepareWorkbookPivotPresentation,
  type WorkbookPivotPresentationPatch,
} from "./workbook-pivot-presentation";
import {
  prepareWorkbookPivotFieldEdit,
  getWorkbookPivotFieldItems,
  canAddWorkbookPivotField,
  type WorkbookPivotFieldEdit,
} from "./workbook-pivot-field-edit";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

type Target = {readonly pivotId: string; readonly sheetId: string; readonly expectedRevision: number};
export type WorkbookPivotEditorCommand = Target & (
  | {readonly kind: "session.setPivotMemberExpanded"; readonly axis: "row" | "column"; readonly memberId: string; readonly expanded: boolean}
  | {readonly kind: "session.refreshPivot"}
  | {readonly kind: "session.refreshAllPivots"}
  | {readonly kind: "session.renamePivot"; readonly name: string}
  | {readonly kind: "session.deletePivot"}
  | {readonly kind: "session.patchPivotPresentation"; readonly patch: WorkbookPivotPresentationPatch}
  | {readonly kind: "session.editPivotSource"; readonly edit: WorkbookPivotSourceEdit}
  | {readonly kind: "session.duplicatePivotReport"; readonly destinationSheetId: string; readonly anchor: string; readonly name: string}
  | {readonly kind: "session.movePivotReport"; readonly destinationSheetId: string; readonly anchor: string}
  | {readonly kind: "session.editPivotManualGrouping"; readonly fieldId: string; readonly edit: WorkbookPivotManualGroupingEdit}
  | {readonly kind: "session.editPivotGrouping"; readonly fieldId: string; readonly edit: WorkbookPivotGroupingEdit}
  | {readonly kind: "session.editPivotAxisPresentation"; readonly fieldId: string; readonly edit: WorkbookPivotAxisPresentationEdit}
  | {readonly kind: "session.editPivotAxisFilter"; readonly fieldId: string; readonly edit: WorkbookPivotAxisFilterEdit}
  | {readonly kind: "session.editPivotItemFilter"; readonly filterId: string; readonly edit: WorkbookPivotItemFilterEdit}
  | {readonly kind: "session.patchPivotMeasure"; readonly measureId: string; readonly patch: WorkbookPivotMeasurePatch}
  | {readonly kind: "session.editPivotField"; readonly edit: WorkbookPivotFieldEdit}
);

/** These operations have report-scoped runtime preconditions and can complete
 * after an unrelated foreground edit. Source/placement/creation stay serialized. */
export function isBackgroundWorkbookPivotEditorCommand(command: WorkbookPivotEditorCommand): boolean {
  switch (command.kind) {
    case "session.setPivotMemberExpanded":
    case "session.refreshPivot":
    case "session.refreshAllPivots":
    case "session.patchPivotPresentation":
    case "session.editPivotManualGrouping":
    case "session.editPivotGrouping":
    case "session.editPivotAxisPresentation":
    case "session.editPivotAxisFilter":
    case "session.editPivotItemFilter":
    case "session.patchPivotMeasure":
    case "session.editPivotField": return true;
    default: return false;
  }
}

/** Navigation only; selecting an owner must not materialize its field inspector. */
export function getWorkbookActivePivotReport(snapshot: WorkbookSessionSnapshot) {
  const cell = snapshot.selection.activeCell;
  return snapshot.workbook.pivotReports().find(report => report.sheetId === snapshot.activeSheetId && (report.range
    ? cell.row >= report.range.start.row && cell.row <= report.range.end.row
      && cell.col >= report.range.start.col && cell.col <= report.range.end.col
    : cell.row === report.anchor.row && cell.col === report.anchor.col)) ?? null;
}
function derive(snapshot: WorkbookSessionSnapshot, pivotId?: string) {
  const workbook = snapshot.workbook;
  const id = pivotId ?? getWorkbookActivePivotReport(snapshot)?.id;
  const data = id ? workbook.pivotEditor(id) : null;
  if (!data) return null;
  const {report} = data, protection = workbook.sheet(report.sheetId).protection;
  const enabled = !snapshot.editing && workbook.sheets.some(sheet => sheet.id === report.sheetId && sheet.visibility === "visible")
    && (!protection || protection.permissions.pivotTables);
  const target = {pivotId: report.id, sheetId: report.sheetId, expectedRevision: workbook.revision};
  const areaNames = ["filters", "columns", "rows", "values"] as const;
  const fieldCommand = (edit: WorkbookPivotFieldEdit): WorkbookPivotEditorCommand | null => enabled ? {...target, kind: "session.editPivotField", edit} : null;
  const sourceFields = new Map(data.retained?.sourceFields.map(field => [field.id, field]));
  const effectiveFields = new Map(data.retained?.fields.map(field => [field.id, field]));
  const captions = new Map(report.definition.measures.map(measure => [measure.id, measure.caption]));
  const axisIds = new Set([...report.definition.rowFieldIds, ...report.definition.columnFieldIds]);
  const filterIds = new Set(getWorkbookPivotFieldItems(report.definition, "filters").map(item => item.fieldId));
  const fields = (data.retained?.sourceFields ?? []).map(field => {
    const placedIn = areaNames.filter(area => getWorkbookPivotFieldItems(report.definition, area).some(item => item.fieldId === field.id)), checked = placedIn.length > 0;
    return {...field, checked, placedIn, checkCommand: fieldCommand({kind: checked ? "uncheck" : "check", fieldId: field.id}),
      addCommands: areaNames.map(area => ({area, addsAnotherMeasure: area === "values" && report.definition.measures.some(measure => measure.sourceFieldId === field.id), command: canAddWorkbookPivotField(report.definition, field.id, area)
        ? fieldCommand({kind: "add", fieldId: field.id, area}) : null}))};
  });
  const areas = areaNames.map(area => {
    const items = getWorkbookPivotFieldItems(report.definition, area);
    return {area, items: items.map((item, index) => ({...item,
      name: area === "values" ? captions.get(item.id)!
        : sourceFields.get(item.fieldId)?.name ?? effectiveFields.get(item.fieldId)?.name ?? item.fieldId,
      manualGroupingAvailable: (area === "rows" || area === "columns") && sourceFields.has(item.fieldId)
        && !report.definition.dateGroupings.some(rule => rule.fieldId === item.fieldId) && !report.definition.numericGroupings.some(rule => rule.fieldId === item.fieldId),
      numericGrouping: (area === "rows" || area === "columns") && sourceFields.get(item.fieldId)?.kind === "number" ? (() => {
        const rule = report.definition.numericGroupings.find(rule => rule.fieldId === item.fieldId);
        const input = (value: Parameters<typeof numericToApproxNumber>[0] | undefined) => value ? String(numericToApproxNumber(value)).replace(".", resolveNumericSeparators(workbook.settings).decimalSeparator) : "";
        return {active: !!rule, start: input(rule?.start), end: input(rule?.end), step: input(rule?.step),
          target: enabled ? {...target, kind: "session.editPivotGrouping" as const, fieldId: item.fieldId} : null,
          clearCommand: enabled && rule ? {...target, kind: "session.editPivotGrouping" as const, fieldId: item.fieldId, edit: {kind: "clearNumeric" as const}} : null};
      })() : null,
      dateGrouping: (area === "rows" || area === "columns") && ["date", "date-time"].includes(sourceFields.get(item.fieldId)?.kind ?? "") ? {
        selectedKey: WORKBOOK_PIVOT_DATE_GROUPINGS.find(option => JSON.stringify(option.levels) === JSON.stringify(report.definition.dateGroupings.find(rule => rule.fieldId === item.fieldId)?.levels ?? []))?.key ?? "none",
        options: WORKBOOK_PIVOT_DATE_GROUPINGS.map(option => ({key: option.key, command: enabled ? {...target,
          kind: "session.editPivotGrouping" as const, fieldId: item.fieldId, edit: {kind: "date" as const, levels: option.levels}} : null})),
      } : null,
      moveCommands: areaNames.filter(destination => destination !== area).map(destination => ({area: destination,
        command: (sourceFields.has(item.fieldId) || effectiveFields.has(item.fieldId))
          && (destination === "values" || (destination === "filters" ? !filterIds.has(item.fieldId)
            : area === "rows" || area === "columns" || !axisIds.has(item.fieldId)))
          ? fieldCommand({kind: "move", itemId: item.id, fromArea: area, toArea: destination}) : null})),
      removeCommand: fieldCommand({kind: "remove", area, itemId: item.id}),
      moveEarlierCommand: index > 0 ? fieldCommand({kind: "move", fromArea: area, toArea: area, itemId: item.id, toIndex: index - 1}) : null,
      moveLaterCommand: index + 1 < items.length ? fieldCommand({kind: "move", fromArea: area, toArea: area, itemId: item.id, toIndex: index + 1}) : null,
    }))};
  });
  const presentationCommand = (patch: WorkbookPivotPresentationPatch): WorkbookPivotEditorCommand | null => enabled
    ? {...target, kind: "session.patchPivotPresentation", patch} : null;
  const reports = workbook.pivotReports();
  const refreshAllowed = enabled && reports.filter(sibling => sibling.sourceId === report.sourceId).every(sibling => {
    const protection = workbook.sheet(sibling.sheetId).protection;
    return !protection || protection.permissions.pivotTables;
  });
  const usedNames = new Set(reports.map(report => pivotNameKey(report.name)));
  let duplicateNumber = 1; while (usedNames.has(`PIVOTTABLE${duplicateNumber}`)) duplicateNumber++;
  const duplicateName = `PivotTable${duplicateNumber}`;
  const extent = data.retained?.range, sheet = workbook.sheet(report.sheetId);
  const duplicateAnchor = extent ? [{row: extent.end.row + 2, col: extent.start.col}, {row: extent.start.row, col: extent.end.col + 2}]
    .find(anchor => anchor.row + extent.end.row - extent.start.row < sheet.rows
      && anchor.col + extent.end.col - extent.start.col < sheet.columns) : null;
  const definition = report.definition;
  const presentation = {
    grandTotals: {mode: definition.grandTotalMode, options: (["rowsAndColumns", "rowsOnly", "columnsOnly", "off"] as const)
      .map(mode => ({mode, command: presentationCommand({grandTotalMode: mode})}))},
    reportLayout: {layout: definition.reportLayout, options: (["compact", "outline", "tabular"] as const)
      .map(layout => ({layout, command: presentationCommand({reportLayout: layout})}))},
    itemLabels: {repeat: definition.repeatItemLabels, isEffective: definition.reportLayout === "tabular", options: [true, false]
      .map(repeat => ({repeat, command: presentationCommand({repeatItemLabels: repeat})}))},
    style: {styleId: definition.style.styleId, isEffective: definition.style.styleId !== "none", presets: (["none", "lightGreen", "mediumGreen"] as const)
      .map(styleId => ({styleId, command: presentationCommand({style: {styleId}})})),
      options: (["showRowHeaders", "showColumnHeaders", "bandedRows", "bandedColumns"] as const)
        .map(id => ({id, checked: definition.style[id], command: presentationCommand({style: {[id]: !definition.style[id]}})})),
      resetCommand: presentationCommand({style: null})},
  };
  const measures = definition.measures.map(measure => ({...measure,
    target: enabled ? {...target, kind: "session.patchPivotMeasure" as const, measureId: measure.id} : null,
    aggregations: WORKBOOK_PIVOT_AGGREGATIONS.map(summarizeBy => ({summarizeBy, command: enabled
      ? {...target, kind: "session.patchPivotMeasure" as const, measureId: measure.id, patch: {summarizeBy}} : null})),
  }));
  return ownData({...target, enabled, ...data, fields, areas, presentation, measures, axisFields: getWorkbookPivotAxisFields(data),
    numberFormatSettings: getWorkbookNumberFormatSettings(workbook.settings),
    sourceSettings: readWorkbookPivotSourceSettings(snapshot, data, enabled),
    duplicateTarget: enabled ? {...target, kind: "session.duplicatePivotReport" as const} : null, duplicateName, duplicateAnchor: duplicateAnchor ? coordToLabel(duplicateAnchor) : "",
    placement: {sheetId: report.sheetId, anchor: coordToLabel(report.anchor),
      target: enabled ? {...target, kind: "session.movePivotReport" as const} : null,
      destinations: workbook.sheets.filter(sheet => sheet.visibility === "visible").map(sheet => ({id: sheet.id, name: sheet.name,
        enabled: !workbook.sheet(sheet.id).protection || workbook.sheet(sheet.id).protection!.permissions.pivotTables}))},
    refreshCommand: refreshAllowed ? {...target, kind: "session.refreshPivot" as const} : null,
    refreshAllCommand: enabled && reports.every(report => {
      const protection = workbook.sheet(report.sheetId).protection;
      return !protection || protection.permissions.pivotTables;
    }) ? {...target, kind: "session.refreshAllPivots" as const} : null,
    deleteCommand: enabled ? {...target, kind: "session.deletePivot" as const} : null});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string | undefined, ReturnType<typeof derive>>>();
/** Explicit owners remain available during reference picking across worksheets. */
export function getWorkbookPivotEditorReadModel(snapshot: WorkbookSessionSnapshot, pivotId?: string) {
  let models = cache.get(snapshot);
  if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(pivotId)) models.set(pivotId, derive(snapshot, pivotId));
  return models.get(pivotId) ?? null;
}
export type WorkbookPivotEditorReadModel = NonNullable<ReturnType<typeof getWorkbookPivotEditorReadModel>>;

export function prepareWorkbookPivotEditor(snapshot: WorkbookSessionSnapshot, command: WorkbookPivotEditorCommand) {
  if (command.kind === "session.setPivotMemberExpanded") {
    const workbook = snapshot.workbook, data = workbook.pivotEditor(command.pivotId), report = data?.report;
    const protection = report ? workbook.sheet(report.sheetId).protection : null;
    const range = data?.retained?.range;
    if (!report || report.sheetId !== command.sheetId || snapshot.editing || snapshot.formatPainter || !range
      || !workbook.sheets.some(sheet => sheet.id === report.sheetId && sheet.visibility === "visible")
      || protection && !protection.permissions.pivotTables || typeof command.expanded !== "boolean")
      return {status: "rejected" as const, code: "unavailable", message: "The PivotTable is unavailable for editing."};
    const member = workbook.pivotMemberControls(report.sheetId, range).find(member => member.pivotId === report.id && member.axis === command.axis && member.memberId === command.memberId);
    if (!member) return {status: "rejected" as const, code: "invalidPivotMember", message: "The PivotTable member is no longer expandable."};
    const key = command.axis === "row" ? "collapsedRowMemberIds" : "collapsedColumnMemberIds";
    const collapsed = report.definition[key] ?? [];
    const next = command.expanded ? collapsed.filter(id => id !== command.memberId) : [...new Set([...collapsed, command.memberId])];
    return {status: "prepared" as const, command: {kind: "pivot.setDefinitions" as const,
      updates: [{pivotId: report.id, definition: {...report.definition, [key]: next}}]}};
  }
  const model = getWorkbookPivotEditorReadModel(snapshot, command.pivotId);
  if (!model?.enabled || model.sheetId !== command.sheetId)
    return {status: "rejected" as const, code: "unavailable", message: "The PivotTable is unavailable for editing."};
  if (command.kind === "session.editPivotSource") {
    if (!model.sourceSettings.target) return {status: "rejected" as const, code: "unavailable", message: "A linked report does not permit source changes."};
    const prepared = prepareWorkbookPivotSourceEdit(snapshot, model, command.edit);
    if (prepared.status === "rejected") return prepared;
    return {status: "prepared" as const, command: {kind: "pivot.setSources" as const, updates: [{sourceId: model.source.id, source: prepared.source}]}};
  }
  if (command.kind === "session.movePivotReport" || command.kind === "session.duplicatePivotReport") {
    const destination = model.placement.destinations.find(sheet => sheet.id === command.destinationSheetId && sheet.enabled);
    const resolved = destination ? resolveWorkbookReferenceInput(snapshot.workbook, destination.id, command.anchor) : null;
    if (resolved?.ok && resolved.whole) return {status: "rejected" as const, code: "wholeAxisUnsupported", message: "Entire rows or columns are not supported here yet."};
    if (!resolved?.ok || resolved.sheetId !== destination?.id || resolved.range.start.row !== resolved.range.end.row || resolved.range.start.col !== resolved.range.end.col)
      return {status: "rejected" as const, code: "invalidPivotDestination", message: "Choose one cell in a visible, editable destination worksheet."};
    if (command.kind === "session.duplicatePivotReport") return {status: "prepared" as const,
      command: {kind: "pivot.duplicate" as const, pivotId: command.pivotId, name: command.name, sheetId: resolved.sheetId, anchor: resolved.range.start}};
    return {status: "prepared" as const, command: {kind: "pivot.setPlacements" as const,
      updates: [{pivotId: command.pivotId, sheetId: resolved.sheetId, anchor: resolved.range.start}]}};
  }
  if (command.kind === "session.editPivotManualGrouping") {
    const prepared = prepareWorkbookPivotManualGrouping(snapshot, command.pivotId, command.fieldId, command.edit);
    if (prepared.status === "rejected") return prepared;
    return {status: "prepared" as const, command: {kind: "pivot.setDefinitions" as const,
      updates: [{pivotId: command.pivotId, definition: prepared.definition}]}};
  }
  if (command.kind === "session.editPivotGrouping") {
    const prepared = prepareWorkbookPivotGrouping(model, command.fieldId, command.edit, snapshot.workbook.settings);
    if (prepared.status === "rejected") return prepared;
    return {status: "prepared" as const, command: {kind: "pivot.setDefinitions" as const,
      updates: [{pivotId: command.pivotId, definition: prepared.definition}]}};
  }
  if (command.kind === "session.editPivotAxisPresentation") {
    const prepared = prepareWorkbookPivotAxisPresentation(model, command.fieldId, command.edit);
    if (prepared.status === "rejected") return prepared;
    return {status: "prepared" as const, command: {kind: "pivot.setDefinitions" as const,
      updates: [{pivotId: command.pivotId, definition: prepared.definition}]}};
  }
  if (command.kind === "session.editPivotAxisFilter") {
    const prepared = prepareWorkbookPivotAxisFilter(snapshot, command.pivotId, command.fieldId, command.edit);
    if (prepared.status === "rejected") return prepared;
    return {status: "prepared" as const, command: {kind: "pivot.setDefinitions" as const,
      updates: [{pivotId: command.pivotId, definition: prepared.definition}]}};
  }
  if (command.kind === "session.editPivotItemFilter") {
    const prepared = prepareWorkbookPivotItemFilter(snapshot, command.pivotId, command.filterId, command.edit);
    if (prepared.status === "rejected") return prepared;
    return {status: "prepared" as const, command: {kind: "pivot.setDefinitions" as const,
      updates: [{pivotId: command.pivotId, definition: prepared.definition}]}};
  }
  if (command.kind === "session.patchPivotMeasure") {
    const prepared = prepareWorkbookPivotMeasure(model, command.measureId, command.patch);
    if (prepared.status === "rejected") return prepared;
    return {status: "prepared" as const, command: {kind: "pivot.setDefinitions" as const,
      updates: [{pivotId: command.pivotId, definition: prepared.definition}]}};
  }
  if (command.kind === "session.patchPivotPresentation") {
    const prepared = prepareWorkbookPivotPresentation(model, command.patch);
    if (prepared.status === "rejected") return prepared;
    return {status: "prepared" as const, command: {kind: "pivot.setDefinitions" as const,
      updates: [{pivotId: command.pivotId, definition: prepared.definition}]}};
  }
  if (command.kind === "session.editPivotField") {
    const prepared = prepareWorkbookPivotFieldEdit(model, command.edit);
    if (prepared.status === "rejected") return prepared;
    return {status: "prepared" as const, command: {kind: "pivot.setDefinitions" as const,
      updates: [{pivotId: command.pivotId, definition: prepared.definition}]}};
  }
  if (command.kind === "session.refreshAllPivots") {
    if (!model.refreshAllCommand) return {status: "rejected" as const, code: "unavailable", message: "A report does not permit refreshing its source."};
    return {status: "prepared" as const, command: {kind: "pivot.refresh" as const, pivotIds: snapshot.workbook.pivotReports().map(report => report.id)}};
  }
  if (command.kind === "session.deletePivot") {
    const deletion = {kind: "pivot.delete" as const, pivotIds: [command.pivotId]};
    // The UI owns the report/source lifecycle. The lower-level delete command
    // deliberately keeps reusable sources; deleting the last UI report cleans
    // up its source in the same transaction after dependent objects are removed.
    const shared = snapshot.workbook.pivotReports().some(report => report.id !== command.pivotId && report.sourceId === model.source.id);
    return {status: "prepared" as const, command: shared ? deletion : {kind: "workbook.batch" as const,
      commands: [deletion, {kind: "pivot.deleteSources" as const, sourceIds: [model.source.id]}]}};
  }
  if (command.kind === "session.refreshPivot" && !model.refreshCommand)
    return {status: "rejected" as const, code: "unavailable", message: "A linked report does not permit refreshing this source."};
  const next: WorkbookCommand = command.kind === "session.refreshPivot" ? {kind: "pivot.refresh",
    pivotIds: snapshot.workbook.pivotReports().filter(report => report.sourceId === model.source.id).map(report => report.id)}
    : {kind: "pivot.rename", pivotId: command.pivotId, name: command.name};
  return {status: "prepared" as const, command: next};
}
