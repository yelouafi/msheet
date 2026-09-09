import {colToLetter} from "@msheet/core/cell-address";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {SelectionState} from "@msheet/core/types";
import type {WorkbookCommand, WorkbookSnapshot, WorkbookSheetDetails} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getSelectedWorkbookAxisBand, hasVisibleWorkbookAxisWithGroups, getWorkbookVisibleAxisEdges} from "./workbook-axis-visibility";

type Axis = "row" | "column";
export type WorkbookOutlineCommand =
  | {readonly kind: "session.groupSelection"; readonly axis: Axis; readonly operation: "group" | "ungroup"}
  | {readonly kind: "session.setOutlineCollapsed"; readonly sheetId: string; readonly axis: Axis; readonly groupId: string; readonly collapsed: boolean; readonly expectedRevision: number}
  | {readonly kind: "session.setOutlineLevel"; readonly sheetId: string; readonly axis: Axis; readonly level: number; readonly expectedRevision: number};
type Groups = WorkbookSheetDetails["rowGroups"];
const hierarchyCache = new WeakMap<Groups, readonly (Groups[number] & {level: number})[]>();
function hierarchy(groups: Groups) {
  const cached = hierarchyCache.get(groups); if (cached) return cached;
  const stack: Groups[number][] = [];
  const result = [...groups].sort((a, b) => a.start - b.start || b.end - a.end).map(group => {
    while (stack.length && stack.at(-1)!.end < group.end) stack.pop();
    const level = stack.length + 1; stack.push(group); return {...group, level};
  });
  hierarchyCache.set(groups, result); return result;
}
function grouping(sheet: WorkbookSheetDetails, selection: Immutable<SelectionState>, axis: Axis) {
  const selected = getSelectedWorkbookAxisBand(sheet, selection, axis), groups = axis === "row" ? sheet.rowGroups : sheet.columnGroups;
  const exact = groups.find(group => group.start === selected.start && group.end === selected.end);
  const containing = groups.filter(group => group.start <= selected.start && group.end >= selected.end)
    .sort((a, b) => (a.end - a.start) - (b.end - b.start))[0];
  const contained = groups.filter(group => group.start >= selected.start && group.end <= selected.end)
    .sort((a, b) => (b.end - b.start) - (a.end - a.start))[0];
  const canGroup = selected.end - selected.start + 1 < (axis === "row" ? sheet.rows : sheet.columns) && !exact
    && groups.every(group => group.end < selected.start || group.start > selected.end
      || (group.start <= selected.start && group.end >= selected.end) || (group.start >= selected.start && group.end <= selected.end));
  return {selected, canGroup, remove: exact ?? containing ?? contained};
}
export function getWorkbookOutlineSelectionOptions(snapshot: WorkbookSessionSnapshot, axis: Axis) {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId), plan = grouping(sheet, snapshot.selection, axis);
  return (["group", "ungroup"] as const).map(operation => ({operation,
    enabled: !snapshot.editing && !sheet.protection && (operation === "group" ? plan.canGroup : !!plan.remove),
    command: {kind: "session.groupSelection" as const, axis, operation}}));
}
export function getWorkbookOutlineReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId), enabled = !snapshot.editing && !sheet.protection;
  const base = {sheetId: sheet.id, expectedRevision: snapshot.workbook.revision};
  return ownData({axes: (["row", "column"] as const).map(axis => {
    const groups = hierarchy(axis === "row" ? sheet.rowGroups : sheet.columnGroups);
    let depth = 0; for (const group of groups) depth = Math.max(depth, group.level);
    const edges = getWorkbookVisibleAxisEdges(sheet, axis);
    return {axis, groups: groups.map(group => ({...group,
      startLabel: axis === "row" ? String(group.start + 1) : colToLetter(group.start),
      endLabel: axis === "row" ? String(group.end + 1) : colToLetter(group.end),
      enabled: enabled && (group.collapsed || (edges.first !== null && edges.first < group.start) || (edges.last !== null && edges.last > group.end)),
      command: {kind: "session.setOutlineCollapsed" as const, ...base, axis, groupId: group.id, collapsed: !group.collapsed}})),
      levels: Array.from({length: depth ? depth + 1 : 0}, (_, index) => ({level: index + 1, enabled,
        command: {kind: "session.setOutlineLevel" as const, ...base, axis, level: index + 1}}))};
  })});
}
export function prepareWorkbookOutline(workbook: WorkbookSnapshot, sheetId: string,
  selection: Immutable<SelectionState>, input: WorkbookOutlineCommand) {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidOutlineSelection", message});
  if (input.axis !== "row" && input.axis !== "column") return reject("Unknown outline axis.");
  if (!workbook.sheets.some(sheet => sheet.id === sheetId && sheet.visibility === "visible")) return reject("The worksheet is no longer available.");
  const sheet = workbook.sheet(sheetId), axis = input.axis;
  if (sheet.protection) return reject("Remove worksheet protection before changing outlines.");
  let command: WorkbookCommand;
  if (input.kind === "session.groupSelection") {
    if (selection.ranges.some(range => [range.start, range.end].some(cell => cell.row >= sheet.rows || cell.col >= sheet.columns)))
      return reject("The selected cells are no longer available.");
    const plan = grouping(sheet, selection, axis);
    if (input.operation === "group") {
      if (!plan.canGroup) return reject("The selected range cannot form an outline group.");
      command = {kind: "outline.create", sheetId, axis, start: plan.selected.start, end: plan.selected.end, collapsed: false};
    } else if (input.operation === "ungroup") {
      command = {kind: "outline.remove", sheetId, axis, groupIds: plan.remove ? [plan.remove.id] : []};
    } else return reject("Unknown grouping operation.");
  } else {
    const groups = hierarchy(axis === "row" ? sheet.rowGroups : sheet.columnGroups);
    let writes: {groupId: string; collapsed: boolean}[];
    if (input.kind === "session.setOutlineCollapsed") {
      if (!groups.some(group => group.id === input.groupId) || typeof input.collapsed !== "boolean") return reject("The outline group is no longer available.");
      writes = [{groupId: input.groupId, collapsed: input.collapsed}];
    } else {
      let depth = 0; for (const group of groups) depth = Math.max(depth, group.level);
      if (!Number.isSafeInteger(input.level) || input.level < 1 || input.level > depth + 1) return reject("Unknown outline level.");
      writes = groups.map(group => ({groupId: group.id, collapsed: group.level >= input.level}));
    }
    const changes = new Map(writes.map(write => [write.groupId, write.collapsed]));
    if (!hasVisibleWorkbookAxisWithGroups(sheet, axis, groups.map(group => ({...group, collapsed: changes.get(group.id) ?? group.collapsed}))))
      return reject("At least one row or column must remain visible.");
    command = {kind: "outline.setCollapsedMany", sheetId, axis, writes};
  }
  return {status: "prepared" as const, command};
}
