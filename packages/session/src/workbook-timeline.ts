import {getSerialDateParts} from "@msheet/core/temporal";
import {ownData} from "@msheet/core/owned-data";
import type {PivotTimelineLevel} from "@msheet/core/types";
import {formatCellValue} from "./cell-display";
import {getWorkbookSlicerReadModel} from "./workbook-slicer";
import type {WorkbookSlicerEditorCommand} from "./workbook-slicer-editor";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export const WORKBOOK_TIMELINE_LEVELS = ["year", "quarter", "month", "day"] as const;
export interface WorkbookTimelineRangeCommand {
  readonly kind: "session.selectTimelineRange";
  readonly objectId: string;
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly level: PivotTimelineLevel;
  readonly startBucketKey: string;
  readonly endBucketKey: string;
}
function derive(snapshot: WorkbookSessionSnapshot, objectId: string) {
  const read = getWorkbookSlicerReadModel(snapshot, objectId);
  if (read?.object.slicer.presentation !== "timeline") return null;
  const level = read.object.slicer.timelineLevel ?? "month", settings = snapshot.workbook.settings;
  const byKey = new Map<string, {key: string; label: string; count: number; memberKeys: string[]; selected: boolean; sortValue: number}>();
  for (const member of read.members) {
    const value = member.value;
    if (!value || typeof value !== "object" || value.kind !== "number") continue;
    const parts = getSerialDateParts(value.value), {year, month, day} = parts;
    if (![year, month, day].every(Number.isFinite)) continue;
    const quarter = Math.floor((month - 1) / 3) + 1;
    const key = level === "year" ? `year:${year}` : level === "quarter" ? `quarter:${year}:Q${quarter}`
      : level === "month" ? `month:${year}-${String(month).padStart(2, "0")}` : `day:${year}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
    const existing = byKey.get(key);
    if (existing) {existing.count += member.count; existing.memberKeys.push(member.key); existing.selected ||= member.selected; continue;}
    const label = level === "year" ? String(year) : level === "quarter" ? `Q${quarter} ${year}` : formatCellValue(
      {input: "", value, format: {displayFormat: level === "month" ? "mmm yyyy" : "d mmm yyyy"}}, settings.locale,
      settings.dateOrderPreference, settings.decimalSeparator, settings.thousandsSeparator, settings.functionLanguage);
    byKey.set(key, {key, label, count: member.count, memberKeys: [member.key], selected: member.selected,
      sortValue: year * 10000 + (level === "year" ? 0 : level === "quarter" ? quarter * 300 : month * 100) + (level === "day" ? day : 0)});
  }
  const buckets = [...byKey.values()].sort((a, b) => a.sortValue - b.sortValue);
  const selected = buckets.filter(bucket => bucket.selected), start = selected[0]?.key ?? null, end = selected.at(-1)?.key ?? null;
  const target = {kind: "session.selectTimelineRange" as const, objectId, sheetId: read.object.sheetId, expectedRevision: snapshot.workbook.revision, level};
  const command = (startBucketKey: string, endBucketKey: string): WorkbookTimelineRangeCommand | null => read.enabled ? {...target, startBucketKey, endBucketKey} : null;
  return ownData({level, selectedStartBucketKey: start, selectedEndBucketKey: end,
    buckets: buckets.map(bucket => ({...bucket, selectCommand: command(bucket.key, bucket.key), extendCommand: command(start ?? bucket.key, bucket.key)})),
    levelOptions: WORKBOOK_TIMELINE_LEVELS.map(candidate => ({level: candidate, active: candidate === level,
      command: read.anchorTarget ? {kind: "session.editSlicer" as const, objectId, sheetId: read.object.sheetId, expectedRevision: snapshot.workbook.revision,
        edit: {kind: "timelineLevel" as const, level: candidate}} satisfies WorkbookSlicerEditorCommand : null}))});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookTimelineReadModel(snapshot: WorkbookSessionSnapshot, objectId: string) {
  let models = cache.get(snapshot); if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(objectId)) models.set(objectId, derive(snapshot, objectId));
  return models.get(objectId) ?? null;
}
export function prepareWorkbookTimelineRange(snapshot: WorkbookSessionSnapshot, command: WorkbookTimelineRangeCommand) {
  const read = getWorkbookSlicerReadModel(snapshot, command.objectId), timeline = getWorkbookTimelineReadModel(snapshot, command.objectId);
  const reject = () => ({status: "rejected" as const, code: "invalidTimelineRange", message: "Choose an available timeline interval."});
  if (!read?.enabled || !timeline || read.object.sheetId !== command.sheetId || timeline.level !== command.level) return reject();
  const start = timeline.buckets.findIndex(bucket => bucket.key === command.startBucketKey), end = timeline.buckets.findIndex(bucket => bucket.key === command.endBucketKey);
  if (start < 0 || end < 0) return reject();
  const keys = new Set(timeline.buckets.slice(Math.min(start, end), Math.max(start, end) + 1).flatMap(bucket => bucket.memberKeys));
  return ownData({status: "prepared" as const, command: {kind: "slicer.setSelection" as const, objectId: command.objectId,
    values: read.members.filter(member => keys.has(member.key)).map(member => member.value)}});
}
