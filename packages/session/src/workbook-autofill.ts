import {toRuntimeCellRange} from "./workbook-selection-axes";
import {getAutofillPlan} from "@msheet/core/autofill-plan";
import {normalizeBounds} from "@msheet/core/bounds";
import {ownData} from "@msheet/core/owned-data";
import {CalculationLimitError, type WorkbookCommand} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export interface WorkbookAutofillCommand {
  readonly kind: "session.autofill";
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly selection: WorkbookSessionSnapshot["selection"];
  readonly target: {readonly row: number; readonly col: number};
}

/** Source eligibility is semantic; the renderer owns the handle and drag geometry. */
function deriveWorkbookAutofillReadModel(snapshot: WorkbookSessionSnapshot) {
  if (snapshot.editing || snapshot.selection.ranges.length !== 1) return null;
  const sheetId = snapshot.activeSheetId, sheet = snapshot.workbook.sheet(sheetId), range = snapshot.selection.ranges[0];
  try {
    const inspection = snapshot.workbook.mergeOptions(sheetId, toRuntimeCellRange(range));
    if (inspection.hasMerge || Object.values(inspection.modes).some(mode => mode.code === "calculationLimit")) return null;
  } catch (error) {if (error instanceof CalculationLimitError) return null; throw error;}
  const bounds = normalizeBounds(range);
  return ownData({sheetId, bounds, maximum: {row: sheet.rows - 1, col: sheet.columns - 1},
    command: {kind: "session.autofill" as const, sheetId, expectedRevision: snapshot.workbook.revision,
      selection: snapshot.selection, target: bounds.bottomRight}});
}

const cache = new WeakMap<WorkbookSessionSnapshot, ReturnType<typeof deriveWorkbookAutofillReadModel>>();
export function getWorkbookAutofillReadModel(snapshot: WorkbookSessionSnapshot) {
  if (!cache.has(snapshot)) cache.set(snapshot, deriveWorkbookAutofillReadModel(snapshot));
  return cache.get(snapshot)!;
}

export function resolveWorkbookAutofillTarget(model: NonNullable<ReturnType<typeof getWorkbookAutofillReadModel>>, target: {readonly row: number; readonly col: number}) {
  if (![target.row, target.col].every(value => Number.isSafeInteger(value) && value >= 0)
    || target.row > model.maximum.row || target.col > model.maximum.col) return null;
  const selected = model.command.selection;
  const plan = getAutofillPlan({activeCell: {...selected.activeCell}, ranges: selected.ranges.map(range => ({start: {...range.start}, end: {...range.end}}))}, target);
  return plan ? ownData({bounds: plan.expanded, command: {...model.command, target: {...target}}}) : null;
}

export function prepareWorkbookAutofill(snapshot: WorkbookSessionSnapshot, intent: WorkbookAutofillCommand) {
  const rejected = (code: string, message: string) => ({status: "rejected" as const, code, message});
  if (intent.expectedRevision !== snapshot.workbook.revision) return rejected("staleRevision", "The workbook changed during autofill.");
  if (intent.sheetId !== snapshot.activeSheetId || JSON.stringify(intent.selection) !== JSON.stringify(snapshot.selection))
    return rejected("selectionChanged", "The source selection changed during autofill.");
  const model = getWorkbookAutofillReadModel(snapshot);
  if (!model) return rejected("autofillUnavailable", "Autofill requires one unmerged selection outside cell editing.");
  const target = intent.target;
  if (!target || ![target.row, target.col].every(value => Number.isSafeInteger(value) && value >= 0)
    || target.row > model.maximum.row || target.col > model.maximum.col) return rejected("invalidAutofillTarget", "The autofill target is outside its worksheet.");
  const selection = {activeCell: {...intent.selection.activeCell}, ranges: intent.selection.ranges.map(range => ({start: {...range.start}, end: {...range.end}}))};
  const plan = getAutofillPlan(selection, target);
  const command: WorkbookCommand = {kind: "range.autofill", sheetId: intent.sheetId, source: selection.ranges[0], target};
  return {status: "prepared" as const, command, target: {activeSheetId: intent.sheetId, selection: {
    activeCell: selection.activeCell, ranges: plan ? [{start: plan.expanded.topLeft, end: plan.expanded.bottomRight}] : selection.ranges,
  }}};
}
