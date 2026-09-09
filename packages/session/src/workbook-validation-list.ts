import {ownData} from "@msheet/core/owned-data";
import {getMergeBounds, resolveMergeAnchor} from "@msheet/core/merges";
import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import type {CellCoord} from "@msheet/core/types";
import {CalculationLimitError, type WorkbookSnapshot} from "@msheet/workbook-runtime";
import {getWorkbookCellReadModel} from "./workbook-cell-read-model";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export interface WorkbookValidationListCommand {
  readonly kind: "session.selectValidationListValue";
  readonly sheetId: string;
  readonly cell: Readonly<CellCoord>;
  readonly ruleId: string;
  readonly value: string;
}

function deriveWorkbookValidationControlReadModel(snapshot: WorkbookSessionSnapshot) {
  if (snapshot.editing) return null;
  const workbook = snapshot.workbook, sheetId = snapshot.activeSheetId, sheet = workbook.sheet(sheetId);
  const bounds = getMergeBounds(sheet, snapshot.selection.activeCell), cell = bounds.topLeft;
  const rule = [...(sheet.dataValidationRules ?? [])].reverse().find(rule => rule.ranges.some(range => isCoordInBounds(normalizeBounds(range), cell)));
  if (!rule) return null;
  const kind = rule.condition.kind === "list" ? "list" as const : "inputHelp" as const;
  if (kind === "inputHelp" && !rule.inputMessage?.title?.trim() && !rule.inputMessage?.message?.trim()) return null;
  let list: NonNullable<ReturnType<WorkbookSnapshot["dataValidation"]>>["list"], readError: string | undefined;
  try {if (kind === "list") list = workbook.dataValidation(sheetId, cell)?.list;}
  catch (error) {readError = error instanceof Error ? error.message : String(error);}
  const presentation = getWorkbookCellReadModel(snapshot, cell);
  if (presentation.hidden) return null;
  const currentValue = presentation.display.text.trim().toLocaleLowerCase(workbook.settings.locale);
  return ownData({id: JSON.stringify([sheetId, cell.row, cell.col, rule.id, kind]), kind, sheetId, cell, bounds, ruleId: rule.id,
    enabled: !readError && !list?.error && (!sheet.protection || presentation.cell?.format?.locked === false),
    inputMessage: rule.inputMessage, sourceError: list?.error, readError,
    options: (list?.values ?? []).map(value => ({label: value, value,
      selected: value.trim().toLocaleLowerCase(workbook.settings.locale) === currentValue,
      command: {kind: "session.selectValidationListValue" as const, sheetId, cell, ruleId: rule.id, value}})),
  });
}

/** Queued choices revalidate the rule, merge owner and available values. */
export function prepareWorkbookValidationListCommand(workbook: WorkbookSnapshot, command: WorkbookValidationListCommand) {
  const rejected = (code: string, message: string) => ({status: "rejected" as const, code, message});
  const sheet = workbook.sheets.find(sheet => sheet.id === command.sheetId && sheet.visibility === "visible"), cell = command.cell;
  if (!sheet || !cell || ![cell.row, cell.col].every(value => Number.isSafeInteger(value) && value >= 0)
    || cell.row >= sheet.rows || cell.col >= sheet.columns) return rejected("staleValidation", "The validation cell is no longer available.");
  const anchor = resolveMergeAnchor(workbook.sheet(sheet.id), cell);
  if (anchor.row !== cell.row || anchor.col !== cell.col) return rejected("staleValidation", "The validation cell's merge owner changed.");
  try {
    const model = workbook.dataValidation(sheet.id, cell);
    if (!model || model.rule.id !== command.ruleId || !model.list || model.list.error || !model.list.values.includes(command.value))
      return rejected("staleValidation", "The selected validation value is no longer available.");
    return ownData({status: "prepared" as const, command: {kind: "cells.write" as const, sheetId: sheet.id, writes: [{...cell, input: command.value}]}});
  } catch (error) {
    if (error instanceof CalculationLimitError) return rejected("calculationLimit", error.message);
    throw error;
  }
}
const cache = new WeakMap<WorkbookSessionSnapshot, ReturnType<typeof deriveWorkbookValidationControlReadModel>>();
export function getWorkbookValidationControlReadModel(snapshot: WorkbookSessionSnapshot) {
  if (cache.has(snapshot)) return cache.get(snapshot)!;
  const model = deriveWorkbookValidationControlReadModel(snapshot); cache.set(snapshot, model); return model;
}
export type WorkbookValidationControlReadModel = NonNullable<ReturnType<typeof getWorkbookValidationControlReadModel>>;
