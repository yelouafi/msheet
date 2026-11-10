import {ownData, type Immutable} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import {colToLetter, coordToLabel, MAX_ROWS} from "@msheet/core/cell-address";
import type {CellCoord, SelectionRange} from "@msheet/core/types";
import {buildFormulaAxisReferenceLabel, buildFormulaRangeReferenceLabel, buildFormulaReferenceLabel, isFormulaReferenceInput, serializeSheetName,
  type FormulaReferenceLabelContext} from "@msheet/formula-language";
import {resolveFormulaDialect} from "@msheet/formula/dialect";
import type {WorkbookSnapshot} from "@msheet/workbook-runtime";
import {startConditionalFormulaReferenceEdit} from "./conditional-format-formulas";
import {formatWorkbookNamedRangeReference} from "./workbook-named-range-reference";
import {sameWorkbookSessionSelection, type WorkbookSessionSelection} from "./workbook-session-selection";
import type {WorkbookSessionSnapshot} from "./workbook-session";

/** `range` fields hold plain A1 references; `formula` fields insert the reference into a formula at the caret. */
export type WorkbookReferencePickMode = "range" | "formula";
/** `owner` fields only accept ranges on their owner sheet; `any` fields accept a sheet-qualified reference. */
export type WorkbookReferencePickSheetPolicy = "owner" | "any";
/** Range mode: `relative` (default) is `A1:B2`, sheet-qualified off the owner sheet; `absolute` is the defined-name
 * form `='Sheet1'!$A$1:$B$2`, always sheet-qualified; `fixed` is a dialog's absolute form `=$A$1:$B$2`, sheet-qualified
 * off the owner sheet (Create Table). */
export type WorkbookReferencePickStyle = "relative" | "absolute" | "fixed";
export interface WorkbookReferencePickRequest {
  /** The field being filled; one pick is active at a time. */
  readonly targetId: string;
  readonly mode: WorkbookReferencePickMode;
  /** Without it only the last selected range is projected. */
  readonly allowMultiple: boolean;
  readonly sheetPolicy: WorkbookReferencePickSheetPolicy;
  /** References on this sheet are unqualified; others carry a sheet prefix. */
  readonly ownerSheetId: string;
  readonly style?: WorkbookReferencePickStyle;
  /** Range mode only: project header intent as whole axes when the field supports it. */
  readonly axes?: "whole";
  /** Formula mode: the field text and caret the reference is inserted at. */
  readonly input?: {readonly value: string; readonly selectionStart: number; readonly selectionEnd: number};
}
export interface WorkbookReferencePickState extends WorkbookReferencePickRequest {
  /** The selection before the pick, restored when it ends (commit or cancel). */
  readonly prior: WorkbookSessionSelection & {readonly selectedSheetObjectId: string | null};
  /** The selection has left the captured one, or a grid gesture selected cells, during the pick: from then on it is
   * projected even when it is the captured one (picking the cell that was selected before the pick). */
  readonly moved: boolean;
}
export interface WorkbookReferencePickProjection {
  readonly sheetId: string;
  readonly ranges: readonly Immutable<SelectionRange>[];
  /** The reference alone: sheet prefix when off the owner sheet, ranges joined by the locale's list separator. */
  readonly reference: string;
  /** The field text after the pick (formula mode: the formula with the reference inserted at the caret). */
  readonly value: string;
  readonly cursor: number;
}
export interface WorkbookReferencePickReadModel {
  readonly targetId: string;
  readonly mode: WorkbookReferencePickMode;
  readonly sheetPolicy: WorkbookReferencePickSheetPolicy;
  readonly ownerSheetId: string;
  /** Null until the live selection first leaves the one captured when the pick began. */
  readonly projection: WorkbookReferencePickProjection | null;
  /** `crossSheet`: an owner-only field is picking on another sheet; commit is rejected. */
  readonly error: "crossSheet" | null;
}
export type WorkbookReferencePickCommitResult =
  | ({readonly status: "committed"; readonly targetId: string} & WorkbookReferencePickProjection)
  | {readonly status: "unchanged"; readonly targetId: string}
  | {readonly status: "rejected"; readonly code: "notPicking" | "crossSheet"};

/** Shared whole-axis labels for formulas and fields; finite pick projections stay grid-clipped. */
export function formatWorkbookWholeReference(workbook: Pick<WorkbookSnapshot, "sheets">, options: {
  readonly ownerSheetId: string; readonly sheetId: string; readonly start: Readonly<CellCoord>; readonly end: Readonly<CellCoord>;
  readonly whole?: SelectionRange["whole"]; readonly absolute?: boolean;
}): string | null {
  if (!options.whole) return null;
  const {topLeft, bottomRight} = normalizeBounds(options);
  const columns = options.whole === "columns", sheet = options.whole === "sheet";
  return buildFormulaAxisReferenceLabel({axis: columns ? "columns" : "rows",
    start: sheet ? 0 : columns ? topLeft.col : topLeft.row,
    end: sheet ? MAX_ROWS - 1 : columns ? bottomRight.col : bottomRight.row, absolute: options.absolute ?? false},
  options.sheetId, {editingSheetId: options.ownerSheetId,
    sheets: Object.fromEntries(workbook.sheets.map(sheet => [sheet.id, {name: sheet.name}]))});
}

/** One label rule for picked references: field picks and the formula bar's reference editing. `editingCell` (the
 * formula bar) also names table cells by structured reference and PivotTable cells by GETPIVOTDATA. */
export function formatWorkbookReferenceLabel(workbook: WorkbookSnapshot, options: {
  readonly mode: WorkbookReferencePickMode; readonly ownerSheetId: string; readonly sheetId: string;
  readonly start: Readonly<CellCoord>; readonly end: Readonly<CellCoord>; readonly editingCell?: Readonly<CellCoord>;
  readonly style?: WorkbookReferencePickStyle; readonly whole?: SelectionRange["whole"]; readonly axes?: "whole";
}): string {
  const {sheetId, ownerSheetId, start, end, editingCell} = options;
  if (options.mode === "range") {
    const sheet = workbook.sheets.find(sheet => sheet.id === sheetId);
    if (options.style === "absolute" && sheet) {
      const whole = formatWorkbookWholeReference(workbook, {...options, ownerSheetId: sheetId, absolute: true});
      return whole === null ? formatWorkbookNamedRangeReference(sheet.name, start, end) : `='${sheet.name.replace(/'/g, "''")}'!${whole}`;
    }
    if (options.axes === "whole") {
      const whole = formatWorkbookWholeReference(workbook, options);
      if (whole !== null) return whole;
    }
    if (options.style === "fixed") {
      const label = (cell: Readonly<CellCoord>) => `$${colToLetter(cell.col)}$${cell.row + 1}`, first = label(start), last = label(end);
      return `${sheet && sheetId !== ownerSheetId ? `${serializeSheetName(sheet.name)}!` : ""}${first}${first === last ? "" : `:${last}`}`;
    }
    const first = coordToLabel(start), last = coordToLabel(end);
    return `${sheet && sheetId !== ownerSheetId ? `${serializeSheetName(sheet.name)}!` : ""}${first}${first === last ? "" : `:${last}`}`;
  }
  const whole = formatWorkbookWholeReference(workbook, options);
  if (whole !== null) return whole;
  // Formula-language label builders are read-only; their option types predate immutable snapshots.
  const context: FormulaReferenceLabelContext = {editingSheetId: ownerSheetId,
    sheets: Object.fromEntries(workbook.sheets.map(sheet => [sheet.id, {name: sheet.name}])),
    namedRanges: workbook.namedRanges as FormulaReferenceLabelContext["namedRanges"],
    ...(editingCell ? {editingCell, tables: workbook.tables as FormulaReferenceLabelContext["tables"]} : {})};
  return start.row === end.row && start.col === end.col
    ? (editingCell ? workbook.pivotFormulaReference(sheetId, start, ownerSheetId) : null) ?? buildFormulaReferenceLabel(start, sheetId, context)
    : buildFormulaRangeReferenceLabel(start, end, sheetId, context);
}

export function captureWorkbookReferencePickRequest(workbook: WorkbookSnapshot, input: WorkbookReferencePickRequest): Immutable<WorkbookReferencePickRequest> {
  const request = ownData(input);
  if (!request || typeof request.targetId !== "string" || !request.targetId || !["range", "formula"].includes(request.mode)
    || typeof request.allowMultiple !== "boolean" || !["owner", "any"].includes(request.sheetPolicy)
    || request.style !== undefined && (request.mode !== "range" || !["relative", "absolute", "fixed"].includes(request.style))
    || request.axes !== undefined && (request.mode !== "range" || request.axes !== "whole")
    || !workbook.sheets.some(sheet => sheet.id === request.ownerSheetId)) throw new TypeError("Invalid reference pick.");
  const text = request.input;
  if (text !== undefined && (request.mode !== "formula" || typeof text.value !== "string"
    || ![text.selectionStart, text.selectionEnd].every(index => Number.isSafeInteger(index) && index >= 0 && index <= text.value.length)))
    throw new TypeError("Invalid reference pick input.");
  return request;
}

/** The live selection projected into the picking field, or null when no pick is active. */
export function getWorkbookReferencePickReadModel(snapshot: WorkbookSessionSnapshot): WorkbookReferencePickReadModel | null {
  const pick = snapshot.referencePick;
  if (!pick) return null;
  const common = {targetId: pick.targetId, mode: pick.mode, sheetPolicy: pick.sheetPolicy, ownerSheetId: pick.ownerSheetId};
  if (!pick.moved && sameWorkbookSessionSelection(pick.prior, snapshot)) return ownData({...common, projection: null, error: null});
  const sheetId = snapshot.activeSheetId, workbook = snapshot.workbook;
  const selected = pick.allowMultiple ? snapshot.selection.ranges : snapshot.selection.ranges.slice(-1);
  const ranges = selected.map(range => {
    const bounds = normalizeBounds(range);
    const whole = pick.mode === "formula" || pick.axes === "whole" ? range.whole : undefined;
    return {start: bounds.topLeft, end: bounds.bottomRight, ...(whole ? {whole} : {})};
  });
  const separator = `${resolveFormulaDialect(workbook.settings).argumentSeparator} `;
  const reference = ranges.map(range => formatWorkbookReferenceLabel(workbook, {mode: pick.mode, ownerSheetId: pick.ownerSheetId, sheetId, style: pick.style, axes: pick.axes, ...range}))
    .join(separator);
  let value = pick.style === "fixed" ? `=${reference}` : reference, cursor = value.length;
  if (pick.mode === "formula") {
    const input = pick.input ?? {value: "", selectionStart: 0, selectionEnd: 0};
    ({value, cursor} = startConditionalFormulaReferenceEdit({value: input.value, label: reference, selectionStart: input.selectionStart,
      selectionEnd: input.selectionEnd, target: ranges[0].start, current: ranges[0].end, sheetId, activeState: null,
      replaceNonFormulaValue: !isFormulaReferenceInput(input.value)}));
  }
  return ownData({...common, projection: {sheetId, ranges, reference, value, cursor},
    error: pick.sheetPolicy === "owner" && sheetId !== pick.ownerSheetId ? "crossSheet" : null});
}
