import {readAuthoredFormat, type AuthoredFormatSource} from "./authored-format-base";
import type {WorksheetProtection} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import {readStoredCell, type CellStore} from "../internal/cell-store";
import {equalData} from "../internal/equal-data";
import type {Immutable} from "../internal/owned-data";
import type {AuthoredCell} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import type {CommandRejection} from "../command-rejection";
import {isProtectedCellEditable} from "./cell-command-protection";

/** Rich replacement checks the original protection, including blank destination
 * cells. Copied unlocked formatting can never grant permission to its own edit. */
export interface RangeReplacementProtectionInput extends Pick<AuthoredFormatSource, "rowFormats" | "columnFormats"> {
  readonly protection?: Immutable<WorksheetProtection>;
  readonly before: CellStore<AuthoredCell>; readonly after: CellStore<AuthoredCell>;
  readonly bounds: Immutable<RectBounds>; readonly rulesChanged: boolean; readonly bordersChanged: boolean;
}
export function checkCopyRangeProtection(input: RangeReplacementProtectionInput, budget: CalculationBudget): CommandRejection | undefined {
  const protection = input.protection;
  if (!protection) return undefined;
  const denied = (): CommandRejection => ({status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit this range copy."});
  if (input.rulesChanged || input.bordersChanged && !protection.permissions.formatCells) return denied();
  const {topLeft, bottomRight} = input.bounds;
  const beforeSource = {...input, cells: input.before}, afterSource = {...input, cells: input.after};
  for (let row = topLeft.row; row <= bottomRight.row; row++) for (let col = topLeft.col; col <= bottomRight.col; col++) {
    if (!isProtectedCellEditable(protection, input.before, row, col, budget, input)) return denied();
    budget.charge("maxCellReads", 2);
    const oldEntry = readStoredCell(input.before, row, col), newEntry = readStoredCell(input.after, row, col);
    const before = oldEntry.present ? oldEntry.value : undefined, after = newEntry.present ? newEntry.value : undefined;
    const oldFormat = readAuthoredFormat(beforeSource, row, col, oldEntry);
    const newFormat = readAuthoredFormat(afterSource, row, col, newEntry);
    if (!equalData(oldFormat, newFormat) && (!protection.permissions.formatCells
      || oldFormat?.locked !== newFormat?.locked || oldFormat?.hiddenFormula !== newFormat?.hiddenFormula)) return denied();
    if ((!equalData(before?.note, after?.note) || !equalData(before?.commentThread, after?.commentThread)) && !protection.permissions.editObjects) return denied();
    if (!equalData(before?.hyperlink, after?.hyperlink) && !protection.permissions.insertHyperlinks) return denied();
  }
  return undefined;
}
