import {readAuthoredFormat, type AuthoredFormatSource} from "./authored-format-base";
import type { WorksheetProtection } from "@msheet/core/types";
import type { SingleWorkbookCommand } from "../commands";
import type { Immutable } from "../internal/owned-data";
import type { CellStore } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CommandRejection } from "../command-rejection";

type CellCommand = Extract<SingleWorkbookCommand, {kind: "cells.write" | "cells.format" | "cells.borders" | "cells.annotate"}>;
/** Edit-safety policy over a single sheet. Password-protected editable ranges
 * remain locked until an explicit verified grant mechanism exists. */
export function checkCellCommandProtection(protection: Immutable<WorksheetProtection> | undefined, cells: CellStore<AuthoredCell>,
  command: Immutable<CellCommand>, budget: CalculationBudget, axes: Pick<AuthoredFormatSource, "rowFormats" | "columnFormats"> = {}): CommandRejection | undefined {
  if (!protection || !Array.isArray(command.writes) || !command.writes.length) return undefined;
  const denied = (): CommandRejection => ({status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit this edit."});
  if (command.kind === "cells.borders") return protection.permissions.formatCells ? undefined : denied();
  for (const write of command.writes) {
    budget.charge("maxCellReads", 1);
    // Command schema validation owns malformed data; do not read invalid points.
    if (!write || ![write.row, write.col].every(n => Number.isSafeInteger(n) && n >= 0 && n < Number.MAX_SAFE_INTEGER)) continue;
    if (command.kind === "cells.write" && !isProtectedCellEditable(protection, cells, write.row, write.col, budget, axes)) return denied();
    if (command.kind === "cells.format") {
      const patch = "format" in write ? write.format : undefined;
      if (!protection.permissions.formatCells || patch && (patch.locked !== undefined || patch.hiddenFormula !== undefined)) return denied();
    }
    if (command.kind === "cells.annotate") {
      if (("note" in write && write.note !== undefined || "commentThread" in write && write.commentThread !== undefined)
        && !protection.permissions.editObjects) return denied();
      if ("hyperlink" in write && write.hyperlink !== undefined
        && (!protection.permissions.insertHyperlinks || !isProtectedCellEditable(protection, cells, write.row, write.col, budget, axes))) return denied();
    }
  }
  return undefined;
}

export function isProtectedCellEditable(protection: Immutable<WorksheetProtection>, cells: CellStore<AuthoredCell>,
  row: number, col: number, budget: CalculationBudget, axes: Pick<AuthoredFormatSource, "rowFormats" | "columnFormats"> = {}) {
    budget.charge("maxCellReads", 1);
    if (readAuthoredFormat({cells, rowFormats: axes.rowFormats, columnFormats: axes.columnFormats}, row, col)?.locked === false) return true;
    for (const group of protection.editableRanges ?? []) {
      budget.charge("maxCellReads", 1);
      if (group.access.kind !== "open") continue;
      for (const range of group.ranges) {
        budget.charge("maxCellReads", 1);
        if (row >= Math.min(range.start.row, range.end.row) && row <= Math.max(range.start.row, range.end.row)
          && col >= Math.min(range.start.col, range.end.col) && col <= Math.max(range.start.col, range.end.col)) return true;
      }
    }
    return false;
}
