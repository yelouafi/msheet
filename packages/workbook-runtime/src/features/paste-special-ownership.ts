import {validateCopyDestinationSpills} from "./copy-range-guards";
import {packCellKey, type CellKey} from "@msheet/core/cell-address";
import {isCoordInBounds, normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import type {CellCoord} from "@msheet/core/types";
import {readStoredCell, type CellStore} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import type {AuthoredSheet, CalculatedCell} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import type {GeneratedSheet} from "../model/generated-sheet";
import {isProtectedCellEditable} from "./cell-command-protection";

/** Finite paste checks exact prepared membership: gaps and skipped blanks cannot
 * complete a spill. Whole-axis replacement uses ordinary paste's lane footprint. */
export function checkPasteSpecialContentOwnership(sheet: Immutable<Pick<AuthoredSheet, "cells" | "merges" | "protection" | "rowFormats" | "columnFormats">> & {readonly calculated: CellStore<CalculatedCell>; readonly generated?: Immutable<GeneratedSheet>},
  affected: readonly Readonly<CellCoord>[], budget: CalculationBudget, wholeAxis?: Immutable<RectBounds>) {
  if (wholeAxis) {
    try {
      validateCopyDestinationSpills({rows: wholeAxis.bottomRight.row + 1, cols: wholeAxis.bottomRight.col + 1, calculated: sheet.calculated}, wholeAxis, budget);
    } catch (error) {
      if (error instanceof TypeError) return {status: "rejected" as const, code: "invalidRangeCopy", message: error.message};
      throw error;
    }
  }
  const selected = new Set<CellKey>();
  for (const {row, col} of affected) {budget.charge("maxMaterializedCells", 1); selected.add(packCellKey(row, col));}
  const checked = new Set<CellKey>();
  for (const coord of affected) {
    budget.charge("maxCellReads", 1);
    if (sheet.protection && !isProtectedCellEditable(sheet.protection, sheet.cells, coord.row, coord.col, budget, sheet))
      return {status: "rejected" as const, code: "worksheetProtected", message: "Worksheet protection does not permit this Paste Special edit."};
    for (const key in sheet.merges) if (Object.hasOwn(sheet.merges, key)) {
      budget.charge("maxCellReads", 1);
      const range = sheet.merges[key];
      if (isCoordInBounds(normalizeBounds(range), coord)) throw new TypeError("Paste Special intersects merged cells.");
    }
    for (const region of sheet.generated?.regions ?? []) {
      budget.charge("maxCellReads", 1);
      if (isCoordInBounds(normalizeBounds(region.range), coord)) throw new TypeError("Paste Special intersects a generated Pivot result.");
    }
    if (wholeAxis) continue;
    const entry = readStoredCell<CalculatedCell>(sheet.calculated, coord.row, coord.col);
    if (!entry.present || !entry.value.spill) continue;
    const anchor = entry.value.spill.kind === "anchor" ? coord : entry.value.spill.anchor;
    const key = packCellKey(anchor.row, anchor.col);
    if (checked.has(key)) continue;
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1); checked.add(key);
    const owner = readStoredCell<CalculatedCell>(sheet.calculated, anchor.row, anchor.col);
    const spill = owner.present ? owner.value.spill : undefined;
    if (spill?.kind !== "anchor") throw new TypeError("Missing destination spill owner.");
    for (let row = anchor.row; row < anchor.row + spill.height; row++) {
      for (let col = anchor.col; col < anchor.col + spill.width; col++) {
        budget.charge("maxCellReads", 1);
        if (!selected.has(packCellKey(row, col))) throw new TypeError("Paste Special must overwrite the complete destination spill.");
      }
    }
  }
  return undefined;
}
