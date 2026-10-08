import type { CellCoord, SpreadsheetTable } from "@msheet/core/types";
import { colToLetter } from "@msheet/core/cell-address";
import { SpreadsheetError } from "@msheet/core/errors";
import { getStructuredReferenceOccurrences, replaceStructuredReferenceOccurrences, resolveStructuredReferenceBounds, serializeSheetName } from "@msheet/formula-language";
import { detachData } from "../internal/detach-data";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Bind references to a departing table's worksheet coordinates. Table-wide
 * references become absolute ranges; current-row references keep a relative
 * row and fixed columns. The caller supplies the formula owner's implicit-table
 * membership and anchor, without granting a mutable workbook context. */
export function prepareTableRangeReferences(input: string, table: Immutable<SpreadsheetTable>, sheetName: string,
  owner: {readonly sheetId?: string; readonly cell?: Immutable<CellCoord>; readonly includeImplicit: boolean}, budget: CalculationBudget): string {
  const occurrences = getStructuredReferenceOccurrences(input);
  let detached: SpreadsheetTable | undefined;
  return replaceStructuredReferenceOccurrences(input, occurrences, occurrence => {
    budget.charge("maxDependencyEdges", 1);
    const reference = occurrence.reference;
    const applies = occurrence.mode === "explicit" ? reference.tableName?.toUpperCase() === table.name.toUpperCase() : owner.includeImplicit;
    if (!applies) return;
    if (reference.area === "thisRow" && !owner.cell)
      throw new TypeError("Converting a current-row table reference requires its formula owner's anchor.");
    detached ??= detachData<SpreadsheetTable>(table);
    const resolved = resolveStructuredReferenceBounds({...reference, tableName: table.name}, {tables: {[table.id]: detached},
      currentSheetId: owner.sheetId ?? table.sheetId, currentCell: owner.cell});
    if (resolved instanceof SpreadsheetError) return resolved.type;
    const {topLeft, bottomRight} = resolved.bounds;
    const rowPrefix = reference.area === "thisRow" ? "" : "$";
    const cell = (row: number, col: number) => `$${colToLetter(col)}${rowPrefix}${row + 1}`;
    const start = cell(topLeft.row, topLeft.col);
    const range = topLeft.row === bottomRight.row && topLeft.col === bottomRight.col ? start : `${start}:${cell(bottomRight.row, bottomRight.col)}`;
    return `${serializeSheetName(sheetName)}!${range}`;
  });
}
