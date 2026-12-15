import {colToLetter} from "@msheet/core/cell-address";
import type {CellCoord} from "@msheet/core/types";

/** The absolute, sheet-qualified defined-name form of a rectangle (`='Sheet 1'!$A$1:$B$2`). */
export function formatWorkbookNamedRangeReference(sheet: string, start: Readonly<CellCoord>, end: Readonly<CellCoord>) {
  const label = (cell: Readonly<CellCoord>) => `$${colToLetter(cell.col)}$${cell.row + 1}`;
  const first = label(start), last = label(end);
  return `='${sheet.replace(/'/g, "''")}'!${first}${first === last ? "" : `:${last}`}`;
}
